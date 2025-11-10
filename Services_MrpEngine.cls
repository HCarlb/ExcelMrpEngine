VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Services_MrpEngine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Mrp Engine
Option Explicit

Private tm As Services_TimeManager
Private df As IDemandFactory
Private lowLevelService As Services_LowLevelCodeService

Private Sub Class_Initialize()

    Set lowLevelService = New Services_LowLevelCodeService
    Set tm = New Services_TimeManager
    Set df = New Factories_DemandFactoryV2
    
End Sub

Public Function Run(ByRef ctx As Models_MrpEngineContext) As Models_MrpEngineResult

    Const METHOD_NAME = "Services_MrpEngine.Run"
    
    Dim StartTime As Double
    Dim EndTime As Double
    Dim LowLevelCodes As Object
    Dim ProductId As Variant
    Dim result As New Models_MrpEngineResult
    
    Logger.LogInfo "Services_MrpEngine Starting...", METHOD_NAME
    
    ' Get a start time of timer to measure MRP execution time
    StartTime = Timer
    ctx.MrpExecutionTime = tm.GetCurrentTime
    
    ' Calculate Low Level Codes from each Product in the MBOM, so we know in what order to run the MRP.
    Set LowLevelCodes = lowLevelService.Calculate(ctx.Boms)
    
    ' Process all products and create orders, demands, capacity usage.
    For Each ProductId In LowLevelCodes.Keys
        Call ProcessSingleProduct(CStr(ProductId), ctx, result)
    Next ProductId

    ' Store the end time
    EndTime = Timer

    ' Compile the result
    result.MrpRunTime = EndTime - StartTime
    Set result.Context = ctx
    Set result.LowLevelCodes = LowLevelCodes
    Set Run = result
    
    Logger.LogInfo "MrpEngine completed in " & result.MrpRunTime & " seconds.", METHOD_NAME
    Debug.Print "MrpEngine completed in " & result.MrpRunTime & " seconds."
    
End Function

Public Sub ProcessSingleProduct( _
    ByVal ProductId As String, _
    ByRef ctx As Models_MrpEngineContext, _
    ByRef result As Models_MrpEngineResult)

    Dim Product As Models_ProductEntity
    Dim Routings As Collection
    Dim Bom As Models_BomHeaderEntity
    Dim ctxDemands As Collection 'of Demand
    Dim ctxOrders As Collection 'of Order
    Dim onHand As Double: onHand = 0
    Dim demandClones As New Collection 'of Demand
    Dim orderClones As New Collection 'of Order
    
    
    Const METHOD_NAME = "Services_MrpEngine.ProcessSingleProduct"
    
    Logger.LogInfo "Processing ProductId: " & ProductId, METHOD_NAME
    
    ' 1. Collect product initial info
    LoadProductMasterData ProductId, ctx, Product, Bom, Routings

    ' Check if Product is valid for MRP. Else bail.
    If (Product.ProductType = ProductType_None) Then
        Logger.LogWarn "ProductType of Product " & Product.Id & " is marked as 'None' and will be ignored in MRP run."
        Exit Sub
    End If
    
    LoadProductTransactionalData Product, ctx, onHand, ctxDemands, ctxOrders

    ' 2. Create demand to cover negative stock and safety stock
    HandleNegativeStock Product, onHand, ctx
    HandleSafetyStockQuantity Product, ctx
    
    ' 3. Clone the demand and ctxOrders so we dont overwrite the originals when netting
    Set orderClones = CloneOrders(ctxOrders)
    Set demandClones = CloneDemands(ctxDemands)
    
    ' 4. Sort cloned Demands and Orders so that we process them in the right sequence
    SortOrdersAndDemands Product, demandClones, orderClones

    ' 5. Reduce Cloned Demands with Balance On Hand Inventory
    ReduceDemandWithAvailableStock Product, onHand, demandClones, orderClones
    
    ' 6. Reduce Cloned Demands with Cloned Orders
    ReduceDemandWithMrpRelevantOrders Product, onHand, demandClones, orderClones
      
    ' 7. For produced materials remaining demand, create planned ctxOrders and dependent demand via the relations in bill of materials.
    HandleMakeProducts Product, ctx, demandClones
    
    '8. Handle Procured BUY materials. Produce purchase orders fron purchasing reqs.(and indep demands)
    HandleBuyProducts Product, ctx, demandClones

    '9. Calculate Projected Stock
    CalculateProjectedStock Product, ctx

End Sub

Private Function IsValidElementType(eType As ElementType) As Boolean

    Select Case eType
        Case ElementType_SafetyStock:   IsValidElementType = False
        Case ElementType_NegativeStock: IsValidElementType = False
        Case Else:                      IsValidElementType = True
    End Select
    
End Function

Public Sub CalculateProjectedStock(ByRef Product As Models_ProductEntity, ctx As Models_MrpEngineContext)
    
    Dim onHand As Double
    Dim MrpEvents As New Collection
    Dim mrpEvent As Models_MrpEventEntity
    Dim m_demand As Models_DemandEntity
    Dim m_order As Models_OrderEntity
    Dim m_counter As Long
    Dim m_cumeStock As Double
    
    Logger.LogInfo "Calculating Projected Stock for product " & Product.Id, "Services_MrpEngine.CalculateProjectedStock"
    
    ' 1. Collect orders and initialize stock with 0
    For Each m_order In ctx.Orders(Product.Id)
        Set mrpEvent = New Models_MrpEventEntity
        mrpEvent.Initialize Product, m_order.ElementType, m_order.PlannedEndTime, m_order.NetQuantity, 0
        MrpEvents.Add mrpEvent
    Next m_order
    
    ' 2. Collect demands and initialize stock with 0
    For Each m_demand In ctx.Demands(Product.Id)
        If (IsValidElementType(m_demand.ElementType)) Then
            Set mrpEvent = New Models_MrpEventEntity
            mrpEvent.Initialize Product, m_demand.ElementType, m_demand.DueTime, -m_demand.Quantity, 0
            MrpEvents.Add mrpEvent
        End If
    Next m_demand
    
    Logger.LogDebug "Sorting MrpEvents for product " & Product.Id & " has been calculated", "Services_MrpEngine.CalculateProjectedStock"
    
    ' 3. Sort all events by time
    SortCollectionByMrpEventTime MrpEvents
    
    ' 4. Add initial stock first, regardless of its timestamp
    onHand = ctx.Inventories(Product.Id)
    Set mrpEvent = New Models_MrpEventEntity
    mrpEvent.Initialize Product, ElementType_InitialInventory, ctx.MrpExecutionTime, onHand, 0

    If (MrpEvents.Count = 0) Then
        MrpEvents.Add item:=mrpEvent
    Else
        MrpEvents.Add item:=mrpEvent, Before:=1
    End If
    
    
    ' 5. Calculate Projected Stock
    m_counter = 0
    m_cumeStock = 0
    For Each mrpEvent In MrpEvents
        m_cumeStock = m_cumeStock + mrpEvent.Quantity
        mrpEvent.ProjectedStock = m_cumeStock
        m_counter = m_counter + 1
    Next mrpEvent

    ' 6. Add the collection back to context
    ctx.MrpEvents.Add Product.Id, MrpEvents

    Logger.LogDebug "Projected Stock Events(" & m_counter & ") for product " & Product.Id & " has been calculated", "Services_MrpEngine.CalculateProjectedStock"

End Sub

Public Sub HandleBuyProducts(ByRef Product As Models_ProductEntity, ctx As Models_MrpEngineContext, demandClones As Collection)
    
    ' Create Purchasing Orders from purch req. and indep demands
    If (Not Product.ProductType = ProductType_Buy) Then Exit Sub
    
    Dim ctxOrders As Collection 'of Order
    Set ctxOrders = ctx.Orders(Product.Id)
    
    CreateOrdersForMakeAndBuyProducts Product, demandClones, ctxOrders, ctx
    
End Sub

Public Sub HandleMakeProducts(ByRef Product As Models_ProductEntity, ctx As Models_MrpEngineContext, demandClones As Collection)
    
    If (Not Product.ProductType = ProductType_Make) Then Exit Sub

    Dim ctxDemands As Collection 'of Demand
    Dim ctxOrders As Collection 'of Order
    Dim ctxBomHeader As Models_BomHeaderEntity
    
    Set ctxDemands = ctx.Demands(Product.Id)
    Set ctxOrders = ctx.Orders(Product.Id)
    Set ctxBomHeader = ctx.Boms(Product.Id)
    
    CreateOrdersForMakeAndBuyProducts Product, demandClones, ctxOrders, ctx
    
    ' Inject the Bill of Materials into each order
    ApplyBomItemsToOrders ctxBomHeader, ctxOrders
                    
    ' Create dependent demands for all orders, including those that are ongoing, firm and frozen etc.
    df.GenerateDemand ctxOrders, ctx
    
End Sub

Public Sub CreateOrdersForMakeAndBuyProducts(ByRef Product As Models_ProductEntity, ByRef Demands As Collection, ByRef outOrders As Collection, ByRef ctx As Models_MrpEngineContext)
        
    Logger.LogDebug Product.Id & ": Generating orders...", "Services_MrpEngine.CreateOrdersForMakeAndBuyProducts"
    
    ' Get the order factory for the lot sizing teqhnique
    Dim orderFac As IOrderFactory
    Dim dem As Models_DemandEntity
    Dim cumulativeDemandQty As Double: cumulativeDemandQty = 0
    Dim orderCountBefore As Long
    Dim orderCountAfter As Long
    Dim newOrder As Models_OrderEntity
    Dim i As Long
    
    Set orderFac = Product.GetOrderFactory()
    
    For Each dem In Demands
        cumulativeDemandQty = cumulativeDemandQty + dem.Quantity
        orderCountBefore = outOrders.Count
        orderFac.Create Product, dem.DueTime, outOrders, cumulativeDemandQty
        orderCountAfter = outOrders.Count
        
        ' Assign resource to newly created orders
        If orderCountAfter > orderCountBefore Then
            For i = orderCountBefore + 1 To orderCountAfter
                Set newOrder = outOrders(i)
                AssignResourceToOrder newOrder, Product, ctx
            Next i
        End If
    Next dem
    
    If cumulativeDemandQty < 0 Then _
        Logger.LogInfo Product.Id & " has overproduced " & Abs(cumulativeDemandQty) & " pcs. (LotSizingMethod:" & Product.LotSizingMethod & "(LotSize:" & Product.LotSize & ")).", "Services_MrpEngine.CreateOrdersForMakeAndBuyProducts"
        
End Sub

Private Sub LoadProductMasterData( _
    ByVal ProductId As String, _
    ByRef ctx As Models_MrpEngineContext, _
    ByRef outProduct As Models_ProductEntity, _
    ByRef outBomHeader As Models_BomHeaderEntity, _
    ByRef outRoutings As Collection)
    
    Const METHOD_NAME = "Services_MrpEngine.LoadProductMasterData"
    
    Logger.LogInfo ProductId & ": Loading Master Data", "Services_MrpEngine.LoadProductMasterData"
    
    If (ctx.Products.Exists(ProductId)) Then
        Logger.LogInfo "Loading Product Masterdata", METHOD_NAME
        Set outProduct = ctx.Products(ProductId)
    Else
        Logger.LogError "Product: " & ProductId & " do not exist in product masterdata. Please maintain it!", METHOD_NAME
        err.Raise ERR_DATA_NOT_FOUND, _
            "ProcessSingleProduct", "Product: " & ProductId & " do not exist in product masterdata. Please maintain it!"
    End If
        
    If (Not ctx.Boms.Exists(ProductId)) Then ctx.Boms.Add ProductId, New Models_BomHeaderEntity
    If (Not ctx.Routings.Exists(ProductId)) Then ctx.Routings.Add ProductId, New Collection
    
    Set outBomHeader = ctx.Boms(ProductId) ' Get Bill of Materials
    Set outRoutings = ctx.Routings(ProductId) ' Get Routings

End Sub

Private Sub LoadProductTransactionalData( _
    ByRef Product As Models_ProductEntity, _
    ByRef ctx As Models_MrpEngineContext, _
    ByRef outOnHand As Double, _
    ByRef outDemands As Collection, _
    ByRef outOrders As Collection)
    
    Dim m_pid As String
    m_pid = Product.Id
    
    Logger.LogInfo m_pid & ": Loading Transactional Data", "Services_MrpEngine.LoadProductTransactionalData"
    
    If (Not ctx.Inventories.Exists(m_pid)) Then ctx.Inventories.Add m_pid, 0    ' Get initial inventory
    If (Not ctx.Demands.Exists(m_pid)) Then ctx.Demands.Add m_pid, New Collection
    If (Not ctx.Orders.Exists(m_pid)) Then ctx.Orders.Add m_pid, New Collection
    
    outOnHand = ctx.Inventories(m_pid)
    Set outDemands = ctx.Demands(m_pid)
    Set outOrders = ctx.Orders(m_pid)

End Sub

Public Sub HandleNegativeStock(ByRef Product As Models_ProductEntity, ByRef outOnHand, ByRef ctx As Models_MrpEngineContext)
    
    If outOnHand >= 0 Then Exit Sub
    
    Logger.LogWarn Product.Id & ": Handling negative stock", "Services_MrpEngine.HandleNegativeStock"
    
    Dim demandFac As IDemandFactory
    Set demandFac = New Factories_DemandFactoryV2
    
    If (Not ctx.Demands.Exists(Product.Id)) Then _
        ctx.Demands.Add Product.Id, New Collection
    
    demandFac.GenerateNegativeStockDemand Product, Abs(outOnHand), ctx
    
    ' Negative stock has been handled, so set stock to zero
    outOnHand = 0
    
End Sub
Public Sub HandleSafetyStockQuantity(ByRef Product As Models_ProductEntity, ByRef ctx As Models_MrpEngineContext)
    
    If Product.SafetyStockQuantity <= 0 Then Exit Sub
    
    Logger.LogInfo Product.Id & ": Handling safety stock", "Services_MrpEngine.HandleSafetyStockQuantity"
    
    Dim demandFac As IDemandFactory
    Set demandFac = New Factories_DemandFactoryV2
    
    If (Not ctx.Demands.Exists(Product.Id)) Then _
        ctx.Demands.Add Product.Id, New Collection
    
    demandFac.GenerateSafetyStockDemand Product, ctx
    
End Sub
Public Sub ApplyBomItemsToOrders(ByRef Bom As Models_BomHeaderEntity, ByRef outOrders As Collection)

    If (outOrders Is Nothing) Then Exit Sub
    If (Bom Is Nothing) Then Exit Sub
    If (Bom.items Is Nothing) Then Exit Sub
    If (outOrders.Count = 0) Then Exit Sub
    
    Logger.LogInfo "Applying Bill of Material Items to all orders", "Services_MrpEngine.ApplyBomItemsToOrders"
    
    Dim m_order As Models_OrderEntity
    For Each m_order In outOrders
        Set m_order.BomItems = Bom.items
    Next m_order
    
End Sub

Public Sub ReduceDemandWithAvailableStock(ByRef Product As Models_ProductEntity, ByRef outOnHand, ByRef outDemand As Collection, ByRef outOrders As Collection)

    If outOnHand <= 0 Or outDemand.Count = 0 Then Exit Sub
    
    Logger.LogInfo Product.Id & " BalanceOnHand is " & outOnHand & " pcs. Starting to net demand with it.", "Services_MrpEngine.ReduceDemandWithAvailableStock"
    
    Dim allocated As Double
    Dim dem As Models_DemandEntity
    For Each dem In outDemand
        If outOnHand <= 0 Then Exit For
        allocated = Application.WorksheetFunction.Min(dem.Quantity, outOnHand)
        dem.Quantity = dem.Quantity - allocated
        outOnHand = outOnHand - allocated
    Next
    
    If (outOnHand > 0) Then
        Logger.LogWarn Product.Id & " Remaining BalanceOnHand after demand netting is " & outOnHand, "Services_MrpEngine.ReduceDemandWithAvailableStock"
    Else
        Logger.LogInfo Product.Id & " BalanceOnHand completely netted by demand." & outOnHand, "Services_MrpEngine.ReduceDemandWithAvailableStock"
    End If

End Sub

Public Sub ReduceDemandWithMrpRelevantOrders(ByRef Product As Models_ProductEntity, ByRef outOnHand, ByRef outDemand As Collection, ByRef outOrders As Collection)

    If (outOnHand > 0) Then Exit Sub
    If (outDemand.Count = 0) Then Exit Sub
    If (outOrders.Count = 0) Then Exit Sub

    Logger.LogInfo Product.Id & " Reducing " & outDemand.Count & " Demand(s) with " & outOrders.Count & " Order(s)", "Services_MrpEngine.ReduceDemandWithMrpRelevantOrders"
    
    Dim m_ord As Models_OrderEntity
    Dim m_dem As Models_DemandEntity
    Dim m_allocated As Double
    
    For Each m_dem In outDemand
        If m_dem.Quantity > 0 Then
            For Each m_ord In outOrders
                If m_ord.NetQuantity > 0 And m_ord.DueTime <= m_dem.DueTime Then
                    m_allocated = Application.WorksheetFunction.Min(m_dem.Quantity, m_ord.NetQuantity)
                    m_dem.Quantity = m_dem.Quantity - m_allocated
                    m_ord.NetQuantity = m_ord.NetQuantity - m_allocated
                End If
            Next m_ord
        End If
    Next

End Sub

Private Function CloneDemands(ByVal Demands As Collection) As Collection
    
    Set CloneDemands = New Collection
    If Demands Is Nothing Then Exit Function

    Dim m_demand As Models_DemandEntity
    For Each m_demand In Demands
        CloneDemands.Add m_demand.Clone
    Next m_demand
    
End Function

Private Function CloneOrders(ByVal Orders As Collection) As Collection
    
    Set CloneOrders = New Collection
    
    If Orders Is Nothing Then Exit Function
    
    Dim m_order As Models_OrderEntity
    For Each m_order In Orders
        CloneOrders.Add m_order.Clone
    Next m_order
    
End Function

Private Sub SortOrdersAndDemands(ByRef Product As Models_ProductEntity, ByRef Demands As Collection, ByRef Orders As Collection)

    Const METHOD_NAME = "Services_MrpEngine.SortOrdersAndDemands"
    
    If (Demands Is Nothing) Then
        Logger.LogDebug Product.Id & " No demands to sort.", METHOD_NAME
    Else
        Logger.LogDebug Product.Id & " Sorting " & Demands.Count & " demands.", METHOD_NAME
        SortCollectionByDueTime Demands
    End If
    
    If (Orders Is Nothing) Then
        Logger.LogDebug Product.Id & " No orders to sort.", METHOD_NAME
    Else
        Logger.LogDebug Product.Id & " Sorting " & Orders.Count & " orders.", METHOD_NAME
        SortCollectionByDueTime Orders
    End If
    
End Sub

Private Sub AssignResourceToOrder(ByRef order As Models_OrderEntity, ByRef Product As Models_ProductEntity, ByRef ctx As Models_MrpEngineContext)
    
    Const METHOD_NAME = "Services_MrpEngine.AssignResourceToOrder"
    Dim safetyTimeSeconds As Long    

    ' Check if routing exists for this product
    If Not ctx.Routings.Exists(Product.Id) Then
        Logger.LogDebug "Product " & Product.Id & " has no routing defined, using product procurement lead time", METHOD_NAME
        order.ResourceId = ""
        ' Use product procurement lead time + safety time when no routing exists (for BUY items)

        Dim productTimeSeconds As Long
        productTimeSeconds = Product.ProcurementLeadtimeSeconds
        safetyTimeSeconds = Product.SafetyTimeOffsetSeconds
        ' For BUY items: DueTime is when it should be in stock
        ' PlannedEndTime is when it arrives (DueTime - SafetyTime)
        ' PlannedStartTime is when procurement starts (PlannedEndTime - ProcurementLeadTime)
        order.PlannedEndTime = DateAdd("s", -safetyTimeSeconds, order.DueTime)
        order.PlannedStartTime = DateAdd("s", -productTimeSeconds, order.PlannedEndTime)
        ' For BUY items, last piece times are same as first piece (no processing time)
        order.LastPlannedStartTime = order.PlannedStartTime
        order.LastPlannedEndTime = order.PlannedEndTime
        Exit Sub
    End If
    
    Dim routings As Collection
    Set routings = ctx.Routings(Product.Id)
    
    ' Check if there are any routings in the collection
    If routings.Count = 0 Then
        Logger.LogWarn "No routing found for product " & Product.Id, METHOD_NAME
        order.ResourceId = ""
        ' Fall back to product procurement lead time
        Dim fallbackSafetySeconds As Long
        fallbackSafetySeconds = Product.SafetyTimeOffsetSeconds
        order.PlannedEndTime = DateAdd("s", -fallbackSafetySeconds, order.DueTime)
        order.PlannedStartTime = DateAdd("s", -Product.ProcurementLeadtimeSeconds, order.PlannedEndTime)
        ' No routing = no processing time, so last piece times are same as first piece
        order.LastPlannedStartTime = order.PlannedStartTime
        order.LastPlannedEndTime = order.PlannedEndTime
        Exit Sub
    End If
    
    ' Use first routing (simple strategy)
    Dim routing As Models_RoutingEntity
    Set routing = routings(1)
    order.ResourceId = routing.ResourceId
    
    ' Calculate total time needed (backward scheduling from DueTime)
    Dim processingTimeSeconds As Long
    Dim leadTimeSeconds As Long
    Dim totalTimeSeconds As Long
    
    ' Processing time for the quantity (time per piece * quantity)
    processingTimeSeconds = routing.ProcessingTimeSeconds * order.NetQuantity
    ' Lead time now comes from routing (resource-specific)
    leadTimeSeconds = routing.LeadtimeSeconds
    ' Safety time remains at product level (business policy)
    safetyTimeSeconds = Product.SafetyTimeOffsetSeconds
    
    ' Total = Lead time + Safety buffer + Processing time
    totalTimeSeconds = leadTimeSeconds + safetyTimeSeconds + processingTimeSeconds
    
    ' Convert seconds to days for VBA Date calculations (ProductionCalendar uses days)
    Dim totalDays As Double
    Dim productionDays As Double
    Dim processingDays As Double
    totalDays = totalTimeSeconds / 86400#  ' 86400 seconds in a day
    
    productionDays = (leadTimeSeconds) / 86400#
    processingDays = processingTimeSeconds / 86400#
    
    ' Backward scheduling with calendar consideration
    ' DueTime = when order should be in stock (final deadline)
    ' PlannedEndTime = when FIRST piece is planned to be completed (DueTime - SafetyTime)
    ' LastPlannedEndTime = when LAST piece completes (PlannedEndTime + ProcessingTime for remaining pieces)
    ' PlannedStartTime = when FIRST piece planned to be started (PlannedEndTime - LeadTime)
    ' LastPlannedStartTime = when LAST piece starts (PlannedStartTime + ProcessingTime for remaining pieces)
    
    If ctx.Calendars.Exists(routing.ResourceId) Then
        Dim calendar As Models_ProductionCalendar
        Set calendar = ctx.Calendars(routing.ResourceId)
        Dim validDueTime As Date
        
        On Error Resume Next
        ' First, find when order should be in stock (validate DueTime against calendar)
        validDueTime = calendar.GetValidSlotTime(order.DueTime)
        
        If Err.Number <> 0 Then
            Logger.LogWarn "Could not find valid slot for DueTime " & Format(order.DueTime, "yyyy-mm-dd hh:nn:ss") & _
                          " on resource '" & routing.ResourceId & "': " & Err.Description & _
                          ". Using DueTime as-is.", METHOD_NAME
            Err.Clear
            validDueTime = order.DueTime
        End If
        
        ' Calculate when first piece must complete (before safety time buffer)
        Dim safetyDays As Double
        safetyDays = safetyTimeSeconds / 86400#
        order.PlannedEndTime = calendar.GetOffsettedTime(validDueTime, -safetyDays)
        
        If Err.Number <> 0 Then
            Logger.LogWarn "Could not calculate PlannedEndTime with safety offset: " & Err.Description & _
                          ". Using simple calculation.", METHOD_NAME
            Err.Clear
            order.PlannedEndTime = DateAdd("s", -safetyTimeSeconds, validDueTime)
        Else
            Logger.LogDebug "Order " & order.Id & " first piece must complete by " & _
                           Format(order.PlannedEndTime, "yyyy-mm-dd hh:nn:ss") & _
                           " (safety buffer before DueTime: " & safetyTimeSeconds & "s)", METHOD_NAME
        End If
        
        ' Calculate when last piece ends (first piece end + processing time for all pieces)
        order.LastPlannedEndTime = calendar.GetOffsettedTime(order.PlannedEndTime, processingDays)
        
        If Err.Number <> 0 Then
            Logger.LogWarn "Could not calculate LastPlannedEndTime: " & Err.Description & _
                          ". Using simple calculation.", METHOD_NAME
            Err.Clear
            order.LastPlannedEndTime = DateAdd("s", processingTimeSeconds, order.PlannedEndTime)
        End If
        
        ' Calculate when first piece starts (backwards from first piece end by lead time)
        order.PlannedStartTime = calendar.GetOffsettedTime(order.PlannedEndTime, -productionDays)
        
        If Err.Number <> 0 Then
            Logger.LogWarn "Could not calculate PlannedStartTime: " & Err.Description & _
                          ". Using simple calculation.", METHOD_NAME
            Err.Clear
            order.PlannedStartTime = DateAdd("s", -leadTimeSeconds, order.PlannedEndTime)
        End If
        
        ' Calculate when last piece starts (first piece start + processing time for all pieces)
        order.LastPlannedStartTime = calendar.GetOffsettedTime(order.PlannedStartTime, processingDays)
        
        If Err.Number <> 0 Then
            Logger.LogWarn "Calendar calculation failed for resource '" & routing.ResourceId & _
                          "': " & Err.Description & ". Falling back to simple calculation.", METHOD_NAME
            Err.Clear
            order.LastPlannedStartTime = DateAdd("s", processingTimeSeconds, order.PlannedStartTime)
        Else
            Logger.LogDebug "Order " & order.Id & " scheduled with calendar on resource '" & routing.ResourceId & "'", METHOD_NAME
        End If
        On Error GoTo 0
    Else
        ' No calendar for this resource, use simple calculation
        ' PlannedEndTime = DueTime - SafetyTime (when first piece completes)
        order.PlannedEndTime = DateAdd("s", -safetyTimeSeconds, order.DueTime)
        ' LastPlannedEndTime = PlannedEndTime + ProcessingTime (when last piece completes)
        order.LastPlannedEndTime = DateAdd("s", processingTimeSeconds, order.PlannedEndTime)
        ' PlannedStartTime = PlannedEndTime - LeadTime (when first piece starts)
        order.PlannedStartTime = DateAdd("s", -leadTimeSeconds, order.PlannedEndTime)
        ' LastPlannedStartTime = PlannedStartTime + ProcessingTime (when last piece starts)
        order.LastPlannedStartTime = DateAdd("s", processingTimeSeconds, order.PlannedStartTime)
        Logger.LogDebug "No calendar for resource '" & routing.ResourceId & "', using simple calculation", METHOD_NAME
    End If
    
    Logger.LogDebug "Order " & order.Id & " scheduled: First piece " & _
                   Format(order.PlannedStartTime, "yyyy-mm-dd hh:nn:ss") & " to " & _
                   Format(order.PlannedEndTime, "yyyy-mm-dd hh:nn:ss") & _
                   ", Last piece " & Format(order.LastPlannedStartTime, "yyyy-mm-dd hh:nn:ss") & " to " & _
                   Format(order.LastPlannedEndTime, "yyyy-mm-dd hh:nn:ss") & _
                   " → stock by " & Format(order.DueTime, "yyyy-mm-dd hh:nn:ss") & _
                   " (Lead:" & leadTimeSeconds & "s + Processing:" & processingTimeSeconds & _
                   "s + Safety:" & safetyTimeSeconds & "s)", METHOD_NAME
    
End Sub
