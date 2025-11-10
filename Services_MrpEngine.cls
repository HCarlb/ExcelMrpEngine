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
        mrpEvent.Initialize Product, m_order.ElementType, m_order.EndTimeFirstPiece, m_order.NetQuantity, 0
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
    
    Const METHOD_NAME As String = "Services_MrpEngine.AssignResourceToOrder"
    
    ' Try to get routing for the product
    Dim routing As Models_RoutingEntity
    Set routing = GetRoutingForProduct(Product, ctx)
    
    ' If no routing, schedule as BUY item (no processing time)
    If routing Is Nothing Then
        ScheduleOrderWithoutRouting order, Product
        Exit Sub
    End If
    
    ' Schedule order with routing (MAKE item with processing time)
    ScheduleOrderWithRouting order, Product, routing, ctx
    
End Sub

Private Function GetRoutingForProduct(ByRef Product As Models_ProductEntity, ByRef ctx As Models_MrpEngineContext) As Models_RoutingEntity
    
    Const METHOD_NAME As String = "Services_MrpEngine.GetRoutingForProduct"
    
    ' Check if routing exists for this product
    If Not ctx.Routings.Exists(Product.Id) Then
        Logger.LogDebug Product.Id & " has no routing defined", METHOD_NAME
        Set GetRoutingForProduct = Nothing
        Exit Function
    End If
    
    Dim routings As Collection
    Set routings = ctx.Routings(Product.Id)
    
    ' Check if there are any routings in the collection
    If routings.Count = 0 Then
        Logger.LogWarn "No routing found for product " & Product.Id, METHOD_NAME
        Set GetRoutingForProduct = Nothing
        Exit Function
    End If
    
    ' Use first routing (simple strategy)
    Set GetRoutingForProduct = routings(1)
    
End Function

Private Sub ScheduleOrderWithoutRouting(ByRef order As Models_OrderEntity, ByRef Product As Models_ProductEntity)
    
    Const METHOD_NAME As String = "Services_MrpEngine.ScheduleOrderWithoutRouting"
    
    ' For BUY items: no routing means no processing time
    ' DueTime = when it should be in stock
    ' EndTimeFirstPiece = when it arrives (DueTime - SafetyTime)
    ' StartTimeFirstPiece = when procurement starts (EndTimeFirstPiece - ProcurementLeadTime)
    
    order.ResourceId = ""
    order.EndTimeFirstPiece = DateAdd("s", -Product.SafetyTimeOffsetSeconds, order.DueTime)
    order.StartTimeFirstPiece = DateAdd("s", -Product.ProcurementLeadtimeSeconds, order.EndTimeFirstPiece)
    
    ' For BUY items, last piece times are same as first piece (no processing time)
    order.StartTimeLastPiece = order.StartTimeFirstPiece
    order.EndTimeLastPiece = order.EndTimeFirstPiece
    
    Logger.LogDebug "Order " & order.Id & " scheduled without routing (BUY item): " & _
                   Format(order.StartTimeFirstPiece, "yyyy-mm-dd hh:nn:ss") & " → " & _
                   Format(order.EndTimeFirstPiece, "yyyy-mm-dd hh:nn:ss") & " → stock by " & _
                   Format(order.DueTime, "yyyy-mm-dd hh:nn:ss"), METHOD_NAME
    
End Sub

Private Sub ScheduleOrderWithRouting(ByRef order As Models_OrderEntity, ByRef Product As Models_ProductEntity, ByRef routing As Models_RoutingEntity, ByRef ctx As Models_MrpEngineContext)
    
    Const METHOD_NAME As String = "Services_MrpEngine.ScheduleOrderWithRouting"
    Const SECONDS_PER_DAY As Double = 86400#
    
    ' Backward scheduling with routing:
    ' DueTime = when order should be in stock (final deadline)
    ' EndTimeFirstPiece = when FIRST piece is planned to be completed (DueTime - SafetyTime)
    ' EndTimeLastPiece = when LAST piece completes (EndTimeFirstPiece + ProcessingTime for remaining pieces)
    ' StartTimeFirstPiece = when FIRST piece planned to be started (EndTimeFirstPiece - LeadTime)
    ' StartTimeLastPiece = when LAST piece starts (StartTimeFirstPiece + ProcessingTime for remaining pieces)
    
    Dim processingTimeSeconds As Long
    Dim leadTimeSeconds As Long
    Dim safetyTimeSeconds As Long
    
    ' Calculate time components
    processingTimeSeconds = routing.ProcessingTimeSeconds * order.NetQuantity
    leadTimeSeconds = routing.LeadtimeSeconds
    safetyTimeSeconds = Product.SafetyTimeOffsetSeconds
    
    order.ResourceId = routing.ResourceId
    
    ' Check if calendar exists for this resource
    If ctx.Calendars.Exists(routing.ResourceId) Then
        ScheduleWithCalendar order, routing.ResourceId, processingTimeSeconds, leadTimeSeconds, safetyTimeSeconds, ctx.Calendars(routing.ResourceId)
    Else
        ScheduleWithSimpleCalculation order, processingTimeSeconds, leadTimeSeconds, safetyTimeSeconds
    End If
    
    ' Log the result
    LogSchedulingResult order, processingTimeSeconds, leadTimeSeconds, safetyTimeSeconds, METHOD_NAME
    
End Sub

Private Sub ScheduleWithCalendar(ByRef order As Models_OrderEntity, ByVal resourceId As String, ByVal processingTimeSeconds As Long, ByVal leadTimeSeconds As Long, ByVal safetyTimeSeconds As Long, ByRef calendar As Models_ProductionCalendar)
    
    Const METHOD_NAME As String = "Services_MrpEngine.ScheduleWithCalendar"
    Const SECONDS_PER_DAY As Double = 86400#
    
    ' Convert to days once
    Dim processingDays As Double
    Dim leadTimeDays As Double
    Dim safetyDays As Double
    
    processingDays = processingTimeSeconds / SECONDS_PER_DAY
    leadTimeDays = leadTimeSeconds / SECONDS_PER_DAY
    safetyDays = safetyTimeSeconds / SECONDS_PER_DAY
    
    On Error Resume Next
    
    ' Step 1: Validate DueTime against calendar
    Dim validDueTime As Date
    validDueTime = calendar.GetValidSlotTime(order.DueTime)
    
    If Err.Number <> 0 Then
        Logger.LogWarn "Could not find valid slot for DueTime " & Format(order.DueTime, "yyyy-mm-dd hh:nn:ss") & _
                      " on resource '" & resourceId & "': " & Err.Description & ". Using DueTime as-is.", METHOD_NAME
        Err.Clear
        validDueTime = order.DueTime
    End If
    
    ' Step 2: Calculate EndTimeFirstPiece (first piece completion)
    order.EndTimeFirstPiece = SafeCalendarOffset(calendar, validDueTime, -safetyDays, -safetyTimeSeconds)
    
    ' Step 3: Calculate EndTimeLastPiece (last piece completion)
    order.EndTimeLastPiece = SafeCalendarOffset(calendar, order.EndTimeFirstPiece, processingDays, processingTimeSeconds)
    
    ' Step 4: Calculate StartTimeFirstPiece (first piece start)
    order.StartTimeFirstPiece = SafeCalendarOffset(calendar, order.EndTimeFirstPiece, -leadTimeDays, -leadTimeSeconds)
    
    ' Step 5: Calculate StartTimeLastPiece (last piece start)
    order.StartTimeLastPiece = SafeCalendarOffset(calendar, order.StartTimeFirstPiece, processingDays, processingTimeSeconds)
    
    On Error GoTo 0
    
    Logger.LogDebug "Order " & order.Id & " scheduled with calendar on resource '" & resourceId & "'", METHOD_NAME
    
End Sub

Private Function SafeCalendarOffset(ByRef calendar As Models_ProductionCalendar, ByVal baseTime As Date, ByVal offsetDays As Double, ByVal offsetSeconds As Long) As Date
    ' Helper function to safely calculate calendar offset with fallback to simple calculation
    On Error Resume Next
    SafeCalendarOffset = calendar.GetOffsettedTime(baseTime, offsetDays)
    If Err.Number <> 0 Then
        Err.Clear
        SafeCalendarOffset = DateAdd("s", offsetSeconds, baseTime)
    End If
    On Error GoTo 0
End Function

Private Sub ScheduleWithSimpleCalculation(ByRef order As Models_OrderEntity, ByVal processingTimeSeconds As Long, ByVal leadTimeSeconds As Long, ByVal safetyTimeSeconds As Long)
    
    Const METHOD_NAME As String = "Services_MrpEngine.ScheduleWithSimpleCalculation"
    
    ' EndTimeFirstPiece = DueTime - SafetyTime (when first piece completes)
    order.EndTimeFirstPiece = DateAdd("s", -safetyTimeSeconds, order.DueTime)
    
    ' EndTimeLastPiece = EndTimeFirstPiece + ProcessingTime (when last piece completes)
    order.EndTimeLastPiece = DateAdd("s", processingTimeSeconds, order.EndTimeFirstPiece)
    
    ' StartTimeFirstPiece = EndTimeFirstPiece - LeadTime (when first piece starts)
    order.StartTimeFirstPiece = DateAdd("s", -leadTimeSeconds, order.EndTimeFirstPiece)
    
    ' StartTimeLastPiece = StartTimeFirstPiece + ProcessingTime (when last piece starts)
    order.StartTimeLastPiece = DateAdd("s", processingTimeSeconds, order.StartTimeFirstPiece)
    
    Logger.LogDebug "Order " & order.Id & " scheduled with simple calculation (no calendar)", METHOD_NAME
    
End Sub

Private Sub LogSchedulingResult(ByRef order As Models_OrderEntity, ByVal processingTimeSeconds As Long, ByVal leadTimeSeconds As Long, ByVal safetyTimeSeconds As Long, ByVal methodName As String)
    ' Only build the detailed log string if debug logging is enabled
    Logger.LogDebug "Order " & order.Id & " scheduled: First piece " & _
                   Format(order.StartTimeFirstPiece, "yyyy-mm-dd hh:nn:ss") & " to " & _
                   Format(order.EndTimeFirstPiece, "yyyy-mm-dd hh:nn:ss") & _
                   ", Last piece " & Format(order.StartTimeLastPiece, "yyyy-mm-dd hh:nn:ss") & " to " & _
                   Format(order.EndTimeLastPiece, "yyyy-mm-dd hh:nn:ss") & _
                   " → stock by " & Format(order.DueTime, "yyyy-mm-dd hh:nn:ss") & _
                   " (Lead:" & leadTimeSeconds & "s + Processing:" & processingTimeSeconds & _
                   "s + Safety:" & safetyTimeSeconds & "s)", methodName
End Sub
