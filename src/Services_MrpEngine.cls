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
    Dim productId As Variant
    Dim result As New Models_MrpEngineResult
    
    
    LogInfo "Services_MrpEngine Starting...", METHOD_NAME
    
    ' Get a start time of timer to measure MRP execution time
    StartTime = Timer
    result.ExecutionTime = Now()
    
    ' Calculate Low Level Codes from each Product in the MBOM, so we know in what order to run the MRP.
    Set LowLevelCodes = lowLevelService.Calculate(ctx.Boms)
    
    ' Process all products and create orders, demands, capacity usage.
    For Each productId In LowLevelCodes.Keys
        Call ProcessSingleProduct(CStr(productId), ctx, result)
    Next productId

    ' Store the end time
    EndTime = Timer

    ' Compile the result
    result.MrpRunTime = EndTime - StartTime
    Set result.Context = ctx
    Set result.LowLevelCodes = LowLevelCodes
    Set Run = result
    
    LogInfo "MrpEngine completed in " & result.MrpRunTime & " seconds.", METHOD_NAME
    Debug.Print "MrpEngine completed in " & result.MrpRunTime & " seconds."
    
End Function

Public Sub ProcessSingleProduct( _
    ByVal productId As String, _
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
    
    LogInfo "Processing ProductId: " & productId, METHOD_NAME
    
    ' 1. Collect product initial info
    LoadProductMasterData productId, ctx, Product, Bom, Routings
    LoadProductTransactionalData productId, ctx, onHand, ctxDemands, ctxOrders

    ' 2. Create demand to cover negative stock
    HandleNegativeStock productId, onHand, ctx
    
    ' 3. Clone the demand and ctxOrders so we dont overwrite the originals when netting
    Set orderClones = CloneOrders(ctxOrders)
    Set demandClones = CloneDemands(ctxDemands)
    
    ' 4. Sort cloned Demands and Orders so that we process them in the right sequence
    SortOrdersAndDemands productId, demandClones, orderClones

    ' 5. Reduce Cloned Demands with Balance On Hand Inventory
    ReduceDemandWithAvailableStock productId, onHand, demandClones, orderClones
    
    ' 6. Reduce Cloned Demands with Cloned Orders
    ReduceDemandWithMrpRelevantOrders productId, onHand, demandClones, orderClones
    
    '## Issue where we use wrong demand to create orders from. use demandClones instead?!
    
    ' 7. For produced materials remaining demand, create planned ctxOrders and dependent demand via the relations in bill of materials.
    HandleMakeProducts Product, ctx, demandClones
    
    '8. Handle Procured BUY materials. Produce purchase orders fron purchasing reqs.(and indep demands)
    HandleBuyProducts Product, ctx, demandClones
End Sub

Public Sub HandleBuyProducts(ByRef Product As Models_ProductEntity, ctx As Models_MrpEngineContext, demandClones As Collection)
    
    ' Create Purchasing Orders from purch req. and indep demands
    If (Not Product.ProductType = "BUY") Then Exit Sub
    
    Dim ctxOrders As Collection 'of Order
    Set ctxOrders = ctx.Orders(Product.id)
    
    CreateOrdersForMakeAndBuyProducts Product, demandClones, ctxOrders
    
End Sub

Public Sub HandleMakeProducts(ByRef Product As Models_ProductEntity, ctx As Models_MrpEngineContext, demandClones As Collection)
    
    If (Not Product.ProductType = "MAKE") Then Exit Sub

    Dim ctxDemands As Collection 'of Demand
    Dim ctxOrders As Collection 'of Order
    Dim ctxBomHeader As Models_BomHeaderEntity
    
    Set ctxDemands = ctx.Demands(Product.id)
    Set ctxOrders = ctx.Orders(Product.id)
    Set ctxBomHeader = ctx.Boms(Product.id)
    
    CreateOrdersForMakeAndBuyProducts Product, demandClones, ctxOrders
    
    ' Inject the Bill of Materials into each order
    ApplyBomItemsToOrders ctxBomHeader, ctxOrders
                    
    ' Create dependent demands for all orders, including those that are ongoing, firm and frozen etc.
    df.GenerateDemand ctxOrders, ctx
    
End Sub

Public Sub CreateOrdersForMakeAndBuyProducts(ByRef Product As Models_ProductEntity, ByRef Demands As Collection, ByRef outOrders As Collection)
        
    LogDebug Product.id & ": Generating orders...", "Services_MrpEngine.CreateOrdersForMakeAndBuyProducts"
    
    ' Get the order factory for the lot sizing teqhnique
    Dim orderFac As IOrderFactory
    Dim dem As Models_DemandEntity
    Dim cumulativeDemandQty As Double: cumulativeDemandQty = 0
    
    Set orderFac = Product.GetOrderFactory()
    
    For Each dem In Demands
        cumulativeDemandQty = cumulativeDemandQty + dem.Quantity
        orderFac.Create Product, dem.DueTime, outOrders, cumulativeDemandQty
    Next dem
    
    If cumulativeDemandQty < 0 Then _
        LogInfo Product.id & " has overproduced " & Abs(cumulativeDemandQty) & " pcs. (LotSizingMethod:" & Product.LotSizingMethod & "(LotSize:" & Product.LotSize & ")).", "Services_MrpEngine.CreateOrdersForMakeAndBuyProducts"
        
End Sub

Private Sub LoadProductMasterData( _
    ByVal productId As String, _
    ByRef ctx As Models_MrpEngineContext, _
    ByRef outProduct As Models_ProductEntity, _
    ByRef outBomHeader As Models_BomHeaderEntity, _
    ByRef outRoutings As Collection)
    
    Const METHOD_NAME = "Services_MrpEngine.LoadProductMasterData"
    
    LogInfo productId & ": Loading Master Data", "Services_MrpEngine.LoadProductMasterData"
    
    If (ctx.Products.Exists(productId)) Then
        LogInfo "Loading Product Masterdata", METHOD_NAME
        Set outProduct = ctx.Products(productId)
    Else
        LogError "Product: " & productId & " do not exist in product masterdata. Please maintain it!", METHOD_NAME
        err.Raise ERR_DATA_NOT_FOUND, _
            "ProcessSingleProduct", "Product: " & productId & " do not exist in product masterdata. Please maintain it!"
    End If
        
    If (Not ctx.Boms.Exists(productId)) Then ctx.Boms.Add productId, New Models_BomHeaderEntity
    If (Not ctx.Routings.Exists(productId)) Then ctx.Routings.Add productId, New Collection
    
    Set outBomHeader = ctx.Boms(productId) ' Get Bill of Materials
    Set outRoutings = ctx.Routings(productId) ' Get Routings

End Sub

Private Sub LoadProductTransactionalData( _
    ByVal productId As String, _
    ByRef ctx As Models_MrpEngineContext, _
    ByRef outOnHand As Double, _
    ByRef outDemands As Collection, _
    ByRef outOrders As Collection)
    
    LogInfo productId & ": Loading Transactional Data", "Services_MrpEngine.LoadProductTransactionalData"
    
    If (Not ctx.Inventories.Exists(productId)) Then ctx.Inventories.Add productId, 0    ' Get initial inventory
    If (Not ctx.Demands.Exists(productId)) Then ctx.Demands.Add productId, New Collection
    If (Not ctx.Orders.Exists(productId)) Then ctx.Orders.Add productId, New Collection
    
    outOnHand = ctx.Inventories(productId)
    Set outDemands = ctx.Demands(productId)
    Set outOrders = ctx.Orders(productId)

End Sub

Public Sub HandleNegativeStock(ByVal productId As String, ByRef outOnHand, ByRef ctx As Models_MrpEngineContext)
    
    If outOnHand >= 0 Then Exit Sub
    
    LogWarn productId & ": Handling negative stock", "Services_MrpEngine.HandleNegativeStock"
    
    Dim demandFac As IDemandFactory
    Set demandFac = New Factories_DemandFactoryV2
    
    If (Not ctx.Demands.Exists(productId)) Then _
        ctx.Demands.Add productId, New Collection
    
    demandFac.GenerateNegativeStockDemand productId, Abs(outOnHand), ctx
    
    ' Negative stock has been handled, so set stock to zero
    outOnHand = 0
    
End Sub

Public Sub ApplyBomItemsToOrders(ByRef Bom As Models_BomHeaderEntity, ByRef outOrders As Collection)

    If (outOrders Is Nothing) Then Exit Sub
    If (Bom Is Nothing) Then Exit Sub
    If (Bom.items Is Nothing) Then Exit Sub
    If (outOrders.Count = 0) Then Exit Sub
    
    LogInfo "Applying Bill of Material Items to all orders", "Services_MrpEngine.ApplyBomItemsToOrders"
    
    Dim m_order As Models_OrderEntity
    For Each m_order In outOrders
        Set m_order.bomItems = Bom.items
    Next m_order
    
End Sub

Public Sub ReduceDemandWithAvailableStock(ByVal productId As String, ByRef outOnHand, ByRef outDemand As Collection, ByRef outOrders As Collection)

    If outOnHand <= 0 Or outDemand.Count = 0 Then Exit Sub
    
    LogInfo productId & " BalanceOnHand is " & outOnHand & " pcs. Starting to net demand with it.", "Services_MrpEngine.ReduceDemandWithAvailableStock"
    
    Dim allocated As Double
    Dim dem As Models_DemandEntity
    For Each dem In outDemand
        If outOnHand <= 0 Then Exit For
        allocated = Application.WorksheetFunction.Min(dem.Quantity, outOnHand)
        dem.Quantity = dem.Quantity - allocated
        outOnHand = outOnHand - allocated
    Next
    
    If (outOnHand > 0) Then
        LogWarn productId & " Remaining BalanceOnHand after demand netting is " & outOnHand, "Services_MrpEngine.ReduceDemandWithAvailableStock"
    Else
        LogInfo productId & " BalanceOnHand completely netted by demand." & outOnHand, "Services_MrpEngine.ReduceDemandWithAvailableStock"
    End If

End Sub

Public Sub ReduceDemandWithMrpRelevantOrders(ByVal productId As String, ByRef outOnHand, ByRef outDemand As Collection, ByRef outOrders As Collection)

    If (outOnHand > 0) Then Exit Sub
    If (outDemand.Count = 0) Then Exit Sub
    If (outOrders.Count = 0) Then Exit Sub

    LogInfo productId & " Reducing " & outDemand.Count & " Demands with " & outOrders.Count & "Orders", "Services_MrpEngine.ReduceDemandWithMrpRelevantOrders"
    
    Dim m_ord As Models_OrderEntity
    Dim m_dem As Models_DemandEntity
    Dim m_allocated As Double
    
    For Each m_dem In outDemand
        If m_dem.Quantity > 0 Then
            For Each m_ord In outOrders
                If m_ord.Quantity > 0 And m_ord.DueTime <= m_dem.DueTime Then
                    m_allocated = Application.WorksheetFunction.Min(m_dem.Quantity, m_ord.Quantity)
                    m_dem.Quantity = m_dem.Quantity - m_allocated
                    m_ord.Quantity = m_ord.Quantity - m_allocated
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

Private Sub SortOrdersAndDemands(ByVal productId As String, ByRef Demands As Collection, ByRef Orders As Collection)

    Const METHOD_NAME = "Services_MrpEngine.SortOrdersAndDemands"
    
    If (Demands Is Nothing) Then
        LogDebug productId & " No demands to sort.", METHOD_NAME
    Else
        LogDebug productId & " Sorting " & Demands.Count & " demands.", METHOD_NAME
        SortCollectionByDueTime Demands
    End If
    
    If (Orders Is Nothing) Then
        LogDebug productId & " No orders to sort.", METHOD_NAME
    Else
        LogDebug productId & " Sorting " & Orders.Count & " orders.", METHOD_NAME
        SortCollectionByDueTime Orders
    End If
    
End Sub
