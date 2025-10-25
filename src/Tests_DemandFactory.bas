Attribute VB_Name = "Tests_DemandFactory"
Option Explicit
Const FAIL_TEXT = "FAIL ##-> : "
Const PASS_TEXT = "PASS      : "

Public Sub Run_DemandFactory_Tests()

    Dim l As String: l = String(35, "-")
    Debug.Print l & " RUNNING TESTS " & l
    Debug.Print "Time:" & Format(Now(), "yyyy-MM-dd HH:mm:ss")
    
    '' Tests
    DemandFactory_GenerateDemand_OneComponentDemand_Test
    OrderFactory_GenerateOrder_MAKELotSizeL4L_Test
    OrderFactory_GenerateOrder_MAKELotSizeFOQ_Test
    OrderFactory_GenerateOrder_MAKELotSizeL4LScraping_Test
    OrderFactory_GenerateOrder_MAKELotSizeL4LSafetyTimeAndLeadTime_Test
    
    Debug.Print l & "  TESTS ENDED  " & l
    
End Sub

Private Sub OrderFactory_GenerateOrder_MAKELotSizeL4LSafetyTimeAndLeadTime_Test()
    Const TEST_SCRIPT As String = "OrderFactory_GenerateOrder_MAKELotSizeL4LSafetyTimeAndLeadTime_Test"

    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", "MAKE", "", "L4L", 0, 3600, 0  ' 24hrs
    p1.LeadtimeSeconds = 7200
    productsDict.Add "P1", p1
    
    ' Prepare Demand
    Dim demandDict As Object
    Set demandDict = CreateObject("Scripting.Dictionary")
    Dim demand1 As New Models_DemandEntity
    demand1.Initialize "P1", 100, #1/10/2025 12:00:00 PM#, ""
    demandDict.Add "P1", New Collection
    demandDict("P1").Add demand1
    
    ' Prepare Context
    Dim ctx As Models_MrpEngineContext
    Set ctx = New Models_MrpEngineContext
    Set ctx.Orders = CreateObject("Scripting.Dictionary")
    Set ctx.Boms = CreateObject("Scripting.Dictionary")
    Set ctx.Routings = CreateObject("Scripting.Dictionary")
    Set ctx.Products = productsDict
    Set ctx.Demands = demandDict
    Set ctx.Inventories = CreateObject("Scripting.Dictionary")
    ctx.Inventories.Add "P1", 0
    
    ' Act
    Dim mrp As New Services_MrpEngine
    Dim dummy_result As New Models_MrpEngineResult
    mrp.ProcessSingleProduct "P1", ctx, dummy_result
    
    ' Assert
    On Error GoTo errorHandler
    AssertTrue ctx.Orders.Count = 1
    AssertTrue ctx.Orders("P1").Count = 1
    Dim order1 As Models_OrderEntity
    Set order1 = ctx.Orders("P1")(1)
    AssertTrue order1.Quantity = 100
    AssertTrue order1.PlannedEndTime = #1/10/2025 11:00:00 AM#
    AssertTrue order1.PlannedStartTime = #1/10/2025 9:00:00 AM#
    
    Debug.Print PASS_TEXT & TEST_SCRIPT
Exit Sub
errorHandler:
    Debug.Print FAIL_TEXT & TEST_SCRIPT
End Sub

Private Sub OrderFactory_GenerateOrder_MAKELotSizeL4LScraping_Test()
    Const TEST_SCRIPT As String = "OrderFactory_GenerateOrder_MAKELotSizeL4LScraping_Test"

    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", "MAKE", "", "L4L", 0, 0, 0.25
    productsDict.Add "P1", p1
    
    ' Prepare Demand
    Dim demandDict As Object
    Set demandDict = CreateObject("Scripting.Dictionary")
    Dim demand1 As New Models_DemandEntity
    demand1.Initialize "P1", 100, #1/10/2025 12:00:00 PM#, ""
    demandDict.Add "P1", New Collection
    demandDict("P1").Add demand1
    
    ' Prepare Context
    Dim ctx As Models_MrpEngineContext
    Set ctx = New Models_MrpEngineContext
    Set ctx.Orders = CreateObject("Scripting.Dictionary")
    Set ctx.Boms = CreateObject("Scripting.Dictionary")
    Set ctx.Routings = CreateObject("Scripting.Dictionary")
    Set ctx.Products = productsDict
    Set ctx.Demands = demandDict
    Set ctx.Inventories = CreateObject("Scripting.Dictionary")
    ctx.Inventories.Add "P1", 0
    
    ' Act
    Dim mrp As New Services_MrpEngine
    Dim dummy_result As New Models_MrpEngineResult
    mrp.ProcessSingleProduct "P1", ctx, dummy_result
    
    ' Assert
    On Error GoTo errorHandler
    AssertTrue ctx.Orders.Count = 1
    AssertTrue ctx.Orders("P1").Count = 1
    Dim order1 As Models_OrderEntity
    Set order1 = ctx.Orders("P1")(1)
    AssertTrue order1.Quantity = 125
    
    Debug.Print PASS_TEXT & TEST_SCRIPT
Exit Sub
errorHandler:
    Debug.Print FAIL_TEXT & TEST_SCRIPT
End Sub

Private Sub OrderFactory_GenerateOrder_MAKELotSizeFOQ_Test()
    Const TEST_SCRIPT As String = "OrderFactory_GenerateOrder_MAKELotSizeFOQ_Test"

    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", "MAKE", "", "FOQ", 75, 0, 0
    productsDict.Add "P1", p1
    
    ' Prepare Demand
    Dim demandDict As Object
    Set demandDict = CreateObject("Scripting.Dictionary")
    Dim demand1 As New Models_DemandEntity
    demand1.Initialize "P1", 100, #1/10/2025 12:00:00 PM#, ""
    demandDict.Add "P1", New Collection
    demandDict("P1").Add demand1
    
    ' Prepare Context
    Dim ctx As Models_MrpEngineContext
    Set ctx = New Models_MrpEngineContext
    Set ctx.Orders = CreateObject("Scripting.Dictionary")
    Set ctx.Boms = CreateObject("Scripting.Dictionary")
    Set ctx.Routings = CreateObject("Scripting.Dictionary")
    Set ctx.Products = productsDict
    Set ctx.Demands = demandDict
    Set ctx.Inventories = CreateObject("Scripting.Dictionary")
    ctx.Inventories.Add "P1", 0
    
    ' Act
    Dim mrp As New Services_MrpEngine
    Dim dummy_result As New Models_MrpEngineResult
    mrp.ProcessSingleProduct "P1", ctx, dummy_result
    
    ' Assert
    On Error GoTo errorHandler
    AssertTrue ctx.Orders.Count = 1
    AssertTrue ctx.Orders("P1").Count = 2
    
    Dim order1 As Models_OrderEntity
    Set order1 = ctx.Orders("P1")(1)
    AssertTrue order1.productId = "P1"
    AssertTrue order1.PlannedStartTime = #1/10/2025 12:00:00 PM#
    AssertTrue order1.PlannedEndTime = #1/10/2025 12:00:00 PM#
    AssertTrue order1.DueTime = #1/10/2025 12:00:00 PM#
    AssertTrue order1.Quantity = 75
    
    Dim order2 As Models_OrderEntity
    Set order2 = ctx.Orders("P1")(2)
    AssertTrue order2.productId = "P1"
    AssertTrue order2.PlannedStartTime = #1/10/2025 12:00:00 PM#
    AssertTrue order2.PlannedEndTime = #1/10/2025 12:00:00 PM#
    AssertTrue order2.DueTime = #1/10/2025 12:00:00 PM#
    AssertTrue order2.Quantity = 75
    
    Debug.Print PASS_TEXT & TEST_SCRIPT
Exit Sub
errorHandler:
    Debug.Print FAIL_TEXT & TEST_SCRIPT
End Sub

Private Sub OrderFactory_GenerateOrder_MAKELotSizeL4L_Test()
    Const TEST_SCRIPT As String = "OrderFactory_GenerateOrder_MAKELotSizeL4L_Test"

    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", "MAKE", "", "L4L", 0, 0, 0
    productsDict.Add "P1", p1
    
    ' Prepare Demand
    Dim demandDict As Object
    Set demandDict = CreateObject("Scripting.Dictionary")
    Dim demand1 As New Models_DemandEntity
    demand1.Initialize "P1", 100, #1/10/2025 12:00:00 PM#, ""
    demandDict.Add "P1", New Collection
    demandDict("P1").Add demand1
    
    ' Prepare Context
    Dim ctx As Models_MrpEngineContext
    Set ctx = New Models_MrpEngineContext
    Set ctx.Orders = CreateObject("Scripting.Dictionary")
    Set ctx.Boms = CreateObject("Scripting.Dictionary")
    Set ctx.Routings = CreateObject("Scripting.Dictionary")
    Set ctx.Products = productsDict
    Set ctx.Demands = demandDict
    Set ctx.Inventories = CreateObject("Scripting.Dictionary")
    ctx.Inventories.Add "P1", 0
    
    ' Act
    Dim mrp As New Services_MrpEngine
    Dim dummy_result As New Models_MrpEngineResult
    mrp.ProcessSingleProduct "P1", ctx, dummy_result
    
    ' Assert
    On Error GoTo errorHandler
    AssertTrue ctx.Orders.Count = 1
    Dim order1 As Models_OrderEntity
    Set order1 = ctx.Orders("P1")(1)
    AssertTrue order1.productId = "P1"
    AssertTrue order1.PlannedStartTime = #1/10/2025 12:00:00 PM#
    AssertTrue order1.PlannedEndTime = #1/10/2025 12:00:00 PM#
    AssertTrue order1.DueTime = #1/10/2025 12:00:00 PM#
    AssertTrue order1.Quantity = 100
    
    Debug.Print PASS_TEXT & TEST_SCRIPT
Exit Sub
errorHandler:
    Debug.Print FAIL_TEXT & TEST_SCRIPT
End Sub

    
Private Sub DemandFactory_GenerateDemand_OneComponentDemand_Test()
    
    Const TEST_SCRIPT As String = "DemandFactory_GenerateDemandAndCheckValidity_OneComponentDemand_Test"
    
    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim p2 As New Models_ProductEntity
    Dim p3 As New Models_ProductEntity
    Dim p4 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", "MAKE"
    p2.Initialize "P2", "MAKE"
    p3.Initialize "P3", "MAKE"
    p4.Initialize "P4", "MAKE"
    productsDict.Add "P1", p1
    productsDict.Add "P2", p2
    productsDict.Add "P3", p3
    productsDict.Add "P4", p4
    
    ' Prepare Orders
    Dim bFactory As New Factories_BomFactory
    Dim Orders As New Collection
    Dim order1 As New Models_OrderEntity
    order1.Initialize "P1", 100, #1/1/3000#, "Planned Order", "" ' Intentionally large date as duetime
    order1.PlannedStartTime = #1/1/2025#        ' This date is what should trigger demand of components
    Set order1.bomItems = New Collection
    order1.bomItems.Add bFactory.CreateBomItem("P2", 5, #1/1/2000#, #1/1/3000#)    ' This will generate component demand * 5
    order1.bomItems.Add bFactory.CreateBomItem("P3", 1, #1/2/2025#, #1/1/3000#)    ' This will not generate any component demand as it is outside of valitidy time
    order1.bomItems.Add bFactory.CreateBomItem("P4", 1, #1/2/2000#, #12/31/2024#)  ' This will not generate any component demand as it is outside of valitidy time
    Orders.Add order1
    
    ' Prepare Context
    Dim ctx As Models_MrpEngineContext
    Set ctx = New Models_MrpEngineContext
    Set ctx.Orders = Orders
    Set ctx.Products = productsDict
    Set ctx.Demands = CreateObject("Scripting.Dictionary")
    
    ' Act
    Dim df As IDemandFactory
    Set df = New Factories_DemandFactoryV2
    df.GenerateDemand Orders, ctx
    
    ' Assert
    On Error GoTo errorHandler
    AssertTrue ctx.Demands.Count = 1
    AssertTrue ctx.Demands("P2")(1).Quantity = 500
    AssertTrue ctx.Demands("P2")(1).DemandType = "Dependent Demand"
    AssertTrue ctx.Demands("P2")(1).DueTime = #1/1/2025#
    
    Debug.Print PASS_TEXT & TEST_SCRIPT
Exit Sub
errorHandler:
    Debug.Print FAIL_TEXT & TEST_SCRIPT
End Sub

Private Sub AssertTrue(result As Boolean)
    If result = False Then err.Raise ERR_TEST_ASSERT_ERROR, "ERR_TEST_ASSERT_ERROR", "Test Failed"
End Sub



