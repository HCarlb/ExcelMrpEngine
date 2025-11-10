VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tests_OrderFactory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub OrderFactory_GenerateOrder_MAKELotSizeL4LSafetyTimeAndLeadTime_Test(Optional dummy As Integer = 0)
    Const TEST_SCRIPT As String = "OrderFactory_GenerateOrder_MAKELotSizeL4LSafetyTimeAndLeadTime_Test"

    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", ProductType_Make, "", LotSizingMethod_L4L, 0, 3600, 0  ' 24hrs
    p1.LeadtimeSeconds = 7200
    productsDict.Add "P1", p1
    
    ' Prepare Demand
    Dim demandDict As Object
    Set demandDict = CreateObject("Scripting.Dictionary")
    Dim demand1 As New Models_DemandEntity
    demand1.Initialize "P1", 100, #1/10/2025 12:00:00 PM#, ElementType_IndependentDemand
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
    Dim MRP As New Services_MrpEngine
    Dim dummy_result As New Models_MrpEngineResult
    MRP.ProcessSingleProduct "P1", ctx, dummy_result
    
    ' Assert
    On Error GoTo ErrorHandler
    AssertTrue ctx.Orders.Count = 1
    AssertTrue ctx.Orders("P1").Count = 1
    Dim order1 As Models_OrderEntity
    Set order1 = ctx.Orders("P1")(1)
    AssertTrue order1.GrossQuantity = 100
    AssertTrue order1.EndTimeFirstPiece = #1/10/2025 11:00:00 AM#
    AssertTrue order1.StartTimeFirstPiece = #1/10/2025 9:00:00 AM#
    
    Logger.LogPass TEST_SCRIPT
Exit Sub
ErrorHandler:
    Logger.LogFail err.Description, TEST_SCRIPT
End Sub


Public Sub OrderFactory_GenerateOrder_MAKELotSizeL4LScraping_Test(Optional dummy As Integer = 0)
    Const TEST_SCRIPT As String = "OrderFactory_GenerateOrder_MAKELotSizeL4LScraping_Test"

    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", ProductType_Make, "descr", LotSizingMethod_L4L, 0, 0, 0.25
    productsDict.Add "P1", p1
    
    ' Prepare Demand
    Dim demandDict As Object
    Set demandDict = CreateObject("Scripting.Dictionary")
    Dim demand1 As New Models_DemandEntity
    demand1.Initialize "P1", 100, #1/10/2025 12:00:00 PM#, ElementType_IndependentDemand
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
    Dim MRP As New Services_MrpEngine
    Dim dummy_result As New Models_MrpEngineResult
    MRP.ProcessSingleProduct "P1", ctx, dummy_result
    
    ' Assert
    On Error GoTo ErrorHandler
    AssertInt 1, ctx.Orders.Count
    AssertInt 1, ctx.Orders("P1").Count
    Dim order1 As Models_OrderEntity
    Set order1 = ctx.Orders("P1")(1)
    AssertDouble 133.333333, Application.WorksheetFunction.RoundDown(order1.GrossQuantity, 6)
    
    Logger.LogPass TEST_SCRIPT
Exit Sub
ErrorHandler:
    Logger.LogFail err.Description, TEST_SCRIPT
End Sub

Public Sub OrderFactory_GenerateOrder_MAKELotSizeFOQ_Test(Optional dummy As Integer = 0)
    Const TEST_SCRIPT As String = "OrderFactory_GenerateOrder_MAKELotSizeFOQ_Test"

    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", ProductType_Make, "", LotSizingMethod_FOQ, 75, 0, 0
    productsDict.Add "P1", p1
    
    ' Prepare Demand
    Dim demandDict As Object
    Set demandDict = CreateObject("Scripting.Dictionary")
    Dim demand1 As New Models_DemandEntity
    demand1.Initialize "P1", 100, #1/10/2025 12:00:00 PM#, ElementType_IndependentDemand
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
    Dim MRP As New Services_MrpEngine
    Dim dummy_result As New Models_MrpEngineResult
    MRP.ProcessSingleProduct "P1", ctx, dummy_result
    
    ' Assert
    On Error GoTo ErrorHandler
    AssertTrue ctx.Orders.Count = 1
    AssertTrue ctx.Orders("P1").Count = 2
    
    Dim order1 As Models_OrderEntity
    Set order1 = ctx.Orders("P1")(1)
    AssertTrue order1.ProductId = "P1"
    AssertTrue order1.StartTimeFirstPiece = #1/10/2025 12:00:00 PM#
    AssertTrue order1.EndTimeFirstPiece = #1/10/2025 12:00:00 PM#
    AssertTrue order1.DueTime = #1/10/2025 12:00:00 PM#
    AssertTrue order1.GrossQuantity = 75
    AssertTrue order1.NetQuantity = 75
    
    Dim order2 As Models_OrderEntity
    Set order2 = ctx.Orders("P1")(2)
    AssertTrue order2.ProductId = "P1"
    AssertTrue order2.StartTimeFirstPiece = #1/10/2025 12:00:00 PM#
    AssertTrue order2.EndTimeFirstPiece = #1/10/2025 12:00:00 PM#
    AssertTrue order2.DueTime = #1/10/2025 12:00:00 PM#
    AssertTrue order2.GrossQuantity = 75
    AssertTrue order2.NetQuantity = 75
    
    Logger.LogPass TEST_SCRIPT
Exit Sub
ErrorHandler:
    Logger.LogFail err.Description, TEST_SCRIPT
End Sub

Public Sub OrderFactory_GenerateOrder_MAKELotSizeL4L_Test(Optional dummy As Integer = 0)
    Const TEST_SCRIPT As String = "OrderFactory_GenerateOrder_MAKELotSizeL4L_Test"

    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", ProductType_Make, "", LotSizingMethod_L4L, 0, 0, 0
    productsDict.Add "P1", p1
    
    ' Prepare Demand
    Dim demandDict As Object
    Set demandDict = CreateObject("Scripting.Dictionary")
    Dim demand1 As New Models_DemandEntity
    demand1.Initialize "P1", 100, #1/10/2025 12:00:00 PM#, ElementType_IndependentDemand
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
    Dim MRP As New Services_MrpEngine
    Dim dummy_result As New Models_MrpEngineResult
    MRP.ProcessSingleProduct "P1", ctx, dummy_result
    
    ' Assert
    On Error GoTo ErrorHandler
    AssertTrue ctx.Orders.Count = 1
    Dim order1 As Models_OrderEntity
    Set order1 = ctx.Orders("P1")(1)
    AssertTrue order1.ProductId = "P1"
    AssertTrue order1.StartTimeFirstPiece = #1/10/2025 12:00:00 PM#
    AssertTrue order1.EndTimeFirstPiece = #1/10/2025 12:00:00 PM#
    AssertTrue order1.DueTime = #1/10/2025 12:00:00 PM#
    AssertTrue order1.GrossQuantity = 100
    
    Logger.LogPass TEST_SCRIPT
Exit Sub
ErrorHandler:
    Logger.LogFail err.Description, TEST_SCRIPT
End Sub


Public Sub OrderFactory_AdjustedDemand_Scrapping_Test(Optional dummy As Integer = 0)
    
    Const TEST_SCRIPT As String = "OrderFactory_AdjustedDemand_Scrapping_Test"
    
    ' Prepare
    Dim of As New Factories_OrderFactory_Common
    
    ' Act
    ' Assert
    On Error GoTo ErrorHandler
    AssertDouble 100, of.CalculateAdjustedDemand(100, 0)
    AssertDouble 200, of.CalculateAdjustedDemand(100, 0.5)
    
    Logger.LogPass TEST_SCRIPT
Exit Sub
ErrorHandler:
    Logger.LogFail err.Description, TEST_SCRIPT
End Sub

Public Sub OrderFactory_CalculateRequiredOrderCount_Test(Optional dummy As Integer = 0)

    Const TEST_SCRIPT As String = "OrderFactory_CalculateRequiredOrderCount_Test"
    
    ' Prepare
    Dim of As New Factories_OrderFactory_Common
    
    ' Act
    ' Assert
    On Error GoTo ErrorHandler
    AssertTrue 4 = of.CalculateRequiredOrderCount(100, 25)
    AssertTrue 1 = of.CalculateRequiredOrderCount(100, 200)
    AssertTrue 5 = of.CalculateRequiredOrderCount(100, 24)
    AssertTrue 500 = of.CalculateRequiredOrderCount(1000, 2)
    
    Logger.LogPass TEST_SCRIPT
Exit Sub
ErrorHandler:
    Logger.LogFail err.Description, TEST_SCRIPT
End Sub
    
Public Sub OrderFactory_CalculateRemainingDemand_Test(Optional dummy As Integer = 0)

    Const TEST_SCRIPT As String = "OrderFactory_CalculateRemainingDemand_Test"
    
    ' Prepare
    Dim of As New Factories_OrderFactory_Common
    
    ' Act
    ' Assert
    On Error GoTo ErrorHandler
    AssertTrue 0 = of.CalculateRemainingDemand(100, 100, 0) ' No scrap. All produced will cover the demand
    AssertTrue 0 = of.CalculateRemainingDemand(50, 100, 0.5) ' 50% scrap. So from 100 produced only 50 will reduce the remaining demand
    AssertTrue 50 = of.CalculateRemainingDemand(100, 100, 0.5)
    AssertTrue -50 = of.CalculateRemainingDemand(0, 100, 0.5)
    AssertTrue -75 = of.CalculateRemainingDemand(0, 100, 0.25) ' 25% scrap. So from 100 produced only 75 will reduce the remaining demand
    AssertTrue -25 = of.CalculateRemainingDemand(0, 100, 0.75) ' 75% scrap. So from 100 produced only 25 will reduce the remaining demand
    AssertTrue False
    
    Logger.LogPass TEST_SCRIPT
Exit Sub
ErrorHandler:
    Logger.LogFail err.Description, TEST_SCRIPT
End Sub

