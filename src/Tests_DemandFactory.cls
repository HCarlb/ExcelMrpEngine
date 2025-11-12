VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tests_DemandFactory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit


Public Sub DemandFactory_GenerateDemand_OneComponentDemand_Test(Optional dummy As Integer = 0)
    
    Const TEST_SCRIPT As String = "DemandFactory_GenerateDemandAndCheckValidity_OneComponentDemand_Test"
    
    ' Prepare Products
    Dim p1 As New Models_ProductEntity
    Dim p2 As New Models_ProductEntity
    Dim p3 As New Models_ProductEntity
    Dim p4 As New Models_ProductEntity
    Dim productsDict As Object
    Set productsDict = CreateObject("Scripting.Dictionary")
    p1.Initialize "P1", ProductType_Make
    p2.Initialize "P2", ProductType_Make
    p3.Initialize "P3", ProductType_Make
    p4.Initialize "P4", ProductType_Make
    productsDict.Add "P1", p1
    productsDict.Add "P2", p2
    productsDict.Add "P3", p3
    productsDict.Add "P4", p4
    
    ' Prepare Orders
    Dim bFactory As New Factories_BomFactory
    Dim Orders As New Collection
    Dim order1 As New Models_OrderEntity
    order1.Initialize "P1", 100, 100, #1/1/3000#, ElementType_PlannedOrder, OrderStatus_Ongoing ' Intentionally large date as duetime
    order1.StartTimeFirstPiece = #1/1/2025#        ' This date is what should trigger demand of components
    Set order1.BomItems = New Collection
    order1.BomItems.Add bFactory.CreateBomItem("P2", 5, #1/1/2000#, #1/1/3000#)    ' This will generate component demand * 5
    order1.BomItems.Add bFactory.CreateBomItem("P3", 1, #1/2/2025#, #1/1/3000#)    ' This will not generate any component demand as it is outside of valitidy time
    order1.BomItems.Add bFactory.CreateBomItem("P4", 1, #1/2/2000#, #12/31/2024#)  ' This will not generate any component demand as it is outside of valitidy time
    Orders.Add order1
    order1.BomItems(1).ComponentType = BomType_ManufacturingBillOfMaterials
    order1.BomItems(2).ComponentType = BomType_ManufacturingBillOfMaterials
    order1.BomItems(3).ComponentType = BomType_ManufacturingBillOfMaterials
    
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
    On Error GoTo ErrorHandler
    AssertTrue ctx.Demands.Count = 1
    AssertTrue ctx.Demands("P2")(1).Quantity = 500
    AssertTrue ctx.Demands("P2")(1).ElementType = ElementType_DependentDemand
    AssertTrue ctx.Demands("P2")(1).DueTime = #1/1/2025#
    
    Logger.LogPass TEST_SCRIPT
Exit Sub
ErrorHandler:
    Logger.LogFail Err.Description, TEST_SCRIPT
End Sub




