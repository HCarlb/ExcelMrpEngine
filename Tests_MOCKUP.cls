VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tests_MOCKUP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' MOCKUP DATA
Function CreateFakeBom() As Object ' as Dictionary

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim bFactory As New Factories_BomFactory
    
    ' Product 1
    Dim p1 As Models_BomHeaderEntity
    Set p1 = bFactory.CreateBomHeader("P1")
    p1.AddItem bFactory.CreateBomItem("P2", 10, Now() - 30, Now() + 1000)
    p1.AddItem bFactory.CreateBomItem("P4", 10, Now() - 30, Now() + 1000)
    dict.Add "P1", p1
    
    ' Product 2
    Dim p2 As Models_BomHeaderEntity
    Set p2 = bFactory.CreateBomHeader("P2")
    p2.AddItem bFactory.CreateBomItem("P4", 10, Now() - 30, Now() + 1000)
    dict.Add "P2", p2
    
'    ' Product 3
'    Dim p3 As BomHeader
'    Set p3 = bFactory.CreateBomHeader("P3")
'    p3.AddItem bFactory.CreateBomItem("P1", 10, Now() - 30, Now() + 1000)
'    p3.AddItem bFactory.CreateBomItem("P4", 10, Now() - 30, Now() + 1000)
'    dict.Add "P3", p3

    Set CreateFakeBom = dict
    
End Function

Public Function CreateFakeInventoryDict() As Object ' as Dictionary

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    dict.Add "P1", 100
    dict.Add "P2", 100
    dict.Add "P3", 100
    dict.Add "P4", 100
    
    Set CreateFakeInventoryDict = dict
    
End Function

Public Function CreateFakeDemandDict() As Object ' as Dictionary

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    Dim i As Long
    
    Dim p1Demands As New Collection
    Dim d1 As Models_DemandEntity
    For i = 1 To 10
        Set d1 = New Models_DemandEntity
        d1.Initialize "P1", i * 10, Now() + i, "INDEPENDENT"
        p1Demands.Add d1
    Next i
    dict.Add "P1", p1Demands
    
    
    Dim p2Demands As New Collection
    Dim d2 As Models_DemandEntity
    For i = 1 To 5
        Set d2 = New Models_DemandEntity
        d2.Initialize "P2", i * 10, Now() + i, "INDEPENDENT"
        p2Demands.Add d2
    Next i
    dict.Add "P2", p2Demands
    
    
    Set CreateFakeDemandDict = dict
    
End Function

Public Function CreateFakeOrderDict() As Object ' as Dictionary

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    Dim i As Long
    
    Dim p1Orders As New Collection
    For i = 1 To 2
        Dim d1 As New Models_OrderEntity
        d1.Initialize "P1", i * 10, i * 10, Now() + i, ElementType_ProductionOrder, OrderStatus_Ongoing
        p1Orders.Add d1
    Next i
    dict.Add "P1", p1Orders
    
    
    Dim p2Orders As New Collection
    For i = 1 To 2
        Dim d2 As New Models_OrderEntity
        d2.Initialize "P2", i * 10, i * 10, Now() + i, ElementType_ProductionOrder, OrderStatus_Released
        p2Orders.Add d2
    Next i
    dict.Add "P2", p2Orders
    
    
    Set CreateFakeOrderDict = dict
    
End Function
