VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_MrpEngineContext"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Private fields - Masterdata
Private pBoms As Object
Private pProducts As Object
Private pRoutings As Object
Private pResources As Object

' Private fields - Transactional Data
Private pInventories As Object
Private pDemands As Object
Private pOrders As Object
Private pMrpEvents As Object
Private pCapacityDemands As Object
Private pCalendars as Object 
 
' Private fields - Mrp Info
Private pMrpExecutionTime As Date

Private Sub Class_Initialize()

    Set pBoms = CreateObject("Scripting.Dictionary")
    Set pProducts = CreateObject("Scripting.Dictionary")
    Set pRoutings = CreateObject("Scripting.Dictionary")
    Set pResources = CreateObject("Scripting.Dictionary")
    Set pInventories = CreateObject("Scripting.Dictionary")
    Set pDemands = CreateObject("Scripting.Dictionary")
    Set pOrders = CreateObject("Scripting.Dictionary")
    Set pCapacityDemands = CreateObject("Scripting.Dictionary")
    Set pMrpEvents = CreateObject("Scripting.Dictionary")
    Set pCalendars = CreateObject("Scripting.Dictionary")

End Sub

' Boms Property
Public Property Get Boms() As Object
    Set Boms = pBoms
End Property

Public Property Set Boms(ByVal value As Object)
    Set pBoms = value
End Property

' Products Property
Public Property Get Products() As Object
    Set Products = pProducts
End Property

Public Property Set Products(ByVal value As Object)
    Set pProducts = value
End Property

' Inventories Property
Public Property Get Inventories() As Object
    Set Inventories = pInventories
End Property

Public Property Set Inventories(ByVal value As Object)
    Set pInventories = value
End Property

' Demands Property
Public Property Get Demands() As Object
    Set Demands = pDemands
End Property

Public Property Set Demands(ByVal value As Object)
    Set pDemands = value
End Property

' Orders Property
Public Property Get Orders() As Object
    Set Orders = pOrders
End Property

Public Property Set Orders(ByVal value As Object)
    Set pOrders = value
End Property

' Routing Property
Public Property Get Routings() As Object
    Set Routings = pRoutings
End Property

Public Property Set Routings(ByVal value As Object)
    Set pRoutings = value
End Property

' Resources Property
Public Property Get Resources() As Object
    Set Resources = pResources
End Property

Public Property Set Resources(ByVal value As Object)
    Set pResources = value
End Property

' CapacityDemands Property
Public Property Get CapacityDemands() As Object
    Set CapacityDemands = pCapacityDemands
End Property

Public Property Set CapacityDemands(ByVal value As Object)
    Set pCapacityDemands = value
End Property

' MrpEvents Property
Public Property Get MrpEvents() As Object
    Set MrpEvents = pMrpEvents
End Property

Public Property Set MrpEvents(ByVal value As Object)
    Set pMrpEvents = value
End Property

' MrpExecutionTime Property
Public Property Get MrpExecutionTime() As Date
    MrpExecutionTime = pMrpExecutionTime
End Property

Public Property Let MrpExecutionTime(ByVal value As Date)
    pMrpExecutionTime = value
End Property

' Calendars Property
Public Property Get Calendars() As Object
    Set Calendars = pCalendars
End Property

Public Property Set Calendars(ByVal value As Object)
    Set pCalendars = value
End Property

Public Sub Initialize(Boms As Object, Products As Object, Inventories As Object, Demands As Object, Orders As Object, Routings As Object, Optional MrpEvents As Object)
    
    Set Me.Boms = Boms
    Set Me.Products = Products
    Set Me.Inventories = Inventories
    Set Me.Demands = Demands
    Set Me.Orders = Orders
    Set Me.Routings = Routings
    Set Me.MrpEvents = MrpEvents
    
End Sub
