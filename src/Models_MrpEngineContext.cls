Attribute VB_Name = "Models_MrpEngineContext"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Private fields - Masterdata
Private m_Boms As Object
Private m_Products As Object
Private m_Routings As Object
Private m_Resources As Object

' Private fields - Transactional Data
Private m_Inventories As Object
Private m_Demands As Object
Private m_Orders As Object
Private m_MrpEvents As Object
Private m_CapacityDemands As Object

' Private fields - Mrp Info
Private m_MrpExecutionTime As Date

Private Sub Class_Initialize()

    Set m_Boms = CreateObject("Scripting.Dictionary")
    Set m_Products = CreateObject("Scripting.Dictionary")
    Set m_Routings = CreateObject("Scripting.Dictionary")
    Set m_Resources = CreateObject("Scripting.Dictionary")
    Set m_Inventories = CreateObject("Scripting.Dictionary")
    Set m_Demands = CreateObject("Scripting.Dictionary")
    Set m_Orders = CreateObject("Scripting.Dictionary")
    Set m_CapacityDemands = CreateObject("Scripting.Dictionary")
    Set m_MrpEvents = CreateObject("Scripting.Dictionary")

End Sub

' Boms Property
Public Property Get Boms() As Object
    Set Boms = m_Boms
End Property

Public Property Set Boms(ByVal value As Object)
    Set m_Boms = value
End Property

' Products Property
Public Property Get Products() As Object
    Set Products = m_Products
End Property

Public Property Set Products(ByVal value As Object)
    Set m_Products = value
End Property

' Inventories Property
Public Property Get Inventories() As Object
    Set Inventories = m_Inventories
End Property

Public Property Set Inventories(ByVal value As Object)
    Set m_Inventories = value
End Property

' Demands Property
Public Property Get Demands() As Object
    Set Demands = m_Demands
End Property

Public Property Set Demands(ByVal value As Object)
    Set m_Demands = value
End Property

' Orders Property
Public Property Get Orders() As Object
    Set Orders = m_Orders
End Property

Public Property Set Orders(ByVal value As Object)
    Set m_Orders = value
End Property

' Routing Property
Public Property Get Routings() As Object
    Set Routings = m_Routings
End Property

Public Property Set Routings(ByVal value As Object)
    Set m_Routings = value
End Property

' Resources Property
Public Property Get Resources() As Object
    Set Resources = m_Resources
End Property

Public Property Set Resources(ByVal value As Object)
    Set m_Resources = value
End Property

' CapacityDemands Property
Public Property Get CapacityDemands() As Object
    Set CapacityDemands = m_CapacityDemands
End Property

Public Property Set CapacityDemands(ByVal value As Object)
    Set m_CapacityDemands = value
End Property

' MrpEvents Property
Public Property Get MrpEvents() As Object
    Set MrpEvents = m_MrpEvents
End Property

Public Property Set MrpEvents(ByVal value As Object)
    Set m_MrpEvents = value
End Property

' MrpExecutionTime Property
Public Property Get MrpExecutionTime() As Date
    MrpExecutionTime = m_MrpExecutionTime
End Property

Public Property Let MrpExecutionTime(ByVal value As Date)
    m_MrpExecutionTime = value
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
