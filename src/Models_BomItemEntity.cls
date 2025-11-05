Attribute VB_Name = "Models_BomItemEntity"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Private fields
Private m_ComponentId As String
Private m_Quantity As Double
Private m_StartTime As Date
Private m_EndTime As Date
Private m_ComponentType As BomType

' ComponentId Property
Public Property Get componentId() As String
    componentId = m_ComponentId
End Property

Public Property Let componentId(ByVal value As String)
    m_ComponentId = value
End Property

' ComponentType Property
Public Property Get ComponentType() As BomType
    ComponentType = m_ComponentType
End Property

Public Property Let ComponentType(ByVal value As BomType)
    m_ComponentType = value
End Property

' Quantity Property
Public Property Get Quantity() As Double
    Quantity = m_Quantity
End Property

Public Property Let Quantity(ByVal value As Double)
    m_Quantity = value
End Property

' StartTime Property
Public Property Get StartTime() As Date
    StartTime = m_StartTime
End Property

Public Property Let StartTime(ByVal value As Date)
    m_StartTime = value
End Property

' EndTime Property
Public Property Get EndTime() As Date
    EndTime = m_EndTime
End Property

Public Property Let EndTime(ByVal value As Date)
    m_EndTime = value
End Property

' Initialize method
Public Sub Initialize(componentId As String, Quantity As Double, Optional StartTime As Date = #1/1/2000#, Optional EndTime As Date = #12/31/9999#, Optional ComponentType As BomType = BomType_ManufacturingBillOfMaterials)

    Me.componentId = componentId
    Me.Quantity = Quantity
    Me.StartTime = StartTime
    Me.EndTime = EndTime
    Me.ComponentType = ComponentType

End Sub


