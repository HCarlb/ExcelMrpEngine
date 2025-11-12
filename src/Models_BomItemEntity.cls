VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_BomItemEntity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Private fields
Private pComponentId As String
Private pQuantity As Double
Private pStartTime As Date
Private pEndTime As Date
Private pComponentType As BomType
Private pDemandTimingStrategy As DemandTimingStrategy

' ComponentId Property
Public Property Get componentId() As String
    componentId = pComponentId
End Property

Public Property Let componentId(ByVal value As String)
    pComponentId = value
End Property

' ComponentType Property
Public Property Get ComponentType() As BomType
    ComponentType = pComponentType
End Property

Public Property Let ComponentType(ByVal value As BomType)
    pComponentType = value
End Property

' Quantity Property
Public Property Get Quantity() As Double
    Quantity = pQuantity
End Property

Public Property Let Quantity(ByVal value As Double)
    pQuantity = value
End Property

' StartTime Property
Public Property Get StartTime() As Date
    StartTime = pStartTime
End Property

Public Property Let StartTime(ByVal value As Date)
    pStartTime = value
End Property

' EndTime Property
Public Property Get EndTime() As Date
    EndTime = pEndTime
End Property

Public Property Let EndTime(ByVal value As Date)
    pEndTime = value
End Property

' DemandTimingStrategy Property
Public Property Get DemandTimingStrategy() As DemandTimingStrategy
    DemandTimingStrategy = pDemandTimingStrategy
End Property

Public Property Let DemandTimingStrategy(ByVal value As DemandTimingStrategy)
    pDemandTimingStrategy = value
End Property

' Initialize method
Public Sub Initialize(componentId As String, Quantity As Double, Optional StartTime As Date = #1/1/2000#, Optional EndTime As Date = #12/31/9999#, Optional ComponentType As BomType = BomType_ManufacturingBillOfMaterials, Optional DemandTimingStrategy As DemandTimingStrategy = DemandTimingStrategy_LastPiece)

    Me.componentId = componentId
    Me.Quantity = Quantity
    Me.StartTime = StartTime
    Me.EndTime = EndTime
    Me.ComponentType = ComponentType
    Me.DemandTimingStrategy = DemandTimingStrategy

End Sub


