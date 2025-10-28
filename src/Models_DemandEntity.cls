VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_DemandEntity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Private fields
Private m_ProductId As String
Private m_Quantity As Double
Private m_DueTime As Date
Private m_demandType As String
Private m_Reference As String
Private m_OriginalDemandType As String

' ProductId Property
Public Property Get productId() As String
    productId = m_ProductId
End Property

Public Property Let productId(ByVal value As String)
    m_ProductId = value
End Property

' Quantity Property
Public Property Get Quantity() As Double
    Quantity = m_Quantity
End Property

Public Property Let Quantity(ByVal value As Double)
    m_Quantity = value
End Property

' DueTime Property
Public Property Get DueTime() As Date
    DueTime = m_DueTime
End Property

Public Property Let DueTime(ByVal value As Date)
    m_DueTime = value
End Property

' DemandType Property
Public Property Get DemandType() As String
    DemandType = m_demandType
End Property

Public Property Let DemandType(ByVal value As String)
    m_demandType = value
End Property

' OriginalDemandType Property
Public Property Get OriginalDemandType() As String
    OriginalDemandType = m_OriginalDemandType
End Property

Public Property Let OriginalDemandType(ByVal value As String)
    m_OriginalDemandType = value
End Property

' DemandType Property
Public Property Get Reference() As String
    Reference = m_Reference
End Property

Public Property Let Reference(ByVal value As String)
    m_Reference = value
End Property

Public Sub Initialize(productId As String, Quantity As Double, DueTime As Date, DemandType As String, Optional Reference As String = "")
    
    Me.productId = productId
    Me.Quantity = Quantity
    Me.DueTime = DueTime
    Me.DemandType = DemandType
    Me.Reference = Reference

End Sub

Public Function Clone() As Models_DemandEntity

    Dim d As New Models_DemandEntity
    
    d.productId = Me.productId
    d.Quantity = Me.Quantity
    d.DueTime = Me.DueTime
    d.DemandType = Me.DemandType
    d.OriginalDemandType = Me.OriginalDemandType
    d.Reference = Me.Reference
       
    Set Clone = d
    
End Function
