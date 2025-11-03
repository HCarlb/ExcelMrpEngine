Attribute VB_Name = "Models_DemandEntity"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Private fields
Private m_ProductId As String
Private m_Quantity As Double
Private m_DueTime As Date
Private m_ElementType As ElementType
Private m_Reference As String
Private m_OriginalElementType As String

' ProductId Property
Public Property Get ProductId() As String
    ProductId = m_ProductId
End Property

Public Property Let ProductId(ByVal value As String)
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

' ElementType Property
Public Property Get ElementType() As ElementType
    ElementType = m_ElementType
End Property

Public Property Let ElementType(ByVal value As ElementType)
    m_ElementType = value
End Property

' OriginalElementType Property
Public Property Get OriginalElementType() As String
    OriginalElementType = m_OriginalElementType
End Property

Public Property Let OriginalElementType(ByVal value As String)
    m_OriginalElementType = value
End Property

' ElementType Property
Public Property Get Reference() As String
    Reference = m_Reference
End Property

Public Property Let Reference(ByVal value As String)
    m_Reference = value
End Property

Public Sub Initialize(ProductId As String, Quantity As Double, DueTime As Date, ElementType As ElementType, Optional Reference As String = "")
    
    Me.ProductId = ProductId
    Me.Quantity = Quantity
    Me.DueTime = DueTime
    Me.ElementType = ElementType
    Me.Reference = Reference

End Sub

Public Function Clone() As Models_DemandEntity

    Dim d As New Models_DemandEntity
    
    d.ProductId = Me.ProductId
    d.Quantity = Me.Quantity
    d.DueTime = Me.DueTime
    d.ElementType = Me.ElementType
    d.OriginalElementType = Me.OriginalElementType
    d.Reference = Me.Reference
       
    Set Clone = d
    
End Function
