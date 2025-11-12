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
Private pProductId As String
Private pQuantity As Double
Private pDueTime As Date
Private pElementType As ElementType
Private pReference As String
Private pOriginalElementType As String

' ProductId Property
Public Property Get ProductId() As String
    ProductId = pProductId
End Property

Public Property Let ProductId(ByVal value As String)
    pProductId = value
End Property

' Quantity Property
Public Property Get Quantity() As Double
    Quantity = pQuantity
End Property

Public Property Let Quantity(ByVal value As Double)
    pQuantity = value
End Property

' DueTime Property
Public Property Get DueTime() As Date
    DueTime = pDueTime
End Property

Public Property Let DueTime(ByVal value As Date)
    pDueTime = value
End Property

' ElementType Property
Public Property Get ElementType() As ElementType
    ElementType = pElementType
End Property

Public Property Let ElementType(ByVal value As ElementType)
    pElementType = value
End Property

' OriginalElementType Property
Public Property Get OriginalElementType() As String
    OriginalElementType = pOriginalElementType
End Property

Public Property Let OriginalElementType(ByVal value As String)
    pOriginalElementType = value
End Property

' ElementType Property
Public Property Get Reference() As String
    Reference = pReference
End Property

Public Property Let Reference(ByVal value As String)
    pReference = value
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
