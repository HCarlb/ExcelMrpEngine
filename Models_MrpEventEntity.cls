VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_MrpEventEntity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private pProduct As Models_ProductEntity
Private pElementType As ElementType
Private pEventTime As Date
Private pQuantity As Double
Private pProjectedStock As Double

Public Property Get Product() As Models_ProductEntity
    Set Product = pProduct
End Property

Public Property Get ElementType() As ElementType
    ElementType = pElementType
End Property

Public Property Get EventTime() As Date
    EventTime = pEventTime
End Property

Public Property Get Quantity() As Double
    Quantity = pQuantity
End Property

Public Property Let ProjectedStock(value As Double)
    pProjectedStock = value
End Property

Public Property Get ProjectedStock() As Double
    ProjectedStock = pProjectedStock
End Property

Public Sub Initialize(Product As Models_ProductEntity, ElementType As ElementType, EventTime As Date, Quantity As Double, ProjectedStock As Double)

    Set pProduct = Product
    pElementType = ElementType
    pEventTime = EventTime
    pQuantity = Quantity
    pProjectedStock = ProjectedStock

End Sub


