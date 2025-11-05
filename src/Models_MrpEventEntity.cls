Attribute VB_Name = "Models_MrpEventEntity"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private m_Product As Models_ProductEntity
Private m_ElementType As ElementType
Private m_EventTime As Date
Private m_Quantity As Double
Private m_ProjectedStock As Double

Public Property Get Product() As Models_ProductEntity
    Set Product = m_Product
End Property

Public Property Get ElementType() As ElementType
    ElementType = m_ElementType
End Property

Public Property Get EventTime() As Date
    EventTime = m_EventTime
End Property

Public Property Get Quantity() As Double
    Quantity = m_Quantity
End Property

Public Property Let ProjectedStock(value As Double)
    m_ProjectedStock = value
End Property

Public Property Get ProjectedStock() As Double
    ProjectedStock = m_ProjectedStock
End Property

Public Sub Initialize(Product As Models_ProductEntity, ElementType As ElementType, EventTime As Date, Quantity As Double, ProjectedStock As Double)

    Set m_Product = Product
    m_ElementType = ElementType
    m_EventTime = EventTime
    m_Quantity = Quantity
    m_ProjectedStock = ProjectedStock

End Sub


