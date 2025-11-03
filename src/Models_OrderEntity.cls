Attribute VB_Name = "Models_OrderEntity"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Private fields
Private m_Id As String
Private m_ProductId As String
Private m_WorkcenterId As String
Private m_Quantity As Double
Private m_ExpectedQuantityOverride As Double
Private m_DueTime As Date
Private m_PlannedStartTime As Date
Private m_PlannedEndTime As Date
Private m_ElementType As ElementType
Private m_OrderStatus As OrderStatus

'Conveneance properties
Private m_Product As Models_ProductEntity
Private m_BomItems As Collection

Private Sub Class_Initialize()
    m_Id = NewGUID
    Set m_BomItems = New Collection
End Sub

' Id Property
Public Property Get Id() As String
    Id = m_Id
End Property

Public Property Let Id(ByVal value As String)
    m_Id = value
End Property

' ProductId Property
Public Property Get bomItems() As Collection
    Set bomItems = m_BomItems
End Property

Public Property Set bomItems(ByVal value As Collection)
    Set m_BomItems = value
End Property

Public Property Get Product() As Models_ProductEntity
    Set Product = m_Product
End Property

Public Property Set Product(ByVal value As Models_ProductEntity)
    Set m_Product = value
End Property

Public Property Get ProductId() As String
    ProductId = m_ProductId
End Property

Public Property Let ProductId(ByVal value As String)
    m_ProductId = value
End Property

' WorkcenterId Property
Public Property Get WorkcenterId() As String
    WorkcenterId = m_WorkcenterId
End Property

Public Property Let WorkcenterId(ByVal value As String)
    m_WorkcenterId = value
End Property

' Quantity Property
Public Property Get Quantity() As Double
    Quantity = m_Quantity
End Property

Public Property Let Quantity(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_OrderEntity", "Quantity cannot be a negative value"
    m_Quantity = value
End Property

' ExpectedQuantity Property
Public Property Get ExpectedQuantity() As Double
    If (m_ExpectedQuantityOverride > 0) Then
        ExpectedQuantity = m_ExpectedQuantityOverride
    Else
        ExpectedQuantity = Quantity * CalculateScrapRatio(Product.ScrapRate)
    End If
End Property

Public Property Let ExpectedQuantityOverride(value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_OrderEntity", "ExpectedQuantityOverride cannot be a negative value"
    m_ExpectedQuantityOverride = value
End Property

' DueTime Property
Public Property Get DueTime() As Date
    DueTime = m_DueTime
End Property

Public Property Let DueTime(ByVal value As Date)
    m_DueTime = value
End Property

' PlannedStartTime Property
Public Property Get PlannedStartTime() As Date
    PlannedStartTime = m_PlannedStartTime
End Property

Public Property Let PlannedStartTime(ByVal value As Date)
    m_PlannedStartTime = value
End Property

' PlannedEndTime Property
Public Property Get PlannedEndTime() As Date
    PlannedEndTime = m_PlannedEndTime
End Property

Public Property Let PlannedEndTime(ByVal value As Date)
    m_PlannedEndTime = value
End Property

' ElementType Property
Public Property Get ElementType() As ElementType
    ElementType = m_ElementType
End Property

Public Property Let ElementType(ByVal value As ElementType)
    m_ElementType = value
End Property

' OrderStatus Property
Public Property Get OrderStatus() As OrderStatus
    OrderStatus = m_OrderStatus
End Property

Public Property Let OrderStatus(ByVal value As OrderStatus)
    m_OrderStatus = value
End Property

' Initialize method
Public Sub Initialize( _
    ProductId As String, _
    Quantity As Double, _
    DueTime As Date, _
    ElementType As ElementType, _
    OrderStatus As OrderStatus, _
    Optional WorkcenterId = "")
 
    Me.ProductId = ProductId
    Me.Quantity = Quantity
    Me.DueTime = DueTime
    Me.PlannedStartTime = DueTime
    Me.PlannedEndTime = DueTime
    Me.ElementType = ElementType
    Me.OrderStatus = OrderStatus
    Me.WorkcenterId = WorkcenterId

End Sub

' Clone method
Public Function Clone() As Models_OrderEntity

    Dim d As New Models_OrderEntity
    
    d.Id = Me.Id
    d.ProductId = Me.ProductId
    d.Quantity = Me.Quantity
    d.DueTime = Me.DueTime
    d.PlannedStartTime = Me.PlannedStartTime
    d.PlannedEndTime = Me.PlannedEndTime
    d.ElementType = Me.ElementType
    d.OrderStatus = Me.OrderStatus
    d.WorkcenterId = Me.WorkcenterId
    Set d.Product = Me.Product
    Set d.bomItems = Me.bomItems
    
    Set Clone = d
    
End Function
