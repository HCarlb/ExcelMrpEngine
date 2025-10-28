VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_OrderEntity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Private fields
Private m_Id As String
Private m_ProductId As String
Private m_WorkcenterId As String
Private m_Quantity As Double
Private m_DueTime As Date
Private m_PlannedStartTime As Date
Private m_PlannedEndTime As Date
Private m_orderType As String
Private m_OrderStatus As String

'Conveneance properties
Private m_Product As Models_ProductEntity
Private m_BomItems As Collection

Private Sub Class_Initialize()
    m_Id = NewGUID
    Set m_BomItems = New Collection
End Sub

' Id Property
Public Property Get id() As String
    id = m_Id
End Property

Public Property Let id(ByVal value As String)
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

Public Property Get productId() As String
    productId = m_ProductId
End Property

Public Property Let productId(ByVal value As String)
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

' OrderType Property
Public Property Get OrderType() As String
    OrderType = m_orderType
End Property

Public Property Let OrderType(ByVal value As String)
    m_orderType = value
End Property

' OrderStatus Property
Public Property Get OrderStatus() As String
    OrderStatus = m_OrderStatus
End Property

Public Property Let OrderStatus(ByVal value As String)
    m_OrderStatus = value
End Property

' Initialize method
Public Sub Initialize( _
    productId As String, _
    Quantity As Double, _
    DueTime As Date, _
    OrderType As String, _
    OrderStatus As String, _
    Optional WorkcenterId = "")
 
    Me.productId = productId
    Me.Quantity = Quantity
    Me.DueTime = DueTime
    Me.PlannedStartTime = DueTime
    Me.PlannedEndTime = DueTime
    Me.OrderType = OrderType
    Me.OrderStatus = OrderStatus
    Me.WorkcenterId = WorkcenterId

End Sub

' Clone method
Public Function Clone() As Models_OrderEntity

    Dim d As New Models_OrderEntity
    
    d.id = Me.id
    d.productId = Me.productId
    d.Quantity = Me.Quantity
    d.DueTime = Me.DueTime
    d.PlannedStartTime = Me.PlannedStartTime
    d.PlannedEndTime = Me.PlannedEndTime
    d.OrderType = Me.OrderType
    d.OrderStatus = Me.OrderStatus
    d.WorkcenterId = Me.WorkcenterId
    Set d.Product = Me.Product
    Set d.bomItems = Me.bomItems
    
    Set Clone = d
    
End Function
