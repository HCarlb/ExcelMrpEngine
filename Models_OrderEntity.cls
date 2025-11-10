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
Private pId As String
Private pProductId As String
Private pResourceId As String
Private pGrossQuantity As Double
Private pNetQuantity As Double
Private pDueTime As Date
Private pPlannedStartTime As Date
Private pPlannedEndTime As Date
Private pLastPlannedStartTime As Date
Private pLastPlannedEndTime As Date
Private pElementType As ElementType
Private pOrderStatus As OrderStatus

'Conveneance properties
Private pProduct As Models_ProductEntity
Private pBomItems As Collection

Private Sub Class_Initialize()
    pId = NewGUID
    Set pBomItems = New Collection
End Sub

' Id Property
Public Property Get Id() As String
    Id = pId
End Property

Public Property Let Id(ByVal value As String)
    pId = value
End Property

' ProductId Property
Public Property Get BomItems() As Collection
    Set BomItems = pBomItems
End Property

Public Property Set BomItems(ByVal value As Collection)
    Set pBomItems = value
End Property

Public Property Get Product() As Models_ProductEntity
    Set Product = pProduct
End Property

Public Property Set Product(ByVal value As Models_ProductEntity)
    Set pProduct = value
End Property

Public Property Get ProductId() As String
    ProductId = pProductId
End Property

Public Property Let ProductId(ByVal value As String)
    pProductId = value
End Property

' ResourceId Property
Public Property Get ResourceId() As String
    ResourceId = pResourceId
End Property

Public Property Let ResourceId(ByVal value As String)
    pResourceId = value
End Property

' GrossQuantity Property
Public Property Get GrossQuantity() As Double
    GrossQuantity = pGrossQuantity
End Property

Public Property Let GrossQuantity(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_OrderEntity", "Quantity cannot be a negative value"
    pGrossQuantity = value
End Property

' NetQuantity Property
Public Property Get NetQuantity() As Double
    NetQuantity = pNetQuantity
End Property

Public Property Let NetQuantity(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_OrderEntity", "Quantity cannot be a negative value"
    pNetQuantity = value
End Property
' DueTime Property
Public Property Get DueTime() As Date
    DueTime = pDueTime
End Property

Public Property Let DueTime(ByVal value As Date)
    pDueTime = value
End Property

' PlannedStartTime Property
Public Property Get PlannedStartTime() As Date
    PlannedStartTime = pPlannedStartTime
End Property

Public Property Let PlannedStartTime(ByVal value As Date)
    pPlannedStartTime = value
End Property

' PlannedEndTime Property
Public Property Get PlannedEndTime() As Date
    PlannedEndTime = pPlannedEndTime
End Property

Public Property Let PlannedEndTime(ByVal value As Date)
    pPlannedEndTime = value
End Property

' LastPlannedStartTime Property
Public Property Get LastPlannedStartTime() As Date
    LastPlannedStartTime = pLastPlannedStartTime
End Property

Public Property Let LastPlannedStartTime(ByVal value As Date)
    pLastPlannedStartTime = value
End Property

' LastPlannedEndTime Property
Public Property Get LastPlannedEndTime() As Date
    LastPlannedEndTime = pLastPlannedEndTime
End Property

Public Property Let LastPlannedEndTime(ByVal value As Date)
    pLastPlannedEndTime = value
End Property

' ElementType Property
Public Property Get ElementType() As ElementType
    ElementType = pElementType
End Property

Public Property Let ElementType(ByVal value As ElementType)
    pElementType = value
End Property

' OrderStatus Property
Public Property Get OrderStatus() As OrderStatus
    OrderStatus = pOrderStatus
End Property

Public Property Let OrderStatus(ByVal value As OrderStatus)
    pOrderStatus = value
End Property

' Initialize method
Public Sub Initialize( _
    ProductId As String, _
    GrossQuantity As Double, _
    NetQuantity As Double, _
    DueTime As Date, _
    ElementType As ElementType, _
    OrderStatus As OrderStatus, _
    Optional ResourceId = "")
 
    Me.ProductId = ProductId
    Me.GrossQuantity = GrossQuantity
    Me.NetQuantity = NetQuantity
    Me.DueTime = DueTime
    Me.PlannedStartTime = DueTime
    Me.PlannedEndTime = DueTime
    Me.LastPlannedStartTime = DueTime
    Me.LastPlannedEndTime = DueTime
    Me.ElementType = ElementType
    Me.OrderStatus = OrderStatus
    Me.ResourceId = ResourceId

End Sub

' Clone method
Public Function Clone() As Models_OrderEntity

    Dim d As New Models_OrderEntity
    
    d.Id = Me.Id
    d.ProductId = Me.ProductId
    d.GrossQuantity = Me.GrossQuantity
    d.NetQuantity = Me.NetQuantity
    d.DueTime = Me.DueTime
    d.PlannedStartTime = Me.PlannedStartTime
    d.PlannedEndTime = Me.PlannedEndTime
    d.LastPlannedStartTime = Me.LastPlannedStartTime
    d.LastPlannedEndTime = Me.LastPlannedEndTime
    d.ElementType = Me.ElementType
    d.OrderStatus = Me.OrderStatus
    d.ResourceId = Me.ResourceId
    Set d.Product = Me.Product
    Set d.BomItems = Me.BomItems
    
    Set Clone = d
    
End Function
