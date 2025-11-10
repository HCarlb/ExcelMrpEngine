VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_ProductEntity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Private fields
Private pId As String
Private pDescription As String
Private pLotSizingMethod As String
Private pLotSize As Double
Private pProductType As ProductType
Private pSafetyTimeOffsetSeconds As Long
Private pSafetyStockQuantity As Double
Private pProcurementLeadtimeSeconds As Long
Private pScrapRate As Double

' ProductId Property
Public Property Get Id() As String
    Id = pId
End Property

Public Property Let Id(ByVal value As String)
    pId = value
End Property

' Description Property
Public Property Get Description() As String
    Description = pDescription
End Property

Public Property Let Description(ByVal value As String)
    pDescription = value
End Property

' LotSizingMethod Property
Public Property Get LotSizingMethod() As String
    LotSizingMethod = pLotSizingMethod
End Property

Public Property Let LotSizingMethod(ByVal value As String)
    pLotSizingMethod = value
End Property

' LotSize Property
Public Property Get LotSize() As Double
    LotSize = pLotSize
End Property

Public Property Let LotSize(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_ProductEntity", "LotSize cannot be a negative value"
    pLotSize = value
End Property

' ProductType Property
Public Property Get ProductType() As ProductType
    ProductType = pProductType
End Property

Public Property Let ProductType(ByVal value As ProductType)
    pProductType = value
End Property

' SafetyTimeOffsetSeconds Property
Public Property Get SafetyTimeOffsetSeconds() As Double
    SafetyTimeOffsetSeconds = pSafetyTimeOffsetSeconds
End Property

Public Property Let SafetyTimeOffsetSeconds(ByVal value As Double)
    pSafetyTimeOffsetSeconds = value ' Do not protect against negatives, so it wi
End Property

' ProcurementLeadtimeSeconds Property
Public Property Get ProcurementLeadtimeSeconds() As Double
    ProcurementLeadtimeSeconds = pProcurementLeadtimeSeconds
End Property

Public Property Let ProcurementLeadtimeSeconds(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_ProductEntity", "ProcurementLeadtimeSeconds cannot be a negative value"
    pProcurementLeadtimeSeconds = value
End Property

' ScrapRate Property
Public Property Get ScrapRate() As Double
    ScrapRate = pScrapRate
End Property

Public Property Let ScrapRate(value As Double)

    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_ProductEntity", "ScrapRate cannot be a negative value"
        
    If (value > 0.99) Then _
        err.Raise ERR_VALUE_OUTSIDE_BOUNDS, "Models_ProductEntity", "ScrapRate cannot be higher than 99%"
        
    pScrapRate = value
    
End Property

' SafetyStockQuantity Property
Public Property Get SafetyStockQuantity() As Double
    SafetyStockQuantity = pSafetyStockQuantity
End Property

Public Property Let SafetyStockQuantity(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_ProductEntity", "SafetyStockQuantity cannot be a negative value"
    pSafetyStockQuantity = value
End Property


' Initialize method
Sub Initialize( _
    Id As String, _
    ProductType As ProductType, _
    Optional Description As String = "", _
    Optional LotSizingMethod As String = "", _
    Optional LotSize As Double = 0, _
    Optional SafetyTimeOffsetSeconds As Long = 0, _
    Optional ScrapRate As Double = 0, _
    Optional SafetyStockQuantity As Double = 0)
    
    Me.Id = Id
    Me.Description = Description
    Me.LotSizingMethod = LotSizingMethod
    Me.LotSize = LotSize
    Me.ProductType = ProductType
    Me.SafetyTimeOffsetSeconds = SafetyTimeOffsetSeconds
    Me.SafetyStockQuantity = SafetyStockQuantity
    Me.ScrapRate = ScrapRate
    
End Sub

Public Function GetOrderFactory() As IOrderFactory

    Select Case pLotSizingMethod
        'Case LotSizingMethod_L4L:   Set GetOrderFactory = New Factories_OrderFactoryL4L
        Case LotSizingMethod_FOQ:   Set GetOrderFactory = New Factories_OrderFactoryFOQ
        Case LotSizingMethod_L4LR:  Set GetOrderFactory = New Factories_OrderFactoryRND
        Case Else:                  Set GetOrderFactory = New Factories_OrderFactoryL4L
    End Select
            
End Function
