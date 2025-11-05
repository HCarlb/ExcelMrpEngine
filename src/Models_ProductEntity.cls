Attribute VB_Name = "Models_ProductEntity"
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
Private m_Description As String
Private m_LotSizingMethod As String
Private m_LotSize As Double
Private m_ProductType As ProductType
Private m_SafetyTimeOffsetSeconds As Long
Private m_SafetyStockQuantity As Double
Private m_LeadtimeSeconds As Long
Private m_ScrapRate As Double

' ProductId Property
Public Property Get Id() As String
    Id = m_Id
End Property

Public Property Let Id(ByVal value As String)
    m_Id = value
End Property

' Description Property
Public Property Get Description() As String
    Description = m_Description
End Property

Public Property Let Description(ByVal value As String)
    m_Description = value
End Property

' LotSizingMethod Property
Public Property Get LotSizingMethod() As String
    LotSizingMethod = m_LotSizingMethod
End Property

Public Property Let LotSizingMethod(ByVal value As String)
    m_LotSizingMethod = value
End Property

' LotSize Property
Public Property Get LotSize() As Double
    LotSize = m_LotSize
End Property

Public Property Let LotSize(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_ProductEntity", "LotSize cannot be a negative value"
    m_LotSize = value
End Property

' ProductType Property
Public Property Get ProductType() As ProductType
    ProductType = m_ProductType
End Property

Public Property Let ProductType(ByVal value As ProductType)
    m_ProductType = value
End Property

' SafetyTimeOffsetSeconds Property
Public Property Get SafetyTimeOffsetSeconds() As Double
    SafetyTimeOffsetSeconds = m_SafetyTimeOffsetSeconds
End Property

Public Property Let SafetyTimeOffsetSeconds(ByVal value As Double)
    m_SafetyTimeOffsetSeconds = value ' Do not protect against negatives, so it wi
End Property

' SafetyTimeOffsetSeconds Property
Public Property Get LeadtimeSeconds() As Double
    LeadtimeSeconds = m_LeadtimeSeconds
End Property

Public Property Let LeadtimeSeconds(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_ProductEntity", "LeadtimeSeconds cannot be a negative value"
    m_LeadtimeSeconds = value
End Property

' ScrapRate Property
Public Property Get ScrapRate() As Double
    ScrapRate = m_ScrapRate
End Property

Public Property Let ScrapRate(value As Double)

    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_ProductEntity", "ScrapRate cannot be a negative value"
        
    If (value > 0.99) Then _
        err.Raise ERR_VALUE_OUTSIDE_BOUNDS, "Models_ProductEntity", "ScrapRate cannot be higher than 99%"
        
    m_ScrapRate = value
    
End Property

' SafetyStockQuantity Property
Public Property Get SafetyStockQuantity() As Double
    SafetyStockQuantity = m_SafetyStockQuantity
End Property

Public Property Let SafetyStockQuantity(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_ProductEntity", "SafetyStockQuantity cannot be a negative value"
    m_SafetyStockQuantity = value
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

    Select Case m_LotSizingMethod
        'Case LotSizingMethod_L4L:   Set GetOrderFactory = New Factories_OrderFactoryL4L
        Case LotSizingMethod_FOQ:   Set GetOrderFactory = New Factories_OrderFactoryFOQ
        Case LotSizingMethod_L4LR:  Set GetOrderFactory = New Factories_OrderFactoryRND
        Case Else:                  Set GetOrderFactory = New Factories_OrderFactoryL4L
    End Select
            
End Function
