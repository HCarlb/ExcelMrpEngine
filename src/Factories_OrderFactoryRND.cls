Attribute VB_Name = "Factories_OrderFactoryRND"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
Implements IOrderFactory

' Interface Implementation
Public Sub IOrderFactory_Create(Product As Models_ProductEntity, DueTime As Date, ByRef outOrders As Collection, ByRef outCumulativeDemandQuantity As Double)
    
    If outCumulativeDemandQuantity <= 0 Then Exit Sub

    Dim helper As New Factories_OrderFactory_Common
    Dim m_adjustedDemand As Double
    Dim m_roundedDemand As Double
    Dim m_orderCount As Long
    
    ' Calculate demand including scrap rate
    m_adjustedDemand = helper.CalculateAdjustedDemand(outCumulativeDemandQuantity, Product.ScrapRate)
    
    ' Round up to closest lotsize rounding value
    m_roundedDemand = helper.CalculateRequiredOrderCount(m_adjustedDemand, Product.LotSize) * Product.LotSize
    
    ' Create the orders
    helper.CreateOrders Product, DueTime, 1, m_roundedDemand, outOrders
    
    ' Update cumulativeDemandQuantity by reference (side effect - consider if this is desired)
    outCumulativeDemandQuantity = helper.CalculateRemainingDemand(outCumulativeDemandQuantity, m_roundedDemand, Product.ScrapRate)
    
End Sub

