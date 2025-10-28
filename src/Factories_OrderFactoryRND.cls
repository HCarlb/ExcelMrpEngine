VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Factories_OrderFactoryRND"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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

