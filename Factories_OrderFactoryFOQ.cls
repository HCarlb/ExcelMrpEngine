VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Factories_OrderFactoryFOQ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements IOrderFactory

Public Sub IOrderFactory_Create(Product As Models_ProductEntity, DueTime As Date, ByRef outOrders As Collection, ByRef outCumulativeDemandQty As Double)

    If outCumulativeDemandQty <= 0 Then Exit Sub
    
    Dim helper As New Factories_OrderFactory_Common

    Dim m_adjustedDemand As Double
    Dim m_orderCount As Long
    Dim m_NetQuantity As Double
    
    ' Calculate demand including scrap rate
    m_adjustedDemand = helper.CalculateAdjustedDemand(outCumulativeDemandQty, Product.ScrapRate)
    
    ' Determine how many orders are needed
    m_orderCount = helper.CalculateRequiredOrderCount(m_adjustedDemand, Product.LotSize)
    
    ' Create the orders
    m_NetQuantity = helper.CreateOrders(Product, DueTime, m_orderCount, Product.LotSize, outOrders)
    
    ' Update cumulativeDemandQuantity by reference
    outCumulativeDemandQty = outCumulativeDemandQty - m_NetQuantity

End Sub


