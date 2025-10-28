VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Factories_OrderFactory_Common"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Helper Methods

Public Function CalculateAdjustedDemand(ByVal Demand As Double, ByVal ScrapRate As Double) As Double

    ' Adjusts demand to account for scrap rate
    CalculateAdjustedDemand = Demand * (1 + ScrapRate)
    
End Function

Public Sub CreateOrders(ByVal Product As Models_ProductEntity, DueTime As Date, ByVal OrderCount As Long, LotSize As Double, ByRef outOrders As Collection)
    
    Dim m_order As Models_OrderEntity
    
    If (outOrders Is Nothing) Then Set outOrders = New Collection
    
    ' Create each order
    Dim i As Long
    For i = 0 To OrderCount - 1
        Set m_order = New Models_OrderEntity
        m_order.Initialize Product.id, LotSize, DueTime, GetOrderType(Product), "Planned", ""
        Set m_order.Product = Product
        m_order.PlannedEndTime = CalculateOffsetTime(Product.SafetyTimeOffsetSeconds, DueTime)
        m_order.PlannedStartTime = CalculateOffsetTime(Product.LeadtimeSeconds, m_order.PlannedEndTime)
        outOrders.Add m_order
    Next i

End Sub

Public Function CalculateRemainingDemand(ByVal originalDemand As Double, ByVal totalProduced As Double, ByVal ScrapRate As Double) As Double

    ' Calculates remaining demand after accounting for production and scrap
    CalculateRemainingDemand = originalDemand - (totalProduced / (1 + ScrapRate))
    
End Function

Public Function CalculateRequiredOrderCount(ByVal adjustedDemand As Double, ByVal LotSize As Double) As Long

    ' Determines how many lot-sized orders are needed to meet demand
    If LotSize <= 0 Then
        err.Raise ERR_VALUE_OUTSIDE_BOUNDS, "Factories_OrderFactory_Common", "Lot size must be greater than zero"
    End If
    
    CalculateRequiredOrderCount = Application.WorksheetFunction.RoundUp(adjustedDemand / LotSize, 0)
    
End Function

Private Function GetOrderType(Product As Models_ProductEntity) As String
    
    Select Case Product.ProductType
        Case "MAKE": GetOrderType = "Planned Order"
        Case "BUY": GetOrderType = "Purchase Order"
    End Select
        
End Function
