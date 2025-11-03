Attribute VB_Name = "Factories_OrderFactory_Common"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Helper Methods

Public Function CalculateAdjustedDemand(ByVal Demand As Double, ByVal ScrapRate As Double) As Double

    ' Adjusts demand to account for scrap rate
    CalculateAdjustedDemand = Demand / CalculateScrapRatio(ScrapRate)
    
End Function

Public Sub CreateOrders(ByVal Product As Models_ProductEntity, DueTime As Date, ByVal OrderCount As Long, LotSize As Double, ByRef outOrders As Collection)
    
    Dim m_order As Models_OrderEntity
    
    If (outOrders Is Nothing) Then Set outOrders = New Collection
    
    ' Create each order
    Dim i As Long
    For i = 0 To OrderCount - 1
        Set m_order = New Models_OrderEntity
        m_order.Initialize Product.Id, LotSize, DueTime, GetElementType(Product), OrderStatus_Planned, "no_wc"
        Set m_order.Product = Product
        m_order.PlannedEndTime = CalculateOffsetTime(Product.SafetyTimeOffsetSeconds, DueTime)
        m_order.PlannedStartTime = CalculateOffsetTime(Product.LeadtimeSeconds, m_order.PlannedEndTime)
        'm_order.ExpectedQuantity = m_order.Quantity * CalculateScrapRatio(Product.scrapRate)
        outOrders.Add m_order
    Next i

End Sub

Public Function CalculateRemainingDemand(ByVal originalDemand As Double, ByVal totalProduced As Double, ByVal ScrapRate As Double) As Double

    ' Calculates remaining demand after accounting for production and scrap
    CalculateRemainingDemand = originalDemand - totalProduced * CalculateScrapRatio(ScrapRate)
    
End Function

Public Function CalculateRequiredOrderCount(ByVal adjustedDemand As Double, ByVal LotSize As Double) As Long

    ' Determines how many lot-sized orders are needed to meet demand
    If LotSize <= 0 Then
        err.Raise ERR_VALUE_OUTSIDE_BOUNDS, "Factories_OrderFactory_Common", "Lot size must be greater than zero"
    End If
    
    CalculateRequiredOrderCount = Application.WorksheetFunction.RoundUp(adjustedDemand / LotSize, 0)
    
End Function

Private Function GetElementType(Product As Models_ProductEntity) As String
    
    Select Case Product.ProductType
        Case ProductType_Make: GetElementType = ElementType_PlannedOrder
        Case ProductType_Buy: GetElementType = ElementType_PurchaseOrder
    End Select
        
End Function
