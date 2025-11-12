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

Private m_IdGenerator As IIdGenerator

Private Sub Class_Initialize()
    Set m_IdGenerator = New Services_GuidGenerator
End Sub

' Helper Methods
Public Function CalculateAdjustedDemand(ByVal Demand As Double, ByVal ScrapRate As Double) As Double

    ' Adjusts demand to account for scrap rate
    CalculateAdjustedDemand = Demand / CalculateScrapRatio(ScrapRate)

End Function

Public Function CreateOrders(ByVal Product As Models_ProductEntity, DueTime As Date, ByVal OrderCount As Long, LotSize As Double, ByRef outOrders As Collection) As Double
    
    Dim m_order As Models_OrderEntity
    Dim m_NetQuantity As Double
    Dim m_TotalNetQuantity As Double
    
    If (outOrders Is Nothing) Then Set outOrders = New Collection
    
    ' Create each order
    Dim i As Long
    m_TotalNetQuantity = 0
    For i = 0 To OrderCount - 1
        
        ' Calculate NetQuantity expected after scrapping
        m_NetQuantity = RoundUp(LotSize * CalculateScrapRatio(Product.ScrapRate), MRP_ORDER_ROUNDING_DECIMALS)
     
        Set m_order = New Models_OrderEntity
        m_order.Initialize Product.Id, LotSize, m_NetQuantity, DueTime, GetElementType(Product), OrderStatus_Planned
        m_order.Id = m_IdGenerator.NewId()
        Set m_order.Product = Product
        ' Note: Timestamps are set later by AssignResourceToOrder in Services_MrpEngine
        outOrders.Add m_order
        m_TotalNetQuantity = m_TotalNetQuantity + m_order.NetQuantity
    Next i

    CreateOrders = m_TotalNetQuantity

End Function

Public Function CalculateRequiredOrderCount(ByVal adjustedDemand As Double, ByVal LotSize As Double) As Long

    ' Determines how many lot-sized orders are needed to meet demand
    If LotSize <= 0 Then
        Err.Raise ERR_VALUE_OUTSIDE_BOUNDS, "Factories_OrderFactory_Common", "Lot size must be greater than zero"
    End If
    
    CalculateRequiredOrderCount = Application.WorksheetFunction.RoundUp(adjustedDemand / LotSize, 0)
    
End Function

Private Function GetElementType(Product As Models_ProductEntity) As String
    
    Select Case Product.ProductType
        Case ProductType_Make: GetElementType = ElementType_PlannedOrder
        Case ProductType_Buy: GetElementType = ElementType_PurchaseOrder
    End Select
        
End Function

