VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Factories_DemandFactoryV2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements IDemandFactory

Private tm As Services_TimeManager

Private Sub Class_Initialize()

    Set tm = New Services_TimeManager

End Sub


Public Sub IDemandFactory_GenerateDemand(ByRef Orders As Collection, ByRef ctx As Models_MrpEngineContext)
    
    Dim m_order As Models_OrderEntity
    Dim m_item As Models_BomItemEntity
    Dim m_demand As Models_DemandEntity
    Dim m_component As Models_ProductEntity
    Dim m_time As Date
    Dim m_demandType As String
    LogInfo "Generating dependent demand", "Factories_DemandFactoryV2.IDemandFactory_GenerateDemand"
    
    For Each m_order In Orders
    
        If (m_order.bomItems Is Nothing) Then
            LogError "Bom Items Missing in OrderId: " & m_order.id & " of Product:" & m_order.productId, "Factories_DemandFactoryV2.IDemandFactory_GenerateDemand"
        Else
            m_time = m_order.PlannedStartTime
            For Each m_item In m_order.bomItems
                
                If (m_item.ComponentType = MBOP_FILTER_TEXT) Then
                    If (m_time >= m_item.StartTime And m_time < m_item.EndTime) Then
                        m_demandType = "Capacity Usage"
                        Set m_demand = New Models_DemandEntity
                        m_demand.Initialize m_item.componentId, _
                                            Application.WorksheetFunction.Round(m_order.Quantity * m_item.Quantity, 6), _
                                            m_time, _
                                            m_demandType, _
                                            m_order.id
                        If (Not ctx.CapacityDemands.Exists(m_component.id)) Then _
                            ctx.CapacityDemands.Add m_component.id, New Collection
                        ctx.CapacityDemands(m_component.id).Add m_demand
                    End If
                End If
                
                If (m_item.ComponentType = MBOM_FILTER_TEXT) Then
                    LogDebug "Generating dependent demand for Component:" & m_item.componentId, "Factories_DemandFactoryV2.IDemandFactory_GenerateDemand"
                    
                    Set m_component = GetComponent(m_item.componentId, ctx)
                   
                    m_demandType = GetDemandType(m_component.ProductType)
                    
                    ' Do NOT consider scraprates here.
                    ' Dependent Demands should reflect the original quantity allways.
                    If (m_time >= m_item.StartTime And m_time < m_item.EndTime) Then
                        Set m_demand = New Models_DemandEntity
                        m_demand.Initialize m_component.id, _
                                            m_order.Quantity * m_item.Quantity, _
                                            m_time, _
                                            m_demandType, _
                                            m_order.id
                                     
                        If (Not ctx.Demands.Exists(m_component.id)) Then _
                            ctx.Demands.Add m_component.id, New Collection
                        ctx.Demands(m_component.id).Add m_demand
                        
                    End If
                End If
            Next m_item
        End If
    Next m_order
    
End Sub

Private Function GetDemandType(ProductType As String) As String

    Select Case ProductType
        Case "MAKE": GetDemandType = "Dependent Demand"
        Case "BUY": GetDemandType = "Purchasing Requisition"
        Case Else
            err.Raise ERR_INVALID_PROCUREMEN_TYPE, "Invalid Procurement Type Detected", "Factories_DemandFactoryV2.GetDemandType"
    End Select
    
End Function

Private Function GetComponent(componentId, ctx) As Models_ProductEntity
        If (ctx.Products.Exists(componentId)) Then _
            Set GetComponent = ctx.Products(componentId)
End Function
    
Public Sub IDemandFactory_GenerateNegativeStockDemand(ByVal productId As String, ByVal Quantity As Double, ByRef ctx As Models_MrpEngineContext)

    LogWarn "Generating Negative Stock Demand with " & Quantity & " pcs for " & productId, "Factories_DemandFactoryV2.IDemandFactory_GenerateNegativeStockDemand"
    
    Dim m_demand As Models_DemandEntity
    Set m_demand = New Models_DemandEntity
    m_demand.Initialize productId, _
                    Quantity, _
                    tm.GetCurrentTime, _
                    "Negative Stock Demand"
                    
    If (Not ctx.Demands.Exists(productId)) Then _
        ctx.Demands.Add productId, New Collection
    ctx.Demands(productId).Add m_demand

End Sub

