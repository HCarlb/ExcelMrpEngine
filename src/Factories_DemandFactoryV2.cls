Attribute VB_Name = "Factories_DemandFactoryV2"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
Implements IDemandFactory

'Private tm As Services_TimeManager
'
'Private Sub Class_Initialize()
'
'    Set tm = New Services_TimeManager
'
'End Sub

Public Sub IDemandFactory_GenerateDemand(ByRef Orders As Collection, ByRef ctx As Models_MrpEngineContext)
    
    Dim m_order As Models_OrderEntity
    Dim m_item As Models_BomItemEntity
    Dim m_demand As Models_DemandEntity
    Dim m_component As Models_ProductEntity
    Dim m_time As Date
    Dim m_ElementType As ElementType
    Logger.LogInfo "Generating dependent demand", "Factories_DemandFactoryV2.IDemandFactory_GenerateDemand"
    
    For Each m_order In Orders
    
        If (m_order.bomItems Is Nothing) Then
            Logger.LogError "Bom Items Missing in OrderId: " & m_order.Id & " of Product:" & m_order.ProductId, "Factories_DemandFactoryV2.IDemandFactory_GenerateDemand"
        Else
            m_time = m_order.PlannedStartTime
            For Each m_item In m_order.bomItems
                
                If (m_item.ComponentType = BomType_ManufacturingBillOfProcess) Then
                    If (m_time >= m_item.StartTime And m_time < m_item.EndTime) Then
                        m_ElementType = ElementType_CapacityUsage
                        Set m_demand = New Models_DemandEntity
                        m_demand.Initialize m_item.componentId, _
                                            Application.WorksheetFunction.Round(m_order.Quantity * m_item.Quantity, 6), _
                                            m_time, _
                                            m_ElementType, _
                                            m_order.Id
                        If (Not ctx.CapacityDemands.Exists(m_component.Id)) Then _
                            ctx.CapacityDemands.Add m_component.Id, New Collection
                        ctx.CapacityDemands(m_component.Id).Add m_demand
                    End If
                End If
                
                If (m_item.ComponentType = BomType_ManufacturingBillOfMaterials) Then
                    Logger.LogDebug "Generating dependent demand for Component:" & m_item.componentId, "Factories_DemandFactoryV2.IDemandFactory_GenerateDemand"
                    
                    Set m_component = GetComponent(m_item.componentId, ctx)
                   
                    m_ElementType = GetElementType(m_component.ProductType)
                    
                    ' Do NOT consider scraprates here.
                    ' Dependent Demands should reflect the original quantity allways.
                    If (m_time >= m_item.StartTime And m_time < m_item.EndTime) Then
                        Set m_demand = New Models_DemandEntity
                        m_demand.Initialize m_component.Id, _
                                            m_order.Quantity * m_item.Quantity, _
                                            m_time, _
                                            m_ElementType, _
                                            m_order.Id
                                     
                        If (Not ctx.Demands.Exists(m_component.Id)) Then _
                            ctx.Demands.Add m_component.Id, New Collection
                        ctx.Demands(m_component.Id).Add m_demand
                        
                    End If
                End If
            Next m_item
        End If
    Next m_order
    
End Sub

Private Function GetElementType(pType As ProductType) As ElementType

    Select Case pType
        Case ProductType_Make: GetElementType = ElementType_DependentDemand
        Case ProductType_Buy: GetElementType = ElementType_PurchasingRequisition
        Case Else
            err.Raise ERR_INVALID_PROCUREMEN_TYPE, "Invalid Product Type Detected", "Factories_DemandFactoryV2.GetElementType"
    End Select
    
End Function

Private Function GetComponent(componentId, ctx) As Models_ProductEntity
        If (ctx.Products.Exists(componentId)) Then _
            Set GetComponent = ctx.Products(componentId)
End Function
    
Public Sub IDemandFactory_GenerateNegativeStockDemand(ByRef Product As Models_ProductEntity, ByVal Quantity As Double, ByRef ctx As Models_MrpEngineContext)

    Logger.LogWarn "Generating Negative Stock Demand with " & Quantity & " pcs for " & Product.Id, "Factories_DemandFactoryV2.IDemandFactory_GenerateNegativeStockDemand"
    
    Dim m_demand As Models_DemandEntity
    Set m_demand = New Models_DemandEntity
    m_demand.Initialize Product.Id, _
                    Quantity, _
                    ctx.MrpExecutionTime, _
                    ElementType_NegativeStock
                    
    If (Not ctx.Demands.Exists(Product.Id)) Then _
        ctx.Demands.Add Product.Id, New Collection
    ctx.Demands(Product.Id).Add m_demand

End Sub
    
Public Sub IDemandFactory_GenerateSafetyStockDemand(ByRef Product As Models_ProductEntity, ByRef ctx As Models_MrpEngineContext)

    Logger.LogWarn "Generating Safety Stock Demand with " & Product.SafetyStockQuantity & " pcs for " & Product.Id, "Factories_DemandFactoryV2.IDemandFactory_GenerateSafetyStockDemand"
    
    Dim m_demand As Models_DemandEntity
    Set m_demand = New Models_DemandEntity
    m_demand.Initialize Product.Id, _
                    Product.SafetyStockQuantity, _
                    ctx.MrpExecutionTime, _
                    ElementType_SafetyStock
                    
    If (Not ctx.Demands.Exists(Product.Id)) Then _
        ctx.Demands.Add Product.Id, New Collection
    ctx.Demands(Product.Id).Add m_demand

End Sub

