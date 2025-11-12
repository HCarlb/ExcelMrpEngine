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

Private Const CLASS_NAME As String = "Factories_DemandFactoryV2"


Public Sub IDemandFactory_GenerateDemand(ByRef Orders As Collection, ByRef ctx As Models_MrpEngineContext)
    Const PROCEDURE_NAME As String = CLASS_NAME & ".IDemandFactory_GenerateDemand"
    
    Logger.LogInfo "Generating dependent demand for " & Orders.Count & " orders.", PROCEDURE_NAME
    
    Dim order As Models_OrderEntity
    Dim bomItem As Models_BomItemEntity
    Dim Demand As Models_DemandEntity
    Dim component As Models_ProductEntity
    Dim plannedTime As Date
    Dim ElementType As ElementType
    Dim demandsCollection As Collection
    
    For Each order In Orders
        If order.BomItems Is Nothing Then
            Logger.LogError "BOM Items missing for Order ID: " & order.Id & " (Product: " & order.ProductId & ")", PROCEDURE_NAME
            GoTo NextOrder
        End If
        
        For Each bomItem In order.BomItems
            ' Determine planned time based on component's DemandTimingStrategy
            Select Case bomItem.DemandTimingStrategy
                Case DemandTimingStrategy_FirstPiece
                    plannedTime = order.StartTimeFirstPiece
                Case DemandTimingStrategy_LastPiece
                    plannedTime = order.StartTimeLastPiece
                Case Else
                    ' Default to LastPiece if strategy is None or invalid
                    plannedTime = order.StartTimeLastPiece
                    Logger.LogWarn "Unknown DemandTimingStrategy for component " & bomItem.componentId & ", defaulting to LastPiece", PROCEDURE_NAME
            End Select
            
            ' Validate time window
            If Not (plannedTime >= bomItem.StartTime And plannedTime < bomItem.EndTime) Then
                GoTo NextBomItem
            End If
            
            ' Process capacity demands (BOP)
            If bomItem.ComponentType = BomType_ManufacturingBillOfProcess Then
                Set Demand = New Models_DemandEntity
                Demand.Initialize bomItem.componentId, _
                                Application.WorksheetFunction.Round(order.GrossQuantity * bomItem.Quantity, 6), _
                                plannedTime, _
                                ElementType_CapacityUsage, _
                                order.Id
                
                ' Add to capacity demands collection
                If Not ctx.CapacityDemands.Exists(bomItem.componentId) Then
                    Set demandsCollection = New Collection
                    ctx.CapacityDemands.Add bomItem.componentId, demandsCollection
                Else
                    Set demandsCollection = ctx.CapacityDemands(bomItem.componentId)
                End If
                demandsCollection.Add Demand
                
                Logger.LogDebug "Generated capacity demand for resource: " & bomItem.componentId & _
                               " (Qty: " & Demand.Quantity & ")", PROCEDURE_NAME
            End If
            
            ' Process material demands (BOM)
            If bomItem.ComponentType = BomType_ManufacturingBillOfMaterials Then
                Logger.LogDebug "Generating dependent demand for component: " & bomItem.componentId, PROCEDURE_NAME
                
                Set component = GetComponent(bomItem.componentId, ctx, PROCEDURE_NAME)
                If component Is Nothing Then
                    Logger.LogError "Component '" & bomItem.componentId & "' not found in Products (Order: " & order.Id & ")", PROCEDURE_NAME
                    GoTo NextBomItem
                End If
                
                ElementType = GetElementType(component.ProductType, PROCEDURE_NAME)
                
                ' Create dependent demand
                ' NOTE: Do NOT apply scrap rate here - dependent demands reflect original BOM quantities
                Set Demand = New Models_DemandEntity
                Demand.Initialize component.Id, _
                                order.GrossQuantity * bomItem.Quantity, _
                                plannedTime, _
                                ElementType, _
                                order.Id
                
                ' Add to demands collection
                If Not ctx.Demands.Exists(component.Id) Then
                    Set demandsCollection = New Collection
                    ctx.Demands.Add component.Id, demandsCollection
                Else
                    Set demandsCollection = ctx.Demands(component.Id)
                End If
                demandsCollection.Add Demand
                
                Logger.LogDebug "Generated " & GetElementTypeName(ElementType) & " for: " & component.Id & _
                               " (Qty: " & Demand.Quantity & ")", PROCEDURE_NAME
            End If
            
NextBomItem:
        Next bomItem
        
NextOrder:
    Next order
    
    Logger.LogInfo "Dependent demand generation completed.", PROCEDURE_NAME
End Sub

Private Function GetElementType(ByVal pType As ProductType, ByVal callerName As String) As ElementType
    Select Case pType
        Case ProductType_Make
            GetElementType = ElementType_DependentDemand
        Case ProductType_Buy
            GetElementType = ElementType_PurchasingRequisition
        Case Else
            Logger.LogError "Invalid Product Type: " & pType, callerName
            err.Raise ERR_INVALID_PROCUREMEN_TYPE, callerName, "Invalid Product Type Detected"
    End Select
End Function

Private Function GetComponent(ByVal componentId As String, ByRef ctx As Models_MrpEngineContext, ByVal callerName As String) As Models_ProductEntity
    If ctx.Products.Exists(componentId) Then
        Set GetComponent = ctx.Products(componentId)
    Else
        Set GetComponent = Nothing
    End If
End Function

Private Function GetElementTypeName(ByVal ElementType As ElementType) As String
    Select Case ElementType
        Case ElementType_DependentDemand: GetElementTypeName = "Dependent Demand"
        Case ElementType_PurchasingRequisition: GetElementTypeName = "Purchasing Requisition"
        Case ElementType_CapacityUsage: GetElementTypeName = "Capacity Usage"
        Case Else: GetElementTypeName = "Unknown Type"
    End Select
End Function

Public Sub IDemandFactory_GenerateNegativeStockDemand(ByRef Product As Models_ProductEntity, ByVal Quantity As Double, ByRef ctx As Models_MrpEngineContext)
    Const PROCEDURE_NAME As String = CLASS_NAME & ".IDemandFactory_GenerateNegativeStockDemand"
    
    If Product Is Nothing Then
        Logger.LogError "Product parameter is Nothing.", PROCEDURE_NAME
        err.Raise ERR_NULL_OR_EMPTY_RESULT, PROCEDURE_NAME, "Product cannot be Nothing."
    End If
    
    If Quantity <= 0 Then
        Logger.LogWarn "Negative stock demand quantity is <= 0 for " & Product.Id & " (Qty: " & Quantity & ")", PROCEDURE_NAME
        Exit Sub
    End If
    
    Logger.LogWarn "Generating negative stock demand: " & Quantity & " pcs for " & Product.Id, PROCEDURE_NAME
    
    Dim Demand As Models_DemandEntity
    Set Demand = New Models_DemandEntity
    Demand.Initialize Product.Id, _
                    Quantity, _
                    ctx.MrpExecutionTime, _
                    ElementType_NegativeStock
    
    Dim demandsCollection As Collection
    If Not ctx.Demands.Exists(Product.Id) Then
        Set demandsCollection = New Collection
        ctx.Demands.Add Product.Id, demandsCollection
    Else
        Set demandsCollection = ctx.Demands(Product.Id)
    End If
    demandsCollection.Add Demand
End Sub

Public Sub IDemandFactory_GenerateSafetyStockDemand(ByRef Product As Models_ProductEntity, ByRef ctx As Models_MrpEngineContext)
    Const PROCEDURE_NAME As String = CLASS_NAME & ".IDemandFactory_GenerateSafetyStockDemand"
    
    If Product Is Nothing Then
        Logger.LogError "Product parameter is Nothing.", PROCEDURE_NAME
        err.Raise ERR_NULL_OR_EMPTY_RESULT, PROCEDURE_NAME, "Product cannot be Nothing."
    End If
    
    If Product.SafetyStockQuantity <= 0 Then
        Logger.LogDebug "Safety stock quantity is <= 0 for " & Product.Id & " (Qty: " & Product.SafetyStockQuantity & ")", PROCEDURE_NAME
        Exit Sub
    End If
    
    Logger.LogInfo "Generating safety stock demand: " & Product.SafetyStockQuantity & " pcs for " & Product.Id, PROCEDURE_NAME
    
    Dim Demand As Models_DemandEntity
    Set Demand = New Models_DemandEntity
    Demand.Initialize Product.Id, _
                    Product.SafetyStockQuantity, _
                    ctx.MrpExecutionTime, _
                    ElementType_SafetyStock
    
    Dim demandsCollection As Collection
    If Not ctx.Demands.Exists(Product.Id) Then
        Set demandsCollection = New Collection
        ctx.Demands.Add Product.Id, demandsCollection
    Else
        Set demandsCollection = ctx.Demands(Product.Id)
    End If
    demandsCollection.Add Demand
End Sub

