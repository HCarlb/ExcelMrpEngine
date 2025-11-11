Attribute VB_Name = "EnumParsers"
Option Explicit

Public Function ElementTypeToString(eType As ElementType) As String

    Select Case eType
        
        Case ElementType_IndependentDemand
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_INDEPENDENT_DEMAND
            
        Case ElementType_DependentDemand
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_DEPENDENT_DEMAND
            
        Case ElementType_PurchasingRequisition
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_PURCHASING_REQUISITION
            
        Case ElementType_CapacityUsage
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_CAPACITY_USAGE
            
        Case ElementType_PlannedOrder
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_PLANNED_ORDER
            
        Case ElementType_ProductionOrder
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_PRODUCTION_ORDER
            
        Case ElementType_PurchaseOrder
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_PURCHASE_ORDER
            
        Case ElementType_InitialInventory
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_INITIAL_INVENTORY
            
        Case ElementType_NegativeStock
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_NEGATIVE_STOCK
            
        Case ElementType_SafetyStock
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_SAFETY_STOCK
            
        Case Else
            ElementTypeToString = ENUM_TXT_ELEMENTTYPE_NONE
            
    End Select
    
End Function

Public Function TryParseElementType(ByVal txt As String, ByRef outElementType As ElementType) As Boolean
    
    txt = Trim(txt)
    If LenB(txt) = 0 Then
        TryParseElementType = False
        Exit Function
    End If

    TryParseElementType = True
    
    Select Case UCase(txt)
        
        Case UCase(ENUM_TXT_ELEMENTTYPE_NONE)
            outElementType = ElementType_None
        
        Case UCase(ENUM_TXT_ELEMENTTYPE_INDEPENDENT_DEMAND)
            outElementType = ElementType_IndependentDemand
    
        Case UCase(ENUM_TXT_ELEMENTTYPE_DEPENDENT_DEMAND)
            outElementType = ElementType_DependentDemand
    
        Case UCase(ENUM_TXT_ELEMENTTYPE_PURCHASING_REQUISITION)
            outElementType = ElementType_PurchasingRequisition
    
        Case UCase(ENUM_TXT_ELEMENTTYPE_CAPACITY_USAGE)
            outElementType = ElementType_CapacityUsage
               
        Case UCase(ENUM_TXT_ELEMENTTYPE_PLANNED_ORDER)
            outElementType = ElementType_PlannedOrder
    
        Case UCase(ENUM_TXT_ELEMENTTYPE_PRODUCTION_ORDER)
            outElementType = ElementType_ProductionOrder
    
        Case UCase(ENUM_TXT_ELEMENTTYPE_PURCHASE_ORDER)
            outElementType = ElementType_PurchaseOrder
    
        Case UCase(ENUM_TXT_ELEMENTTYPE_INITIAL_INVENTORY)
            outElementType = ElementType_InitialInventory
            
        Case UCase(ENUM_TXT_ELEMENTTYPE_INITIAL_INVENTORY)
            outElementType = ElementType_NegativeStock
            
        Case UCase(ENUM_TXT_ELEMENTTYPE_NEGATIVE_STOCK)
            outElementType = ElementType_SafetyStock
            
        Case Else
            TryParseElementType = False
    
    End Select
    
End Function

Public Function OrderStatusToString(oStatus As OrderStatus) As String

    Select Case oStatus
        Case OrderStatus_Completed
            OrderStatusToString = ENUM_TXT_ORDERSTATUS_COMPLETED
            
        Case OrderStatus_Ongoing
            OrderStatusToString = ENUM_TXT_ORDERSTATUS_ONGOING
            
        Case OrderStatus_Released
            OrderStatusToString = ENUM_TXT_ORDERSTATUS_RELEASED
        
        Case OrderStatus_Firmed
            OrderStatusToString = ENUM_TXT_ORDERSTATUS_FIRMED
        
        Case OrderStatus_Planned
            OrderStatusToString = ENUM_TXT_ORDERSTATUS_PLANNED
            
        Case Else
            OrderStatusToString = ENUM_TXT_ORDERSTATUS_NONE
            
    End Select
    
End Function

Public Function TryParseOrderStatus(ByVal txt As String, ByRef outOrderStatus As OrderStatus) As Boolean

    txt = Trim(txt)
    If LenB(txt) = 0 Then
        TryParseOrderStatus = False
        Exit Function
    End If

    TryParseOrderStatus = True
    
    Select Case UCase(txt)
        
        Case UCase(ENUM_TXT_ORDERSTATUS_COMPLETED)
            outOrderStatus = OrderStatus_Completed
        
        Case UCase(ENUM_TXT_ORDERSTATUS_ONGOING)
            outOrderStatus = OrderStatus_Ongoing
    
        Case UCase(ENUM_TXT_ORDERSTATUS_RELEASED)
            outOrderStatus = OrderStatus_Released
    
        Case UCase(ENUM_TXT_ORDERSTATUS_FIRMED)
            outOrderStatus = OrderStatus_Firmed
        
        Case UCase(ENUM_TXT_ORDERSTATUS_PLANNED)
            outOrderStatus = OrderStatus_Planned
        
        Case UCase(ENUM_TXT_ORDERSTATUS_NONE)
            outOrderStatus = OrderStatus_None
        
        Case Else
            TryParseOrderStatus = False
    
    End Select
    
End Function

Public Function BomTypeToString(bType As BomType) As String

    Select Case bType
        Case BomType_ManufacturingBillOfMaterials
            BomTypeToString = ENUM_TXT_BOMTYPE_MBOM
            
        Case BomType_ManufacturingBillOfProcess
            BomTypeToString = ENUM_TXT_BOMTYPE_MBOP
            
        Case Else
            BomTypeToString = ENUM_TXT_BOMTYPE_NONE
            
    End Select
    
End Function

Public Function TryParseBomType(ByVal txt As String, ByRef outBomType As BomType) As Boolean

    txt = Trim(txt)
    If LenB(txt) = 0 Then
        TryParseBomType = False
        Exit Function
    End If

    TryParseBomType = True
    
    Select Case UCase(txt)
        
        Case UCase(ENUM_TXT_BOMTYPE_NONE)
            outBomType = BomType_None
        
        Case UCase(ENUM_TXT_BOMTYPE_MBOM)
            outBomType = BomType_ManufacturingBillOfMaterials
        
        Case UCase(ENUM_TXT_BOMTYPE_MBOP)
            outBomType = BomType_ManufacturingBillOfProcess
            
        Case Else
            TryParseBomType = False
    
    End Select
    
End Function

Public Function ProductTypeToString(pType As ProductType) As String

    Select Case pType
        Case ProductType_Make
            ProductTypeToString = ENUM_TXT_PRODUCTTYPE_MAKE
            
        Case ProductType_Buy
            ProductTypeToString = ENUM_TXT_PRODUCTTYPE_BUY
            
        Case Else
            ProductTypeToString = ENUM_TXT_PRODUCTTYPE_NONE
            
    End Select
    
End Function

Public Function TryParseProductType(ByVal txt As String, ByRef outProductType As ProductType) As Boolean

    txt = Trim(txt)
    If LenB(txt) = 0 Then
        TryParseProductType = False
        Exit Function
    End If

    TryParseProductType = True
    
    Select Case UCase(txt)
        
        Case UCase(ENUM_TXT_PRODUCTTYPE_NONE)
            outProductType = ProductType_None
        
        Case UCase(ENUM_TXT_PRODUCTTYPE_MAKE)
            outProductType = ProductType_Make
        
        Case UCase(ENUM_TXT_PRODUCTTYPE_BUY)
            outProductType = ProductType_Buy
            
        Case Else
            TryParseProductType = False
    
    End Select
    
End Function

Public Function LotSizingMethodToString(lType As LotSizingMethod) As String

    Select Case lType
        
        Case LotSizingMethod_L4L
            LotSizingMethodToString = ENUM_TXT_LOTSIZINGMETHOD_L4L
            
        Case LotSizingMethod_L4LR
            LotSizingMethodToString = ENUM_TXT_LOTSIZINGMETHOD_L4LR
            
        Case LotSizingMethod_FOQ
            LotSizingMethodToString = ENUM_TXT_LOTSIZINGMETHOD_FOQ
            
        Case Else
            LotSizingMethodToString = ENUM_TXT_LOTSIZINGMETHOD_NONE
            
    End Select
    
End Function



Public Function TryParseLotSizingMethod(ByVal txt As String, ByRef outLotSizingMethod As LotSizingMethod) As Boolean

    txt = Trim(txt)
    If LenB(txt) = 0 Then
        TryParseLotSizingMethod = False
        Exit Function
    End If

    TryParseLotSizingMethod = True
    
    Select Case UCase(txt)
        
        Case UCase(ENUM_TXT_LOTSIZINGMETHOD_NONE)
            outLotSizingMethod = LotSizingMethod_None
        
        Case UCase(ENUM_TXT_LOTSIZINGMETHOD_L4L)
            outLotSizingMethod = LotSizingMethod_L4L
        
        Case UCase(ENUM_TXT_LOTSIZINGMETHOD_L4LR)
            outLotSizingMethod = LotSizingMethod_L4LR
            
        Case UCase(ENUM_TXT_LOTSIZINGMETHOD_FOQ)
            outLotSizingMethod = LotSizingMethod_FOQ
            
        Case Else
            TryParseLotSizingMethod = False
    
    End Select
    
End Function

Public Function DemandTimingStrategyToString(dType As DemandTimingStrategy) As String

    Select Case dType
        
        Case DemandTimingStrategy_FirstPiece
            DemandTimingStrategyToString = ENUM_TXT_DEMANDTIMINGSTRATEGY_FIRSTPIECE
            
        Case DemandTimingStrategy_LastPiece
            DemandTimingStrategyToString = ENUM_TXT_DEMANDTIMINGSTRATEGY_LASTPIECE
            
        Case Else
            DemandTimingStrategyToString = ENUM_TXT_DEMANDTIMINGSTRATEGY_NONE
            
    End Select
    
End Function

Public Function TryParseDemandTimingStrategy(ByVal txt As String, ByRef outDemandTimingStrategy As DemandTimingStrategy) As Boolean

    txt = Trim(txt)
    If LenB(txt) = 0 Then
        TryParseDemandTimingStrategy = False
        Exit Function
    End If

    TryParseDemandTimingStrategy = True
    
    Select Case UCase(txt)
        
        Case UCase(ENUM_TXT_DEMANDTIMINGSTRATEGY_NONE)
            outDemandTimingStrategy = DemandTimingStrategy_None
        
        Case UCase(ENUM_TXT_DEMANDTIMINGSTRATEGY_FIRSTPIECE)
            outDemandTimingStrategy = DemandTimingStrategy_FirstPiece
        
        Case UCase(ENUM_TXT_DEMANDTIMINGSTRATEGY_LASTPIECE)
            outDemandTimingStrategy = DemandTimingStrategy_LastPiece
            
        Case Else
            TryParseDemandTimingStrategy = False
    
    End Select
    
End Function

