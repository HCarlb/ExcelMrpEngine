VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Enums"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Enum ElementType     ' This enum is also used for sorting in projected stock, so consider that when assigning the enum values
    
    ElementType_None = 100
    ElementType_InitialInventory = 110
    ElementType_ProductionOrder = 120
    ElementType_PlannedOrder = 130
    ElementType_PurchaseOrder = 140
    ElementType_NegativeStock = 200
    ElementType_SafetyStock = 210
    ElementType_IndependentDemand = 220
    ElementType_DependentDemand = 230
    ElementType_PurchasingRequisition = 240
    ElementType_CapacityUsage = 250

End Enum

Public Enum BomType
    
    BomType_None = 400
    BomType_ManufacturingBillOfMaterials = 420
    BomType_ManufacturingBillOfProcess = 430
    
End Enum

Public Enum OrderStatus

    OrderStatus_None = 500
    OrderStatus_Completed = 510
    OrderStatus_Ongoing = 520
    OrderStatus_Released = 530
    OrderStatus_Firmed = 540
    OrderStatus_Planned = 550
    
End Enum

Public Enum ProductType
    
    ProductType_None = 600
    ProductType_Make = 610
    ProductType_Buy = 620

End Enum

Public Enum LotSizingMethod

    LotSizingMethod_None = 700
    LotSizingMethod_FOQ = 710
    LotSizingMethod_L4L = 720
    LotSizingMethod_L4LR = 730
    
End Enum

Public Enum DemandTimingStrategy
    
    DemandTimingStrategy_None = 800
    DemandTimingStrategy_FirstPiece = 810
    DemandTimingStrategy_LastPiece = 820
    
End Enum

