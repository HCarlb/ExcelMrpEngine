Attribute VB_Name = "IOrderFactory"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Interface
Option Explicit


Public Sub Create(Product As Models_ProductEntity, DueTime As Date, ByRef outOrders As Collection, ByRef outCumulativeDemandQty As Double)
End Sub
