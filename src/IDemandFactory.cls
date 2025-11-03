Attribute VB_Name = "IDemandFactory"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Interface
Option Explicit

Public Sub GenerateDemand(ByRef Orders As Collection, ByRef ctx As Models_MrpEngineContext)
    ' Generated dependet demand and purchasing req and other demands
End Sub
Public Sub GenerateNegativeStockDemand(ByRef Product As Models_ProductEntity, ByVal Quantity As Double, ByRef ctx As Models_MrpEngineContext)
    ' Generated dependet demand and purchasing req and other demands
End Sub
Public Sub GenerateSafetyStockDemand(ByRef Product As Models_ProductEntity, ByRef ctx As Models_MrpEngineContext)
    ' Generated dependet demand and purchasing req and other demands
End Sub

