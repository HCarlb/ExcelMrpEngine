VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IDemandFactory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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

