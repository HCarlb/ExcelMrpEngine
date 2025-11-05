Attribute VB_Name = "Models_WorkcenterRatioModel"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private m_Quantity As Double
Private m_Target As Double

Public Sub SetTarget(TargetRatio As Double)
    m_Target = TargetRatio
End Sub

Public Sub AppendQuantity(value As Double)
    m_Quantity = m_Quantity + value
End Sub

Public Function IsAboveTarget(totalQty As Double) As Boolean

    IsAboveTarget = False
    
    If (GetRatio(totalQty) > m_Target) Then _
        IsAboveTarget = True

End Function

Public Function GetRatio(totalQty As Double) As Double
   GetRatio = m_Quantity / totalQty
End Function

Public Function ToString() As String
    ToString = "Quantity: " & m_Quantity & ", Target: " & m_Target
End Function
