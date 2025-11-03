Attribute VB_Name = "Services_WorkcenterRatioManager"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private m_ShareDict As Object
Private m_sum As Double

Private Sub Class_Initialize()

    Logger.LogDebug "Initializing Services_Services_WorkcenterRatioManager", "Services_Services_WorkcenterRatioManager.Class_Initialize"
    m_sum = 0
    Set m_ShareDict = CreateObject("Scripting.Dictionary")
    
End Sub

Public Sub AddCreatedQuantity(WorkcenterId As String, Quantity As Double)

    If (Not m_ShareDict.Exists(WorkcenterId)) Then
         m_ShareDict.Add WorkcenterId, New Models_WorkcenterRatioModel
    End If
    
    m_sum = m_sum + Quantity  ' Accumulate the sum of all orders
    m_ShareDict(WorkcenterId).AppendQuantity Quantity
    
End Sub

Public Sub SetTarget(WorkcenterId As String, ratio As Double)

    If (Not m_ShareDict.Exists(WorkcenterId)) Then _
        m_ShareDict.Add WorkcenterId, New Models_WorkcenterRatioModel

    m_ShareDict(WorkcenterId).SetTarget ratio

End Sub

Public Function GetFirstWcNotMetTarget() As String
    
    If m_ShareDict.Count = 0 Then Exit Function

    Dim wc As Variant
    For Each wc In m_ShareDict.Keys
        If (m_ShareDict(wc).IsAboveTarget(m_sum) = False) Then
            GetFirstWcNotMetTarget = CStr(wc)
            Exit Function
        End If
    Next wc

End Function

Public Function ToString() As String
    
    Dim sb As String
    Dim key As Variant
    
    sb = "TotalSum: " & m_sum & Chr(13)
    
    For Each key In m_ShareDict.Keys
        sb = sb & key & ", " & m_ShareDict(key).ToString() & ", Ratio:" & m_ShareDict(key).GetRatio(m_sum) & Chr(13)
    Next key

    ToString = sb

End Function
