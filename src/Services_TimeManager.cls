Attribute VB_Name = "Services_TimeManager"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Public Function GetCurrentTime() As Date
    GetCurrentTime = Now()
End Function

Public Function AddSeconds(Seconds As Long, DateTime As Date) As Date

    If Seconds = 0 Then
        AddSeconds = DateTime
        Exit Function
    End If

    Dim m_dayFractions As Double
    m_dayFractions = Seconds / 86400
    
    AddSeconds = DateTime + m_dayFractions
    
End Function


