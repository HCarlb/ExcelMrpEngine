VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Services_TimeManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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


