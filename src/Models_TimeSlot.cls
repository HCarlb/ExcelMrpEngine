VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_TimeSlot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private pStart As Date
Private pEnd As Date

Public Property Get StartTime() As Date
    StartTime = pStart
End Property

Public Property Let StartTime(value As Date)
    pStart = value
End Property

Public Property Get EndTime() As Date
    EndTime = pEnd
End Property

Public Property Let EndTime(value As Date)
    If value <= pStart Then Err.Raise ERR_INVALID_INPUT, , "End time must be after start time."
    pEnd = value
End Property

Public Property Get Duration() As Double
    Duration = pEnd - pStart
End Property

Public Function Overlaps(other As Models_TimeSlot) As Boolean
    Overlaps = (pStart < other.EndTime) And (other.StartTime < pEnd)
End Function

Public Function Contains(timeValue As Date) As Boolean
    Contains = (timeValue >= pStart) And (timeValue <= pEnd)
End Function
