VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_ProductionCalendar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private pTimeSlots As Collection

Private Sub Class_Initialize()
    Set pTimeSlots = New Collection
End Sub

Public Property Get TimeSlots() As Collection
    Set TimeSlots = pTimeSlots
End Property

Public Sub AddTimeSlot(startTime As Date, endTime As Date)
    Dim newSlot As Models_TimeSlot, slot As Models_TimeSlot, i As Long, inserted As Boolean
    Set newSlot = New Models_TimeSlot
    newSlot.StartTime = startTime
    newSlot.EndTime = endTime
    
    For Each slot In pTimeSlots
        If slot.Overlaps(newSlot) Then Err.Raise vbObjectError + 2, , "Time slot overlaps with an existing one."
    Next slot
    
    ' Insert sorted by StartTime
    inserted = False
    For i = 1 To pTimeSlots.Count
        If newSlot.StartTime < pTimeSlots(i).StartTime Then
            pTimeSlots.Add newSlot, , i
            inserted = True
            Exit For
        End If
    Next i
    If Not inserted Then pTimeSlots.Add newSlot
End Sub

Public Function GetValidSlotTime(pointInTime As Date) As Date
    Dim slot As Models_TimeSlot, lastSlotBefore As Models_TimeSlot
    For Each slot In pTimeSlots
        If slot.Contains(pointInTime) Then
            GetValidSlotTime = pointInTime
            Exit Function
        End If
        If slot.StartTime > pointInTime Then Exit For
        If slot.EndTime <= pointInTime Then Set lastSlotBefore = slot
    Next slot
    
    If Not lastSlotBefore Is Nothing Then
        GetValidSlotTime = lastSlotBefore.EndTime
    Else
        Err.Raise vbObjectError + 3, , "No valid start time found within slots."
    End If
End Function

Public Function GetOffsettedTime(fromPointInTime As Date, duration As Double) As Date
    If pTimeSlots.Count = 0 Then Err.Raise vbObjectError + 4, , "No time slots defined."
    If duration = 0 Then
        GetOffsettedTime = GetValidSlotTime(fromPointInTime)
    ElseIf duration > 0 Then
        GetOffsettedTime = GetOffsettedTimeForward(fromPointInTime, duration)
    Else
        GetOffsettedTime = GetOffsettedTimeBackward(fromPointInTime, -duration)
    End If
End Function

Private Function GetOffsettedTimeForward(fromPointInTime As Date, duration As Double) As Date
    Dim currentTime As Date, remaining As Double, slot As Models_TimeSlot
    currentTime = GetValidSlotTime(fromPointInTime)
    remaining = duration
    
    For Each slot In pTimeSlots
        If slot.EndTime <= currentTime Then GoTo NextSlot
        If currentTime < slot.StartTime Then currentTime = slot.StartTime
        
        Dim available As Double
        available = slot.EndTime - currentTime
        If available >= remaining Then
            GetOffsettedTimeForward = currentTime + remaining
            Exit Function
        End If
        
        remaining = remaining - available
        currentTime = slot.EndTime
NextSlot:
    Next slot
    
    Err.Raise vbObjectError + 5, , "No valid end time found within slots."
End Function

Private Function GetOffsettedTimeBackward(fromPointInTime As Date, duration As Double) As Date
    Dim currentTime As Date, remaining As Double, i As Long, slot As Models_TimeSlot
    currentTime = GetValidSlotTime(fromPointInTime)
    remaining = duration
    
    For i = pTimeSlots.Count To 1 Step -1
        Set slot = pTimeSlots(i)
        If slot.StartTime >= currentTime Then GoTo PrevSlot
        If currentTime > slot.EndTime Then currentTime = slot.EndTime
        
        Dim available As Double
        available = currentTime - slot.StartTime
        If available >= remaining Then
            GetOffsettedTimeBackward = currentTime - remaining
            Exit Function
        End If
        
        remaining = remaining - available
        currentTime = slot.StartTime
PrevSlot:
    Next i
    
    Err.Raise vbObjectError + 6, , "No valid start time found within slots."
End Function
