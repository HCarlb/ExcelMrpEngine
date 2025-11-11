Attribute VB_Name = "Helpers"
Option Explicit

' Constants for better performance and maintainability
Private Const SECONDS_PER_DAY As Long = 86400

Public Function CalculateScrapRatio(ScrapRate As Double) As Double
    CalculateScrapRatio = 1# - ScrapRate
End Function

Public Function RoundUp(value As Double, Optional decimals As Integer = 6) As Double
    RoundUp = Application.WorksheetFunction.RoundUp(value, decimals)
End Function

Public Function NewGUID$(Optional lowercase As Boolean = False, Optional parens As Boolean = False)
    Dim k As Long
    Dim h As String
    Dim result As String
    
    result = Space$(36)
    
    For k = 1 To 36
        Select Case k
            Case 9, 14, 19, 24
                h = "-"
            Case 15
                h = "4"
            Case 20
                h = Hex$(Int(Rnd() * 4) + 8)
            Case Else
                h = Hex$(Int(Rnd() * 16))
        End Select
        Mid$(result, k, 1) = h
    Next k
    
    If lowercase Then result = LCase$(result)
    If parens Then result = "{" & result & "}"
    
    NewGUID$ = result
End Function

Public Function GetKeysSortedByValues(dict As Object) As Object
    Dim arr() As Variant
    Dim i As Long, j As Long
    Dim dictCount As Long
    Dim tempKey As Variant, tempValue As Variant
    Dim key As Variant
    
    dictCount = dict.Count
    If dictCount = 0 Then
        Set GetKeysSortedByValues = CreateObject("Scripting.Dictionary")
        Exit Function
    End If
    
    ' Copy dictionary to 2D array
    ReDim arr(1 To dictCount, 1 To 2)
    i = 0
    For Each key In dict.Keys
        i = i + 1
        arr(i, 1) = key
        arr(i, 2) = dict(key)
    Next key
    
    ' Bubble sort by value (ascending) - for small datasets
    ' Consider QuickSort for larger datasets
    For i = 1 To dictCount - 1
        For j = i + 1 To dictCount
            If arr(i, 2) > arr(j, 2) Then
                ' Swap both key and value
                tempKey = arr(i, 1)
                tempValue = arr(i, 2)
                arr(i, 1) = arr(j, 1)
                arr(i, 2) = arr(j, 2)
                arr(j, 1) = tempKey
                arr(j, 2) = tempValue
            End If
        Next j
    Next i
    
    ' Rebuild the dictionary with sorted keys
    Dim newDict As Object
    Set newDict = CreateObject("Scripting.Dictionary")
    For i = 1 To dictCount
        newDict.Add arr(i, 1), arr(i, 2)
    Next i
    
    Set GetKeysSortedByValues = newDict
End Function

Public Sub SortCollectionByDueTime(ByRef coll As Collection)
    Dim arr() As Object
    Dim i As Long
    Dim collCount As Long
    
    collCount = coll.Count
    If collCount <= 1 Then Exit Sub
    
    ' Convert collection to array
    ReDim arr(1 To collCount)
    For i = 1 To collCount
        Set arr(i) = coll(i)
    Next i
    
    ' Sort the array using QuickSort
    QuickSortArrayByDueTime arr, 1, collCount
    
    ' Clear and rebuild collection
    Set coll = New Collection
    For i = 1 To collCount
        coll.Add arr(i)
    Next i
End Sub

Private Sub QuickSortArrayByDueTime(ByRef arr() As Object, ByVal left As Long, ByVal right As Long)
    Dim i As Long, j As Long
    Dim pivot As Date
    Dim temp As Object
    Dim mid As Long
    
    If left >= right Then Exit Sub
    
    i = left
    j = right
    mid = (left + right) \ 2
    pivot = arr(mid).DueTime
    
    Do While i <= j
        Do While arr(i).DueTime < pivot
            i = i + 1
        Loop
        
        Do While arr(j).DueTime > pivot
            j = j - 1
        Loop
        
        If i <= j Then
            If i <> j Then
                ' Swap only if indices differ
                Set temp = arr(i)
                Set arr(i) = arr(j)
                Set arr(j) = temp
            End If
            i = i + 1
            j = j - 1
        End If
    Loop
    
    ' Recursive calls
    If left < j Then QuickSortArrayByDueTime arr, left, j
    If i < right Then QuickSortArrayByDueTime arr, i, right
End Sub

Public Sub SortCollectionByMrpEventTime(ByRef coll As Collection)
    Dim arr() As Object
    Dim i As Long
    Dim collCount As Long
    
    collCount = coll.Count
    If collCount <= 1 Then Exit Sub
    
    ' Convert collection to array
    ReDim arr(1 To collCount)
    For i = 1 To collCount
        Set arr(i) = coll(i)
    Next i
    
    ' Sort the array using QuickSort
    QuickSortArrayByMrpEventTime arr, 1, collCount
    
    ' Clear and rebuild collection
    Set coll = New Collection
    For i = 1 To collCount
        coll.Add arr(i)
    Next i
End Sub

Private Sub QuickSortArrayByMrpEventTime(ByRef arr() As Object, ByVal left As Long, ByVal right As Long)
    Dim i As Long, j As Long
    Dim pivot As Date, pivotType As ElementType
    Dim temp As Object
    Dim mid As Long
    Dim compareResult As Boolean
    
    If left >= right Then Exit Sub
    
    On Error GoTo ErrorHandler
    
    i = left
    j = right
    mid = (left + right) \ 2
    
    ' Null check for pivot element
    If arr(mid) Is Nothing Then
        Logger.LogWarn "QuickSortArrayByMrpEventTime: Null element at index " & mid
        Exit Sub
    End If
    
    pivot = arr(mid).EventTime
    pivotType = arr(mid).ElementType
    
    Do While i <= j
        ' Find element on left that should be on right
        Do While i <= right
            compareResult = (arr(i).EventTime < pivot) Or _
                           (arr(i).EventTime = pivot And arr(i).ElementType < pivotType)
            If Not compareResult Then Exit Do
            i = i + 1
        Loop
        
        ' Find element on right that should be on left
        Do While j >= left
            compareResult = (arr(j).EventTime > pivot) Or _
                           (arr(j).EventTime = pivot And arr(j).ElementType > pivotType)
            If Not compareResult Then Exit Do
            j = j - 1
        Loop
        
        If i <= j Then
            If i <> j Then
                ' Swap only if indices differ
                Set temp = arr(i)
                Set arr(i) = arr(j)
                Set arr(j) = temp
            End If
            i = i + 1
            j = j - 1
        End If
    Loop
    
    ' Recursive calls
    If left < j Then QuickSortArrayByMrpEventTime arr, left, j
    If i < right Then QuickSortArrayByMrpEventTime arr, i, right
    
    Exit Sub
    
ErrorHandler:
    Logger.LogError "QuickSortArrayByMrpEventTime failed: " & err.Description
    err.Raise err.Number, "QuickSortArrayByMrpEventTime", err.Description
End Sub

Public Function CalculateOffsetTime(OffsetSeconds As Long, DateTime As Date) As Date
    If OffsetSeconds = 0 Then
        CalculateOffsetTime = DateTime
    Else
        CalculateOffsetTime = DateTime - (OffsetSeconds / SECONDS_PER_DAY)
    End If
End Function