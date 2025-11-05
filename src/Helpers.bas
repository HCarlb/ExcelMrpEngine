Attribute VB_Name = "Helpers"
Option Explicit

Public Function CalculateScrapRatio(ScrapRate As Double) As Double
    CalculateScrapRatio = 1 - ScrapRate
End Function

Public Function NewGUID$(Optional lowercase As Boolean, Optional parens As Boolean)
    Dim k&, h$
    NewGUID$ = Space(36)
    For k = 1 To Len(NewGUID$)
        Randomize
        Select Case k
            Case 9, 14, 19, 24: h = "-"
            Case 15:            h = "4"
            Case 20:            h = Hex(Rnd * 3 + 8)
            Case Else:          h = Hex(Rnd * 15)
        End Select
        Mid$(NewGUID$, k, 1) = h
    Next
    If lowercase Then NewGUID$ = LCase$(NewGUID$)
    If parens Then NewGUID$ = "{" & NewGUID$ & "}"
End Function

Public Function GetKeysSortedByValues(dict As Object) As Object
    Dim arr() As Variant
    Dim i As Long, j As Long
    Dim tempKey As Variant, tempValue As Variant
    
    ' Copy dictionary to 2D array
    ReDim arr(1 To dict.Count, 1 To 2)
    i = 0
    Dim key As Variant
    For Each key In dict.Keys
        i = i + 1
        arr(i, 1) = key
        arr(i, 2) = dict(key)
    Next key
    
    ' Bubble sort by value (ascending)
    For i = 1 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(i, 2) > arr(j, 2) Then
                ' swap both key and value
                tempKey = arr(i, 1)
                tempValue = arr(i, 2)
                arr(i, 1) = arr(j, 1)
                arr(i, 2) = arr(j, 2)
                arr(j, 1) = tempKey
                arr(j, 2) = tempValue
            End If
        Next j
    Next i
    
    ' Extract sorted keys
    Dim sortedKeys() As Variant
    ReDim sortedKeys(1 To dict.Count)
    For i = 1 To dict.Count
        sortedKeys(i) = arr(i, 1)
    Next i
    
    ' Rebuid the dictionary
    Dim newdict As Object
    Set newdict = CreateObject("Scripting.Dictionary")
    For Each key In sortedKeys
        newdict.Add key, dict(key)
    Next key
    
    Set GetKeysSortedByValues = newdict
    
End Function

Public Sub SortCollectionByDueTime(ByRef coll As Collection)
    Dim arr() As Object
    Dim i As Long
    
    ' Check if collection is empty
    If coll.Count = 0 Then Exit Sub
    
    ' Convert collection to array
    ReDim arr(1 To coll.Count)
    For i = 1 To coll.Count
        Set arr(i) = coll(i)
    Next i
    
    ' Sort the array using QuickSort (automatically calculate bounds)
    QuickSortArrayByDueTime arr, LBound(arr), UBound(arr)
    
    ' Clear and rebuild collection
    Set coll = New Collection
    For i = LBound(arr) To UBound(arr)
        coll.Add arr(i)
    Next i
End Sub

Private Sub QuickSortArrayByDueTime(ByRef arr() As Object, ByVal left As Long, ByVal right As Long)
    Dim i As Long, j As Long
    Dim pivot As Date
    Dim temp As Object
    
    If left < right Then
        i = left
        j = right
        pivot = arr((left + right) \ 2).DueTime
        
        Do While i <= j
            Do While arr(i).DueTime < pivot
                i = i + 1
            Loop
            
            Do While arr(j).DueTime > pivot
                j = j - 1
            Loop
            
            If i <= j Then
                ' Swap
                Set temp = arr(i)
                Set arr(i) = arr(j)
                Set arr(j) = temp
                i = i + 1
                j = j - 1
            End If
        Loop
        
        If left < j Then QuickSortArrayByDueTime arr, left, j
        If i < right Then QuickSortArrayByDueTime arr, i, right
    End If
End Sub

Public Sub SortCollectionByMrpEventTime(ByRef coll As Collection)
    Dim arr() As Object
    Dim i As Long
    
    ' Check if collection is empty
    If coll.Count = 0 Then Exit Sub
    
    ' Convert collection to array
    ReDim arr(1 To coll.Count)
    For i = 1 To coll.Count
        Set arr(i) = coll(i)
    Next i
    
    ' Sort the array using QuickSort (automatically calculate bounds)
    QuickSortArrayByMrpEventTime arr, LBound(arr), UBound(arr)
    
    ' Clear and rebuild collection
    Set coll = New Collection
    For i = LBound(arr) To UBound(arr)
        coll.Add arr(i)
    Next i
End Sub

Private Sub QuickSortArrayByMrpEventTime(ByRef arr() As Object, ByVal left As Long, ByVal right As Long)
    Dim i As Long, j As Long
    Dim pivot As Date
    Dim pivotType As ElementType
    Dim temp As Object
    
    On Error GoTo ErrorHandler
    
    If left < right Then
        i = left
        j = right
        
        ' Null check
        If arr((left + right) \ 2) Is Nothing Then Exit Sub
        pivot = arr((left + right) \ 2).EventTime
        pivotType = arr((left + right) \ 2).ElementType
        
        Do While i <= j
            ' Compare EventTime first, then ElementType by custom order if equal
            Do While i <= right And (arr(i).EventTime < pivot Or _
                                      (arr(i).EventTime = pivot And arr(i).ElementType < pivotType))
                i = i + 1
            Loop
            
            Do While j >= left And (arr(j).EventTime > pivot Or _
                                     (arr(j).EventTime = pivot And arr(j).ElementType > pivotType))
                j = j - 1
            Loop
            
            If i <= j Then
                ' Swap
                Set temp = arr(i)
                Set arr(i) = arr(j)
                Set arr(j) = temp
                i = i + 1
                j = j - 1
            End If
        Loop
        
        If left < j Then QuickSortArrayByMrpEventTime arr, left, j
        If i < right Then QuickSortArrayByMrpEventTime arr, i, right
    End If
    
    Exit Sub
    
ErrorHandler:
    Debug.Print "QuickSort Error: " & err.Description
    err.Raise err.Number, "QuickSortArrayByMrpEventTime", err.Description
End Sub

Public Function CalculateOffsetTime(OffsetSeconds As Long, DateTime As Date) As Date
    
    If (OffsetSeconds = 0) Then
        CalculateOffsetTime = DateTime
        Exit Function
    End If
    
    CalculateOffsetTime = DateTime - (OffsetSeconds / 86400)
    
End Function

