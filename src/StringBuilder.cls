VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StringBuilder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const CLASS_NAME As String = "StringBuilder"
Private Const INITIAL_CAPACITY As Long = 100
Private Const GROWTH_FACTOR As Double = 1.5

Private m_buffer() As String
Private m_count As Long
Private m_capacity As Long

Private Sub Class_Initialize()
    m_capacity = INITIAL_CAPACITY
    ReDim m_buffer(0 To m_capacity - 1)
    m_count = 0
End Sub

' Append text with line break (CRLF)
Public Sub AppendLine(ByVal txt As String)
    Append txt & vbCrLf
End Sub

' Append text with line break at the beginning
Public Sub AppendLineFirst(ByVal txt As String)
    InsertAt 0, txt & vbCrLf
End Sub

' Append text without line break
Public Sub Append(ByVal txt As String)
    If Len(txt) = 0 Then Exit Sub
    
    EnsureCapacity m_count + 1
    m_buffer(m_count) = txt
    m_count = m_count + 1
End Sub

' Insert text at specific position
Public Sub InsertAt(ByVal index As Long, ByVal txt As String)
    If index < 0 Or index > m_count Then
        Err.Raise 9, CLASS_NAME & ".InsertAt", "Index out of bounds: " & index
    End If
    
    If Len(txt) = 0 Then Exit Sub
    
    EnsureCapacity m_count + 1
    
    ' Shift elements right
    If index < m_count Then
        Dim i As Long
        For i = m_count To index + 1 Step -1
            m_buffer(i) = m_buffer(i - 1)
        Next i
    End If
    
    m_buffer(index) = txt
    m_count = m_count + 1
End Sub

' Append multiple lines from an array
Public Sub AppendLines(ByRef lines As Variant)
    If Not IsArray(lines) Then Exit Sub
    
    Dim i As Long
    For i = LBound(lines) To UBound(lines)
        AppendLine CStr(lines(i))
    Next i
End Sub

' Append formatted string (simple replacement of {0}, {1}, etc.)
Public Sub AppendFormat(ByVal format As String, ParamArray args() As Variant)
    Dim result As String
    result = format
    
    Dim i As Long
    For i = LBound(args) To UBound(args)
        result = Replace(result, "{" & i & "}", CStr(args(i)))
    Next i
    
    Append result
End Sub

' Clear all content
Public Sub Clear()
    m_count = 0
    m_capacity = INITIAL_CAPACITY
    ReDim m_buffer(0 To m_capacity - 1)
End Sub

' Get the current length (number of segments)
Public Property Get Length() As Long
    Length = m_count
End Property

' Get approximate character count
Public Property Get CharacterCount() As Long
    Dim total As Long
    Dim i As Long
    
    total = 0
    For i = 0 To m_count - 1
        total = total + Len(m_buffer(i))
    Next i
    
    CharacterCount = total
End Property

' Check if empty
Public Property Get IsEmpty() As Boolean
    IsEmpty = (m_count = 0)
End Property

' Convert to string
Public Function ToString() As String
    If m_count = 0 Then
        ToString = vbNullString
        Exit Function
    End If
    
    ' Pre-allocate approximate size for better performance
    Dim result As String
    Dim i As Long
    
    result = vbNullString
    For i = 0 To m_count - 1
        result = result & m_buffer(i)
    Next i
    
    ToString = result
End Function

' Get string with custom separator between segments
Public Function ToStringWithSeparator(ByVal separator As String) As String
    If m_count = 0 Then
        ToStringWithSeparator = vbNullString
        Exit Function
    End If
    
    Dim result As String
    Dim i As Long
    
    result = m_buffer(0)
    For i = 1 To m_count - 1
        result = result & separator & m_buffer(i)
    Next i
    
    ToStringWithSeparator = result
End Function

' Ensure buffer has enough capacity
Private Sub EnsureCapacity(ByVal requiredCapacity As Long)
    If requiredCapacity <= m_capacity Then Exit Sub
    
    ' Grow capacity
    Do While m_capacity < requiredCapacity
        m_capacity = CLng(m_capacity * GROWTH_FACTOR)
    Loop
    
    ReDim Preserve m_buffer(0 To m_capacity - 1)
End Sub

