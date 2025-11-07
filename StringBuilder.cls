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

Private m_strings As New Collection

Public Sub AppendLine(txt As String)
    m_strings.Add txt & Chr(13)
End Sub

Public Sub AppendLineFirst(txt As String)
    If (m_strings.Count = 0) Then
        m_strings.Add item:=txt & Chr(13)
    Else
        m_strings.Add item:=txt & Chr(13), Before:=1
    End If
End Sub

Public Sub Append(txt As String)
    m_strings.Add txt
End Sub

Public Sub Clear()
    Set m_strings = New Collection
End Sub

Public Function ToString() As String
    
    Dim txt As Variant
    Dim result As String
    
    For Each txt In m_strings
        result = result & CStr(txt)
    Next txt
    
    ToString = result
    
End Function

