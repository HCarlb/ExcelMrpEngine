VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Services_GuidGenerator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IIdGenerator

Public Function IIdGenerator_NewId() As String
    IIdGenerator_NewId = NewGUID(False, False)
End Function

Private Function NewGUID$(Optional lowercase As Boolean = False, Optional parens As Boolean = False)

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
