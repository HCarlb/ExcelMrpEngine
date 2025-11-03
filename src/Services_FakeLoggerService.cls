Attribute VB_Name = "Services_FakeLoggerService"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
Implements ILogger

Private Const sep As String = ","

Private m_messages As Collection

Private Sub Class_Initialize()

    Set m_messages = New Collection
    
End Sub

Public Sub ILogger_LogDebug(message As String, Optional sender As String = "")
End Sub

Public Sub ILogger_LogInfo(message As String, Optional sender As String = "")
End Sub

Public Sub ILogger_LogWarn(message As String, Optional sender As String = "")
End Sub

Public Sub ILogger_LogError(message As String, Optional sender As String = "")
End Sub

Private Sub Log(message As String, errorKind As String, Optional sender As String = "")
    m_messages.Add errorKind & sep & sender & sep & message
End Sub
Public Function ILogger_GetMessages() As String
   
    Dim msg As Variant
    Dim sb As New StringBuilder
    
    For Each msg In m_messages
        sb.AppendLine (CStr(msg))
    Next msg
    
    ILogger_GetMessages = sb.ToString()

End Function

Public Sub ILogger_LogFail(message As String, Optional sender As String = "")
    Log message, FAIL_TEXT, sender
End Sub
Public Sub ILogger_LogPass(message As String, Optional sender As String = "")
    Log message, PASS_TEXT, sender
End Sub

