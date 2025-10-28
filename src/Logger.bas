Attribute VB_Name = "Logger"
Option Explicit

Private Const sep As String = " | "

Public Enum LogLevel
    DebugLevel = 0
    InfoLevel = 1
    WarnLevel = 2
    ErrorLevel = 3
End Enum

Public Sub LogDebug(message As String, Optional sender As String = "")
    If LOGGER_LOGLEVEL = LogLevel.DebugLevel Then _
        Log message, LogLevel.DebugLevel, sender
End Sub
Public Sub LogInfo(message As String, Optional sender As String = "")
    If LOGGER_LOGLEVEL <= LogLevel.InfoLevel Then _
        Log message, LogLevel.InfoLevel, sender
End Sub
Public Sub LogWarn(message As String, Optional sender As String = "")
    If LOGGER_LOGLEVEL <= LogLevel.WarnLevel Then _
        Log message, LogLevel.WarnLevel, sender
End Sub
Public Sub LogError(message As String, Optional sender As String = "")
    If LOGGER_LOGLEVEL <= LogLevel.ErrorLevel Then _
        Log message, LogLevel.ErrorLevel, sender
End Sub
Private Sub Log(message As String, level As LogLevel, Optional sender As String = "")
    If LOGGER_LOGLEVEL < 0 Then Exit Sub
    Debug.Print Format(Now(), LOGGER_TIME_FORMAT) & sep & _
        LogLevelToString(level) & sep & _
        sender & sep & _
        message
End Sub

'Private Function AddBrackets(txt As String) As String
'    AddBrackets = "[" & txt & "]"
'End Function

Private Function LogLevelToString(level As LogLevel) As String
    Select Case level
        Case LogLevel.DebugLevel
            LogLevelToString = "DEBUG"
        Case LogLevel.InfoLevel
            LogLevelToString = "INFO"
        Case LogLevel.WarnLevel
            LogLevelToString = "WARN"
        Case LogLevel.ErrorLevel
            LogLevelToString = "ERROR"
        Case Else
            LogLevelToString = "UNKNOWN"
    End Select
End Function

