Attribute VB_Name = "Services_LoggerService"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
Implements ILogger

Private Const sep As String = " | "

Public Enum LogLevel
    DebugLevel = 0
    InfoLevel = 1
    WarnLevel = 2
    ErrorLevel = 3
End Enum

Public Sub ILogger_LogDebug(message As String, Optional sender As String = "")
    If LOGGER_LOGLEVEL = LogLevel.DebugLevel Then _
        Log message, LogLevel.DebugLevel, sender
End Sub
Public Sub ILogger_LogInfo(message As String, Optional sender As String = "")
    If LOGGER_LOGLEVEL <= LogLevel.InfoLevel Then _
        Log message, LogLevel.InfoLevel, sender
End Sub
Public Sub ILogger_LogWarn(message As String, Optional sender As String = "")
    If LOGGER_LOGLEVEL <= LogLevel.WarnLevel Then _
        Log message, LogLevel.WarnLevel, sender
End Sub
Public Sub ILogger_LogError(message As String, Optional sender As String = "")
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
Public Sub ILogger_LogFail(message As String, Optional sender As String = "")
End Sub
Public Sub ILogger_LogPass(message As String, Optional sender As String = "")
End Sub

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
Public Function ILogger_GetMessages() As String
   ' Debug.Assert False ' this is not used yet her. Mainly used for test implementations
End Function


