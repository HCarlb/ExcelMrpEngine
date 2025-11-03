Attribute VB_Name = "ILogger"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Public Sub LogDebug(message As String, Optional sender As String = "")
End Sub
Public Sub LogInfo(message As String, Optional sender As String = "")
End Sub
Public Sub LogWarn(message As String, Optional sender As String = "")
End Sub
Public Sub LogError(message As String, Optional sender As String = "")
End Sub
Public Sub LogFail(message As String, Optional sender As String = "")
End Sub
Public Sub LogPass(message As String, Optional sender As String = "")
End Sub
Public Function GetMessages() As String
End Function

