VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_MrpEngineResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Private fields
Private pContext As Models_MrpEngineContext
Private pLowLevelCodes As Object
Private pMrpRunTime As Double


Private Sub Class_Initialize()

    Set pLowLevelCodes = CreateObject("Scripting.Dictionary")
    Set pContext = New Models_MrpEngineContext
    pMrpRunTime = 0
    
End Sub

' Context Property
Public Property Get Context() As Models_MrpEngineContext
    Set Context = pContext
End Property

Public Property Set Context(ByVal value As Models_MrpEngineContext)
    Set pContext = value
End Property

' LowLevelCodes Property
Public Property Get LowLevelCodes() As Object
    Set LowLevelCodes = pLowLevelCodes
End Property

Public Property Set LowLevelCodes(ByVal value As Object)
    Set pLowLevelCodes = value
End Property

' MrpRunTime Property
Public Property Get MrpRunTime() As Double
    MrpRunTime = pMrpRunTime
End Property

Public Property Let MrpRunTime(ByVal value As Double)
    pMrpRunTime = value
End Property

Public Sub Initialize(Context As Models_MrpEngineContext, LowLevelCodes As Object, Optional MrpRunTime As Double = 0)
    
    Set Me.Context = Context
    Set Me.LowLevelCodes = LowLevelCodes
    Me.MrpRunTime = MrpRunTime

End Sub
