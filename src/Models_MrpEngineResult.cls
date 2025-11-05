Attribute VB_Name = "Models_MrpEngineResult"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Private fields
Private m_Context As Models_MrpEngineContext
Private m_LowLevelCodes As Object
Private m_MrpRunTime As Double


Private Sub Class_Initialize()

    Set m_LowLevelCodes = CreateObject("Scripting.Dictionary")
    Set m_Context = New Models_MrpEngineContext
    m_MrpRunTime = 0
    
End Sub

' Context Property
Public Property Get Context() As Models_MrpEngineContext
    Set Context = m_Context
End Property

Public Property Set Context(ByVal value As Models_MrpEngineContext)
    Set m_Context = value
End Property

' LowLevelCodes Property
Public Property Get LowLevelCodes() As Object
    Set LowLevelCodes = m_LowLevelCodes
End Property

Public Property Set LowLevelCodes(ByVal value As Object)
    Set m_LowLevelCodes = value
End Property

' MrpRunTime Property
Public Property Get MrpRunTime() As Double
    MrpRunTime = m_MrpRunTime
End Property

Public Property Let MrpRunTime(ByVal value As Double)
    m_MrpRunTime = value
End Property

Public Sub Initialize(Context As Models_MrpEngineContext, LowLevelCodes As Object, Optional MrpRunTime As Double = 0)
    
    Set Me.Context = Context
    Set Me.LowLevelCodes = LowLevelCodes
    Me.MrpRunTime = MrpRunTime

End Sub
