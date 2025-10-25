VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_RoutingEntity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Private fields
Private m_ProductId As String
Private m_WorkcenterId As String
'Private m_LeadtimeSeconds As Long
Private m_CapacityUsageRatio As Double
Private m_StartTime As Date
Private m_EndTime As Date

' ProductId
Public Property Get productId() As String
    productId = m_ProductId
End Property

Public Property Let productId(ByVal value As String)
    m_ProductId = value
End Property

' WorkcenterId
Public Property Get WorkcenterId() As String
    WorkcenterId = m_WorkcenterId
End Property

Public Property Let WorkcenterId(ByVal value As String)
    m_WorkcenterId = value
End Property

' LeadtimeSeconds
'Public Property Get LeadtimeSeconds() As Long
'    LeadtimeSeconds = m_LeadtimeSeconds
'End Property
'
'Public Property Let LeadtimeSeconds(ByVal value As Long)
'    If (value < 0) Then _
'        err.Raise ERR_NEGATIVE_VALUE, "Models_RoutingEntity", "LeadtimeSeconds cannot be a negative value"
'    m_LeadtimeSeconds = value
'End Property

' CapacityUsageRatio
Public Property Get CapacityUsageRatio() As Double
    CapacityUsageRatio = m_CapacityUsageRatio
End Property

Public Property Let CapacityUsageRatio(ByVal value As Double)
    If (value < 0) Then _
        err.Raise ERR_NEGATIVE_VALUE, "Models_RoutingEntity", "CapacityUsageRatio cannot be a negative value"
    m_CapacityUsageRatio = value
End Property

' StartTime
Public Property Get StartTime() As Date
    StartTime = m_StartTime
End Property

Public Property Let StartTime(ByVal value As Date)
    m_StartTime = value
End Property

' EndTime
Public Property Get EndTime() As Date
    EndTime = m_EndTime
End Property

Public Property Let EndTime(ByVal value As Date)
    m_EndTime = value
End Property

Public Sub Initialize( _
    ByVal productId As String, _
    ByVal WorkcenterId As String, _
    ByVal LeadtimeSeconds As Long, _
    ByVal CapacityUsageRatio As Double, _
    ByVal StartTime As Date, _
    ByVal EndTime As Date)
    
    Me.productId = productId
    Me.WorkcenterId = WorkcenterId
'    Me.LeadtimeSeconds = LeadtimeSeconds
    Me.CapacityUsageRatio = CapacityUsageRatio
    Me.StartTime = StartTime
    Me.EndTime = EndTime

End Sub



