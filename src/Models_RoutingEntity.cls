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
Private pProductId As String
Private pResourceId As String
Private pProcessingTimeSeconds As Long
Private pLeadtimeSeconds As Long

' Properties
Public Property Get ProductId() As String
    ProductId = pProductId
End Property

Public Property Let ProductId(ByVal value As String)
    pProductId = value
End Property

Public Property Get ResourceId() As String
    ResourceId = pResourceId
End Property

Public Property Let ResourceId(ByVal value As String)
    pResourceId = value
End Property

Public Property Get processingTimeSeconds() As Long
    processingTimeSeconds = pProcessingTimeSeconds
End Property

Public Property Let processingTimeSeconds(ByVal value As Long)
    pProcessingTimeSeconds = value
End Property

Public Property Get leadTimeSeconds() As Long
    leadTimeSeconds = pLeadtimeSeconds
End Property

Public Property Let leadTimeSeconds(ByVal value As Long)
    pLeadtimeSeconds = value
End Property

' Initialize method
Public Sub Initialize(ByVal ProductId As String, ByVal ResourceId As String, Optional ByVal processingTimeSeconds As Long = 0, Optional ByVal leadTimeSeconds As Long = 0)
    Me.ProductId = ProductId
    Me.ResourceId = ResourceId
    Me.processingTimeSeconds = processingTimeSeconds
    Me.leadTimeSeconds = leadTimeSeconds
End Sub
