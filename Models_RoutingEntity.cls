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

' Initialize method
Public Sub Initialize(ByVal ProductId As String, ByVal ResourceId As String)
    Me.ProductId = ProductId
    Me.ResourceId = ResourceId
End Sub

