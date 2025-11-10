VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_ResourceEntity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

' Private fields
Private pResourceId As String
Private pDescription As String

' Properties
Public Property Get ResourceId() As String
    ResourceId = pResourceId
End Property

Public Property Let ResourceId(ByVal value As String)
    pResourceId = value
End Property

Public Property Get Description() As String
    Description = pDescription
End Property

Public Property Let Description(ByVal value As String)
    pDescription = value
End Property

' Initialize method
Public Sub Initialize(ByVal resourceId As String, ByVal Description As String)
    Me.ResourceId = resourceId
    Me.Description = Description
End Sub
