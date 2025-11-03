Attribute VB_Name = "Models_ResourceEntity"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

' Private fields
Private m_Id As String
Private m_Description As String
Private m_ResourceType As String


' ProductId Property
Public Property Get Id() As String
    Id = m_Id
End Property

Public Property Let Id(ByVal value As String)
    m_Id = value
End Property

' Description Property
Public Property Get Description() As String
    Description = m_Description
End Property

Public Property Let Description(ByVal value As String)
    m_Description = value
End Property

' ResourceType Property
Public Property Get ResourceType() As String
    ResourceType = m_ResourceType
End Property

Public Property Let ResourceType(ByVal value As String)
    m_ResourceType = value
End Property

Public Sub Initialize(Id As String, Description, ResourceType As String)

    Me.Id = Id
    Me.Description = Description
    Me.ResourceType = ResourceType

End Sub
