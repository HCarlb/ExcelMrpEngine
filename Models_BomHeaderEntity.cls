VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Models_BomHeaderEntity"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Private fields
Private m_ProductId As String
Private m_Items As Collection ' A Collection of BomItem(s)

Private Sub Class_Initialize()

    Set m_Items = New Collection

End Sub


' ProductId Property
Public Property Get ProductId() As String
    ProductId = m_ProductId
End Property

Public Property Let ProductId(ByVal value As String)
    m_ProductId = value
End Property

' Items Property (Read-only)
Public Property Get items() As Collection
    Set items = m_Items
End Property

' AddItem method
Public Sub AddItem(item As Models_BomItemEntity)
    m_Items.Add item
End Sub
