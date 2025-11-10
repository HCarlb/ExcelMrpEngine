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
Private pProductId As String
Private pItems As Collection ' A Collection of BomItem(s)

Private Sub Class_Initialize()

    Set pItems = New Collection

End Sub


' ProductId Property
Public Property Get ProductId() As String
    ProductId = pProductId
End Property

Public Property Let ProductId(ByVal value As String)
    pProductId = value
End Property

' Items Property (Read-only)
Public Property Get items() As Collection
    Set items = pItems
End Property

' AddItem method
Public Sub AddItem(item As Models_BomItemEntity)
    pItems.Add item
End Sub
