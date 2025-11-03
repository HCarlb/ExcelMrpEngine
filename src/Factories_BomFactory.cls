Attribute VB_Name = "Factories_BomFactory"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Public Function CreateBomItem(componentId As String, Quantity As Double, StartTime As Date, EndTime As Date) As Models_BomItemEntity

    Dim m_item As New Models_BomItemEntity
    m_item.Initialize componentId, Quantity, StartTime, EndTime
    Set CreateBomItem = m_item

End Function

Public Function CreateBomHeader(ProductId As String, Optional items As Collection) As Models_BomHeaderEntity

    Dim m_header As New Models_BomHeaderEntity
    
    m_header.ProductId = ProductId
    
    If (Not items Is Nothing) Then
        Dim m_item As Models_BomItemEntity
        For Each m_item In items
            m_header.AddItem m_item
        Next m_item
    End If
    
    Set CreateBomHeader = m_header
    
End Function

