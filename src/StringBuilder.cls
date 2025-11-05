Attribute VB_Name = "StringBuilder"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private m_sb As String

Public Sub AppendLine(txt As String)
    m_sb = m_sb & txt & Chr(13)
End Sub

Public Sub Append(txt As String)
    m_sb = m_sb & txt
End Sub

Public Function ToString() As String
    ToString = m_sb
End Function

Public Sub Clear()
    m_sb = ""
End Sub
