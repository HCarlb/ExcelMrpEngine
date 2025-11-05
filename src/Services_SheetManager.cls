Attribute VB_Name = "Services_SheetManager"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private m_Workbook As Workbook

' Workbook Property
Public Property Get Workbook() As Workbook
    Set Workbook = m_Workbook
End Property

Public Property Set Workbook(ByVal value As Workbook)
    Set m_Workbook = value
End Property

Private Sub Class_Initialize()
    If m_Workbook Is Nothing Then _
        Set m_Workbook = ThisWorkbook
End Sub

Public Sub Initialize(Optional wb As Workbook = Nothing)
    If wb Is Nothing Then
        Set m_Workbook = ThisWorkbook
    Else
        Set m_Workbook = wb
    End If
End Sub

Public Function SheetExists(sheetName As String) As Boolean
    Dim ws As Worksheet
    
    If m_Workbook Is Nothing Then Initialize
    
    On Error Resume Next
    Set ws = m_Workbook.Sheets(sheetName)
    On Error GoTo 0
    
    SheetExists = Not ws Is Nothing
End Function

Public Function GetOrCreateSheet(sheetName As String) As Worksheet
    Dim ws As Worksheet
    
    If m_Workbook Is Nothing Then Initialize
    
    On Error Resume Next
    Set ws = m_Workbook.Sheets(sheetName)
    On Error GoTo 0
    
    If ws Is Nothing Then
        Set ws = m_Workbook.Sheets.Add(After:=m_Workbook.Sheets(m_Workbook.Sheets.Count))
        ws.Name = sheetName
    End If
    
    Set GetOrCreateSheet = ws
End Function

Public Sub CreateSheetIfNotExists(sheetName As String)
    
    If m_Workbook Is Nothing Then Initialize
    
    If Not SheetExists(sheetName) Then
        Dim ws As Worksheet
        Set ws = m_Workbook.Sheets.Add(After:=m_Workbook.Sheets(m_Workbook.Sheets.Count))
        ws.Name = sheetName
    End If
End Sub

Public Sub DeleteSheetIfExists(sheetName As String)
    Dim ws As Worksheet
    
    If m_Workbook Is Nothing Then Initialize
    
    On Error Resume Next
    Set ws = m_Workbook.Sheets(sheetName)
    On Error GoTo 0
    
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
End Sub

