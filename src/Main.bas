Attribute VB_Name = "Main"
Option Explicit

Sub ExecuteMRP()
    
    Dim ctx As Models_MrpEngineContext
    Dim mrpResult As Models_MrpEngineResult
    Dim mrp As New Services_MrpEngine
    Dim wb As Workbook
    Set wb = ThisWorkbook
    
    'On Error GoTo ErrHandler
    
    ' Load Models_MrpEngineContext from Sheets
    Dim ctxLoader As New Services_MrpEngineContextLoader
    Set ctx = ctxLoader.Load(wb)
    
    ' Create and run Services_MrpEngine
    Set mrpResult = mrp.Run(ctx)
    
    ' Output results to sheets
    Call WriteResults(wb, mrpResult)


Exit Sub
ErrHandler:
    Select Case err.Number
        Case ERR_DIVIDE_BY_ZERO
            MsgBox "Division by Zero: " & err.Description
        Case ERR_DATA_NOT_FOUND
            MsgBox "Data not Found: " & err.Description
        Case ERR_MAX_LOOP_ITERATIONS
            MsgBox "Max Loops Reached: " & err.Description
        Case ERR_NEGATIVE_VALUE
            MsgBox "Negative Value Detected: " & err.Description
        Case ERR_VALUE_OUTSIDE_BOUNDS
            MsgBox "Invalid Value Detected: " & err.Description
        Case Else
            MsgBox "Unhandled Error: " & err.Number & " - " & err.Description
    End Select
End Sub

Private Sub WriteResults(wb As Workbook, mrpResult As Models_MrpEngineResult)

    ' Output the result to sheets
    Dim writer As New Services_SheetWriter
    Dim sheetMgr As New Services_SheetManager
    
    sheetMgr.Initialize wb
    
    writer.OrderWriter sheetMgr.GetOrCreateSheet("OutputOrders"), mrpResult
    writer.DemandWriter sheetMgr.GetOrCreateSheet("OutputDemands"), mrpResult
    writer.CapacityUsageWriter sheetMgr.GetOrCreateSheet("OutputCapacityUsage"), mrpResult
    
End Sub
