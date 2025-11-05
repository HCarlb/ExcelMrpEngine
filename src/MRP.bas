Attribute VB_Name = "MRP"
Option Explicit



Sub ExecuteMRP()
    
    Set Logger = New Services_LoggerService

    Dim ctx As Models_MrpEngineContext
    Dim mrpResult As Models_MrpEngineResult
    Dim MRP As New Services_MrpEngine
    Dim wb As Workbook
    Set wb = ThisWorkbook
    
    'On Error GoTo ErrHandler
    
    ' Load Models_MrpEngineContext from Sheets
    Dim ctxLoader As New Services_MrpEngineContextLoader
    Set ctx = ctxLoader.Load(wb)
    
    ' Create and run Services_MrpEngine
    Set mrpResult = MRP.Run(ctx)
    
    ' Output results to sheets
    Call WriteResults(wb, mrpResult)

Set Logger = Nothing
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
    
Set Logger = Nothing

End Sub

Private Sub WriteResults(wb As Workbook, mrpResult As Models_MrpEngineResult)

    ' Output the result to sheets
    Dim writer As New Services_SheetWriter
    Dim sheetMgr As New Services_SheetManager
    
    sheetMgr.Initialize wb
    
    writer.OrderWriter sheetMgr.GetOrCreateSheet(SHT_OUTPUT_ORDERS), mrpResult
    writer.DemandWriter sheetMgr.GetOrCreateSheet(SHT_OUTPUT_DEMANDS), mrpResult
    writer.CapacityUsageWriter sheetMgr.GetOrCreateSheet(SHT_OUTPUT_CAPAUSAGE), mrpResult
    writer.ProjectedStockWriter sheetMgr.GetOrCreateSheet(SHT_OUTPUT_PROJSTOCK), mrpResult
    
End Sub
