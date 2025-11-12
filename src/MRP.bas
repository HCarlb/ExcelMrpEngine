Attribute VB_Name = "MRP"
Option Explicit

Sub ExecuteMRP()
    
    Set Logger = New Services_LoggerService

    Dim ctx As Models_MrpEngineContext
    Dim mrpResult As Models_MrpEngineResult
    Dim MRP As New Services_MrpEngine
    Dim wb As Workbook
    Set wb = ThisWorkbook
    
    On Error GoTo ErrHandler
    
    ' Load Models_MrpEngineContext from Sheets
    Dim ctxLoader As New Services_MrpEngineContextLoader
    Set ctx = ctxLoader.Load(wb)

    If ctx Is Nothing Then
        Err.Raise ERR_NULL_OR_EMPTY_RESULT, "MRP.ExecuteMRP", "Context loader returned Nothing"
    End If
    
    ' Create and run Services_MrpEngine
    Set mrpResult = MRP.Run(ctx)

    If mrpResult Is Nothing Then
        Err.Raise ERR_NULL_OR_EMPTY_RESULT, "MRP.ExecuteMRP", "MRP.Run returned Nothing"
    End If
    
    ' Output results to sheets
    Call WriteResults(wb, mrpResult)

Set Logger = Nothing
Exit Sub
ErrHandler:
        ' Centralized error handling
        HandleExecuteMRPError

        Set Logger = Nothing

End Sub

Private Sub HandleExecuteMRPError()
    Dim procInfo As String
    procInfo = ""
    On Error Resume Next
    procInfo = Err.Source
    On Error GoTo 0

    ' Log if logger exists
    If Not Logger Is Nothing Then
        On Error Resume Next
        Logger.LogError "Error in ExecuteMRP: " & Err.Number & " - " & Err.Description & IIf(procInfo <> "", " (Source: " & procInfo & ")", "")
        On Error GoTo 0
    End If

    Select Case Err.Number
        Case ERR_INVALID_INPUT
            MsgBox "Invalid input: " & Err.Description, vbExclamation, "MRP Error"
        Case ERR_FILE_NOT_FOUND
            MsgBox "File not found: " & Err.Description, vbExclamation, "MRP Error"
        Case ERR_DIVIDE_BY_ZERO
            MsgBox "Division by zero occurred: " & Err.Description, vbCritical, "MRP Error"
        Case ERR_DATA_NOT_FOUND
            MsgBox "Required data not found: " & Err.Description, vbExclamation, "MRP Error"
        Case ERR_MAX_LOOP_ITERATIONS
            MsgBox "Exceeded maximum loop iterations: " & Err.Description, vbCritical, "MRP Error"
        Case ERR_NEGATIVE_VALUE
            MsgBox "Negative value encountered where not allowed: " & Err.Description, vbExclamation, "MRP Error"
        Case ERR_VALUE_OUTSIDE_BOUNDS
            MsgBox "Value outside expected bounds: " & Err.Description, vbExclamation, "MRP Error"
        Case ERR_INVALID_PROCUREMEN_TYPE
            MsgBox "Invalid procurement type: " & Err.Description, vbExclamation, "MRP Error"
        Case ERR_NULL_OR_EMPTY_RESULT
            MsgBox "Operation returned no result: " & Err.Description, vbExclamation, "MRP Error"
        Case ERR_TEST_ASSERT_ERROR
            MsgBox "Test assertion failed: " & Err.Description, vbExclamation, "MRP Test Error"
        Case Else
            MsgBox "Unhandled error (" & Err.Number & "): " & Err.Description, vbCritical, "MRP Error"
    End Select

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

