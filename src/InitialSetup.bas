Attribute VB_Name = "InitialSetup"
Option Explicit

Private Sub BuildWorkbook() ' Keep this method private to avoid it showing up in the Macro dialog.

    ' WARNING! This method should only be used to initialize new workbooks (preferably blank ones), where
    ' the vba files have just been imported. (Using xlwings or similar)
    ' Running this action will destroy content in existing sheets when recreating them.

    Dim wb As Workbook
    Set wb = ActiveWorkbook
    Dim response As Long

    response = MsgBox("WARNING!!!!!!! Are you sure?" & vbLf & _
                      "This action will destroy content in existing sheets when recreating them." & vbLf & vbLf & _
                      "Do you really want to proceed with this dangerous task?" _
                      , vbYesNo + vbExclamation)
    If (Not response = vbYes) Then
        Exit Sub
    End If

    ' Create all input sheets with tables
    Call CreateOrdersSheet(wb)
    Call CreateIndepDemandsSheet(wb)
    Call CreateBalanceOnHandSheet(wb)
    Call CreateProductionCalendarsSheet(wb)
    Call CreateRoutingSheet(wb)
    Call CreateResourcesSheet(wb)
    Call CreateBillOfMaterialsSheet(wb)
    Call CreateProductsSheet(wb)

    MsgBox "Workbook structure created successfully!", vbInformation

End Sub

Private Sub CreateProductsSheet(wb As Workbook)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headers() As Variant
    
    ' Create or get worksheet
    On Error Resume Next
    Set ws = wb.Sheets(SHT_PRODUCTS)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add
        ws.Name = SHT_PRODUCTS
    Else
        ws.Cells.Clear
    End If
    
    ' Define headers
    headers = Array(COL_PRODUCT_ID, COL_DESCRIPTION, COL_PRODUCT_TYPE, _
                   COL_LOT_SIZING_METHOD, COL_LOT_SIZE, COL_SCRAP_RATE, _
                   COL_SAFETY_TIME_OFFSET_SECONDS, COL_SAFETY_STOCK_QUANTITY, _
                   COL_PROCUREMENT_LEADTIME_SECONDS)
    
    ' Create table
    Call CreateTableFromHeaders(ws, TBL_PRODUCTS, headers)
    
    ' Add sample data
    Call AddSampleProductsData(ws)
End Sub

Private Sub AddSampleProductsData(ws As Worksheet)
    Dim row As Long
    row = 2 ' Start after header
    
    ' Product A - MAKE product (Final Assembly) using FOQ with lot size 100
    ws.Cells(row, 1).value = "PROD-A"
    ws.Cells(row, 2).value = "Final Assembly Product A"
    ws.Cells(row, 3).value = ENUM_TXT_PRODUCTTYPE_MAKE
    ws.Cells(row, 4).value = ENUM_TXT_LOTSIZINGMETHOD_FOQ
    ws.Cells(row, 5).value = 100                    ' Lot size
    ws.Cells(row, 6).value = 0.05                   ' 5% scrap rate
    ws.Cells(row, 7).value = 3600                   ' 1 hour safety time
    ws.Cells(row, 8).value = 20                     ' Safety stock: 20 units
    'ws.Cells(row, 9).value = 14400                  ' 4 hours procurement leadtime
    row = row + 1
    
    ' Product B - MAKE product (Sub-Assembly) using L4L
    ws.Cells(row, 1).value = "PROD-B"
    ws.Cells(row, 2).value = "Sub-Assembly Product B"
    ws.Cells(row, 3).value = ENUM_TXT_PRODUCTTYPE_MAKE
    ws.Cells(row, 4).value = ENUM_TXT_LOTSIZINGMETHOD_L4L
    'ws.Cells(row, 5).value = 1                      ' Not used for L4L
    'ws.Cells(row, 6).value = 0.02                   ' 2% scrap rate
    ws.Cells(row, 7).value = 1800                   ' 30 min safety time
    ws.Cells(row, 8).value = 10                     ' Safety stock: 10 units
    'ws.Cells(row, 9).value = 7200                   ' 2 hours procurement leadtime
    row = row + 1
    
    ' Product C - BUY product (Raw Material) using L4LR
    ws.Cells(row, 1).value = "PROD-C"
    ws.Cells(row, 2).value = "Raw Material Product C"
    ws.Cells(row, 3).value = ENUM_TXT_PRODUCTTYPE_BUY
    ws.Cells(row, 4).value = ENUM_TXT_LOTSIZINGMETHOD_L4LR
    ws.Cells(row, 5).value = 10                      ' Rounding Value used for L4LR
    'ws.Cells(row, 6).value = 0                      ' No scrap for purchased items
    ws.Cells(row, 7).value = 7200                   ' 2 hours safety time
    ws.Cells(row, 8).value = 50                     ' Safety stock: 50 units
    ws.Cells(row, 9).value = 86400                  ' 24 hours (1 day) procurement leadtime
End Sub

Private Sub CreateBillOfMaterialsSheet(wb As Workbook)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headers() As Variant
    
    ' Create or get worksheet
    On Error Resume Next
    Set ws = wb.Sheets(SHT_BOM)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add
        ws.Name = SHT_BOM
    Else
        ws.Cells.Clear
    End If
    
    ' Define headers
    headers = Array(COL_PRODUCT_ID, COL_COMPONENT_ID, COL_QUANTITY, _
                   COL_COMPONENT_TYPE, COL_DEMAND_TIMING_STRATEGY, _
                   COL_START_TIME, COL_END_TIME)
    
    ' Create table
    Call CreateTableFromHeaders(ws, TBL_BOM, headers)
    
    ' Add sample data
    Call AddSampleBomData(ws)
End Sub

Private Sub AddSampleBomData(ws As Worksheet)
    Dim row As Long
    row = 2 ' Start after header
    
    ' Product A requires 2 units of Product B (MBOM - Material)
    ws.Cells(row, 1).value = "PROD-A"
    ws.Cells(row, 2).value = "PROD-B"
    ws.Cells(row, 3).value = 2                                      ' Quantity per unit
    ws.Cells(row, 4).value = ENUM_TXT_BOMTYPE_MBOM
    ws.Cells(row, 5).value = ENUM_TXT_DEMANDTIMINGSTRATEGY_LASTPIECE
    ws.Cells(row, 6).value = DEFAULT_MINDATE
    ws.Cells(row, 7).value = DEFAULT_MAXDATE
    row = row + 1
    
    ' Product A requires Resource R1 (MBOP - Process)
    ws.Cells(row, 1).value = "PROD-A"
    ws.Cells(row, 2).value = "R1"
    ws.Cells(row, 3).value = 1                                      ' 1 hour per unit
    ws.Cells(row, 4).value = ENUM_TXT_BOMTYPE_MBOP
    ws.Cells(row, 5).value = ENUM_TXT_DEMANDTIMINGSTRATEGY_LASTPIECE
    ws.Cells(row, 6).value = DEFAULT_MINDATE
    ws.Cells(row, 7).value = DEFAULT_MAXDATE
    row = row + 1
    
    ' Product B requires 3 units of Product C (MBOM - Material)
    ws.Cells(row, 1).value = "PROD-B"
    ws.Cells(row, 2).value = "PROD-C"
    ws.Cells(row, 3).value = 3                                      ' Quantity per unit
    ws.Cells(row, 4).value = ENUM_TXT_BOMTYPE_MBOM
    ws.Cells(row, 5).value = ENUM_TXT_DEMANDTIMINGSTRATEGY_FIRSTPIECE
    ws.Cells(row, 6).value = DEFAULT_MINDATE
    ws.Cells(row, 7).value = DEFAULT_MAXDATE
    row = row + 1
    
    ' Product B requires Resource R2 (MBOP - Process)
    ws.Cells(row, 1).value = "PROD-B"
    ws.Cells(row, 2).value = "R2"
    ws.Cells(row, 3).value = 0.5                                    ' 30 min per unit
    ws.Cells(row, 4).value = ENUM_TXT_BOMTYPE_MBOP
    ws.Cells(row, 5).value = ENUM_TXT_DEMANDTIMINGSTRATEGY_LASTPIECE
    ws.Cells(row, 6).value = DEFAULT_MINDATE
    ws.Cells(row, 7).value = DEFAULT_MAXDATE
End Sub

Private Sub CreateProductionCalendarsSheet(wb As Workbook)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headers() As Variant
    
    ' Create or get worksheet
    On Error Resume Next
    Set ws = wb.Sheets(SHT_CALENDARS)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add
        ws.Name = SHT_CALENDARS
    Else
        ws.Cells.Clear
    End If
    
    ' Define headers
    headers = Array(COL_RESOURCE_ID, COL_START_TIME, COL_END_TIME)
    
    ' Create table
    Call CreateTableFromHeaders(ws, TBL_CALENDARS, headers)
    
    ' Add sample data
    Call AddSampleCalendarsData(ws)
End Sub

Private Sub AddSampleCalendarsData(ws As Worksheet)
    Dim row As Long
    Dim startDate As Date
    Dim i As Integer
    
    row = 2 ' Start after header
    startDate = DateSerial(2025, 11, 10) ' Start from Nov 10, 2025
    
    ' Create 5 working days for Resource R1 (8 AM to 5 PM)
    For i = 0 To 4
        ws.Cells(row, 1).value = "R1"
        ws.Cells(row, 2).value = startDate + i + TimeSerial(8, 0, 0)   ' 8:00 AM
        ws.Cells(row, 3).value = startDate + i + TimeSerial(17, 0, 0)  ' 5:00 PM
        row = row + 1
    Next i
    
    ' Create 5 working days for Resource R2 (8 AM to 5 PM)
    For i = 0 To 4
        ws.Cells(row, 1).value = "R2"
        ws.Cells(row, 2).value = startDate + i + TimeSerial(8, 0, 0)   ' 8:00 AM
        ws.Cells(row, 3).value = startDate + i + TimeSerial(17, 0, 0)  ' 5:00 PM
        row = row + 1
    Next i
End Sub

Private Sub CreateResourcesSheet(wb As Workbook)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headers() As Variant
    
    ' Create or get worksheet
    On Error Resume Next
    Set ws = wb.Sheets(SHT_RESOURCES)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add
        ws.Name = SHT_RESOURCES
    Else
        ws.Cells.Clear
    End If
    
    ' Define headers
    headers = Array(COL_RESOURCE_ID, COL_DESCRIPTION)
    
    ' Create table
    Call CreateTableFromHeaders(ws, TBL_RESOURCES, headers)
    
    ' Add sample data
    Call AddSampleResourcesData(ws)
End Sub

Private Sub AddSampleResourcesData(ws As Worksheet)
    Dim row As Long
    row = 2 ' Start after header
    
    ' Resource R1 - Assembly Station
    ws.Cells(row, 1).value = "R1"
    ws.Cells(row, 2).value = "Assembly Station"
    row = row + 1
    
    ' Resource R2 - Machining Center
    ws.Cells(row, 1).value = "R2"
    ws.Cells(row, 2).value = "Machining Center"
End Sub

Private Sub CreateRoutingSheet(wb As Workbook)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headers() As Variant
    
    ' Create or get worksheet
    On Error Resume Next
    Set ws = wb.Sheets(SHT_ROUTING)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add
        ws.Name = SHT_ROUTING
    Else
        ws.Cells.Clear
    End If
    
    ' Define headers
    headers = Array(COL_PRODUCT_ID, COL_RESOURCE_ID, _
                   COL_PROCESSING_TIME_SECONDS, COL_LEADTIME_SECONDS)
    
    ' Create table
    Call CreateTableFromHeaders(ws, TBL_ROUTING, headers)
    
    ' Add sample data
    Call AddSampleRoutingData(ws)
End Sub

Private Sub AddSampleRoutingData(ws As Worksheet)
    Dim row As Long
    row = 2 ' Start after header
    
    ' Product A routing on Resource R1
    ws.Cells(row, 1).value = "PROD-A"
    ws.Cells(row, 2).value = "R1"
    ws.Cells(row, 3).value = 60       ' 1 minute processing time per unit
    ws.Cells(row, 4).value = 7200       ' 2 hours leadtime (setup + teardown)
    row = row + 1
    
    ' Product B routing on Resource R2
    ws.Cells(row, 1).value = "PROD-B"
    ws.Cells(row, 2).value = "R2"
    ws.Cells(row, 3).value = 30       ' 30 sec in processing time per unit
    ws.Cells(row, 4).value = 3600       ' 1 hour leadtime (setup + teardown)
End Sub

Private Sub CreateBalanceOnHandSheet(wb As Workbook)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headers() As Variant
    
    ' Create or get worksheet
    On Error Resume Next
    Set ws = wb.Sheets(SHT_BOH)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add
        ws.Name = SHT_BOH
    Else
        ws.Cells.Clear
    End If
    
    ' Define headers
    headers = Array(COL_PRODUCT_ID, COL_QUANTITY)
    
    ' Create table
    Call CreateTableFromHeaders(ws, TBL_BOH, headers)
    
    ' Add sample data
    Call AddSampleBalanceOnHandData(ws)
End Sub

Private Sub AddSampleBalanceOnHandData(ws As Worksheet)
    Dim row As Long
    row = 2 ' Start after header
    
    ' Product A - Initial inventory: 10 units
    ws.Cells(row, 1).value = "PROD-A"
    ws.Cells(row, 2).value = 10
    row = row + 1
    
    ' Product B - Initial inventory: 25 units
    ws.Cells(row, 1).value = "PROD-B"
    ws.Cells(row, 2).value = 25
    row = row + 1
    
    ' Product C - Initial inventory: 100 units
    ws.Cells(row, 1).value = "PROD-C"
    ws.Cells(row, 2).value = 100
End Sub

Private Sub CreateIndepDemandsSheet(wb As Workbook)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headers() As Variant
    
    ' Create or get worksheet
    On Error Resume Next
    Set ws = wb.Sheets(SHT_INDEP_DEMANDS)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add
        ws.Name = SHT_INDEP_DEMANDS
    Else
        ws.Cells.Clear
    End If
    
    ' Define headers
    headers = Array(COL_CUSTOMER_ID, COL_PRODUCT_ID, COL_QUANTITY, COL_DUE_TIME, _
                   COL_ORIGINAL_DEMAND_TYPE)
    
    ' Create table
    Call CreateTableFromHeaders(ws, TBL_INDEP_DEMANDS, headers)
    
    ' Add sample data
    Call AddSampleIndepDemandsData(ws)
End Sub

Private Sub AddSampleIndepDemandsData(ws As Worksheet)
    Dim row As Long
    Dim dueDate As Date
    
    row = 2 ' Start after header
    dueDate = DateSerial(2025, 11, 14) + TimeSerial(12, 0, 0) ' Nov 14, 2025 at noon
    
    ' Customer order for 50 units of Product A
    ws.Cells(row, 1).value = "CUST-001"
    ws.Cells(row, 2).value = "PROD-A"
    ws.Cells(row, 3).value = 50
    ws.Cells(row, 4).value = dueDate
    ws.Cells(row, 5).value = ENUM_TXT_ELEMENTTYPE_INDEPENDENT_DEMAND
    row = row + 1
    
    ' Another customer order for 30 units of Product A (later date)
    ws.Cells(row, 1).value = "CUST-002"
    ws.Cells(row, 2).value = "PROD-A"
    ws.Cells(row, 3).value = 30
    ws.Cells(row, 4).value = dueDate + 1  ' Nov 15, 2025 at noon
    ws.Cells(row, 5).value = ENUM_TXT_ELEMENTTYPE_INDEPENDENT_DEMAND
End Sub

Private Sub CreateOrdersSheet(wb As Workbook)
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim headers() As Variant
    
    ' Create or get worksheet
    On Error Resume Next
    Set ws = wb.Sheets(SHT_ORDERS)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add
        ws.Name = SHT_ORDERS
    Else
        ws.Cells.Clear
    End If
    
    ' Define headers
    headers = Array(COL_ORDER_ID, COL_PRODUCT_ID, COL_RESOURCE_ID, _
                   COL_ORDER_STATUS, COL_ELEMENT_TYPE, _
                   COL_GROSS_QUANTITY, COL_NET_QUANTITY, COL_DUE_TIME, _
                   COL_PLANNED_START_TIME, COL_PLANNED_END_TIME, _
                   COL_LAST_PLANNED_START_TIME, COL_LAST_PLANNED_END_TIME)
    
    ' Create table
    Call CreateTableFromHeaders(ws, TBL_ORDERS, headers)
    
    ' Add sample data (optional - can leave empty for new planning scenario)
    ' Call AddSampleOrdersData(ws)
End Sub

Private Sub CreateTableFromHeaders(ws As Worksheet, tableName As String, headers() As Variant)
    Dim tbl As ListObject
    Dim i As Long
    Dim rng As Range
    
    ' Write headers in first row
    For i = LBound(headers) To UBound(headers)
        ws.Cells(1, i + 1).value = headers(i)
    Next i
    
    ' Create table range (header row + one data row)
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(2, UBound(headers) + 1))
    
    ' Delete existing table if it exists
    On Error Resume Next
    ws.ListObjects(tableName).Delete
    On Error GoTo 0
    
    ' Create new table
    Set tbl = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    tbl.Name = tableName
    'tbl.TableStyle = "TableStyleMedium2"
    
    ' Auto-fit columns
    ws.Columns.AutoFit
End Sub


