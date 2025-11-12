VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Services_MrpEngineContextLoader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function Load(wb As Workbook) As Models_MrpEngineContext
    
    Logger.LogInfo "Loading Mrp Context", "Services_MrpContextLoader.Load"
    
    Dim ctx As New Models_MrpEngineContext
    
    Set ctx.Calendars = LoadCalendarsFromTable(wb.Sheets(SHT_CALENDARS), TBL_CALENDARS)
    Set ctx.Products = LoadProductsFromTable(wb.Sheets(SHT_PRODUCTS), TBL_PRODUCTS)
    Set ctx.Resources = LoadResourcesFromTable(wb.Sheets(SHT_RESOURCES), TBL_RESOURCES)
    Set ctx.routings = LoadRoutingsFromTable(wb.Sheets(SHT_ROUTING), TBL_ROUTING)
    Set ctx.Boms = LoadBillOfMaterialsFromTable(wb.Sheets(SHT_BOM), TBL_BOM)
    Set ctx.Inventories = LoadInventoryFromTable(wb.Sheets(SHT_BOH), TBL_BOH)
    Set ctx.Demands = LoadDemandsFromTable(wb.Sheets(SHT_INDEP_DEMANDS), TBL_INDEP_DEMANDS)
    Set ctx.Orders = LoadOrdersFromTable(wb.Sheets(SHT_ORDERS), TBL_ORDERS)
    
    Set Load = ctx

    Logger.LogDebug "Load of Mrp Context is Completed", "Services_MrpContextLoader.Load"

End Function

Private Function LoadCalendarsFromTable(ws As Worksheet, tableName As String) As Object
    
    Logger.LogInfo "Loading Mrp Context Calendars", "Services_MrpContextLoader.LoadCalendarsFromTable"
    
    Dim tbl As ListObject
    Dim row As ListRow
    Dim resid As String
    Dim m_start As Date
    Dim m_end As Date
    Dim calendar As Models_ProductionCalendar

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
     
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows

        ' Map columns to properties
        resid = GetStringValue(row, tbl, COL_RESOURCE_ID)
        m_start = GetDateValue(row, tbl, COL_START_TIME)
        m_end = GetDateValue(row, tbl, COL_END_TIME)

        ' Check if resource already exists in dictionary
        If Not dict.Exists(resid) Then
            Set calendar = New Models_ProductionCalendar
            dict.Add resid, calendar
        Else
            Set calendar = dict(resid)
        End If
        
        ' Add time slot to the calendar
        calendar.AddTimeSlot m_start, m_end
        
        Logger.LogDebug "Added calendar slot for resource '" & resid & "': " & _
                       format(m_start, "yyyy-mm-dd hh:nn:ss") & " to " & _
                       format(m_end, "yyyy-mm-dd hh:nn:ss"), _
                       "Services_MrpContextLoader.LoadCalendarsFromTable"
        
    Next row
    
    Logger.LogInfo "Loaded " & dict.Count & " production calendars", "Services_MrpContextLoader.LoadCalendarsFromTable"
    
    Set LoadCalendarsFromTable = dict
    
End Function

Private Function LoadProductsFromTable(ws As Worksheet, tableName As String) As Object

    Logger.LogInfo "Loading Mrp Context Products ", "Services_MrpContextLoader.LoadProductsFromTable"

    Dim tbl As ListObject
    Dim row As ListRow
    Dim pId As String
    Dim Product As Models_ProductEntity
    Dim sProductType As String
    Dim tProductType As ProductType
    Dim sLotSizingMethod As String
    Dim tLotSizingMethod As LotSizingMethod
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        ' Map columns to properties
        Set Product = New Models_ProductEntity
        Product.Id = GetStringValue(row, tbl, COL_PRODUCT_ID)
        Product.Description = GetStringValue(row, tbl, COL_DESCRIPTION)
        Product.LotSize = GetDoubleValue(row, tbl, COL_LOT_SIZE, 0)
        Product.ScrapRate = GetDoubleValue(row, tbl, COL_SCRAP_RATE, 0)
        Product.SafetyTimeOffsetSeconds = GetDoubleValue(row, tbl, COL_SAFETY_TIME_OFFSET_SECONDS, 0)
        Product.SafetyStockQuantity = GetDoubleValue(row, tbl, COL_SAFETY_STOCK_QUANTITY, 0)
        Product.ProcurementLeadtimeSeconds = GetDoubleValue(row, tbl, COL_PROCUREMENT_LEADTIME_SECONDS, 0)
        
        ' Parse the LotSizingMethod
        sLotSizingMethod = GetStringValue(row, tbl, COL_LOT_SIZING_METHOD)
        If (Not TryParseLotSizingMethod(sLotSizingMethod, tLotSizingMethod)) Then
            Logger.LogError "Could not parse LotSizingMethod '" & sLotSizingMethod & "' for product " & Product.Id, "Services_MrpContextLoader.LoadProductsFromTable"
            Err.Raise ERR_INVALID_INPUT, "Services_MrpContextLoader.LoadProductsFromTable", "Could not parse LotSizingMethod '" & sLotSizingMethod & "' for product " & Product.Id
        End If
        Product.LotSizingMethod = tLotSizingMethod
        
        ' Parse the product type
        sProductType = GetStringValue(row, tbl, COL_PRODUCT_TYPE)
        If (Not TryParseProductType(sProductType, tProductType)) Then
            Logger.LogError "Could not parse product type '" & sProductType & "' for product " & Product.Id, "Services_MrpContextLoader.LoadProductsFromTable"
            Err.Raise ERR_INVALID_INPUT, "Services_MrpContextLoader.LoadProductsFromTable", "Could not parse product type '" & sProductType & "' for product " & Product.Id
        End If
        Product.ProductType = tProductType
        
        dict.Add Product.Id, Product
    Next row
    
    Set LoadProductsFromTable = dict
    
End Function

Private Function LoadResourcesFromTable(ws As Worksheet, tableName As String) As Object

    Logger.LogInfo "Loading Mrp Context Resources ", "Services_MrpContextLoader.LoadResourcesFromTable"

    Dim tbl As ListObject
    Dim row As ListRow
    Dim resource As Models_ResourceEntity
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        Set resource = New Models_ResourceEntity
        
        ' Map columns to properties
        resource.ResourceId = GetStringValue(row, tbl, COL_RESOURCE_ID)
        resource.Description = GetStringValue(row, tbl, COL_DESCRIPTION)
        
        dict.Add resource.ResourceId, resource
    Next row
    
    Set LoadResourcesFromTable = dict
    
End Function

Private Function LoadRoutingsFromTable(ws As Worksheet, tableName As String) As Object

    Logger.LogInfo "Loading Mrp Context Routings ", "Services_MrpContextLoader.LoadRoutingsFromTable"

    Dim tbl As ListObject
    Dim row As ListRow
    Dim routing As Models_RoutingEntity
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        Set routing = New Models_RoutingEntity
        
        ' Map columns to properties
        routing.ProductId = GetStringValue(row, tbl, COL_PRODUCT_ID)
        routing.ResourceId = GetStringValue(row, tbl, COL_RESOURCE_ID)
        routing.processingTimeSeconds = GetLongValue(row, tbl, COL_PROCESSING_TIME_SECONDS, 0)
        routing.leadTimeSeconds = GetLongValue(row, tbl, COL_LEADTIME_SECONDS, 0)
        
        ' Check if ProductId already exists in dictionary
        If Not dict.Exists(routing.ProductId) Then
            dict.Add routing.ProductId, New Collection
        End If
        dict(routing.ProductId).Add routing
        
    Next row
    
    Set LoadRoutingsFromTable = dict
    
End Function

Private Function LoadDemandsFromTable(ws As Worksheet, tableName As String) As Object
    
    Logger.LogInfo "Loading Mrp Context Demands ", "Services_MrpContextLoader.LoadDemandsFromTable"
    
    Dim tbl As ListObject
    Dim row As ListRow
    Dim Demand As Models_DemandEntity
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
     
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        Set Demand = New Models_DemandEntity
        
        ' Map columns to properties
        Demand.ProductId = GetStringValue(row, tbl, COL_PRODUCT_ID)
        Demand.Quantity = GetDoubleValue(row, tbl, COL_QUANTITY, 0)
        Demand.DueTime = GetDateValue(row, tbl, COL_DUE_TIME)
        Demand.OriginalElementType = GetStringValue(row, tbl, COL_ORIGINAL_DEMAND_TYPE, "Independent Demand")
        Demand.ElementType = ElementType_IndependentDemand

        ' Check if ProductId already exists in dictionary
        If Not dict.Exists(Demand.ProductId) Then
            dict.Add Demand.ProductId, New Collection
        End If
        dict(Demand.ProductId).Add Demand
        
    Next row
    
    Set LoadDemandsFromTable = dict
    
End Function

Private Function LoadOrdersFromTable(ws As Worksheet, tableName As String) As Object

    Logger.LogInfo "Loading Mrp Context Orders ", "Services_MrpContextLoader.LoadOrdersFromTable"
    
    Dim tbl As ListObject
    Dim row As ListRow
    Dim order As Models_OrderEntity
     
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    Dim sOrderStatus As String
    Dim tOrderStatus As OrderStatus
    Dim sElementType As String
    Dim tElementType As ElementType
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        Set order = New Models_OrderEntity
        
        ' Map columns to properties
        'order.OrderStatus = row.Range.Cells(1, tbl.ListColumns(COL_ORDER_STATUS).Index).value
        sOrderStatus = GetStringValue(row, tbl, COL_ORDER_STATUS)
        If (Not TryParseOrderStatus(sOrderStatus, tOrderStatus)) Then
            Logger.LogError "Cannot parse Order Status '" & sOrderStatus & " for order.", "Services_MrpContextLoader.LoadOrdersFromTable"
            Err.Raise ERR_INVALID_INPUT, "Services_MrpContextLoader.LoadOrdersFromTable", "Cannot parse Order Status '" & sOrderStatus & " for order."
        End If
        
        ' Filter on order statuses that are planning relevant
        If (IsValidOrderStatus(tOrderStatus)) Then
            order.OrderStatus = tOrderStatus
            order.Id = GetStringValue(row, tbl, COL_ORDER_ID)
            order.ResourceId = GetStringValue(row, tbl, COL_RESOURCE_ID)
            order.ProductId = GetStringValue(row, tbl, COL_PRODUCT_ID)
            order.GrossQuantity = GetDoubleValue(row, tbl, COL_GROSS_QUANTITY, 0)
            order.NetQuantity = GetDoubleValue(row, tbl, COL_NET_QUANTITY, 0)
            order.StartTimeFirstPiece = GetDateValue(row, tbl, COL_PLANNED_START_TIME)
            order.EndTimeFirstPiece = GetDateValue(row, tbl, COL_PLANNED_END_TIME)
            order.StartTimeLastPiece = GetDateValue(row, tbl, COL_LAST_PLANNED_START_TIME)
            order.EndTimeLastPiece = GetDateValue(row, tbl, COL_LAST_PLANNED_END_TIME)
            order.DueTime = GetDateValue(row, tbl, COL_DUE_TIME)
            
            sElementType = GetStringValue(row, tbl, COL_ELEMENT_TYPE)
            If (Not TryParseElementType(sElementType, tElementType)) Then
                Logger.LogError "Cannot parse ElementType " & sElementType & " for order.", "Services_MrpContextLoader.LoadOrdersFromTable"
                Err.Raise ERR_INVALID_INPUT, "Services_MrpContextLoader.LoadOrdersFromTable", "Cannot parse ElementType " & sElementType & " for order."
            End If
            order.ElementType = tElementType
            ' Check if ProductId already exists in dictionary
            If Not dict.Exists(order.ProductId) Then
                dict.Add order.ProductId, New Collection
            End If
            dict(order.ProductId).Add order
        End If
    Next row
    
    Set LoadOrdersFromTable = dict
    
End Function

Private Function IsValidOrderStatus(status As OrderStatus) As Boolean
    
    Select Case status
        Case OrderStatus_Ongoing:   IsValidOrderStatus = True
        Case OrderStatus_Released:  IsValidOrderStatus = True
        Case OrderStatus_Firmed:    IsValidOrderStatus = True
        Case Else:                  IsValidOrderStatus = False
    End Select
    
End Function

Private Function LoadInventoryFromTable(ws As Worksheet, tableName As String) As Object

    Logger.LogInfo "Loading Mrp Context Inventory ", "Services_MrpContextLoader.LoadInventoryFromTable"

    Dim tbl As ListObject
    Dim row As ListRow
    Dim pId As String
    Dim qty As Double
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        ' Map columns to properties
        pId = GetStringValue(row, tbl, COL_PRODUCT_ID)
        qty = GetDoubleValue(row, tbl, COL_QUANTITY, 0)
        dict(pId) = qty
    Next row
    
    Set LoadInventoryFromTable = dict
    
End Function

Private Function LoadBillOfMaterialsFromTable(ws As Worksheet, tableName As String) As Object
    
    Logger.LogInfo "Loading Mrp Context BillOfMaterials ", "Services_MrpContextLoader.LoadBillOfMaterialsFromTable"
    
    Dim bFactory As New Factories_BomFactory
    
    Dim tbl As ListObject
    Dim row As ListRow
    Dim header As Models_BomHeaderEntity
    Dim item As Models_BomItemEntity
     
    Dim m_pid As String
    Dim m_compid As String

    Dim m_qty As Double
    Dim m_start As Date
    Dim m_end As Date
    Dim sBomType As String
    Dim tBomType As BomType
    Dim sDemandTimingStrategy As String
    Dim tDemandTimingStrategy As DemandTimingStrategy
     
    Dim headerDict As Object
    Set headerDict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        
        ' Map columns to properties
        m_pid = GetStringValue(row, tbl, COL_PRODUCT_ID)
        m_compid = GetStringValue(row, tbl, COL_COMPONENT_ID)
        m_qty = GetDoubleValue(row, tbl, COL_QUANTITY, 0)
        m_start = GetDateValue(row, tbl, COL_START_TIME, DEFAULT_MINDATE)
        m_end = GetDateValue(row, tbl, COL_END_TIME, DEFAULT_MAXDATE)
        
        
       ' m_comptype = GetStringValue(row, tbl, COL_COMPONENT_TYPE)
        sBomType = GetStringValue(row, tbl, COL_COMPONENT_TYPE)
        
        ' Parse the BomType
        If (Not TryParseBomType(sBomType, tBomType)) Then
            Logger.LogError "Could not parse bom type '" & sBomType & "' for product " & m_pid, "Services_MrpContextLoader.LoadBillOfMaterialsFromTable"
            Err.Raise ERR_INVALID_INPUT, "Services_MrpContextLoader.LoadBillOfMaterialsFromTable", "Could not parse bom type '" & sBomType & "' for product " & m_pid
        End If
        
        ' Parse the DemandTimingStrategy (optional - default to LastPiece if not provided)
        sDemandTimingStrategy = GetStringValue(row, tbl, COL_DEMAND_TIMING_STRATEGY, ENUM_TXT_DEMANDTIMINGSTRATEGY_LASTPIECE)
        If (Not TryParseDemandTimingStrategy(sDemandTimingStrategy, tDemandTimingStrategy)) Then
            Logger.LogWarn "Could not parse demand timing strategy '" & sDemandTimingStrategy & "' for product " & m_pid & ", defaulting to LastPiece", "Services_MrpContextLoader.LoadBillOfMaterialsFromTable"
            tDemandTimingStrategy = DemandTimingStrategy_LastPiece
        End If
        
        ' Check if ProductId already exists in dictionary
        If Not headerDict.Exists(m_pid) Then
            headerDict.Add m_pid, New Models_BomHeaderEntity
        End If
        
        Set item = New Models_BomItemEntity
        item.Initialize m_compid, m_qty, m_start, m_end, tBomType, tDemandTimingStrategy
        headerDict(m_pid).AddItem item

    Next row
    
    Set LoadBillOfMaterialsFromTable = headerDict
    
End Function

' Return the ListObject by name on the worksheet. Returns Nothing if not found.
Public Function GetListObject(ws As Worksheet, tableName As String) As ListObject
    On Error Resume Next
    Set GetListObject = ws.ListObjects(tableName)
    On Error GoTo 0
End Function

' Return the zero-based index of the column within a ListObject, or -1 if not found.
' (Return is 1-based to match ListColumns.Index; use -1 to indicate missing.)
Public Function ColIndex(tbl As ListObject, colName As String) As Long
    Dim lc As ListColumn
    If tbl Is Nothing Then
        ColIndex = -1
        Exit Function
    End If
    For Each lc In tbl.ListColumns
        If StrComp(Trim$(lc.Name), Trim$(colName), vbTextCompare) = 0 Then
            ColIndex = lc.index
            Exit Function
        End If
    Next lc
    ColIndex = -1
End Function

' Get value from a ListRow by column name. Returns Empty if table or column missing.
Public Function RowValueByName(row As ListRow, tbl As ListObject, colName As String) As Variant
    Dim idx As Long
    idx = ColIndex(tbl, colName)
    If idx = -1 Then
        RowValueByName = Empty
    Else
        RowValueByName = row.Range.Cells(1, idx).value
    End If
End Function

' Typed readers with defaults and safe conversions
Public Function GetStringValue(row As ListRow, tbl As ListObject, colName As String, Optional defaultValue As String = "") As String
    Dim v As Variant
    v = RowValueByName(row, tbl, colName)
    If IsError(v) Or IsEmpty(v) Then
        GetStringValue = defaultValue
    Else
        GetStringValue = Trim(CStr(v))
    End If
End Function

Public Function GetDoubleValue(row As ListRow, tbl As ListObject, colName As String, Optional defaultValue As Double = 0#) As Double
    Dim v As Variant
    v = RowValueByName(row, tbl, colName)
    If IsError(v) Or IsEmpty(v) Then
        GetDoubleValue = defaultValue
    ElseIf IsNumeric(v) Then
        GetDoubleValue = CDbl(v)
    Else
        GetDoubleValue = defaultValue
    End If
End Function

Public Function GetLongValue(row As ListRow, tbl As ListObject, colName As String, Optional defaultValue As Long = 0) As Long
    Dim v As Variant
    v = RowValueByName(row, tbl, colName)
    If IsError(v) Or IsEmpty(v) Then
        GetLongValue = defaultValue
    ElseIf IsNumeric(v) Then
        GetLongValue = CLng(v)
    Else
        GetLongValue = defaultValue
    End If
End Function

Public Function GetDateValue(row As ListRow, tbl As ListObject, colName As String, Optional defaultValue As Date = 0) As Date
    Dim v As Variant
    v = RowValueByName(row, tbl, colName)
    If IsError(v) Or IsEmpty(v) Then
        GetDateValue = defaultValue
    ElseIf IsDate(v) Then
        GetDateValue = CDate(v)
    Else
        ' attempt to parse string date
        On Error Resume Next
        GetDateValue = CDate(v)
        If Err.Number <> 0 Then
            GetDateValue = defaultValue
        End If
        On Error GoTo 0
    End If
End Function

Public Function GetBooleanValue(row As ListRow, tbl As ListObject, colName As String, Optional defaultValue As Boolean = False) As Boolean
    Dim v As Variant
    v = RowValueByName(row, tbl, colName)
    If IsError(v) Or IsEmpty(v) Then
        GetBooleanValue = defaultValue
    ElseIf VarType(v) = vbBoolean Then
        GetBooleanValue = CBool(v)
    Else
        ' treat common text forms
        Select Case LCase$(Trim$(CStr(v)))
            Case "true", "yes", "1", "sure": GetBooleanValue = True
            Case "false", "no", "0", "hell no": GetBooleanValue = False
            Case Else: GetBooleanValue = defaultValue
        End Select
    End If
End Function
