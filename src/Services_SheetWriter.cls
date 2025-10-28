VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Services_SheetWriter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub DemandWriter(ws As Worksheet, result As Models_MrpEngineResult)
    
    Logger.LogInfo "Writing Mrp Result Demands to WS: " & ws.Name, "Services_SheetWriter.DemandWriter"
    
    Dim row As Long
    Dim key As Variant
    
    Dim demCol As Collection
    Dim dem As Models_DemandEntity
    
    ' First, count total rows needed
    Dim totalRows As Long
    totalRows = 0
    For Each key In result.Context.Demands.Keys
        Set demCol = result.Context.Demands(key)
        totalRows = totalRows + demCol.Count
    Next key
    
    ' Create array to hold all data
    Dim outputArray() As Variant
    ReDim outputArray(1 To totalRows + 1, 1 To 6) ' +1 for header row
    
    ' Set headers
    outputArray(1, 1) = "ProductId"
    outputArray(1, 2) = "DemandType"
    outputArray(1, 3) = "Quantity"
    outputArray(1, 4) = "DueTime"
    outputArray(1, 5) = "Pegged OrderId"
    outputArray(1, 6) = "MrpExecutionTime"
    
    ' Fill array with data
    row = 2
    For Each key In result.Context.Demands.Keys
        Set demCol = result.Context.Demands(key)
        For Each dem In demCol
            outputArray(row, 1) = dem.productId
            outputArray(row, 2) = dem.DemandType
            outputArray(row, 3) = dem.Quantity
            outputArray(row, 4) = dem.DueTime
            outputArray(row, 5) = dem.Reference
            outputArray(row, 6) = result.ExecutionTime
            row = row + 1
        Next dem
    Next key
    
    ' Clear worksheet and write array all at once
    ws.Cells.ClearContents
    ws.Range(ws.Cells(1, 1), ws.Cells(totalRows + 1, 6)).value = outputArray

End Sub
Public Sub CapacityUsageWriter(ws As Worksheet, result As Models_MrpEngineResult)
    
    Logger.LogInfo "Writing Mrp Result CapacityUsage to WS: " & ws.Name, "Services_SheetWriter.CapacityUsageWriter"
    
    Dim row As Long
    Dim key As Variant
    
    Dim demCol As Collection
    Dim dem As Models_DemandEntity
    
    ' First, count total rows needed
    Dim totalRows As Long
    totalRows = 0
    For Each key In result.Context.CapacityDemands.Keys
        Set demCol = result.Context.CapacityDemands(key)
        totalRows = totalRows + demCol.Count
    Next key
    
    ' Create array to hold all data
    Dim outputArray() As Variant
    ReDim outputArray(1 To totalRows + 1, 1 To 6) ' +1 for header row
    
    ' Set headers
    outputArray(1, 1) = "ResourceId"
    outputArray(1, 2) = "DemandType"
    outputArray(1, 3) = "CapacityUsage"
    outputArray(1, 4) = "TimeOfUsage"
    outputArray(1, 5) = "Pegged OrderId"
    outputArray(1, 6) = "MrpExecutionTime"
    
    ' Fill array with data
    row = 2
    For Each key In result.Context.CapacityDemands.Keys
        Set demCol = result.Context.CapacityDemands(key)
        For Each dem In demCol
            outputArray(row, 1) = dem.productId
            outputArray(row, 2) = dem.DemandType
            outputArray(row, 3) = dem.Quantity
            outputArray(row, 4) = dem.DueTime
            outputArray(row, 5) = dem.Reference
            outputArray(row, 6) = result.ExecutionTime
            row = row + 1
        Next dem
    Next key
    
    ' Clear worksheet and write array all at once
    ws.Cells.ClearContents
    ws.Range(ws.Cells(1, 1), ws.Cells(totalRows + 1, 6)).value = outputArray

End Sub
Public Sub OrderWriter(ws As Worksheet, result As Models_MrpEngineResult)
    
    Logger.LogInfo "Writing Mrp Result Orders to WS: " & ws.Name, "Services_SheetWriter.OrderWriter"
    
    Dim row As Long
    Dim key As Variant
    
    Dim ordCol As Collection
    Dim ord As Models_OrderEntity
    
    ' First, count total rows needed
    Dim totalRows As Long
    totalRows = 0
    For Each key In result.Context.Orders.Keys
        Set ordCol = result.Context.Orders(key)
        totalRows = totalRows + ordCol.Count
    Next key
    
    ' Create array to hold all data
    Dim outputArray() As Variant
    ReDim outputArray(1 To totalRows + 1, 1 To 10) ' +1 for header row
    
    ' Set headers
    outputArray(1, 1) = "WorkcenterId"
    outputArray(1, 2) = "ProductId"
    outputArray(1, 3) = "OrderType"
    outputArray(1, 4) = "OrderStatus"
    outputArray(1, 5) = "Quantity"
    outputArray(1, 6) = "PlannedStartTime"
    outputArray(1, 7) = "PlannedEndTime"
    outputArray(1, 8) = "DueTime"
    outputArray(1, 9) = "OrderId"
    outputArray(1, 10) = "MrpExecutionTime"
        
    ' Fill array with data
    row = 2
    For Each key In result.Context.Orders.Keys
        Set ordCol = result.Context.Orders(key)
        For Each ord In ordCol
            outputArray(row, 1) = ord.WorkcenterId
            outputArray(row, 2) = ord.productId
            outputArray(row, 3) = ord.OrderType
            outputArray(row, 4) = ord.OrderStatus
            outputArray(row, 5) = ord.Quantity
            outputArray(row, 6) = ord.PlannedStartTime
            outputArray(row, 7) = ord.PlannedEndTime
            outputArray(row, 8) = ord.DueTime
            outputArray(row, 9) = ord.id
            outputArray(row, 10) = result.ExecutionTime
            row = row + 1
        Next ord
    Next key
    
    ' Clear worksheet and write array all at once
    ws.Cells.ClearContents
    ws.Range(ws.Cells(1, 1), ws.Cells(totalRows + 1, 10)).value = outputArray

End Sub
