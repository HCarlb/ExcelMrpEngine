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
    outputArray(1, 2) = "ElementType"
    outputArray(1, 3) = "Quantity"
    outputArray(1, 4) = "DueTime"
    outputArray(1, 5) = "Pegged OrderId"
    outputArray(1, 6) = "MrpExecutionTime"
    
    ' Fill array with data
    row = 2
    For Each key In result.Context.Demands.Keys
        Set demCol = result.Context.Demands(key)
        For Each dem In demCol
            outputArray(row, 1) = dem.ProductId
            outputArray(row, 2) = ElementTypeToString(dem.ElementType)
            outputArray(row, 3) = dem.Quantity
            outputArray(row, 4) = dem.DueTime
            outputArray(row, 5) = dem.Reference
            outputArray(row, 6) = result.Context.MrpExecutionTime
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
    outputArray(1, 2) = "ElementType"
    outputArray(1, 3) = "CapacityUsage"
    outputArray(1, 4) = "TimeOfUsage"
    outputArray(1, 5) = "Pegged OrderId"
    outputArray(1, 6) = "MrpExecutionTime"
    
    ' Fill array with data
    row = 2
    For Each key In result.Context.CapacityDemands.Keys
        Set demCol = result.Context.CapacityDemands(key)
        For Each dem In demCol
            outputArray(row, 1) = dem.ProductId
            outputArray(row, 2) = ElementTypeToString(dem.ElementType)
            outputArray(row, 3) = dem.Quantity
            outputArray(row, 4) = dem.DueTime
            outputArray(row, 5) = dem.Reference
            outputArray(row, 6) = result.Context.MrpExecutionTime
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
    ReDim outputArray(1 To totalRows + 1, 1 To 13) ' +1 for header row
    
    ' Set headers
    outputArray(1, 1) = "ResourceId"
    outputArray(1, 2) = "ProductId"
    outputArray(1, 3) = "ElementType"
    outputArray(1, 4) = "OrderStatus"
    outputArray(1, 5) = "GrossQuantity"
    outputArray(1, 6) = "NetQuantity"
    outputArray(1, 7) = "StartTimeLastPiece"
    outputArray(1, 8) = "StartTimeFirstPiece"
    outputArray(1, 9) = "EndTimeLastPiece"
    outputArray(1, 10) = "EndTimeFirstPiece"
    outputArray(1, 11) = "DueTime"
    outputArray(1, 12) = "OrderId"
    outputArray(1, 13) = "MrpExecutionTime"
        
    ' Fill array with data
    row = 2
    For Each key In result.Context.Orders.Keys
        Set ordCol = result.Context.Orders(key)
        For Each ord In ordCol
            outputArray(row, 1) = ord.ResourceId
            outputArray(row, 2) = ord.ProductId
            outputArray(row, 3) = ElementTypeToString(ord.ElementType)
            outputArray(row, 4) = OrderStatusToString(ord.OrderStatus)
            outputArray(row, 5) = ord.GrossQuantity
            outputArray(row, 6) = ord.NetQuantity
            outputArray(row, 7) = ord.StartTimeLastPiece
            outputArray(row, 8) = ord.StartTimeFirstPiece
            outputArray(row, 9) = ord.EndTimeLastPiece
            outputArray(row, 10) = ord.EndTimeFirstPiece
            outputArray(row, 11) = ord.DueTime
            outputArray(row, 12) = ord.Id
            outputArray(row, 13) = result.Context.MrpExecutionTime
            row = row + 1
        Next ord
    Next key
    
    ' Clear worksheet and write array all at once
    ws.Cells.ClearContents
    ws.Range(ws.Cells(1, 1), ws.Cells(totalRows + 1, 13)).value = outputArray

End Sub

Public Sub ProjectedStockWriter(ws As Worksheet, result As Models_MrpEngineResult)
    
    Logger.LogInfo "Writing Mrp Events to WS: " & ws.Name, "Services_SheetWriter.ProjectedStockWriter"
    
    Dim row As Long
    Dim key As Variant
    
    Dim evtCol As Collection
    Dim evt As Models_MrpEventEntity
    
    ' First, count total rows needed
    Dim totalRows As Long
    totalRows = 0
    For Each key In result.Context.MrpEvents.Keys
        Set evtCol = result.Context.MrpEvents(key)
        totalRows = totalRows + evtCol.Count
    Next key
    
    ' Create array to hold all data
    Dim outputArray() As Variant
    ReDim outputArray(1 To totalRows + 1, 1 To 6) ' +1 for header row
    
    ' Set headers
    outputArray(1, 1) = "ProductId"
    outputArray(1, 2) = "ElementType"
    outputArray(1, 3) = "Time"
    outputArray(1, 4) = "Quantity"
    outputArray(1, 5) = "ProjectedStock"
    outputArray(1, 6) = "MrpExecutionTime"
        
    ' Fill array with data
    row = 2
    For Each key In result.Context.MrpEvents.Keys
        Set evtCol = result.Context.MrpEvents(key)
        For Each evt In evtCol
            outputArray(row, 1) = evt.Product.Id
            outputArray(row, 2) = ElementTypeToString(evt.ElementType)
            outputArray(row, 3) = evt.EventTime
            outputArray(row, 4) = evt.Quantity
            outputArray(row, 5) = evt.ProjectedStock
            outputArray(row, 6) = result.Context.MrpExecutionTime
            row = row + 1
        Next evt
    Next key
    
    ' Clear worksheet and write array all at once
    ws.Cells.ClearContents
    ws.Range(ws.Cells(1, 1), ws.Cells(totalRows + 1, 6)).value = outputArray

End Sub
