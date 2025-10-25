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
    
    Set ctx.Products = LoadProductsFromTable(wb.Sheets("Products"), "TableProducts")
    Set ctx.Resources = LoadResourcesFromTable(wb.Sheets("Resources"), "TableResources")
    Set ctx.Boms = LoadBillOfMaterialsFromTable(wb.Sheets("Bill of Materials"), "TableBOM")
    Set ctx.Routings = LoadRoutingFromTable(wb.Sheets("Routing"), "TableRouting")
    Set ctx.Inventories = LoadInventoryFromTable(wb.Sheets("Balance on Hand"), "TableBOH")
    Set ctx.Demands = LoadDemandsFromTable(wb.Sheets("Indep. Demands"), "TableIndepDemands")
    Set ctx.Orders = LoadOrdersFromTable(wb.Sheets("Orders"), "TableOrders")
    
    Set Load = ctx

     Logger.LogDebug "Load of Mrp Context is Completed", "Services_MrpContextLoader.Load"

End Function

Private Function LoadProductsFromTable(ws As Worksheet, tableName As String) As Object

    Logger.LogInfo "Loading Mrp Context Products ", "Services_MrpContextLoader.LoadProductsFromTable"

    Dim tbl As ListObject
    Dim row As ListRow
    Dim pid As String
    Dim Product As Models_ProductEntity
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        ' Map columns to properties
        Set Product = New Models_ProductEntity
        Product.id = row.Range.Cells(1, tbl.ListColumns("ProductId").Index).value
        Product.Description = row.Range.Cells(1, tbl.ListColumns("Description").Index).value
        Product.LotSizingMethod = row.Range.Cells(1, tbl.ListColumns("LotSizingMethod").Index).value
        Product.LotSize = row.Range.Cells(1, tbl.ListColumns("Lotsize").Index).value
        Product.ProductType = row.Range.Cells(1, tbl.ListColumns("ProductType").Index).value
        Product.ScrapRate = row.Range.Cells(1, tbl.ListColumns("ScrapRate").Index).value
        Product.SafetyTimeOffsetSeconds = row.Range.Cells(1, tbl.ListColumns("SafetyTimeOffsetSeconds").Index).value
        Product.LeadtimeSeconds = row.Range.Cells(1, tbl.ListColumns("LeadtimeSeconds").Index).value
        
        Set dict(Product.id) = Product
    Next row
    
    Set LoadProductsFromTable = dict
    
End Function

Private Function LoadResourcesFromTable(ws As Worksheet, tableName As String) As Object

    Logger.LogInfo "Loading Mrp Context Resource ", "Services_MrpContextLoader.LoadResourcesFromTable"

    Dim tbl As ListObject
    Dim row As ListRow
    Dim pid As String
    Dim m_resource As Models_ResourceEntity
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        ' Map columns to properties
        Set m_resource = New Models_ResourceEntity
        m_resource.id = row.Range.Cells(1, tbl.ListColumns("ResourceId").Index).value
        m_resource.Description = row.Range.Cells(1, tbl.ListColumns("Description").Index).value
        m_resource.ResourceType = row.Range.Cells(1, tbl.ListColumns("ResourceType").Index).value
        Set dict(m_resource.id) = m_resource
    Next row
    
    Set LoadResourcesFromTable = dict
    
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
        Demand.productId = row.Range.Cells(1, tbl.ListColumns("ProductId").Index).value
        Demand.Quantity = row.Range.Cells(1, tbl.ListColumns("Quantity").Index).value
        Demand.DueTime = row.Range.Cells(1, tbl.ListColumns("DueTime").Index).value
        Demand.OriginalDemandType = row.Range.Cells(1, tbl.ListColumns("OriginalDemandType").Index).value
        Demand.DemandType = "Independent Demand"

        ' Check if ProductId already exists in dictionary
        If Not dict.Exists(Demand.productId) Then
            dict.Add Demand.productId, New Collection
        End If
        dict(Demand.productId).Add Demand
        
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
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        Set order = New Models_OrderEntity
        
        ' Map columns to properties
        order.OrderStatus = row.Range.Cells(1, tbl.ListColumns("OrderStatus").Index).value
        
        ' Filter on order statuses that are planning relevant
        If (order.OrderStatus = "Ongoing" Or _
            order.OrderStatus = "Released" Or _
            order.OrderStatus = "Firmed") Then
        
            order.id = row.Range.Cells(1, tbl.ListColumns("OrderId").Index).value
            order.WorkcenterId = row.Range.Cells(1, tbl.ListColumns("WorkcenterId").Index).value
            order.productId = row.Range.Cells(1, tbl.ListColumns("ProductId").Index).value
            order.Quantity = row.Range.Cells(1, tbl.ListColumns("Quantity").Index).value
            order.PlannedStartTime = row.Range.Cells(1, tbl.ListColumns("PlannedStartTime").Index).value
            order.PlannedEndTime = row.Range.Cells(1, tbl.ListColumns("PlannedEndTime").Index).value
            order.DueTime = row.Range.Cells(1, tbl.ListColumns("DueTime").Index).value
            order.OrderType = row.Range.Cells(1, tbl.ListColumns("OrderType").Index).value
        
            ' Check if ProductId already exists in dictionary
            If Not dict.Exists(order.productId) Then
                dict.Add order.productId, New Collection
            End If
            dict(order.productId).Add order
        End If
    Next row
    
    Set LoadOrdersFromTable = dict
    
End Function

Private Function LoadInventoryFromTable(ws As Worksheet, tableName As String) As Object

    Logger.LogInfo "Loading Mrp Context Inventory ", "Services_MrpContextLoader.LoadInventoryFromTable"

    Dim tbl As ListObject
    Dim row As ListRow
    Dim pid As String
    Dim qty As Double
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        ' Map columns to properties
        pid = row.Range.Cells(1, tbl.ListColumns("ProductId").Index).value
        qty = row.Range.Cells(1, tbl.ListColumns("Quantity").Index).value
        dict(pid) = qty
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
    Dim m_comptype As String
    Dim m_qty As Double
    Dim m_start As Date
    Dim m_end As Date
     
    Dim headerDict As Object
    Set headerDict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    
    ' Loop through each row in the table
    For Each row In tbl.ListRows
        
        ' Map columns to properties
        m_pid = row.Range.Cells(1, tbl.ListColumns("ProductId").Index).value
        m_compid = row.Range.Cells(1, tbl.ListColumns("ComponentId").Index).value
        m_comptype = row.Range.Cells(1, tbl.ListColumns("ComponentType").Index).value
        m_qty = row.Range.Cells(1, tbl.ListColumns("Quantity").Index).value
        m_start = row.Range.Cells(1, tbl.ListColumns("StartTime").Index).value
        m_end = row.Range.Cells(1, tbl.ListColumns("EndTime").Index).value
        
        ' Check if ProductId already exists in dictionary
        If Not headerDict.Exists(m_pid) Then
            headerDict.Add m_pid, New Models_BomHeaderEntity
        End If
        
        Set item = New Models_BomItemEntity
        item.Initialize m_compid, m_qty, m_start, m_end, m_comptype
        headerDict(m_pid).AddItem item

    Next row
    
    Set LoadBillOfMaterialsFromTable = headerDict
    
End Function

Private Function LoadRoutingFromTable(ws As Worksheet, tableName As String) As Object
    
    Logger.LogInfo "Loading Mrp Context Routing ", "Services_MrpContextLoader.LoadRoutingFromTable"
        
    Dim tbl As ListObject
    Dim row As ListRow
    Dim route As Models_RoutingEntity
    
    Dim m_pid As String
    Dim m_wid As String
    Dim m_ratio As Double
    Dim m_lts As Long
    Dim m_start As Date
    Dim m_end As Date
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Get the table
    Set tbl = ws.ListObjects(tableName)
    For Each row In tbl.ListRows
        ' Map columns to properties
        m_pid = row.Range.Cells(1, tbl.ListColumns("ProductId").Index).value
        m_wid = row.Range.Cells(1, tbl.ListColumns("WorkcenterId").Index).value
        m_ratio = row.Range.Cells(1, tbl.ListColumns("CapacityUsageRatio").Index).value
        m_start = row.Range.Cells(1, tbl.ListColumns("StartTime").Index).value
        m_end = row.Range.Cells(1, tbl.ListColumns("EndTime").Index).value
        
        ' Check if ProductId already exists in dictionary
        If Not dict.Exists(m_pid) Then
            dict.Add m_pid, New Collection
        End If
        
        Set route = New Models_RoutingEntity
        route.Initialize m_pid, m_wid, m_lts, m_ratio, m_start, m_end
        dict(m_pid).Add route
        
    Next row
    
    Set LoadRoutingFromTable = dict
    
End Function


