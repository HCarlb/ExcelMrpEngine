Attribute VB_Name = "Globals"
Option Explicit

'System Policies
Public Const DEFAULT_TIMESTAMP_FORMAT = "yyyy-MM-dd HH:MM:ss"
Public Const DEFAULT_MINDATE As Date = #1/1/2000#
Public Const DEFAULT_MAXDATE As Date = #1/1/2999#

' Logging
Public Logger As ILogger
Public Const LOGGER_TIME_FORMAT = "HH:MM:ss"
Public Const LOGGER_LOGLEVEL = LogLevel.ErrorLevel

' MRP Policies
Public Const MRP_LOWLEVELCODE_MAX_ITERATIONS = 1000
Public Const MRP_ORDER_ROUNDING_DECIMALS = 6        ' Min 0 to Max 6

' Test Texts
Public Const FAIL_TEXT = "#FAIL:"
Public Const PASS_TEXT = "PASS :"

' Sheets
Public Const SHT_PRODUCTS As String = "Products"
Public Const SHT_BOM As String = "Bill of Materials"
Public Const SHT_ORDERS As String = "Orders"
Public Const SHT_CALENDARS As String = "ProductionCalendars"
Public Const SHT_INDEP_DEMANDS As String = "Indep. Demands"
Public Const SHT_BOH As String = "Balance on Hand"
Public Const SHT_RESOURCES As String = "Resources"
Public Const SHT_ROUTING As String = "Routing"
Public Const SHT_OUTPUT_ORDERS As String = "OutputOrders"
Public Const SHT_OUTPUT_DEMANDS As String = "OutputDemands"
Public Const SHT_OUTPUT_CAPAUSAGE As String = "OutputCapacityUsage"
Public Const SHT_OUTPUT_PROJSTOCK As String = "OutputProjStock"

' Table names
Public Const TBL_PRODUCTS As String = "TableProducts"
Public Const TBL_BOM As String = "TableBom"
Public Const TBL_BOH As String = "TableBOH"
Public Const TBL_INDEP_DEMANDS As String = "TableIndepDemands"
Public Const TBL_ORDERS As String = "TableOrders"
Public Const TBL_CALENDARS As String = "TableCalendars"
Public Const TBL_RESOURCES As String = "TableResources"
Public Const TBL_ROUTING As String = "TableRouting"

' Column names
Public Const COL_PRODUCT_ID As String = "ProductId"
Public Const COL_DESCRIPTION As String = "Description"
Public Const COL_LOT_SIZING_METHOD As String = "LotSizingMethod"
Public Const COL_LOT_SIZE As String = "Lotsize"
Public Const COL_PRODUCT_TYPE As String = "ProductType"
Public Const COL_SCRAP_RATE As String = "ScrapRate"
Public Const COL_SAFETY_TIME_OFFSET_SECONDS As String = "SafetyTimeOffsetSeconds"
Public Const COL_SAFETY_STOCK_QUANTITY As String = "SafetyStockQty"
Public Const COL_PROCUREMENT_LEADTIME_SECONDS As String = "ProcurementLeadtimeSeconds"
Public Const COL_LEADTIME_SECONDS As String = "LeadtimeSeconds"  ' For Routing table
Public Const COL_RESOURCE_ID As String = "ResourceId"
Public Const COL_RESOURCE_TYPE As String = "ResourceType"
Public Const COL_PROCESSING_TIME_SECONDS As String = "ProcessingTimeSeconds"
Public Const COL_QUANTITY As String = "Quantity"
Public Const COL_GROSS_QUANTITY As String = "GrossQuantity"
Public Const COL_NET_QUANTITY As String = "NetQuantity"
Public Const COL_DUE_TIME As String = "DueTime"
Public Const COL_ORIGINAL_DEMAND_TYPE As String = "OriginalElementType"
Public Const COL_ORDER_STATUS As String = "OrderStatus"
Public Const COL_ORDER_ID As String = "OrderId"
Public Const COL_PLANNED_START_TIME As String = "StartTimeFirstPiece"
Public Const COL_LAST_PLANNED_START_TIME As String = "StartTimeLastPiece"
Public Const COL_PLANNED_END_TIME As String = "EndTimeLastPiece"
Public Const COL_LAST_PLANNED_END_TIME As String = "EndTimeFirstPiece"
Public Const COL_ELEMENT_TYPE As String = "ElementType"
Public Const COL_COMPONENT_ID As String = "ComponentId"
Public Const COL_COMPONENT_TYPE As String = "ComponentType"
Public Const COL_DEMAND_TIMING_STRATEGY As String = "DemandTimingStrategy"
Public Const COL_START_TIME As String = "StartTime"
Public Const COL_END_TIME As String = "EndTime"
Public Const COL_CAPACITY_USAGE_RATIO As String = "CapacityUsageRatio"
Public Const COL_CUSTOMER_ID As String = "CustomerId"

' Enums
Public Const ENUM_TXT_ELEMENTTYPE_NONE As String = "None"
Public Const ENUM_TXT_ELEMENTTYPE_NEGATIVE_STOCK As String = "Negative Stock Quantity"
Public Const ENUM_TXT_ELEMENTTYPE_SAFETY_STOCK As String = "Safety Stock Quantity"
Public Const ENUM_TXT_ELEMENTTYPE_DEPENDENT_DEMAND As String = "Dependent Demand"
Public Const ENUM_TXT_ELEMENTTYPE_INDEPENDENT_DEMAND As String = "Independent Demand"
Public Const ENUM_TXT_ELEMENTTYPE_PURCHASING_REQUISITION As String = "Purchasing Requisition"
Public Const ENUM_TXT_ELEMENTTYPE_CAPACITY_USAGE As String = "Capacity Usage"
Public Const ENUM_TXT_ELEMENTTYPE_INITIAL_INVENTORY As String = "Initial Inventory"
Public Const ENUM_TXT_ELEMENTTYPE_PLANNED_ORDER As String = "Planned Order"
Public Const ENUM_TXT_ELEMENTTYPE_PRODUCTION_ORDER As String = "Production Order"
Public Const ENUM_TXT_ELEMENTTYPE_PURCHASE_ORDER As String = "Purchase Order"

Public Const ENUM_TXT_ORDERSTATUS_NONE As String = "None"
Public Const ENUM_TXT_ORDERSTATUS_COMPLETED As String = "Completed"
Public Const ENUM_TXT_ORDERSTATUS_ONGOING As String = "Ongoing"
Public Const ENUM_TXT_ORDERSTATUS_RELEASED As String = "Released"
Public Const ENUM_TXT_ORDERSTATUS_FIRMED As String = "Firmed"
Public Const ENUM_TXT_ORDERSTATUS_PLANNED As String = "Planned"

Public Const ENUM_TXT_BOMTYPE_NONE As String = "None"
Public Const ENUM_TXT_BOMTYPE_MBOM As String = "MBOM"
Public Const ENUM_TXT_BOMTYPE_MBOP As String = "MBOP"

Public Const ENUM_TXT_PRODUCTTYPE_NONE As String = "None"
Public Const ENUM_TXT_PRODUCTTYPE_MAKE As String = "Make"
Public Const ENUM_TXT_PRODUCTTYPE_BUY As String = "Buy"

Public Const ENUM_TXT_LOTSIZINGMETHOD_NONE As String = "None"
Public Const ENUM_TXT_LOTSIZINGMETHOD_L4L As String = "L4L"
Public Const ENUM_TXT_LOTSIZINGMETHOD_L4LR As String = "L4LR"
Public Const ENUM_TXT_LOTSIZINGMETHOD_FOQ As String = "FOQ"

Public Const ENUM_TXT_DEMANDTIMINGSTRATEGY_NONE As String = "None"
Public Const ENUM_TXT_DEMANDTIMINGSTRATEGY_FIRSTPIECE As String = "FirstPiece"
Public Const ENUM_TXT_DEMANDTIMINGSTRATEGY_LASTPIECE As String = "LastPiece"

' Errors
Public Const ERR_INVALID_INPUT As Long = vbObjectError + 1000
Public Const ERR_FILE_NOT_FOUND As Long = vbObjectError + 1001
Public Const ERR_DIVIDE_BY_ZERO As Long = vbObjectError + 1002
Public Const ERR_DATA_NOT_FOUND As Long = vbObjectError + 1003
Public Const ERR_MAX_LOOP_ITERATIONS As Long = vbObjectError + 1004
Public Const ERR_NEGATIVE_VALUE As Long = vbObjectError + 1005
Public Const ERR_VALUE_OUTSIDE_BOUNDS As Long = vbObjectError + 1006
Public Const ERR_INVALID_PROCUREMEN_TYPE As Long = vbObjectError + 1007
Public Const ERR_NULL_OR_EMPTY_RESULT As Long = vbObjectError + 1008

' Test Errors from 2000 ->
Public Const ERR_TEST_ASSERT_ERROR As Long = vbObjectError + 2000





