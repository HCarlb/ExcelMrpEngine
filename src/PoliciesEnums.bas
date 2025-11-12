Attribute VB_Name = "PoliciesEnums"
Option Explicit

' Enums (text representations)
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
