Attribute VB_Name = "Policies_System"
Option Explicit

' System Policies
Public Const DEFAULT_TIMESTAMP_FORMAT = "yyyy-MM-dd HH:MM:ss"
Public Const DEFAULT_MINDATE As Date = #1/1/2000#
Public Const DEFAULT_MAXDATE As Date = #1/1/2999#

' Logging
Public Logger As ILogger
Public Const LOGGER_TIME_FORMAT = "HH:MM:ss"
Public Const LOGGER_LOGLEVEL = LogLevel.ErrorLevel