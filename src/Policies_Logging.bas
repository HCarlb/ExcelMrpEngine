Attribute VB_Name = "Policies_Logging"
Option Explicit

' Logging
Public Logger As ILogger
Public Const LOGGER_TIME_FORMAT = "HH:MM:ss"
Public Const LOGGER_LOGLEVEL = LogLevel.ErrorLevel
