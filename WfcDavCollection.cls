VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavCollection"
Option Explicit

' An address book or a calendar on a server.

Public Address As String
Public DisplayName As String
Public Description As String
Public ReadOnly As Boolean
Public MostBytes As Double      ' the largest item that it takes; 0: not told
Public Versions As String       ' of its format, such as " 3.0 4.0 "
Public Components As String     ' of a calendar, such as " VEVENT VTODO "
