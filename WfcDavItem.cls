VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavItem"
Option Explicit

' One item of a collection, as the store of the program and WfcDavSync know it.

Public Id As String             ' the name that the store gave it
Public Path As String           ' its path on the server, "" while it is new
Public ETag As String           ' the server's version that we have, "" for none
Public Changed As Boolean       ' changed here since then
Public Deleted As Boolean       ' deleted here, and the server does not know yet
Public Revision As Long         ' count this up with each change here
