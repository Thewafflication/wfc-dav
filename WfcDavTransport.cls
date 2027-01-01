VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavTransport"
Option Explicit

' Interface: sends one HTTP request and waits for its answer. An
' implementation
'
' - checks the certificate of an https server and refuses a bad one, always;
' - follows no redirects and sends no credentials that the request does not
'   have: WfcDavClient decides on both;
' - lets the windows of the program live while it waits, when WaitLively is
'   set, and gives up when Cancel was called.

Public Function Send(ByVal request As WfcDavRequest) As WfcDavResponse
End Function

Public Property Let WaitLively(ByVal value As Boolean)
End Property

Public Sub Cancel()
End Sub
