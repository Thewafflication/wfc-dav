VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FakeTransport"
Option Explicit
Implements WfcDavTransport

' Answers without a network, and writes down what it was asked.

Public Asked As String          ' "MKCOL host+password MKCALENDAR host ..."
Public Answers As String        ' "405 201": one after another
Public Location As String

Private Function WfcDavTransport_Send(ByVal request As WfcDavRequest) As WfcDavResponse
    Dim answer As New WfcDavResponse, i As Long, protocol As String, host As String, port As Long, path As String
    SplitAddress request.Address, protocol, host, port, path
    Asked = Trim$(Asked & " " & request.Method & " " & host)
    For i = 1 To request.HeaderCount
        If SameName(request.HeaderName(i), "Authorization") Then Asked = Asked & "+password"
    Next
    answer.Status = Split(Answers & " ", " ")(0)
    Answers = Mid$(Answers, 5)
    answer.Address = request.Address
    If answer.Status = 401 Then answer.Headers = "WWW-Authenticate: Basic realm=""x"""
    If answer.Status = 301 Then answer.Headers = "Location: " & Location
    Set WfcDavTransport_Send = answer
End Function

Private Property Let WfcDavTransport_WaitLively(ByVal value As Boolean)
End Property

Private Sub WfcDavTransport_Cancel()
End Sub
