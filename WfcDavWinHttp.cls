VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavWinHttp"
Option Explicit
Implements WfcDavTransport

' HTTP and HTTPS with WinHTTP, through its COM object. It checks certificates
' with the store of Windows. SslErrorIgnoreFlags exists there and must never
' be set here.

Private lively As Boolean
Private cancelled As Boolean

Private Sub WfcDavTransport_Cancel()
    cancelled = True
End Sub

Private Property Let WfcDavTransport_WaitLively(ByVal value As Boolean)
    lively = value
End Property

Private Function WfcDavTransport_Send(ByVal request As WfcDavRequest) As WfcDavResponse
    Dim http As Object, answer As New WfcDavResponse, bytes() As Byte, i As Long, size As Long
    Set WfcDavTransport_Send = answer
    answer.Address = request.Address
    cancelled = False
    On Error GoTo Failed
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 15000, 15000, 60000, 120000
    http.Open request.Method, request.Address, True
    http.Option(6) = False          ' EnableRedirects
    http.Option(0) = "wfc-dav/0.1"  ' UserAgentString
    http.SetAutoLogonPolicy 2       ' never the Windows password by itself
    For i = 1 To request.HeaderCount
        http.SetRequestHeader request.HeaderName(i), request.HeaderValue(i)
    Next
    If request.UserName <> "" Then http.SetCredentials request.UserName, request.Password, 0
    If request.Body = "" Then
        http.Send
    Else
        http.SetRequestHeader "Content-Type", request.ContentType
        bytes = Utf8Bytes(request.Body)
        http.Send bytes
    End If
    If lively Then
        Do Until http.WaitForResponse(0)
            DoEvents
            If cancelled Then
                http.Abort
                answer.Problem = "Cancelled."
                Exit Function
            End If
            Rest 10
        Loop
    Else
        http.WaitForResponse
    End If
    answer.Headers = http.GetAllResponseHeaders()
    answer.StatusText = http.StatusText
    size = BodySize(http, bytes)
    If size > 0 Then answer.SetBody bytes, size
    answer.Status = http.Status
    Exit Function
Failed:
    answer.Status = 0
    TellProblem answer, Err.Number, Err.Description
End Function

Private Function BodySize(ByVal http As Object, bytes() As Byte) As Long
    On Error GoTo Nothing_
    bytes = http.ResponseBody
    BodySize = UBound(bytes) + 1
Nothing_:
End Function

Private Sub TellProblem(ByVal answer As WfcDavResponse, ByVal number As Long, ByVal description As String)
    ' The errors of WinHTTP are 12000 and more, as HRESULT &H80072EE0 and more.
    Select Case number And &HFFFF&
        Case 12002: answer.Problem = "The server did not answer in time."
        Case 12007: answer.Problem = "There is no server of this name, or this PC is not connected."
        Case 12029: answer.Problem = "The server cannot be reached."
        Case 12030, 12152: answer.Problem = "The server ended the connection."
        Case 12037, 12038, 12044, 12045, 12057, 12157, 12169, 12170, 12175, 12179
            answer.BadCertificate = (number And &HFFFF&) <> 12044
            answer.Problem = "The server has no certificate that Windows trusts, so nothing was sent to it."
            If (number And &HFFFF&) = 12037 Then answer.Problem = "The certificate of the server has expired or is not valid yet. Nothing was sent to it."
            If (number And &HFFFF&) = 12038 Then answer.Problem = "The certificate of the server is for another name. Nothing was sent to it."
            If (number And &HFFFF&) = 12044 Then answer.Problem = "The server wants a certificate of the user, which is not supported."
        Case Else
            answer.Problem = Trim$(Replace(Replace(description, vbCr, ""), vbLf, " "))
            If answer.Problem = "" Then answer.Problem = "The connection failed (" & Hex$(number) & ")."
    End Select
End Sub
