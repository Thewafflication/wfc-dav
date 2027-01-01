VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavResponse"
Option Explicit

' The answer to a request. Status is 0 when there was none; Problem says why.

Public Status As Long
Public StatusText As String
Public Problem As String
Public BadCertificate As Boolean
Public Headers As String        ' as received, one in each line
Public Address As String        ' where the answer came from in the end
Private held() As Byte
Private heldSize As Long

Private Sub Class_Initialize()
    ReDim held(0 To 0)
End Sub

Public Sub SetBody(bytes() As Byte, ByVal size As Long)
    held = bytes
    heldSize = size
End Sub

Public Property Get Size() As Long
    Size = heldSize
End Property

Public Function Bytes() As Byte()
    Bytes = held
End Function

Public Function Text() As String
    Text = Utf8Text(held, 0, heldSize)
End Function

' The values of a header, from each line that has it, with line feeds between.
Public Function Header(ByVal name As String) As String
    Dim one As Variant, at As Long
    For Each one In Split(Replace(Headers, vbCr, ""), vbLf)
        at = InStr(one, ":")
        If at > 1 Then
            If SameName(Trim$(Left$(one, at - 1)), name) Then
                If Header <> "" Then Header = Header & vbLf
                Header = Header & Trim$(Mid$(one, at + 1))
            End If
        End If
    Next
End Function

Public Property Get Succeeded() As Boolean
    Succeeded = Status >= 200 And Status < 300
End Property
