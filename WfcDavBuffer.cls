VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavBuffer"
Option Explicit

' UTF-8 bytes that grow at the end: for texts put together from many pieces.

Private held() As Byte
Private used As Long

Private Sub Class_Initialize()
    ReDim held(0 To 4095)
End Sub

Public Property Get Size() As Long
    Size = used
End Property

Public Sub Add(ByVal text As String)
    Dim bytes() As Byte
    If text = "" Then Exit Sub
    bytes = Utf8Bytes(text)
    AddBytes bytes, 0, UBound(bytes) + 1
End Sub

Public Sub AddBytes(bytes() As Byte, ByVal first As Long, ByVal count As Long)
    Dim i As Long, room As Long
    If count <= 0 Then Exit Sub
    If used + count > UBound(held) + 1 Then
        room = (UBound(held) + 1) * 2
        If room < used + count Then room = used + count
        ReDim Preserve held(0 To room - 1)
    End If
    For i = 0 To count - 1
        held(used + i) = bytes(first + i)
    Next
    used = used + count
End Sub

Public Sub AddByte(ByVal value As Byte)
    If used > UBound(held) Then ReDim Preserve held(0 To used * 2 - 1)
    held(used) = value
    used = used + 1
End Sub

' The bytes so far; one byte when there is none (see Size).
Public Function Bytes() As Byte()
    Dim out() As Byte
    out = held
    If used = 0 Then ReDim Preserve out(0 To 0) Else ReDim Preserve out(0 To used - 1)
    Bytes = out
End Function

Public Function Text() As String
    Text = Utf8Text(held, 0, used)
End Function

Public Sub Clear()
    used = 0
End Sub
