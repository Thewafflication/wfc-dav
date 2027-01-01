VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavRequest"
Option Explicit

' One HTTP request.

Public Method As String
Public Address As String
Public Body As String
Public ContentType As String
Public UserName As String       ' with Password, only for the scheme Digest
Public Password As String
Private names As Collection
Private values As Collection

Private Sub Class_Initialize()
    Set names = New Collection
    Set values = New Collection
End Sub

Public Sub SetHeader(ByVal name As String, ByVal value As String)
    Dim i As Long
    For i = names.Count To 1 Step -1
        If SameName(names(i), name) Then names.Remove i: values.Remove i
    Next
    If value = "" Then Exit Sub
    names.Add name
    values.Add Replace(Replace(value, vbCr, ""), vbLf, "")
End Sub

Public Property Get HeaderCount() As Long
    HeaderCount = names.Count
End Property

Public Property Get HeaderName(ByVal index As Long) As String
    HeaderName = names(index)
End Property

Public Property Get HeaderValue(ByVal index As Long) As String
    HeaderValue = values(index)
End Property
