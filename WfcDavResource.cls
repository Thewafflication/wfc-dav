VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavResource"
Option Explicit

' What a multistatus answer says of one address: its properties, or that it is
' gone (Status 404).

Public Address As String        ' in full
Public Path As String           ' its path in one spelling, to compare with
Public Status As Long           ' 0 unless the answer is only a status
Public Properties As WfcDavNode ' those that were found; each is a child
Public Error As WfcDavNode

Private Sub Class_Initialize()
    Set Properties = New WfcDavNode
End Sub

' Without the W/ that web servers in front put there: If-Match wants it plain.
Public Property Get ETag() As String
    ETag = Trim$(Properties.ChildText("DAV:", "getetag"))
    If Left$(ETag, 2) = "W/" Then ETag = Mid$(ETag, 3)
End Property

Public Property Get IsCollection() As Boolean
    Dim kind As WfcDavNode
    Set kind = Properties.Child("DAV:", "resourcetype")
    If Not kind Is Nothing Then IsCollection = kind.Has("DAV:", "collection")
End Property
