VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavComponent"
Option Explicit

' An object of content lines from BEGIN to END: a VCARD, or a VCALENDAR with
' the components in it. BEGIN and END are not among the lines.

Public ComponentName As String          ' in capitals
Public Broken As Boolean                ' the file ended before its END
Private allLines As Collection
Private allChildren As Collection

Private Sub Class_Initialize()
    Set allLines = New Collection
    Set allChildren = New Collection
End Sub

Public Property Get Lines() As Collection
    Set Lines = allLines
End Property

Public Property Get Children() As Collection
    Set Children = allChildren
End Property

' The first line of a name, or Nothing.
Public Function First(ByVal name As String) As WfcDavLine
    Dim one As WfcDavLine
    name = UCase$(name)
    For Each one In allLines
        If one.LineName = name Then Set First = one: Exit Function
    Next
End Function

Public Function All(ByVal name As String) As Collection
    Dim one As WfcDavLine, found As New Collection
    name = UCase$(name)
    For Each one In allLines
        If one.LineName = name Then found.Add one
    Next
    Set All = found
End Function

' The plain text of the first line of a name; "" for none.
Public Function TextOf(ByVal name As String) As String
    Dim one As WfcDavLine
    Set one = First(name)
    If Not one Is Nothing Then TextOf = one.Text
End Function

' Adds a line behind the last of the same name, else at the end. `value` is
' written as given.
Public Function Add(ByVal head As String, ByVal value As String) As WfcDavLine
    Dim one As New WfcDavLine, i As Long
    one.Load head, value
    For i = allLines.Count To 1 Step -1
        If allLines(i).LineName = one.LineName Then
            allLines.Add one, , , i
            Set Add = one
            Exit Function
        End If
    Next
    allLines.Add one
    Set Add = one
End Function

' Sets the first line of a name to a plain text; "" takes all of them away.
Public Sub SetText(ByVal name As String, ByVal plain As String)
    Dim one As WfcDavLine
    If plain = "" Then RemoveAll name: Exit Sub
    Set one = First(name)
    If one Is Nothing Then Set one = Add(UCase$(name), "")
    If one.Text <> plain Or one.Value = "" Then one.Text = plain
End Sub

Public Sub Remove(ByVal which As WfcDavLine)
    Dim i As Long
    For i = allLines.Count To 1 Step -1
        If allLines(i) Is which Then allLines.Remove i
    Next
End Sub

Public Sub RemoveAll(ByVal name As String)
    Dim i As Long
    name = UCase$(name)
    For i = allLines.Count To 1 Step -1
        If allLines(i).LineName = name Then allLines.Remove i
    Next
End Sub

' The lines that belong to the same group as this one, without it.
Public Function Companions(ByVal which As WfcDavLine) As Collection
    Dim one As WfcDavLine, found As New Collection
    Set Companions = found
    If which.Group = "" Then Exit Function
    For Each one In allLines
        If Not one Is which Then If SameName(one.Group, which.Group) Then found.Add one
    Next
End Function

Public Function Copy() As WfcDavComponent
    Dim one As WfcDavLine, child As WfcDavComponent
    Set Copy = New WfcDavComponent
    Copy.ComponentName = ComponentName
    Copy.Broken = Broken
    For Each one In allLines
        Copy.Lines.Add one.Copy()
    Next
    For Each child In allChildren
        Copy.Children.Add child.Copy()
    Next
End Function

' The whole object as text with folded lines.
Public Function Format() As String
    Dim bytes() As Byte
    bytes = FormatBytes()
    Format = Utf8Text(bytes, 0, UBound(bytes) + 1)
End Function

Public Function FormatBytes() As Byte()
    Dim out As New WfcDavBuffer
    FormatInto out
    FormatBytes = out.Bytes()
End Function

Public Sub FormatInto(ByVal out As WfcDavBuffer)
    Dim one As WfcDavLine, child As WfcDavComponent
    out.Add "BEGIN:" & ComponentName & vbCrLf
    For Each one In allLines
        AddFolded out, one.Head & ":" & one.Value
    Next
    For Each child In allChildren
        child.FormatInto out
    Next
    out.Add "END:" & ComponentName & vbCrLf
End Sub
