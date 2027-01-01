VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MemoryStore"
Option Explicit
Implements WfcDavStore

' A store in memory for the tests of WfcDavSync. An item is a card of a few
' lines, and the key of everything is the Id.

Public Log As String            ' what WfcDavSync did, a word each
Public Conflicts As Collection
Public EditWhileSending As String   ' an Id to change while it is being sent
Private all As Collection
Private texts As Collection
Private bases As Collection
Private tokenText As String
Private number As Long

Private Sub Class_Initialize()
    Set all = New Collection
    Set texts = New Collection
    Set bases = New Collection
    Set Conflicts = New Collection
End Sub

' ----- What a user does

Public Function Create(ByVal id As String, ByVal lines As String) As WfcDavItem
    Dim item As New WfcDavItem
    item.Id = id
    item.Changed = True
    all.Add item, id
    SetIn texts, id, CardText("UID:" & id & " " & lines)
    Set Create = item
End Function

Public Sub Edit(ByVal id As String, ByVal lines As String)
    Dim item As WfcDavItem
    Set item = ItemOf(id)
    If Not item.Changed Then SetIn bases, id, texts(id)
    item.Changed = True
    item.Revision = item.Revision + 1
    SetIn texts, id, CardText("UID:" & id & " " & lines)
End Sub

Public Sub Delete(ByVal id As String)
    ItemOf(id).Deleted = True
End Sub

Public Function ItemOf(ByVal id As String) As WfcDavItem
    On Error Resume Next
    Set ItemOf = all(id)
End Function

' The lines of a card without UID, or "-" when there is none.
Public Function Lines(ByVal id As String) As String
    Dim one As WfcDavLine
    If ItemOf(id) Is Nothing Then Lines = "-": Exit Function
    For Each one In ParseComponent(texts(id)).Lines
        If one.LineName <> "UID" And one.LineName <> "VERSION" Then Lines = Lines & one.LineName & ":" & one.Value & " "
    Next
    Lines = Trim$(Lines) & IIf(ItemOf(id).Changed, " *", "") & IIf(ItemOf(id).Deleted, " deleted", "")
End Function

Public Property Get Count() As Long
    Count = all.Count
End Property

Public Sub ForgetToken()
    tokenText = ""
End Sub

Public Function CardText(ByVal lines As String) As String
    CardText = "BEGIN:VCARD" & vbCrLf & "VERSION:3.0" & vbCrLf & Replace(lines, " ", vbCrLf) & vbCrLf & "END:VCARD" & vbCrLf
End Function

Private Sub SetIn(ByVal where As Collection, ByVal id As String, ByVal value As String)
    On Error Resume Next
    where.Remove id
    On Error GoTo 0
    where.Add value, id
End Sub

Private Sub Note(ByVal word As String)
    Log = Trim$(Log & " " & word)
End Sub

' ----- WfcDavStore

Private Function WfcDavStore_Items() As Collection
    Dim one As WfcDavItem, copy As New Collection
    For Each one In all
        copy.Add one
    Next
    Set WfcDavStore_Items = copy
End Function

Private Function WfcDavStore_DataOf(ByVal item As WfcDavItem) As String
    WfcDavStore_DataOf = texts(item.Id)
    If item.Id = EditWhileSending Then
        EditWhileSending = ""
        Edit item.Id, "FN:typed NOTE:later"
    End If
End Function

Private Function WfcDavStore_NameOf(ByVal item As WfcDavItem) As String
    WfcDavStore_NameOf = item.Id & ".vcf"
End Function

Private Sub WfcDavStore_Added(ByVal path As String, ByVal etag As String, ByVal data As String)
    Dim id As String, item As WfcDavItem
    id = ParseComponent(data).TextOf("UID")
    Set item = ItemOf(id)
    If item Is Nothing Then
        Set item = New WfcDavItem
        item.Id = id
        all.Add item, id
    ElseIf Not SameComponents(ParseComponent(texts(id)), ParseComponent(data)) Then
        Conflicts.Add texts(id)
    End If
    Note "added"
    item.Path = path
    item.ETag = etag
    item.Changed = False
    SetIn texts, id, data
End Sub

Private Sub WfcDavStore_Updated(ByVal item As WfcDavItem, ByVal etag As String, ByVal data As String)
    Dim merged As WfcDavComponent, theirs As WfcDavComponent
    Note "updated"
    Set theirs = ParseComponent(data)
    If item.Changed And Not SameComponents(ParseComponent(texts(item.Id)), theirs) Then
        If MergeComponents(ParseComponent(bases(item.Id)), ParseComponent(texts(item.Id)), theirs, " FN ", merged) Then
            SetIn texts, item.Id, merged.Format()
            SetIn bases, item.Id, data
            item.ETag = etag
            item.Changed = Not SameComponents(merged, theirs)
            Exit Sub
        End If
        Conflicts.Add texts(item.Id)
    End If
    item.Changed = False
    item.Deleted = False
    item.ETag = etag
    SetIn texts, item.Id, data
End Sub

Private Sub WfcDavStore_Gone(ByVal item As WfcDavItem)
    Note "gone"
    If item.Changed Then
        item.Path = ""
        item.ETag = ""
    Else
        all.Remove item.Id
    End If
End Sub

Private Sub WfcDavStore_Sent(ByVal item As WfcDavItem, ByVal path As String, ByVal etag As String, ByVal data As String, ByVal revision As Long)
    Note "sent"
    item.Path = path
    item.ETag = etag
    SetIn bases, item.Id, data
    If item.Revision = revision Then item.Changed = False
End Sub

Private Sub WfcDavStore_Removed(ByVal item As WfcDavItem)
    Note "removed"
    all.Remove item.Id
End Sub

Private Sub WfcDavStore_Refused(ByVal item As WfcDavItem, ByVal reason As String)
    Note "refused"
End Sub

Private Property Get WfcDavStore_Token() As String
    WfcDavStore_Token = tokenText
End Property

Private Property Let WfcDavStore_Token(ByVal value As String)
    tokenText = value
End Property

Private Sub WfcDavStore_Progress(ByVal text As String, ByVal done As Long, ByVal total As Long)
End Sub
