VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavSync"
Option Explicit

' Synchronizes one collection on a server with a WfcDavStore, both ways. The
' rules are in docs/design.md.

Public Client As WfcDavClient
Public Address As String        ' of the collection
Public Version As String        ' of the format to ask for, "" for the server's
Public ReadOnly As Boolean      ' send nothing

Public Problem As String
Public CountAdded As Long       ' what came from the server
Public CountUpdated As Long
Public CountGone As Long
Public CountSent As Long        ' what went there
Public CountRemoved As Long
Public CountRefused As Long

Private store As WfcDavStore
Private stopped As Boolean
Private Const GroupSize As Long = 50
Private Const MostTries As Long = 4

Public Sub Cancel()
    stopped = True
    If Not Client.Transport Is Nothing Then Client.Transport.Cancel
End Sub

' False when it did not come to its end; Problem says why. What was done
' until then is done, and the next run goes on from there.
Public Function Run(ByVal target As WfcDavStore) As Boolean
    Set store = target
    stopped = False
    Problem = ""
    CountAdded = 0: CountUpdated = 0: CountGone = 0
    CountSent = 0: CountRemoved = 0: CountRefused = 0
    If Right$(Address, 1) <> "/" Then Address = Address & "/"
    If Not Receive() Then Exit Function
    If Not ReadOnly Then If Not Push() Then Exit Function
    Run = True
End Function

' (A For Each straight over store.Items() stops compiled programs of WFC 0.9.20.)

' ----- From the server

Private Function Receive() As Boolean
    Dim token As String, more As Boolean, forgotten As Boolean, found As Collection, rounds As Long
    Dim everything As Boolean, seen As Collection
    token = store.Token
    everything = token = ""
    Set seen = New Collection
    store.Progress "Asking for changes", 0, 0
    Do
        Set found = Client.Changes(Address, token, more, forgotten)
        If found Is Nothing Then
            If Not forgotten Then Problem = Client.Problem: Exit Function
            If token <> "" And Not everything Then
                ' (The token is too old: the whole list, with the same report.)
                token = ""
                everything = True
                more = True
            Else
                Set found = Client.Listing(Address, token)
                If found Is Nothing Then Problem = Client.Problem: Exit Function
                Set seen = New Collection
                If Not TakeChanges(found, seen) Then Exit Function
                DropMissing seen
                store.Token = token
                Receive = True
                Exit Function
            End If
        Else
            If Not TakeChanges(found, seen) Then Exit Function
            If Not everything Then store.Token = token
        End If
        rounds = rounds + 1
        If stopped Then Problem = "Cancelled.": Exit Function
    Loop While more And rounds < 10000
    If everything Then DropMissing seen
    store.Token = token
    Receive = True
End Function

' After a whole list: what the server did not name is gone there.
Private Sub DropMissing(ByVal seen As Collection)
    Dim item As WfcDavItem, gone As New Collection, all_ As Collection
    Set all_ = store.Items()
    For Each item In all_
        If item.Path <> "" Then If Not HasKey(seen, item.Path) Then gone.Add item
    Next
    For Each item In gone
        LoseItem item
    Next
End Sub

Private Sub LoseItem(ByVal item As WfcDavItem)
    If item.Deleted Then
        store.Removed item
    Else
        store.Gone item
        CountGone = CountGone + 1
    End If
End Sub

Private Function HasKey(ByVal all As Collection, ByVal key As String) As Boolean
    Dim ignored As Variant
    On Error GoTo Missing
    ignored = all(CaseKey(key))
    HasKey = True
Missing:
End Function

' (Keys of a Collection do not tell capitals apart, paths do.)
Private Function CaseKey(ByVal path As String) As String
    Dim i As Long, one As String, out As String, upper As Boolean
    For i = 1 To Len(path)
        one = Mid$(path, i, 1)
        If one >= "A" And one <= "Z" Then out = out & "^"
        out = out & one
    Next
    CaseKey = out
End Function

Private Function ItemsByPath() As Collection
    Dim item As WfcDavItem, all As New Collection, all_ As Collection
    On Error Resume Next
    Set all_ = store.Items()
    For Each item In all_
        If item.Path <> "" Then all.Add item, CaseKey(item.Path)
    Next
    Set ItemsByPath = all
End Function

Private Function ItemAt(ByVal all As Collection, ByVal path As String) As WfcDavItem
    On Error GoTo Missing
    Set ItemAt = all(CaseKey(path))
Missing:
End Function

Private Function TakeChanges(ByVal found As Collection, seen As Collection) As Boolean
    Dim one As WfcDavResource, known As Collection, item As WfcDavItem, wanted As New Collection
    Dim group As Collection, i As Long, answers As Collection, fetched As Long
    Set known = ItemsByPath()
    For Each one In found
        If one.Status = 404 Or one.Status = 410 Then
            Set item = ItemAt(known, one.Path)
            If Not item Is Nothing Then LoseItem item
        ElseIf one.Status = 0 Then
            If Not HasKey(seen, one.Path) Then seen.Add one.Path, CaseKey(one.Path)
            Set item = ItemAt(known, one.Path)
            If item Is Nothing Then
                wanted.Add one.Path
            ElseIf item.ETag <> one.ETag Or one.ETag = "" Then
                wanted.Add one.Path
            End If
        End If
    Next
    i = 1
    Do While i <= wanted.Count
        store.Progress "Fetching", i - 1, wanted.Count
        Set group = New Collection
        Do While i <= wanted.Count And group.Count < GroupSize
            group.Add wanted(i)
            i = i + 1
        Loop
        Set answers = Client.Fetch(Address, group, Version)
        If answers Is Nothing Then Problem = Client.Problem: Exit Function
        fetched = 0
        For Each one In answers
            Set item = ItemAt(known, one.Path)
            If one.Status = 404 Or one.Status = 410 Then
                If Not item Is Nothing Then LoseItem item
                fetched = fetched + 1
            ElseIf Client.DataOf(one) <> "" And one.ETag <> "" Then
                TakeItem item, one
                fetched = fetched + 1
            End If
        Next
        If fetched < group.Count Then
            ' (Nothing is lost: the token is not saved, so they come again.)
            Problem = "The server did not give " & (group.Count - fetched) & " of its items."
            Exit Function
        End If
        If stopped Then Problem = "Cancelled.": Exit Function
    Loop
    TakeChanges = True
End Function

Private Sub TakeItem(ByVal item As WfcDavItem, ByVal one As WfcDavResource)
    If item Is Nothing Then
        store.Added one.Path, one.ETag, Client.DataOf(one)
        CountAdded = CountAdded + 1
    Else
        store.Updated item, one.ETag, Client.DataOf(one)
        CountUpdated = CountUpdated + 1
    End If
End Sub

' ----- To the server

Private Function Push() As Boolean
    Dim item As WfcDavItem, work As New Collection, done As Long, all_ As Collection
    Set all_ = store.Items()
    For Each item In all_
        If item.Deleted Or item.Changed Then work.Add item
    Next
    For Each item In work
        store.Progress "Sending", done, work.Count
        done = done + 1
        If item.Deleted Then
            If Not PushDeletion(item) Then Exit Function
        ElseIf item.Changed Then
            If Not PushItem(item) Then Exit Function
        End If
        If stopped Then Problem = "Cancelled.": Exit Function
    Next
    Push = True
End Function

' Whether an error concerns this item only, so that the others can go on.
Private Function OnlyThisItem() As Boolean
    Select Case Client.Status
        Case 400, 403, 404, 405, 409, 412, 413, 415, 422: OnlyThisItem = True
    End Select
End Function

Private Function PushDeletion(ByVal item As WfcDavItem) As Boolean
    Dim one As WfcDavResource
    If item.Path = "" Then
        store.Removed item
        PushDeletion = True
        Exit Function
    End If
    If Client.Remove(ResolveAddress(Address, item.Path), item.ETag) Then
        store.Removed item
        CountRemoved = CountRemoved + 1
    ElseIf Client.Status = 412 Then
        ' Changed there after all: the change comes back to us.
        Set one = Client.FetchOne(ResolveAddress(Address, item.Path), Version)
        If one Is Nothing Then Problem = Client.Problem: Exit Function
        If one.Status = 404 Then
            store.Removed item
        Else
            TakeItem item, one
        End If
    ElseIf OnlyThisItem() Then
        store.Refused item, Client.Problem
        CountRefused = CountRefused + 1
    Else
        Problem = Client.Problem
        Exit Function
    End If
    PushDeletion = True
End Function

Private Function PushItem(ByVal item As WfcDavItem) As Boolean
    Dim tries As Long, data As String, etag As String, path As String, revision As Long, one As WfcDavResource
    Dim reason As String
    For tries = 1 To MostTries
        revision = item.Revision
        data = store.DataOf(item)
        If data = "" Then
            store.Refused item, "It cannot be read."
            CountRefused = CountRefused + 1
            PushItem = True
            Exit Function
        End If
        etag = item.ETag
        path = item.Path
        If path = "" Then
            etag = ""
            path = PathOfAddress(Address) & PercentEncode(store.NameOf(item))
        ElseIf etag = "" Then
            ' (We do not know what the server has: look before writing.)
            If Not LookAgain(item, path) Then Exit Function
            If Not item.Changed Then PushItem = True: Exit Function
            etag = item.ETag
            path = item.Path
            If path = "" Then path = PathOfAddress(Address) & PercentEncode(store.NameOf(item))
            data = store.DataOf(item)
            revision = item.Revision
        End If
        If Client.Store(ResolveAddress(Address, path), data, etag) Then
            store.Sent item, path, etag, data, revision
            CountSent = CountSent + 1
            If etag = "" Then
                ' The server stored it in its own way: that is the version to have.
                Set one = Client.FetchOne(ResolveAddress(Address, path), Version)
                If one Is Nothing Then Problem = Client.Problem: Exit Function
                If one.Status = 0 And one.ETag <> "" Then store.Updated item, one.ETag, Client.DataOf(one)
            End If
            PushItem = True
            Exit Function
        End If
        reason = Client.Problem
        If Client.Status = 404 And item.Path <> "" Then
            store.Gone item             ' (it becomes new, and the loop sends it)
        ElseIf Client.Status = 412 Then
            ' Changed there, or an answer to us was lost: see what it has.
            If Not LookAgain(item, path) Then Exit Function
            If Not item.Changed Then PushItem = True: Exit Function
        ElseIf OnlyThisItem() Then
            Exit For
        Else
            Problem = reason
            Exit Function
        End If
    Next
    store.Refused item, reason
    CountRefused = CountRefused + 1
    PushItem = True
End Function

Private Function LookAgain(ByVal item As WfcDavItem, ByVal path As String) As Boolean
    Dim one As WfcDavResource
    Set one = Client.FetchOne(ResolveAddress(Address, path), Version)
    If one Is Nothing Then Problem = Client.Problem: Exit Function
    If one.Status = 404 Then
        If item.Path <> "" Then store.Gone item
    ElseIf item.Path = "" Then
        ' A new item whose name is taken: ours, or that of somebody else.
        store.Added path, one.ETag, Client.DataOf(one)
    Else
        store.Updated item, one.ETag, Client.DataOf(one)
    End If
    LookAgain = True
End Function
