Attribute VB_Name = "Server"
Option Explicit

' WfcDavClient and WfcDavSync against tests/server.py, or with one address
' more against a real server: Server <http address> <https address>
'                            Server --real <address> <user> <password>

Private base As String
Private bookAddress As String

Sub Main()
    Dim words() As String
    words = Split(Replace(Command$, """", ""), " ")
    If words(0) = "--real" Then
        TestReal words(1), words(2), words(3)
    Else
        base = words(0)
        TestDiscovery words(1)
        TestBasics "plain"
        TestBasics "nosync"
        TestBasics "paged"
        TestBasics "forget"
        TestBasics "weak"
        TestBasics "digest"
        TestConflicts "plain"
        TestConflicts "nosync"
        TestRewrite
        TestLost
        TestRace
        TestLimited
        TestTyping
        TestMany
    End If
    Report
End Sub

Private Function Password() As String
    Password = "Gr" & ChrW$(252) & "n:7"
End Function

Private Function NewClient(ByVal mode As String) As WfcDavClient
    Dim client As New WfcDavClient
    client.UserName = "eva"
    client.Password = IIf(mode = "digest", "digest7", Password())
    client.TrustHost "127.0.0.1"
    Set NewClient = client
End Function

Private Sub TestDiscovery(ByVal secure As String)
    Dim client As WfcDavClient, all As Collection, one As WfcDavCollection, address As String, found As Collection
    Set client = NewClient("")
    Check "discovery by well-known", client.Discover(base) And client.Homes.Count = 1, True
    Check "home", client.Homes(1), base & "plain/books/"
    Check "principal", client.PrincipalAddress, base & "plain/eva@home/"
    Set all = client.Collections()
    Check "collections", all.Count, 2
    Set one = all(1)
    Check "name", one.DisplayName & "|" & one.Versions & one.ReadOnly, "My friends & co| 3.0 4.0 False"
    Check "discovery by one address", NewClient("").Discover(base & "moved/"), True
    address = client.CreateCollection(client.Homes(1), "New <one>")
    Check "new collection", address <> "" And client.Collections().Count = 3, True
    Set client = NewClient("")
    client.Password = "wrong"
    Check "wrong password", client.Discover(base) Or Not client.BadSignIn, False
    client.Password = ""
    client.UserName = ""
    Check "no user", client.Discover(base) Or Not client.BadSignIn, False
    Set client = NewClient("")
    Check "only oauth", client.PropFind(base & "oauth/", 0, "<D:getetag/>") Is Nothing And InStr(client.Problem, "Bearer") > 0, True
    Check "redirect in a circle", client.PropFind(base & "circle/", 0, "<D:getetag/>") Is Nothing And InStr(client.Problem, "circle") > 0, True
    Check "redirect to a strange host", client.PropFind(base & "offsite/", 0, "<D:getetag/>") Is Nothing, True
    Check "asks for the host", client.AskForHost, "dav.example.invalid"
    Check "no WebDAV", client.PropFind(base & "html/", 0, "<D:getetag/>") Is Nothing And InStr(client.Problem, "WebDAV") > 0, True
    Check "bad certificate", client.PropFind(secure, 0, "<D:getetag/>") Is Nothing And client.BadCertificate, True
    Check "bad certificate told", InStr(client.Problem, "certificate") > 0, True
    Check "bad certificate in discovery", client.Discover(secure) Or Not client.BadCertificate, False
    Check "nobody there", client.PropFind("http://127.0.0.1:9/", 0, "<D:getetag/>") Is Nothing And client.Status = 0 And client.Problem <> "", True
End Sub

Private Function NewSync(ByVal mode As String, ByVal book As String) As WfcDavSync
    Dim sync As New WfcDavSync
    Set sync.Client = NewClient(mode)
    sync.Address = base & mode & "/books/" & book & "/"
    Set NewSync = sync
End Function

Private Sub RunSync(ByVal name As String, ByVal sync As WfcDavSync, ByVal store As MemoryStore, ByVal wanted As String)
    Dim ok As Boolean
    store.Log = ""
    ok = sync.Run(store)
    ' (A server with weak ETags has each item fetched again after it was sent.)
    If Left$(name, 5) = "weak:" Then wanted = Replace(wanted, "sent", "sent updated")
    Check name, Sorted(store.Log) & IIf(ok, "", " [" & sync.Problem & "]"), Sorted(wanted)
End Sub

' Words in the order of the alphabet: a server may name changes in any order.
Private Function Sorted(ByVal text As String) As String
    Dim word As Variant, one As Variant
    For Each word In Array("added", "gone", "refused", "removed", "sent", "updated")
        For Each one In Split(text, " ")
            If one = word Then Sorted = Trim$(Sorted & " " & one)
        Next
    Next
End Function

Private Sub TestBasics(ByVal mode As String)
    Dim sync As WfcDavSync, a As New MemoryStore, b As New MemoryStore
    Set sync = NewSync(mode, "friends")
    TwoStores mode, sync, a, b
End Sub

' Two programs, `a` and `b`, with the same address book.
Private Sub TwoStores(ByVal mode As String, ByVal sync As WfcDavSync, ByVal a As MemoryStore, ByVal b As MemoryStore)
    Dim i As Long
    RunSync mode & ": empty", sync, a, ""
    For i = 1 To 5
        a.Create "c" & i, "FN:Card" & i & " TEL:" & i
    Next
    RunSync mode & ": send five", sync, a, "sent sent sent sent sent"
    RunSync mode & ": nothing to do", sync, a, ""
    RunSync mode & ": b gets five", sync, b, "added added added added added"
    Check mode & ": b has them", b.Count & b.Lines("c4"), "5FN:Card4 TEL:4"
    a.Edit "c1", "FN:Other TEL:1"
    a.Delete "c2"
    RunSync mode & ": a sends", sync, a, "removed sent"
    Check mode & ": a is clean", a.Lines("c1") & "/" & a.Lines("c2"), "FN:Other TEL:1/-"
    b.Edit "c3", "FN:Third"
    RunSync mode & ": b both ways", sync, b, "updated gone sent"
    Check mode & ": b is the same", b.Count & b.Lines("c1") & b.Lines("c3"), "4FN:Other TEL:1FN:Third"
    RunSync mode & ": a gets it", sync, a, "updated"
    Check mode & ": a is the same", a.Lines("c3"), "FN:Third"
    a.ForgetToken
    RunSync mode & ": without a token", sync, a, ""
End Sub

Private Sub TestConflicts(ByVal mode As String)
    Dim sync As WfcDavSync, a As New MemoryStore, b As New MemoryStore, i As Long
    Set sync = NewSync(mode, "work")
    For i = 1 To 6
        a.Create "c" & i, "FN:Card" & i & " TEL:" & i
    Next
    sync.Run a
    sync.Run b
    a.Edit "c1", "FN:A1 TEL:1"                  ' different properties
    b.Edit "c1", "FN:Card1 TEL:1 NOTE:b"
    a.Edit "c2", "FN:A2 TEL:2"                  ' the same property
    b.Edit "c2", "FN:B2 TEL:2"
    a.Edit "c3", "FN:A3 TEL:3"                  ' changed and deleted
    b.Delete "c3"
    a.Delete "c4"                               ' deleted and changed
    b.Edit "c4", "FN:B4"
    a.Delete "c5"                               ' deleted by both
    b.Delete "c5"
    a.Edit "c6", "FN:Same"                      ' both alike
    b.Edit "c6", "FN:Same"
    Check mode & ": a first", sync.Run(a), True
    Check mode & ": then b", sync.Run(b), True
    Check mode & ": merged", b.Lines("c1"), "FN:A1 TEL:1 NOTE:b"
    Check mode & ": the server's stays", b.Lines("c2"), "FN:A2 TEL:2"
    Check mode & ": ours is kept", InStr(b.Conflicts(1), "FN:B2") > 0, True
    Check mode & ": a deletion does not win", b.Lines("c3"), "FN:A3 TEL:3"
    Check mode & ": a change survives a deletion", b.Lines("c4"), "FN:B4"
    Check mode & ": both deleted", b.Lines("c5"), "-"
    Check mode & ": both alike", b.Lines("c6") & b.Conflicts.Count, "FN:Same1"
    sync.Run a
    For i = 1 To 6
        Check mode & ": the same in the end " & i, a.Lines("c" & i), b.Lines("c" & i)
    Next
    RunSync mode & ": quiet a", sync, a, ""
    RunSync mode & ": quiet b", sync, b, ""
End Sub

Private Sub TestRewrite()
    Dim sync As WfcDavSync, a As New MemoryStore
    Set sync = NewSync("rewrite", "friends")
    a.Create "r1", "FN:x"
    RunSync "rewrite: fetched again", sync, a, "sent updated"
    Check "rewrite: as the server has it", a.Lines("r1"), "FN:x X-SERVER:was here"
    a.Edit "r1", "FN:y X-SERVER:was"
    RunSync "rewrite: change", sync, a, "sent"
    RunSync "rewrite: quiet", sync, a, ""
End Sub

Private Sub TestLost()
    Dim sync As WfcDavSync, a As New MemoryStore, ok As Boolean
    Set sync = NewSync("lost", "friends")
    a.Create "l1", "FN:x"
    ok = sync.Run(a)
    Check "lost: told", ok Or sync.Problem = "", False
    Check "lost: still to send", a.Lines("l1"), "FN:x *"
    RunSync "lost: found again", sync, a, "added"
    Check "lost: no conflict", a.Lines("l1") & a.Conflicts.Count & a.Count, "FN:x01"
End Sub

Private Sub TestRace()
    Dim sync As WfcDavSync, a As New MemoryStore
    Set sync = NewSync("race", "friends")
    a.Create "x1", "FN:x"
    sync.Run a
    a.Edit "x1", "FN:y"
    RunSync "race: refused, merged, sent", sync, a, "updated sent"
    Check "race: both changes", Replace(a.Lines("x1"), "somebody else", "s"), "FN:y NOTE:s"
End Sub

Private Sub TestLimited()
    Dim sync As WfcDavSync, a As New MemoryStore
    Set sync = NewSync("limited", "friends")
    a.Create "big", "FN:x NOTE:" & String$(3000, "n")
    a.Create "bad", "FN:REFUSE"
    a.Create "good", "FN:good"
    RunSync "limited: the others go on", sync, a, "refused refused sent"
    Check "limited: count", sync.CountRefused & Right$(a.Lines("bad"), 1), "2*"
End Sub

' The user changes a card while it is on its way.
Private Sub TestTyping()
    Dim sync As WfcDavSync, a As New MemoryStore
    Set sync = NewSync("plain", "work")
    sync.Run a
    a.Create "t1", "FN:first"
    a.EditWhileSending = "t1"
    RunSync "typing: sent", sync, a, "sent"
    Check "typing: still changed", a.Lines("t1"), "FN:typed NOTE:later *"
    RunSync "typing: sent again", sync, a, "sent"
    Check "typing: clean", a.Lines("t1"), "FN:typed NOTE:later"
End Sub

Private Sub TestMany()
    Dim sync As WfcDavSync, a As New MemoryStore, b As New MemoryStore, i As Long, started As Single
    Set sync = NewSync("plain", "friends")
    sync.Run a
    For i = 1 To 120
        a.Create "m" & i, "FN:" & i
    Next
    started = Timer
    Check "many: send", sync.Run(a), True
    Check "many: get", sync.Run(b), True
    Check "many: all", b.Count, a.Count
    Check "many: in time", Timer - started < 30, True
End Sub

' A real server with an empty address book of this user.
Private Sub TestReal(ByVal address As String, ByVal user As String, ByVal secret As String)
    Dim client As New WfcDavClient, sync As New WfcDavSync, a As New MemoryStore, b As New MemoryStore
    Dim book As String
    client.UserName = user
    client.Password = secret
    Check "real: discovery", client.Discover(address), True
    If client.Homes.Count = 0 Then Print client.Problem: Exit Sub
    book = client.CreateCollection(client.Homes(1), "Tests")
    Check "real: new address book", book <> "" & client.Problem, True
    Set sync.Client = client
    sync.Address = book
    TwoStores "real", sync, a, b
End Sub
