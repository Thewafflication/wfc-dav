Attribute VB_Name = "Library"
Option Explicit

' The parts of the library that need no server.

Sub Main()
    TestText
    TestAddresses
    TestXml
    TestLines
    TestMalformed
    TestLegacy
    TestMerge
    TestWindows
    TestTrust
    TestRequests
    Report
End Sub

Private Function Letters() As String
    ' a-umlaut, a Cyrillic letter, a Chinese one, and one outside the first 65536
    Dim bytes() As Byte
    bytes = "x    "
    bytes(2) = &HE4: bytes(3) = 0
    bytes(4) = &H16: bytes(5) = 4
    bytes(6) = &H20: bytes(7) = &H5F
    ReDim Preserve bytes(0 To 11)
    bytes(8) = &H3D: bytes(9) = &HD8: bytes(10) = 0: bytes(11) = &HDE
    Letters = bytes
End Function

Private Function FromHex(ByVal digits As String) As Byte()
    Dim out() As Byte, i As Long
    ReDim out(0 To Len(digits) \ 2 - 1)
    For i = 0 To UBound(out)
        out(i) = CLng("&H" & Mid$(digits, i * 2 + 1, 2))
    Next
    FromHex = out
End Function

Private Function ToHex(bytes() As Byte) As String
    Dim i As Long
    For i = 0 To UBound(bytes)
        ToHex = ToHex & Right$("0" & Hex$(bytes(i)), 2)
    Next
End Function

Private Sub TestText()
    Dim bytes() As Byte, size As Long, i As Long, text As String
    bytes = Utf8Bytes(Letters())
    Check "utf8 write", ToHex(bytes), "78C3A4D096E5BCA0F09F9880"
    Check "utf8 read", Utf8Text(bytes, 0, UBound(bytes) + 1) = Letters(), True
    Check "utf8 valid", IsUtf8(bytes, UBound(bytes) + 1), True
    bytes = FromHex("41C0AF42EDA08043F4908080FF")
    Check "utf8 invalid", IsUtf8(bytes, UBound(bytes) + 1), False
    text = Utf8Text(bytes, 0, UBound(bytes) + 1)
    Check "utf8 damaged keeps the rest", Left$(text, 1) & (InStr(text, "B") > 0) & (InStr(text, "C") > 0), "ATrueTrue"
    bytes = FromHex("4AFC7267656E80")
    Check "western letters", ToHex(FileAsUtf8(bytes, 7)), "4AC3BC7267656EE282AC"
    bytes = FromHex("FFFE4A00FC00")
    Check "utf16", ToHex(FileAsUtf8(bytes, 6)), "4AC3BC"
    bytes = FromHex("FEFF004A00FC")
    Check "utf16 big end first", ToHex(FileAsUtf8(bytes, 6)), "4AC3BC"
    bytes = FromHex("EFBBBF4A")
    Check "utf8 mark", ToHex(FileAsUtf8(bytes, 4)), "4A"
    For i = 0 To 7
        text = Left$("foobar!", i)
        bytes = Utf8Bytes(text)
        Check "base64 write " & i, Base64Text(bytes, i), Split(",Zg==,Zm8=,Zm9v,Zm9vYg==,Zm9vYmE=,Zm9vYmFy,Zm9vYmFyIQ==", ",")(i)
        Check "base64 read " & i, Base64Bytes(Base64Text(bytes, i), bytes, size) And Utf8Text(bytes, 0, size) = text, True
    Next
    Check "base64 blanks", Base64Bytes(" Zm9v" & vbCrLf & " YmFy ", bytes, size) And size = 6, True
    Check "base64 damaged", Base64Bytes("Zm9v*mFy", bytes, size), False
    Check "base64 after its end", Base64Bytes("Zg==Zg", bytes, size), False
    ReDim bytes(0 To 9999)
    For i = 0 To 9999: bytes(i) = i And 255: Next
    text = Base64Text(bytes, 10000)
    Check "base64 large", Base64Bytes(text, bytes, size) And size = 10000 And bytes(9999) = (9999 And 255), True
    Check "uuid", NewUuid() Like "????????-????-4???-[89ab]???-????????????", True
    Check "same name", SameName("Tel", "tEL") And Not SameName("Tel", "Telx"), True
    Check "xml escape", XmlEscape("a<b>&""" & vbCr), "a&lt;b&gt;&amp;&quot;&#13;"
End Sub

Private Sub TestAddresses()
    Dim scheme As String, host As String, port As Long, path As String
    Check "split", SplitAddress("HTTPS://Dav.Example.com:8443/a/b?c", scheme, host, port, path) And _
        scheme & " " & host & " " & port & " " & path = "https dav.example.com 8443 /a/b?c", True
    Check "split plain", SplitAddress("http://x", scheme, host, port, path) And port & path = "80/", True
    Check "split ipv6", SplitAddress("http://[::1]:5232/", scheme, host, port, path) And host & port = "[::1]5232", True
    Check "user in an address", SplitAddress("https://good.com@evil.com/", scheme, host, port, path), False
    Check "path of an address", PathOfAddress("https://x/a/b"), "/a/b"
    Check "bad port", SplitAddress("https://x:99999/", scheme, host, port, path), False
    Check "other scheme", SplitAddress("file:///c:/x", scheme, host, port, path), False
    Check "resolve path", ResolveAddress("https://a.com/x/y", "/q/z z"), "https://a.com/q/z%20z"
    Check "resolve beside", ResolveAddress("https://a.com/x/y", "z"), "https://a.com/x/z"
    Check "resolve up", ResolveAddress("https://a.com/x/y/z", "../q"), "https://a.com/x/q"
    Check "resolve far up", ResolveAddress("https://a.com/x", "../../q"), "https://a.com/q"
    Check "resolve whole", ResolveAddress("https://a.com/x", "https://B.com:443"), "https://b.com/"
    Check "resolve host", ResolveAddress("https://a.com/x", "//b.com/c"), "https://b.com/c"
    Check "resolve script", ResolveAddress("https://a.com/x", "javascript://x"), ""
    Check "one spelling", PlainPath("/a%40b/%c3%a4%7E/c%2fd e"), "/a@b/%C3%A4~/c%2Fd%20e"
    Check "decode", PercentDecode("a%20b%zz%4"), "a b%zz%4"
End Sub

Private Function Xml(ByVal text As String, problem As String) As WfcDavNode
    Dim bytes() As Byte
    bytes = Utf8Bytes(text)
    Set Xml = ParseXml(bytes, UBound(bytes) + 1, problem)
End Function

Private Sub TestXml()
    Dim root As WfcDavNode, problem As String, one As Variant
    Set root = Xml("<?xml version=""1.0""?><!-- c --><d:a xmlns:d=""DAV:"" xmlns=""urn:x"" k='1 &lt; 2'><b>1 &amp; 2&#13;" & vbCrLf & _
        "</b><d:b><![CDATA[<raw>&amp;]]>!</d:b><c xmlns=""urn:y""/><e/></d:a>", problem)
    Check "xml reads", problem, ""
    Check "xml root", root.Space & root.LocalName & root.AttributeOf("k"), "DAV:a1 < 2"
    Check "xml text", root.ChildText("urn:x", "b"), "1 & 2" & vbCr & vbLf
    Check "xml cdata", root.ChildText("DAV:", "b"), "<raw>&amp;!"
    Check "xml inner space", root.Has("urn:y", "c") & root.Has("urn:x", "e") & root.Has("urn:y", "e"), "TrueTrueFalse"
    Check "xml letters", Xml("<a>&#x1F600;&#228;</a>", problem).Text = Right$(Letters(), 2) & Mid$(Letters(), 2, 1), True
    Check "xml unknown entity", Xml("<a>&what; &</a>", problem).Text, "&what; &"
    For Each one In Array("", "text", "<a>", "<a></b>", "</a>", "<a", "<a b>", "<a b='>", "<a/><b/>", "<a><!-- </a>", _
            "<a><![CDATA[ </a>", "<?xml", "<!DOCTYPE a [<!ENTITY x ""y"">]><a>&x;</a>", "<a b=c/>", "<>", "<a b=""1")
        Check "xml refuses " & one, Xml(one, problem) Is Nothing And problem <> "", True
    Next
    Check "xml too deep", Xml(Replace(Space$(200), " ", "<a>"), problem) Is Nothing, True
End Sub

Private Function Read(ByVal text As String, problems As Collection) As Collection
    Dim bytes() As Byte
    Set problems = New Collection
    bytes = Utf8Bytes(text)
    Set Read = ParseComponents(bytes, UBound(bytes) + 1, problems)
End Function

Private Sub TestLines()
    Dim all As Collection, problems As Collection, card As WfcDavComponent, one As WfcDavLine, text As String
    Dim i As Long, longText As String, lines_ As Variant, good As Boolean, parts() As String, bytes() As Byte
    text = "BEGIN:VCARD" & vbCrLf & "VERSION:4.0" & vbCrLf & _
        "item1.Tel;type=""home,x"",work;TYPE=voice;X-Q=""a^'b^nc^^d^e"":tel:+1;ext=5" & vbCrLf & _
        "NOTE:one\, two\;\nthree\\n fo" & vbCrLf & " ur\x" & vbCrLf & "X-UNKNOWN;;Y=:a:b" & vbCrLf & "END:VCARD" & vbCrLf
    Set all = Read(text, problems)
    Check "one card, no problem", all.Count & "/" & problems.Count, "1/0"
    Set card = all(1)
    Set one = card.First("TEL")
    Check "group", one.Group & "|" & one.LineName, "item1|TEL"
    Check "types", one.ParameterValues("TYPE").Count & one.ParameterValues("type")(1) & one.ParameterValues("type")(3), "4homework"
    Check "has value", one.HasValue("TYPE", "WORK") & one.HasValue("TYPE", "home"), "TrueTrue"
    Check "RFC 6868", one.Parameter("x-q"), "a""b" & vbCrLf & "c^d^e"
    Check "value with a colon", one.Value, "tel:+1;ext=5"
    Check "unescape", card.TextOf("NOTE"), "one, two;" & vbCrLf & "three\n four\x"
    Check "round trip", card.Format(), Replace(text, "fo" & vbCrLf & " ur", "four")
    one.SetParameter "X-Q", "a,""b"""
    Check "set parameter", one.Head, "item1.TEL;TYPE=""home,x"",work;TYPE=voice;X-Q=""a,^'b^'"""
    one.SetParameterRaw "TYPE", "cell"
    Check "set types", one.Head, "item1.TEL;TYPE=cell;X-Q=""a,^'b^'"""
    one.RemoveParameter "x-q"
    Check "remove parameter", one.Head, "item1.TEL;TYPE=cell"
    Check "escape", EscapeText("a,b;c\d" & vbCrLf & "e" & vbLf), "a\,b\;c\\d\ne\n"
    parts = SplitValue("Doe;J\;ohn;a\,b,c;;", ";")
    Check "split", UBound(parts) & parts(1) & "|" & parts(2), "4J\;ohn|a\,b,c"
    Check "split letters", SplitValue("a;" & Letters(), ";")(1) = Letters(), True
    ' Folding: 75 bytes, and no letter cut in two
    For i = 1 To 100
        longText = longText & Letters() & i
    Next
    Set card = New WfcDavComponent
    card.ComponentName = "VCARD"
    card.Add "NOTE", longText
    bytes = card.FormatBytes()
    good = IsUtf8(bytes, UBound(bytes) + 1)
    For Each lines_ In Split(Utf8Text(bytes, 0, UBound(bytes) + 1), vbCrLf)
        bytes = Utf8Bytes(CStr(lines_))
        If UBound(bytes) + 1 > 75 Or Not IsUtf8(bytes, UBound(bytes) + 1) Then good = False
    Next
    Check "folding", good, True
    Check "unfolding", ParseComponent(card.Format()).First("NOTE").Value = longText, True
    ' A fold inside of a letter, as careless programs make it
    bytes = Utf8Bytes("BEGIN:VCARD" & vbLf & "FN:J" & ChrW$(252) & "rgen" & vbLf & "END:VCARD")
    Dim cut As New WfcDavBuffer
    cut.AddBytes bytes, 0, 17
    cut.Add vbLf & " "
    cut.AddBytes bytes, 17, UBound(bytes) + 1 - 17
    bytes = cut.Bytes()
    Set problems = New Collection
    ' (As a whole that file is no UTF-8. It must not turn into western letters.)
    Set all = ParseComponents(bytes, UBound(bytes) + 1, problems)
    Check "fold inside of a letter", all(1).TextOf("FN") = "J" & ChrW$(252) & "rgen", True
    ' iCalendar
    Set all = Read("BEGIN:VCALENDAR" & vbLf & "VERSION:2.0" & vbLf & "BEGIN:VEVENT" & vbLf & "SUMMARY:x" & vbLf & "BEGIN:VALARM" & vbLf & _
        "ACTION:DISPLAY" & vbLf & "END:VALARM" & vbLf & "END:VEVENT" & vbLf & "END:VCALENDAR", problems)
    Check "components inside", all(1).Children(1).Children(1).TextOf("ACTION") & problems.Count, "DISPLAY0"
    Check "iCalendar round trip", ParseComponent(all(1).Format()).Format() = all(1).Format(), True
End Sub

Private Sub TestMalformed()
    Dim all As Collection, problems As Collection, bytes() As Byte, i As Long, size As Long, text As String
    Set all = Read("hello" & vbLf & "BEGIN:VCARD" & vbLf & "FN:A" & vbLf & "no colon here" & vbLf & ":x" & vbLf & "END:VCARD" & vbLf & _
        "END:VCARD" & vbLf & "TEL:1" & vbLf & vbLf & "BEGIN:VCARD" & vbLf & "FN:B" & vbLf & "BEGIN:VCARD" & vbLf & "FN:C" & vbLf & "TEL;TYPE=""x:1" & vbLf, problems)
    Check "damaged file", all.Count & " " & all(1).TextOf("FN") & all(2).TextOf("FN") & all(3).TextOf("FN"), "3 ABC"
    Check "damaged cards are marked", all(1).Broken & all(2).Broken & all(3).Broken, "FalseTrueTrue"
    Check "damage is told", problems.Count, 7
    Check "a quote without end", all(3).First("TEL").Value, "1"
    Check "empty file", Read(" ", problems).Count & problems.Count, "00"
    ' Random damage must never stop the program.
    text = "BEGIN:VCARD" & vbCrLf & "VERSION:2.1" & vbCrLf & "N;ENCODING=QUOTED-PRINTABLE:=4A=" & vbCrLf & "=FC;x" & vbCrLf & _
        "PHOTO;ENCODING=BASE64:AAAA" & vbCrLf & " BBBB" & vbCrLf & vbCrLf & "TEL;A=""b"";^n:1" & vbCrLf & "END:VCARD" & vbCrLf
    Rnd -1
    Randomize 7
    For i = 1 To 300
        bytes = Utf8Bytes(text)
        For size = 1 To 1 + Int(Rnd * 6)
            bytes(Int(Rnd * (UBound(bytes) + 1))) = Array(0, 10, 13, 32, 34, 58, 59, 61, 92, 94, 200, 255)(Int(Rnd * 12))
        Next
        size = 1 + Int(Rnd * (UBound(bytes) + 1))
        Set problems = New Collection
        Set all = ParseComponents(bytes, size, problems)
        If all.Count > 0 Then text = text & "": If all(1).Format() = "" Then Check "random damage " & i, "", "text"
        ParseXml bytes, size, ""
    Next
    Check "random damage", i, 301
End Sub

Private Sub TestLegacy()
    Dim all As Collection, problems As Collection, one As WfcDavLine, bytes() As Byte, size As Long
    Set all = Read("BEGIN:VCARD" & vbCrLf & "VERSION:2.1" & vbCrLf & "N;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:M=C3=BC=" & vbCrLf & "ller;Eva" & vbCrLf & _
        "TEL;HOME;VOICE:1" & vbCrLf & "NOTE:folded" & vbCrLf & " here" & vbCrLf & "PHOTO;JPEG;ENCODING=BASE64:Zm9v" & vbCrLf & "  YmFy" & vbCrLf & "Zm9v" & vbCrLf & vbCrLf & _
        "AGENT:" & vbCrLf & "BEGIN:VCARD" & vbCrLf & "VERSION:2.1" & vbCrLf & "FN:Helper" & vbCrLf & "END:VCARD" & vbCrLf & "FN:x" & vbCrLf & "END:VCARD", problems)
    Check "2.1", all.Count & problems.Count & all(1).Children.Count & all(1).Children(1).TextOf("FN") & all(1).TextOf("FN"), "101Helperx"
    bytes = QuotedPrintableBytes(all(1).First("N").Value, size)
    Check "quoted-printable", Utf8Text(bytes, 0, size) = "M" & ChrW$(252) & "ller;Eva", True
    Set one = all(1).First("TEL")
    Check "bare words", one.ParameterCount & one.ParameterName(0) & one.ParameterRaw(1), "2VOICE"
    Check "2.1 folds at spaces", all(1).TextOf("NOTE"), "folded here"
    Check "2.1 photo", Base64Bytes(all(1).First("PHOTO").Value, bytes, size) And Utf8Text(bytes, 0, size) = "foobarfoo", True
End Sub

Private Function Merged(ByVal base As String, ByVal mine As String, ByVal theirs As String) As String
    Dim out As WfcDavComponent, one As WfcDavLine
    If Not MergeComponents(Card(base), Card(mine), Card(theirs), " FN N BDAY ", out) Then Merged = "conflict": Exit Function
    For Each one In out.Lines
        Merged = Merged & one.LineName & ":" & one.Value & " "
    Next
    Merged = Trim$(Merged)
End Function

Private Function Card(ByVal lines As String) As WfcDavComponent
    Set Card = ParseComponent("BEGIN:VCARD" & vbLf & Replace(lines, " ", vbLf) & vbLf & "END:VCARD")
End Function

Private Sub TestMerge()
    Check "only ours", Merged("FN:a TEL:1", "FN:b TEL:1", "FN:a TEL:1"), "FN:b TEL:1"
    Check "different properties", Merged("FN:a TEL:1", "FN:b TEL:1", "FN:a TEL:1 NOTE:n"), "FN:b TEL:1 NOTE:n"
    Check "the higher number", Merged("FN:a SEQUENCE:8", "FN:b SEQUENCE:9", "FN:a TEL:1 SEQUENCE:10"), "FN:b TEL:1 SEQUENCE:10"
    Check "both added", Merged("FN:a", "FN:a TEL:1", "FN:a TEL:2"), "FN:a TEL:2 TEL:1"
    Check "one changed, one added", Merged("FN:a TEL:1", "FN:a TEL:3", "FN:a TEL:1 TEL:2"), "FN:a TEL:2 TEL:3"
    Check "two lines, each changed one", Merged("FN:a TEL:1 TEL:2", "FN:a TEL:1 TEL:4", "FN:a TEL:3 TEL:2"), "FN:a TEL:3 TEL:4"
    Check "both changed the same", Merged("FN:a TEL:1", "FN:a TEL:2", "FN:a TEL:3"), "conflict"
    Check "both changed it alike", Merged("FN:a TEL:1", "FN:a TEL:2", "FN:a TEL:2"), "FN:a TEL:2"
    Check "deleted and changed", Merged("FN:a TEL:1", "FN:a", "FN:a TEL:3"), "conflict"
    Check "both gave a birthday", Merged("FN:a", "FN:a BDAY:1", "FN:a BDAY:2"), "conflict"
    Check "stamps are no conflict", Merged("FN:a REV:1", "FN:b REV:3", "FN:a REV:2"), "FN:b REV:3"
    Check "two with one group name", Merged("FN:a", "FN:a item1.TEL:1", "FN:a item1.EMAIL:x"), "conflict"
    Check "the same in another order", SameComponents(Card("FN:a TEL:1 REV:1"), Card("TEL:1 FN:a REV:2")), True
    Check "not the same", SameComponents(Card("FN:a"), Card("FN:b")), False
    Dim out As WfcDavComponent, b As WfcDavComponent, m As WfcDavComponent, t As WfcDavComponent
    Set b = Event_("S:1", "S:2"): Set m = Event_("S:3", "S:2"): Set t = Event_("S:1", "S:4")
    Check "children", MergeComponents(b, m, t, "", out) And SameComponents(out, Event_("S:3", "S:4")), True
    Check "children conflict", MergeComponents(b, m, Event_("S:5", "S:2"), " S ", out), False
    Set t = Event_("S:1", "S:2"): t.Children.Remove 1
    Check "child deleted and changed", MergeComponents(b, m, t, "", out), False
End Sub

Private Function Event_(ByVal first As String, ByVal second As String) As WfcDavComponent
    Set Event_ = ParseComponent("BEGIN:VCALENDAR" & vbLf & "BEGIN:VEVENT" & vbLf & "UID:1" & vbLf & first & vbLf & "END:VEVENT" & vbLf & _
        "BEGIN:VEVENT" & vbLf & "UID:2" & vbLf & second & vbLf & "END:VEVENT" & vbLf & "END:VCALENDAR")
End Function

Private Sub TestWindows()
    Dim folder As String, path As String, secret As String, text As String, names As Collection, lock_ As Long
    secret = "pass " & Letters() & " word"
    text = ProtectSecret(secret)
    Check "secret is hidden", text <> "" And InStr(text, "pass") = 0, True
    Check "secret comes back", UnprotectSecret(text) = secret, True
    Check "long secret comes back", UnprotectSecret(ProtectSecret(String$(1999, "x") & "y")) = String$(1999, "x") & "y", True
    Check "damaged secret", UnprotectSecret(Left$(text, 40) & "AAAA" & Mid$(text, 45)), ""
    Check "no secret", UnprotectSecret("nonsense!"), ""
    folder = Environ$("TEMP") & "\wfc-dav-" & Left$(NewUuid(), 8)
    path = PathJoin(folder & "\deep " & Letters(), "file " & Letters() & ".txt")
    Check "make folder", MakeFolder(folder & "\deep " & Letters()), True
    Check "write", WriteFileText(path, Letters()) And FileThere(path), True
    Check "append", AppendFileText(path, "+") And ReadFileText(path) = Letters() & "+", True
    Check "replace", WriteFileText(path, "new") And ReadFileText(path) = "new", True
    Set names = FolderNames(folder & "\deep " & Letters())
    Check "names", names.Count & (names(1) = "file " & Letters() & ".txt"), "1True"
    Check "move", MoveFile(path, folder & "\b") And FileThere(folder & "\b") And Not FileThere(path), True
    Check "missing file", ReadFileText(path), ""
    lock_ = LockFile(folder & "\lock")
    Check "lock", lock_ <> 0 And LockFile(folder & "\lock") = 0, True
    UnlockFile lock_
    Check "unlocked", FileThere(folder & "\lock"), False
    Check "remove", RemoveFile(folder & "\b"), True
    Check "folder is not empty", RemoveFolder(folder), False
    Check "remove folder", RemoveFolder(folder & "\deep " & Letters()), True
    RmDir folder
    Check "folder gone", FolderThere(folder), False
End Sub

Private Sub TestTrust()
    Dim client As WfcDavClient, one As Variant, parts() As String
    For Each one In Array("example.com dav.example.com True", "example.com example.com True", "example.com evil.com False", _
            "example.com notexample.com False", "contacts.icloud.com p34-contacts.icloud.com False", "dav.example.com example.com False", "example.co.uk evil.co.uk False", "me.github.io you.github.io False", _
            "a.com b.com False", "127.0.0.1 127.0.0.2 False", "10.0.0.1 1.10.0.0.1 False", "localhost evil.localhost True")
        parts = Split(one, " ")
        Set client = New WfcDavClient
        client.TrustHost parts(0)
        Check "trust " & one, client.IsTrusted(parts(1)), parts(2)
    Next
    Set client = New WfcDavClient
    Check "no plain http", client.Discover("http://dav.example.com/") Or InStr(client.Problem, "without encryption") = 0, False
End Sub

Private Sub TestRequests()
    Dim client As New WfcDavClient, fake As New FakeTransport, address As String
    Set client.Transport = fake
    client.UserName = "eva"
    client.Password = "x"
    client.TrustHost "example.co.uk"
    fake.Answers = "401 301 207"
    fake.Location = "https://evil.co.uk/"
    client.Send "PROPFIND", "https://example.co.uk/", ""
    Check "the password stays here", fake.Asked, "PROPFIND example.co.uk PROPFIND example.co.uk+password"
    Check "the user is asked", client.AskForHost, "evil.co.uk"
    fake.Asked = ""
    fake.Answers = "301 207"
    fake.Location = "https://dav.example.co.uk/"
    client.Send "PROPFIND", "https://example.co.uk/", ""
    Check "a host below", fake.Asked, "PROPFIND example.co.uk+password PROPFIND dav.example.co.uk+password"
    client.Service = "caldav"
    fake.Asked = ""
    fake.Answers = "405 201"
    address = client.CreateCollection("https://example.co.uk/c/", "A & b")
    Check "a calendar on an old server", fake.Asked, "MKCOL example.co.uk+password MKCALENDAR example.co.uk+password"
    Check "its address", address Like "https://example.co.uk/c/*/", True
    client.Service = "carddav"
    fake.Asked = ""
    fake.Answers = "405 201"
    Check "no such way for contacts", client.CreateCollection("https://example.co.uk/c/", "A"), ""
End Sub
