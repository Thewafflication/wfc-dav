VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavClient"
Option Explicit

' A client for CardDAV (RFC 6352) and CalDAV (RFC 4791) servers: signs in,
' follows redirects, finds the collections of a user, and sends the requests
' that WfcDavSync is made of. Functions give False or Nothing when they fail;
' then Problem and Status tell more.

Public UserName As String
Public Password As String
Public Transport As WfcDavTransport

Public Problem As String
Public Status As Long           ' of the last answer, 0 when there was none
Public BadSignIn As Boolean     ' the server refused the user or the password
Public BadCertificate As Boolean
Public AskForHost As String     ' ask the user about this host, then TrustHost

Public PrincipalAddress As String
Public Homes As Collection      ' of addresses, set by Discover
Public StartAddress As String   ' the address that worked

Private serviceName As String   ' "carddav" or "caldav"
Private trusted As Collection
Private scheme As String        ' "", "Basic" or "Digest"
Private direct As Collection    ' collections whose own address was given

Private Const Dav As String = "DAV:"

Private Sub Class_Initialize()
    serviceName = "carddav"
    Set trusted = New Collection
    Set Homes = New Collection
    Set direct = New Collection
End Sub

Public Property Get Service() As String
    Service = serviceName
End Property

' "carddav" (as set at first) or "caldav".
Public Property Let Service(ByVal name As String)
    If name <> "carddav" And name <> "caldav" Then Err.Raise 5
    serviceName = name
End Property

Public Property Get Space() As String
    Space = "urn:ietf:params:xml:ns:" & serviceName
End Property

Public Property Get ContentType() As String
    ContentType = IIf(serviceName = "carddav", "text/vcard", "text/calendar") & "; charset=utf-8"
End Property

Private Property Get DataName() As String
    DataName = IIf(serviceName = "carddav", "address-data", "calendar-data")
End Property

' ----- Hosts

' Lets requests with the password go to this host and those of its domain.
Public Sub TrustHost(ByVal host As String)
    trusted.Add LCase$(host)
End Sub

Public Property Get TrustedHosts() As String
    Dim one As Variant
    For Each one In trusted
        TrustedHosts = TrustedHosts & IIf(TrustedHosts = "", "", " ") & one
    Next
End Property

Public Function IsTrusted(ByVal host As String) As Boolean
    Dim one As Variant
    For Each one In trusted
        If host = one Then IsTrusted = True: Exit Function
        If Not one Like "*[!0-9.]*" Or Left$(one, 1) = "[" Then
            ' (a number: only the same one)
        ElseIf Right$(host, Len(one) + 1) = "." & one Then
            ' (Only hosts below it: nobody can tell from the name whether
            ' a.co.uk and b.co.uk belong to the same people.)
            IsTrusted = True
            Exit Function
        End If
    Next
End Function

Private Function MayConnect(ByVal address As String) As Boolean
    Dim protocol As String, host As String, port As Long, path As String
    If Not SplitAddress(address, protocol, host, port, path) Then
        Problem = "This is no web address: " & address
    ElseIf protocol = "http" And Not IsLoopback(host) Then
        Problem = "The address " & host & " is without encryption (http). Only https is used."
    ElseIf Not IsTrusted(host) Then
        AskForHost = host
        Problem = "The server sends us to another one, " & host & "."
    Else
        MayConnect = True
    End If
End Function

' ----- Requests

Private Sub Forget()
    Problem = ""
    Status = 0
    BadSignIn = False
    BadCertificate = False
    AskForHost = ""
End Sub

' Sends a request, signs in when the server asks, and follows redirects.
' `headers` are lines such as `Depth: 0`, with line feeds between. Never Nothing.
Public Function Send(ByVal method As String, ByVal address As String, Optional ByVal body As String, _
        Optional ByVal headers As String, Optional ByVal kind As String = "application/xml; charset=utf-8") As WfcDavResponse
    Dim request As WfcDavRequest, answer As WfcDavResponse, hops As Long, target As String
    Dim one As Variant, tries As Long
    Forget
    Set Send = New WfcDavResponse
    If Transport Is Nothing Then Set Transport = New WfcDavWinHttp
    Do
        If Not MayConnect(address) Then
            Set Send = New WfcDavResponse
            Send.Problem = Problem
            Exit Function
        End If
        Set request = New WfcDavRequest
        request.Method = method
        request.Address = address
        request.Body = body
        request.ContentType = kind
        If headers <> "" Then
            For Each one In Split(headers, vbLf)
                request.SetHeader Trim$(Left$(one, InStr(one, ":") - 1)), Trim$(Mid$(one, InStr(one, ":") + 1))
            Next
        End If
        If scheme = "Basic" Then
            request.SetHeader "Authorization", "Basic " & Base64Text(Utf8Bytes(UserName & ":" & Password), _
                UBound(Utf8Bytes(UserName & ":" & Password)) + 1)
        ElseIf scheme = "Digest" Then
            request.UserName = UserName
            request.Password = Password
        End If
        Set answer = Transport.Send(request)
        Set Send = answer
        Status = answer.Status
        Problem = answer.Problem
        BadCertificate = answer.BadCertificate
        If Status = 401 And tries = 0 And UserName <> "" Then
            tries = 1
            If Not ChooseScheme(answer.Header("WWW-Authenticate")) Then Exit Function
        ElseIf Status = 301 Or Status = 302 Or Status = 303 Or Status = 307 Or Status = 308 Then
            target = ResolveAddress(address, Split(answer.Header("Location") & vbLf, vbLf)(0))
            hops = hops + 1
            If target = "" Or hops > 8 Then
                Problem = "The server sends us around in a circle."
                Exit Function
            End If
            If Left$(address, 6) = "https:" And Left$(target, 6) <> "https:" Then
                Problem = "The server sends us to an address without encryption. That was not done."
                Exit Function
            End If
            address = target
            tries = 0
        Else
            Exit Do
        End If
    Loop
    answer.Address = address
    If Status = 401 Then
        BadSignIn = True
        Problem = IIf(UserName = "", "The server asks for a user and a password.", "The server does not accept the user or the password.")
    ElseIf Status >= 300 And Problem = "" Then
        Problem = TellStatus(answer)
    End If
End Function

Private Function ChooseScheme(ByVal offers As String) As Boolean
    Dim offer As String
    offer = " " & LCase$(Replace(Replace(offers, vbLf, " "), ",", " ")) & " "
    If InStr(offer, " basic ") > 0 Then
        scheme = "Basic"
        ChooseScheme = True
    ElseIf InStr(offer, " digest ") > 0 Then
        scheme = "Digest"
        ChooseScheme = True
    Else
        BadSignIn = True
        Problem = "The server wants a way of signing in that is not supported: " & Replace(offers, vbLf, ", ")
    End If
End Function

Private Function TellStatus(ByVal answer As WfcDavResponse) As String
    Dim text As String, root As WfcDavNode, ignored As String, bytes() As Byte
    Select Case answer.Status
        Case 403: text = "The server does not allow that."
        Case 404, 410: text = "The server does not have this address."
        Case 405, 501: text = "The server does not know this request."
        Case 412: text = "The item was changed on the server meanwhile."
        Case 413: text = "The item is too large for the server."
        Case 429, 503: text = "The server is busy. Try again later."
        Case 507: text = "The server has no more room."
        Case Else: text = "The server answered " & answer.Status & " " & answer.StatusText & "."
    End Select
    If InStr(LCase$(answer.Header("Content-Type")), "xml") > 0 Then
        bytes = answer.Bytes()
        Set root = ParseXml(bytes, answer.Size, ignored)
        If Not root Is Nothing Then
            If root.LocalName = "error" Then
                If root.Children.Count > 0 Then text = text & " (" & root.Children(1).LocalName & ")"
            End If
        End If
    End If
    TellStatus = text
End Function

' Asks for properties. `properties` is XML with the prefixes D for DAV: and C
' for the service: "<D:getetag/><C:address-data/>".
Public Function PropFind(ByVal address As String, ByVal depth As Long, ByVal properties As String) As Collection
    Dim answer As WfcDavResponse
    Set answer = Send("PROPFIND", address, XmlHead("D:propfind") & "<D:prop>" & properties & "</D:prop></D:propfind>", "Depth: " & depth)
    If answer.Status = 207 Then
        Set PropFind = ReadMultistatus(answer, "")
    ElseIf answer.Succeeded Then
        Problem = "This is no WebDAV server."
    End If
End Function

Private Function XmlHead(ByVal root As String) As String
    XmlHead = "<?xml version=""1.0"" encoding=""utf-8""?>" & vbLf & "<" & root & _
        " xmlns:D=""DAV:"" xmlns:C=""" & Space & """ xmlns:S=""http://calendarserver.org/ns/"">"
End Function

' The resources of a multistatus answer, or Nothing. `token` gets the
' sync-token that stands beside them.
Public Function ReadMultistatus(ByVal answer As WfcDavResponse, token As String) As Collection
    Dim root As WfcDavNode, node As WfcDavNode, part As WfcDavNode, one As WfcDavResource
    Dim found As New Collection, bytes() As Byte, reason As String, properties As WfcDavNode, child As WfcDavNode
    Dim href As WfcDavNode
    bytes = answer.Bytes()
    Set root = ParseXml(bytes, answer.Size, reason)
    If root Is Nothing Then
        Problem = "The answer of the server cannot be read. " & reason
        Exit Function
    End If
    If root.LocalName <> "multistatus" Or root.Space <> Dav Then
        Problem = "The server answered with something else than asked for."
        Exit Function
    End If
    token = Trim$(root.ChildText(Dav, "sync-token"))
    For Each node In root.Children
        If node.LocalName = "response" And node.Space = Dav Then
            For Each href In node.Children
                If href.LocalName = "href" And href.Space = Dav Then
                    Set one = New WfcDavResource
                    one.Address = ResolveAddress(answer.Address, Trim$(Replace(href.Text, vbLf, "")))
                    one.Path = PathOfAddress(one.Address)
                    one.Status = StatusOf(node.ChildText(Dav, "status"))
                    Set one.Error = node.Child(Dav, "error")
                    For Each part In node.Children
                        If part.LocalName = "propstat" And part.Space = Dav Then
                            If StatusOf(part.ChildText(Dav, "status")) \ 100 = 2 Then
                                Set properties = part.Child(Dav, "prop")
                                If Not properties Is Nothing Then
                                    For Each child In properties.Children
                                        one.Properties.Children.Add child
                                    Next
                                End If
                            End If
                        End If
                    Next
                    If one.Address <> "" Then found.Add one
                End If
            Next
        End If
    Next
    Set ReadMultistatus = found
End Function

Private Function StatusOf(ByVal text As String) As Long
    Dim words() As String
    words = Split(Trim$(text), " ")
    If UBound(words) >= 1 Then StatusOf = Val(words(1))
End Function

' ----- Discovery (RFC 6764)

' Finds the collections of the user from an e-mail address, a domain or a web
' address. True when Homes is set. When AskForHost is set then, ask the user,
' call TrustHost and then Discover once more.
Public Function Discover(ByVal start As String) As Boolean
    Dim candidates As New Collection, one As Variant, domain As String, protocol As String, host As String
    Dim port As Long, path As String, reason As String, mail As String, firstStatus As Long, server As Variant
    Dim refusal As Boolean
    Forget
    start = Trim$(start)
    Set Homes = New Collection
    Set direct = New Collection
    PrincipalAddress = ""
    If InStr(start, "://") > 0 Then
        If Not SplitAddress(start, protocol, host, port, path) Then Problem = "This is no web address: " & start: Exit Function
        If protocol = "http" And Not IsLoopback(host) Then
            Problem = "The address " & host & " is without encryption (http). Only https is used."
            Exit Function
        End If
        TrustHost host
        candidates.Add JoinAddress(protocol, host, port, path)
        candidates.Add JoinAddress(protocol, host, port, "/.well-known/" & serviceName)
        If path <> "/" Then candidates.Add JoinAddress(protocol, host, port, "/")
    Else
        domain = start
        If InStr(start, "@") > 0 Then
            mail = start
            domain = Mid$(start, InStrRev(start, "@") + 1)
            If UserName = "" Then UserName = mail
        End If
        If Not SplitAddress("https://" & domain, protocol, host, port, path) Then Problem = "This is no address: " & start: Exit Function
        TrustHost host
        For Each server In DnsServers("_" & serviceName & "s._tcp." & host)
            ' (A server outside the domain is asked about: MayConnect.)
            path = DnsPath("_" & serviceName & "s._tcp." & host)
            If path <> "" Then candidates.Add ResolveAddress("https://" & server & "/", path)
            candidates.Add "https://" & server & "/.well-known/" & serviceName
        Next
        candidates.Add JoinAddress("https", host, port, "/.well-known/" & serviceName)
        candidates.Add JoinAddress("https", host, port, "/")
    End If
    For Each one In candidates
        If LookAt(one) Then
            StartAddress = one
            Discover = True
            Exit Function
        End If
        If BadSignIn And mail <> "" And UserName = mail And InStr(mail, "@") > 1 Then
            UserName = Left$(mail, InStrRev(mail, "@") - 1)
            If LookAt(one) Then StartAddress = one: Discover = True: Exit Function
            UserName = mail
            refusal = True
        End If
        If BadSignIn Or refusal Or AskForHost <> "" Or BadCertificate Then Exit Function
        If reason = "" Or (firstStatus = 0 And Status <> 0) Then reason = Problem: firstStatus = Status
    Next
    Problem = reason
    If firstStatus = 404 Or firstStatus = 405 Or Problem = "" Then Problem = "No " & _
        IIf(serviceName = "carddav", "address books", "calendars") & " were found at " & start & "."
End Function

Private Function LookAt(ByVal address As String) As Boolean
    Dim found As Collection, one As WfcDavResource, principal As WfcDavNode, pass As Long, asked As String
    asked = "<D:current-user-principal/><D:resourcetype/><D:displayname/><C:" & HomeName() & "/>"
    For pass = 1 To 2
        Set found = PropFind(address, 0, asked)
        If found Is Nothing Then Exit Function
        If found.Count = 0 Then Problem = "The server told nothing of this address.": Exit Function
        Set one = found(1)
        Set principal = one.Properties.Child(Dav, "current-user-principal")
        If principal Is Nothing Then Exit For
        If Not principal.Has(Dav, "unauthenticated") Or UserName = "" Or scheme <> "" Then Exit For
        scheme = "Basic"    ' (a server that answers strangers too)
    Next
    If IsService(one) Then direct.Add one.Address
    If TakeHomes(one) Then LookAt = True
    If Not principal Is Nothing Then
        If principal.ChildText(Dav, "href") <> "" Then
            PrincipalAddress = ResolveAddress(one.Address, Trim$(principal.ChildText(Dav, "href")))
            Set found = PropFind(PrincipalAddress, 0, "<C:" & HomeName() & "/>")
            If Not found Is Nothing Then If found.Count > 0 Then If TakeHomes(found(1)) Then LookAt = True
            If BadSignIn Or AskForHost <> "" Or BadCertificate Then LookAt = False: Exit Function
        End If
    End If
    If direct.Count > 0 Then LookAt = True
    If Not LookAt And Problem = "" Then Problem = "The server names no collections of this user."
End Function

Private Function HomeName() As String
    HomeName = IIf(serviceName = "carddav", "addressbook-home-set", "calendar-home-set")
End Function

Private Function TakeHomes(ByVal one As WfcDavResource) As Boolean
    Dim node As WfcDavNode, href As WfcDavNode, address As String, known As Variant, there As Boolean
    Set node = one.Properties.Child(Space, HomeName())
    If node Is Nothing Then Exit Function
    For Each href In node.Children
        If href.LocalName = "href" And Trim$(href.Text) <> "" Then
            address = ResolveAddress(one.Address, Trim$(href.Text))
            If Right$(address, 1) <> "/" Then address = address & "/"
            there = False
            For Each known In Homes
                If known = address Then there = True
            Next
            If Not there Then Homes.Add address
            TakeHomes = True
        End If
    Next
End Function

Private Function IsService(ByVal one As WfcDavResource) As Boolean
    Dim kind As WfcDavNode
    Set kind = one.Properties.Child(Dav, "resourcetype")
    If Not kind Is Nothing Then IsService = kind.Has(Space, IIf(serviceName = "carddav", "addressbook", "calendar"))
End Function

' The address books or calendars in Homes, or Nothing.
Public Function Collections() As Collection
    Dim all As New Collection, home As Variant, found As Collection, one As WfcDavResource, asked As String
    asked = "<D:resourcetype/><D:displayname/><D:current-user-privilege-set/>"
    If serviceName = "carddav" Then
        asked = asked & "<C:addressbook-description/><C:supported-address-data/><C:max-resource-size/>"
    Else
        asked = asked & "<C:calendar-description/><C:supported-calendar-component-set/><C:max-resource-size/>"
    End If
    For Each home In Homes
        Set found = PropFind(home, 1, asked)
        If found Is Nothing Then Exit Function
        For Each one In found
            If IsService(one) Then AddCollection all, one
        Next
    Next
    For Each home In direct
        Set found = PropFind(home, 0, asked)
        If found Is Nothing Then Exit Function
        If found.Count > 0 Then AddCollection all, found(1)
    Next
    Set Collections = all
End Function

Private Sub AddCollection(all As Collection, ByVal one As WfcDavResource)
    Dim item As New WfcDavCollection, node As WfcDavNode, child As WfcDavNode, known As WfcDavCollection
    Dim parts() As String
    item.Address = one.Address
    If Right$(item.Address, 1) <> "/" Then item.Address = item.Address & "/"
    For Each known In all
        If known.Address = item.Address Then Exit Sub
    Next
    item.DisplayName = Trim$(one.Properties.ChildText(Dav, "displayname"))
    If item.DisplayName = "" Then
        parts = Split(item.Address, "/")
        item.DisplayName = PercentDecode(parts(UBound(parts) - 1))
    End If
    item.Description = one.Properties.ChildText(Space, IIf(serviceName = "carddav", "addressbook-description", "calendar-description"))
    item.MostBytes = Val(one.Properties.ChildText(Space, "max-resource-size"))
    item.Versions = " "
    Set node = one.Properties.Child(Space, "supported-address-data")
    If Not node Is Nothing Then
        For Each child In node.Children
            If LCase$(child.AttributeOf("content-type")) = "text/vcard" Or child.AttributeOf("content-type") = "" Then
                item.Versions = item.Versions & IIf(child.AttributeOf("version") = "", "3.0", child.AttributeOf("version")) & " "
            End If
        Next
    End If
    ' (Without the property it is 3.0 only: RFC 6352, section 6.2.2.)
    If item.Versions = " " And serviceName = "carddav" Then item.Versions = " 3.0 "
    item.Components = " "
    Set node = one.Properties.Child(Space, "supported-calendar-component-set")
    If Not node Is Nothing Then
        For Each child In node.Children
            item.Components = item.Components & child.AttributeOf("name") & " "
        Next
    End If
    Set node = one.Properties.Child(Dav, "current-user-privilege-set")
    If Not node Is Nothing Then
        item.ReadOnly = True
        For Each child In node.Children
            If child.Has(Dav, "all") Or child.Has(Dav, "write") Or child.Has(Dav, "write-content") Then item.ReadOnly = False
        Next
        If node.Children.Count = 0 Then item.ReadOnly = False
    End If
    all.Add item
End Sub

' Makes a new address book or calendar (RFC 5689); its address, or "".
Public Function CreateCollection(ByVal home As String, ByVal name As String) As String
    Dim address As String, answer As WfcDavResponse, kind As String
    address = home & NewUuid() & "/"
    kind = IIf(serviceName = "carddav", "addressbook", "calendar")
    Set answer = Send("MKCOL", address, XmlHead("D:mkcol") & "<D:set><D:prop><D:resourcetype><D:collection/><C:" & _
        kind & "/></D:resourcetype><D:displayname>" & XmlEscape(name) & "</D:displayname></D:prop></D:set></D:mkcol>")
    If kind = "calendar" And (answer.Status = 403 Or answer.Status = 405 Or answer.Status = 415 Or answer.Status = 501) Then
        ' (Servers from before RFC 5689 know only the method of RFC 4791.)
        Set answer = Send("MKCALENDAR", address, XmlHead("C:mkcalendar") & "<D:set><D:prop><D:displayname>" & _
            XmlEscape(name) & "</D:displayname></D:prop></D:set></C:mkcalendar>")
    End If
    If answer.Succeeded Then CreateCollection = address
End Function

' ----- Items

' What changed in a collection since a token, "" for everything (RFC 6578).
' `more` means: ask again with the new token. `forgotten` means that the server
' does not know the token any more, or does not know this report at all.
Public Function Changes(ByVal address As String, token As String, more As Boolean, forgotten As Boolean) As Collection
    Dim answer As WfcDavResponse, found As Collection, one As WfcDavResource, out As New Collection, newToken As String
    more = False
    forgotten = False
    Set answer = Send("REPORT", address, XmlHead("D:sync-collection") & "<D:sync-token>" & XmlEscape(token) & _
        "</D:sync-token><D:sync-level>1</D:sync-level><D:prop><D:getetag/></D:prop></D:sync-collection>", "Depth: 0")
    If answer.Status <> 207 Then
        Select Case answer.Status
            Case 400, 403, 405, 409, 410, 412, 415, 422, 501, 507: forgotten = True
        End Select
        If answer.Succeeded Then forgotten = True: Problem = "The server does not know this report."
        Exit Function
    End If
    Set found = ReadMultistatus(answer, newToken)
    If found Is Nothing Then Exit Function
    For Each one In found
        If one.Status = 507 Then
            more = True
        ElseIf IsMember(one, address) Then
            out.Add one
        End If
    Next
    If newToken = "" Then forgotten = True: Problem = "The server gave no sync-token.": Exit Function
    If more And newToken = token Then more = False: forgotten = True: Problem = "The server does not get on with its changes.": Exit Function
    token = newToken
    Set Changes = out
End Function

' All items with their ETags, and the token from before, "" when it has none.
Public Function Listing(ByVal address As String, token As String) As Collection
    Dim found As Collection, one As WfcDavResource, out As New Collection
    token = ""
    Set found = PropFind(address, 0, "<D:sync-token/>")
    If found Is Nothing Then Exit Function
    If found.Count > 0 Then token = Trim$(found(1).Properties.ChildText(Dav, "sync-token"))
    Set found = PropFind(address, 1, "<D:getetag/><D:resourcetype/>")
    If found Is Nothing Then Exit Function
    For Each one In found
        If IsMember(one, address) And Not one.IsCollection Then out.Add one
    Next
    Set Listing = out
End Function

Private Function IsMember(ByVal one As WfcDavResource, ByVal address As String) As Boolean
    Dim base As String
    base = PathOfAddress(address)
    IsMember = Right$(one.Path, 1) <> "/" And Left$(one.Path, Len(base)) = base
End Function

' Fetches items by their paths; each resource has its ETag and, for
' DataOf, its text. Those that are gone have Status 404.
Public Function Fetch(ByVal address As String, ByVal paths As Collection, Optional ByVal version As String) As Collection
    Dim body As WfcDavBuffer, path As Variant, answer As WfcDavResponse, kind As String, asked As String
    Dim found As Collection, one As WfcDavResource
    kind = IIf(serviceName = "carddav", "C:addressbook-multiget", "C:calendar-multiget")
    asked = "<C:" & DataName & "/>"
    If version <> "" Then asked = "<C:" & DataName & " content-type=""" & _
        IIf(serviceName = "carddav", "text/vcard", "text/calendar") & """ version=""" & version & """/>"
    Set body = New WfcDavBuffer
    body.Add XmlHead(kind) & "<D:prop><D:getetag/>" & asked & "</D:prop>"
    For Each path In paths
        body.Add "<D:href>" & XmlEscape(path) & "</D:href>"
    Next
    body.Add "</" & kind & ">"
    Set answer = Send("REPORT", address, body.Text(), "Depth: 0")
    If answer.Status = 207 Then
        Set found = ReadMultistatus(answer, "")
        Set Fetch = found
        Exit Function
    End If
    If Status = 0 Or BadSignIn Or Status >= 500 And Status <> 501 Then Exit Function
    ' (A server without this report: one after the other.)
    Set found = New Collection
    For Each path In paths
        Set one = FetchOne(ResolveAddress(address, path), version)
        If one Is Nothing Then Exit Function
        found.Add one
    Next
    Set Fetch = found
End Function

Public Function FetchOne(ByVal address As String, Optional ByVal version As String) As WfcDavResource
    Dim answer As WfcDavResponse, one As New WfcDavResource, node As WfcDavNode
    Set answer = Send("GET", address, "", "Accept: " & IIf(serviceName = "carddav", "text/vcard" & _
        IIf(version = "", "", "; version=" & version) & ", text/vcard;q=0.9", "text/calendar"))
    one.Address = address
    one.Path = PathOfAddress(address)
    If answer.Status = 404 Or answer.Status = 410 Then
        one.Status = 404
    ElseIf Not answer.Succeeded Then
        Exit Function
    Else
        Set node = New WfcDavNode
        node.Space = Dav
        node.LocalName = "getetag"
        node.Text = answer.Header("ETag")
        one.Properties.Children.Add node
        Set node = New WfcDavNode
        node.Space = Space
        node.LocalName = DataName
        node.Text = answer.Text()
        one.Properties.Children.Add node
    End If
    Set FetchOne = one
End Function

Public Function DataOf(ByVal one As WfcDavResource) As String
    DataOf = one.Properties.ChildText(Space, DataName)
End Function

' Stores an item. With `etag` only over that version, without only as a new
' item. `etag` gets the new version, "" when the server stored something else.
Public Function Store(ByVal address As String, ByVal data As String, etag As String) As Boolean
    Dim answer As WfcDavResponse, condition As String
    condition = IIf(etag = "", "If-None-Match: *", "If-Match: " & etag)
    Set answer = Send("PUT", address, data, condition, ContentType)
    If Not answer.Succeeded Then Exit Function
    etag = Trim$(answer.Header("ETag"))
    If Left$(etag, 1) <> """" Then etag = ""
    Store = True
End Function

' Deletes an item if it still is this version. True also when it was gone.
Public Function Remove(ByVal address As String, ByVal etag As String) As Boolean
    Dim answer As WfcDavResponse
    Set answer = Send("DELETE", address, "", IIf(etag = "", "", "If-Match: " & etag))
    Remove = answer.Succeeded Or answer.Status = 404 Or answer.Status = 410
End Function
