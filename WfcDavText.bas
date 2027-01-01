Attribute VB_Name = "WfcDavText"
Option Explicit

' Text as the web has it: UTF-8, Base64, percent signs, addresses, XML escapes.
' Loops run over Byte arrays, never over the letters of a long String: that is
' slow in WFC (see docs/design.md).

Private decoded(0 To 255) As Integer    ' Base64 letters, -1 for others
Private decodedReady As Boolean

' ----- UTF-8

' The UTF-8 bytes of a text. An empty text gives one byte; use Utf8Size too.
Public Function Utf8Bytes(ByVal text As String) As Byte()
    Dim wide() As Byte, out() As Byte, i As Long, n As Long, c As Long, d As Long
    If Len(text) = 0 Then
        ReDim out(0 To 0)
        Utf8Bytes = out
        Exit Function
    End If
    wide = text
    ReDim out(0 To ((UBound(wide) + 1) \ 2) * 3)
    i = 0
    Do While i < UBound(wide)
        c = wide(i) + wide(i + 1) * 256&
        i = i + 2
        If c >= &HD800& And c <= &HDBFF& And i < UBound(wide) Then
            d = wide(i) + wide(i + 1) * 256&
            If d >= &HDC00& And d <= &HDFFF& Then
                c = (c - &HD800&) * 1024 + (d - &HDC00&) + &H10000
                i = i + 2
            End If
        End If
        If c >= &HD800& And c <= &HDFFF& Then c = &HFFFD&   ' (half a pair)
        If c < 128 Then
            out(n) = c
            n = n + 1
        ElseIf c < 2048 Then
            out(n) = 192 Or (c \ 64)
            out(n + 1) = 128 Or (c And 63)
            n = n + 2
        ElseIf c < 65536 Then
            out(n) = 224 Or (c \ 4096)
            out(n + 1) = 128 Or ((c \ 64) And 63)
            out(n + 2) = 128 Or (c And 63)
            n = n + 3
        Else
            out(n) = 240 Or (c \ 262144)
            out(n + 1) = 128 Or ((c \ 4096) And 63)
            out(n + 2) = 128 Or ((c \ 64) And 63)
            out(n + 3) = 128 Or (c And 63)
            n = n + 4
        End If
    Loop
    ReDim Preserve out(0 To n - 1)
    Utf8Bytes = out
End Function

' The text of `count` bytes from `first` on. What is no UTF-8 becomes U+FFFD.
Public Function Utf8Text(bytes() As Byte, ByVal first As Long, ByVal count As Long) As String
    Dim wide() As Byte, i As Long, n As Long, last As Long, c As Long, more As Long, k As Long
    Dim least As Long, good As Boolean
    If count <= 0 Then Exit Function
    ReDim wide(0 To count * 2 - 1)
    i = first
    last = first + count - 1
    Do While i <= last
        c = bytes(i)
        i = i + 1
        If c < 128 Then
            wide(n) = c
            n = n + 2
        Else
            good = True
            If c >= 194 And c <= 223 Then
                more = 1: c = c And 31: least = 128
            ElseIf c >= 224 And c <= 239 Then
                more = 2: c = c And 15: least = 2048
            ElseIf c >= 240 And c <= 244 Then
                more = 3: c = c And 7: least = 65536
            Else
                more = 0: good = False
            End If
            For k = 1 To more
                If i > last Then good = False: Exit For
                If (bytes(i) And 192) <> 128 Then good = False: Exit For
                c = c * 64 + (bytes(i) And 63)
                i = i + 1
            Next
            If good Then good = c >= least And c <= &H10FFFF And (c < &HD800& Or c > &HDFFF&)
            If Not good Then c = &HFFFD&
            If c < 65536 Then
                wide(n) = c And 255
                wide(n + 1) = c \ 256
                n = n + 2
            Else
                c = c - 65536
                k = &HD800& + c \ 1024
                wide(n) = k And 255
                wide(n + 1) = k \ 256
                k = &HDC00& + (c And 1023)
                wide(n + 2) = k And 255
                wide(n + 3) = k \ 256
                n = n + 4
            End If
        End If
    Loop
    If n - 1 <> UBound(wide) Then ReDim Preserve wide(0 To n - 1)
    Utf8Text = wide
End Function

Public Function IsUtf8(bytes() As Byte, ByVal size As Long) As Boolean
    Dim i As Long, more As Long, c As Long
    For i = 0 To size - 1
        c = bytes(i)
        If more > 0 Then
            If (c And 192) <> 128 Then Exit Function
            more = more - 1
        ElseIf c >= 128 Then
            If c >= 194 And c <= 223 Then
                more = 1
            ElseIf c >= 224 And c <= 239 Then
                more = 2
            ElseIf c >= 240 And c <= 244 Then
                more = 3
            Else
                Exit Function
            End If
        End If
    Next
    IsUtf8 = more = 0
End Function

' Text in the letters of western Windows (code page 1252). The names of the
' character sets that mean the same are in TextInCharset.
Public Function WesternText(bytes() As Byte, ByVal first As Long, ByVal count As Long) As String
    Dim wide() As Byte, i As Long, c As Long
    Const Special As String = "20AC0081201A0192201E20262020202102C62030016020390152008D017D008F" & _
        "009020182019201C201D20222013201402DC21220161203A0153009D017E0178"
    If count <= 0 Then Exit Function
    ReDim wide(0 To count * 2 - 1)
    For i = 0 To count - 1
        c = bytes(first + i)
        If c >= 128 And c < 160 Then
            c = HexNumber(Mid$(Special, (c - 128) * 4 + 1, 4))
        End If
        wide(i * 2) = c And 255
        wide(i * 2 + 1) = c \ 256
    Next
    WesternText = wide
End Function

' The bytes of any text file as UTF-8 without a mark in front: files may come
' as UTF-16, or in the letters of western Windows.
Public Function FileAsUtf8(bytes() As Byte, ByVal size As Long) As Byte()
    Dim text As String, wide() As Byte, i As Long
    If size >= 3 Then
        If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
            FileAsUtf8 = PartOf(bytes, 3, size - 3)
            Exit Function
        End If
    End If
    If size >= 4 Then
        If (bytes(0) = 255 And bytes(1) = 254) Or (bytes(0) = 254 And bytes(1) = 255) Then
            wide = PartOf(bytes, 2, ((size - 2) \ 2) * 2)
            If bytes(0) = 254 Then
                For i = 0 To UBound(wide) - 1 Step 2
                    wide(i) = bytes(i + 3)
                    wide(i + 1) = bytes(i + 2)
                Next
            End If
            text = wide
            FileAsUtf8 = Utf8Bytes(text)
            Exit Function
        End If
    End If
    If IsUtf8(bytes, size) Then
        FileAsUtf8 = PartOf(bytes, 0, size)
    Else
        FileAsUtf8 = Utf8Bytes(WesternText(bytes, 0, size))
    End If
End Function

' A copy of some bytes. For none it has one byte, a line feed.
Public Function PartOf(bytes() As Byte, ByVal first As Long, ByVal count As Long) As Byte()
    Dim out() As Byte, i As Long
    If count <= 0 Then
        ReDim out(0 To 0)
        out(0) = 10
    Else
        ReDim out(0 To count - 1)
        For i = 0 To count - 1
            out(i) = bytes(first + i)
        Next
    End If
    PartOf = out
End Function

' ----- Base64

Public Function Base64Text(bytes() As Byte, ByVal size As Long) As String
    Dim out() As Byte, i As Long, n As Long, v As Long, letters() As Byte
    If size <= 0 Then Exit Function
    letters = Utf8Bytes("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/")
    ReDim out(0 To ((size + 2) \ 3) * 4 - 1)
    For i = 0 To size - 1 Step 3
        v = bytes(i) * 65536
        If i + 1 < size Then v = v + bytes(i + 1) * 256&
        If i + 2 < size Then v = v + bytes(i + 2)
        out(n) = letters(v \ 262144)
        out(n + 1) = letters((v \ 4096) And 63)
        out(n + 2) = letters((v \ 64) And 63)
        out(n + 3) = letters(v And 63)
        If i + 2 >= size Then out(n + 3) = 61
        If i + 1 >= size Then out(n + 2) = 61
        n = n + 4
    Next
    Base64Text = Utf8Text(out, 0, n)
End Function

' Spaces and line ends are skipped, and the letters of Base64url are taken too.
' False when there is anything else.
Public Function Base64Bytes(ByVal text As String, bytes() As Byte, size As Long) As Boolean
    Dim given() As Byte, i As Long, v As Long, bits As Long, c As Long, ended As Boolean
    size = 0
    ReDim bytes(0 To 0)
    If text = "" Then
        Base64Bytes = True
        Exit Function
    End If
    If Not decodedReady Then PrepareBase64
    given = Utf8Bytes(text)
    ReDim bytes(0 To ((UBound(given) + 1) \ 4) * 3 + 3)
    For i = 0 To UBound(given)
        c = decoded(given(i))
        If c >= 0 Then
            If ended Then Exit Function
            v = (v And &H3FFFF) * 64 + c
            bits = bits + 6
            If bits >= 8 Then
                bits = bits - 8
                If bits = 0 Then
                    bytes(size) = v And 255
                ElseIf bits = 2 Then
                    bytes(size) = (v \ 4) And 255
                Else
                    bytes(size) = (v \ 16) And 255
                End If
                size = size + 1
            End If
        ElseIf given(i) = 61 Then
            ended = True
        ElseIf given(i) > 32 Then
            Exit Function
        End If
    Next
    If size > 0 Then ReDim Preserve bytes(0 To size - 1)
    Base64Bytes = bits < 6
End Function

Private Sub PrepareBase64()
    Dim i As Long
    For i = 0 To 255
        decoded(i) = -1
    Next
    For i = 0 To 25
        decoded(65 + i) = i
        decoded(97 + i) = 26 + i
    Next
    For i = 0 To 9
        decoded(48 + i) = 52 + i
    Next
    decoded(43) = 62: decoded(45) = 62
    decoded(47) = 63: decoded(95) = 63
    decodedReady = True
End Sub

' ----- Addresses (RFC 3986)

' Encodes all but the letters that a segment of a path may have.
Public Function PercentEncode(ByVal text As String, Optional ByVal plain As String = "-._~!$&'()*+,;=:@") As String
    Dim bytes() As Byte, i As Long, c As Long, out As String
    If text = "" Then Exit Function
    bytes = Utf8Bytes(text)
    For i = 0 To UBound(bytes)
        c = bytes(i)
        If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Then
            out = out & Chr$(c)
        ElseIf c < 128 And InStr(1, plain, Chr$(c), vbBinaryCompare) > 0 Then
            out = out & Chr$(c)
        Else
            out = out & "%" & Right$("0" & Hex$(c), 2)
        End If
    Next
    PercentEncode = out
End Function

Public Function PercentDecode(ByVal text As String) As String
    Dim bytes() As Byte, i As Long, n As Long
    PercentDecode = text
    If InStr(text, "%") = 0 Then Exit Function
    bytes = Utf8Bytes(text)
    i = 0
    Do While i <= UBound(bytes)
        bytes(n) = bytes(i)
        If bytes(i) = 37 And i + 2 <= UBound(bytes) Then
            If HexValue(bytes(i + 1)) >= 0 And HexValue(bytes(i + 2)) >= 0 Then
                bytes(n) = HexValue(bytes(i + 1)) * 16 + HexValue(bytes(i + 2))
                i = i + 2
            End If
        End If
        n = n + 1
        i = i + 1
    Loop
    PercentDecode = Utf8Text(bytes, 0, n)
End Function

' The number of hexadecimal digits, whatever their count: &HFFFF is -1 in VB.
Public Function HexNumber(ByVal digits As String) As Long
    Dim i As Long
    For i = 1 To Len(digits)
        HexNumber = HexNumber * 16 + HexValue(Asc(Mid$(digits, i, 1)))
    Next
End Function

Private Function HexValue(ByVal c As Long) As Long
    HexValue = -1
    If c >= 48 And c <= 57 Then HexValue = c - 48
    If c >= 65 And c <= 70 Then HexValue = c - 55
    If c >= 97 And c <= 102 Then HexValue = c - 87
End Function

' One spelling for each path: servers write the same one with and without
' percent signs. An encoded slash stays one.
Public Function PlainPath(ByVal path As String) As String
    Dim parts() As String, i As Long, query As String, at As Long, pieces() As String, k As Long
    at = InStr(path, "#")
    If at > 0 Then path = Left$(path, at - 1)
    at = InStr(path, "?")
    If at > 0 Then query = Mid$(path, at): path = Left$(path, at - 1)
    If path = "" Then path = "/"
    parts = Split(path, "/")
    For i = 0 To UBound(parts)
        pieces = Split(Replace(parts(i), "%2f", "%2F"), "%2F")
        For k = 0 To UBound(pieces)
            pieces(k) = PercentEncode(PercentDecode(pieces(k)))
        Next
        parts(i) = Join(pieces, "%2F")
    Next
    PlainPath = Join(parts, "/") & query
End Function

' Takes https://host:port/path apart; `host` in small letters, `port` always
' set. False for an address that is none, or has a user name in it.
Public Function SplitAddress(ByVal address As String, scheme As String, host As String, _
        port As Long, path As String) As Boolean
    Dim at As Long, rest As String, i As Long, digits As String
    at = InStr(address, "://")
    If at < 2 Then Exit Function
    scheme = LCase$(Left$(address, at - 1))
    If scheme <> "http" And scheme <> "https" Then Exit Function
    rest = Mid$(address, at + 3)
    at = Len(rest) + 1
    For i = 1 To Len(rest)
        If InStr("/?#", Mid$(rest, i, 1)) > 0 Then at = i: Exit For
    Next
    path = Mid$(rest, at)
    If Left$(path, 1) <> "/" Then path = "/" & path
    host = LCase$(Left$(rest, at - 1))
    port = IIf(scheme = "https", 443, 80)
    at = InStrRev(host, ":")
    If at > InStrRev(host, "]") Then
        digits = Mid$(host, at + 1)
        host = Left$(host, at - 1)
        If digits <> "" Then
            If Len(digits) > 5 Or digits Like "*[!0-9]*" Then Exit Function
            port = CLng(digits)
            If port < 1 Or port > 65535 Then Exit Function
        End If
    End If
    If host = "" Or host Like "*[ @\""<>^`{|}%]*" Then Exit Function
    SplitAddress = True
End Function

Public Function JoinAddress(ByVal scheme As String, ByVal host As String, ByVal port As Long, _
        ByVal path As String) As String
    JoinAddress = scheme & "://" & host
    If port <> IIf(scheme = "https", 443, 80) Then JoinAddress = JoinAddress & ":" & port
    JoinAddress = JoinAddress & path
End Function

' The address that `reference` means when it stands in the answer of `base`.
Public Function ResolveAddress(ByVal base As String, ByVal reference As String) As String
    Dim scheme As String, host As String, port As Long, path As String
    Dim s As String, h As String, p As Long, q As String, at As Long
    If SplitAddress(reference, s, h, p, q) Then
        ResolveAddress = JoinAddress(s, h, p, PlainPath(q))
        Exit Function
    End If
    If Not SplitAddress(base, scheme, host, port, path) Then Exit Function
    If Left$(reference, 2) = "//" Then
        ResolveAddress = ResolveAddress(base, scheme & ":" & reference)
        Exit Function
    End If
    If InStr(reference, "://") > 0 Then Exit Function    ' (another scheme)
    If Left$(reference, 1) = "/" Then
        path = reference
    ElseIf reference <> "" Then
        at = InStr(path, "?")
        If at > 0 Then path = Left$(path, at - 1)
        path = Left$(path, InStrRev(path, "/")) & reference
    End If
    ResolveAddress = JoinAddress(scheme, host, port, PlainPath(RemoveDots(path)))
End Function

Private Function RemoveDots(ByVal path As String) As String
    Dim parts() As String, kept() As String, i As Long, n As Long, query As String, at As Long
    at = InStr(path, "?")
    If at > 0 Then query = Mid$(path, at): path = Left$(path, at - 1)
    parts = Split(path, "/")
    ReDim kept(0 To UBound(parts) + 1)
    For i = 0 To UBound(parts)
        If parts(i) = ".." Then
            If n > 1 Then n = n - 1
            If i = UBound(parts) Then kept(n) = "": n = n + 1
        ElseIf parts(i) = "." Then
            If i = UBound(parts) Then kept(n) = "": n = n + 1
        Else
            kept(n) = parts(i)
            n = n + 1
        End If
    Next
    ReDim Preserve kept(0 To n - 1)
    RemoveDots = Join(kept, "/") & query
End Function

Public Function PathOfAddress(ByVal address As String) As String
    Dim scheme As String, host As String, port As Long, path As String
    If SplitAddress(address, scheme, host, port, path) Then PathOfAddress = path
End Function

Public Function IsLoopback(ByVal host As String) As Boolean
    IsLoopback = host = "localhost" Or host = "127.0.0.1" Or host = "[::1]"
End Function

' ----- XML

Public Function XmlEscape(ByVal text As String) As String
    text = Replace(text, "&", "&amp;")
    text = Replace(text, "<", "&lt;")
    text = Replace(text, ">", "&gt;")
    text = Replace(text, """", "&quot;")
    XmlEscape = Replace(text, vbCr, "&#13;")
End Function

' ----- Small things

' Capital letters of ASCII only, as in names of properties: other alphabets
' have nothing to do there.
Public Function SameName(ByVal first As String, ByVal second As String) As Boolean
    If Len(first) <> Len(second) Then Exit Function
    SameName = StrComp(UCase$(first), UCase$(second), vbBinaryCompare) = 0
End Function

' A random identifier as RFC 9562 has it (version 4), without `urn:uuid:`.
Public Function NewUuid() As String
    Dim bytes() As Byte, i As Long, out As String
    bytes = RandomBytes(16)
    bytes(6) = (bytes(6) And 15) Or 64
    bytes(8) = (bytes(8) And 63) Or 128
    For i = 0 To 15
        If i = 4 Or i = 6 Or i = 8 Or i = 10 Then out = out & "-"
        out = out & Right$("0" & Hex$(bytes(i)), 2)
    Next
    NewUuid = LCase$(out)
End Function
