Attribute VB_Name = "WfcDavLines"
Option Explicit

' Reads and writes the content lines that vCard (RFC 6350, 2426, and 2.1) and
' iCalendar (RFC 5545) share: folding, names, parameters (RFC 6868), escapes.
' What a line means is not known here.

Private piece() As Byte         ' the logical line being put together
Private pieceSize As Long
Private Const MostDepth As Long = 20

' The objects in a file. What could not be read is told in `problems`, one text
' each, and the rest is read all the same.
Public Function ParseComponents(bytes() As Byte, ByVal size As Long, problems As Collection) As Collection
    Dim found As New Collection, stack As New Collection, source() As Byte, total As Long
    Dim start As Long, last As Long, i As Long, number As Long, begun As Long, legacy As Boolean
    Dim kind As Long
    Set ParseComponents = found
    If problems Is Nothing Then Set problems = New Collection
    If size <= 0 Then Exit Function
    If IsFoldedUtf8(bytes, size) Then source = PartOf(bytes, 0, size) Else source = FileAsUtf8(bytes, size)
    total = UBound(source) + 1
    ReDim piece(0 To 1023)
    pieceSize = 0
    start = 0
    number = 1
    Do While start < total
        last = start
        Do While last < total
            If source(last) = 10 Or source(last) = 13 Then Exit Do
            last = last + 1
        Loop
        ' 0: a new line, 1: folded, 2: goes on after a soft break of 2.1,
        ' 3: Base64 of 2.1 that was not indented
        kind = 0
        If pieceSize > 0 And last > start Then
            If piece(pieceSize - 1) = 61 And legacy Then If HeadHas("QUOTED-PRINTABLE") Then kind = 2
            If kind = 0 Then
                If source(start) = 32 Or source(start) = 9 Then
                    kind = 1
                ElseIf legacy Then
                    If Not HasColon(source, start, last) Then If HeadHas("BASE64") Or HeadHas("ENCODING=B") Then kind = 3
                End If
            End If
        End If
        If kind = 0 Then
            If pieceSize > 0 Then TakeLine stack, found, problems, begun, legacy
            pieceSize = 0
            begun = number
            AddPiece source, start, last - start
        ElseIf kind = 1 Then
            ' (2.1 folds at a space, which stays; later versions put one in.)
            If legacy And Not (HeadHas("BASE64") Or HeadHas("ENCODING=B")) Then
                AddPiece source, start, last - start
            Else
                AddPiece source, start + 1, last - start - 1
            End If
        ElseIf kind = 2 Then
            pieceSize = pieceSize - 1
            AddPiece source, start, last - start
        Else
            AddPiece source, start, last - start
        End If
        start = last + 1
        If last < total - 1 Then If source(last) = 13 And source(last + 1) = 10 Then start = last + 2
        number = number + 1
    Loop
    If pieceSize > 0 Then TakeLine stack, found, problems, begun, legacy
    If stack.Count > 0 Then
        problems.Add "The file ends in the middle of a " & stack(1).ComponentName & "."
        stack(1).Broken = True
        found.Add stack(1)
    End If
    pieceSize = 0
End Function

' Whether it is UTF-8 without a mark in front. A fold may stand inside of a
' letter: careless programs count bytes.
Private Function IsFoldedUtf8(bytes() As Byte, ByVal size As Long) As Boolean
    Dim i As Long, more As Long, c As Long
    If bytes(0) = 239 Or bytes(0) >= 254 Then Exit Function
    Do While i < size
        c = bytes(i)
        If more > 0 Then
            If c = 13 Or c = 10 Then
                If c = 13 And i + 1 < size Then If bytes(i + 1) = 10 Then i = i + 1
                i = i + 1
                If i >= size Then Exit Function
                If bytes(i) <> 32 And bytes(i) <> 9 Then Exit Function
            ElseIf (c And 192) = 128 Then
                more = more - 1
            Else
                Exit Function
            End If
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
        i = i + 1
    Loop
    IsFoldedUtf8 = more = 0
End Function

' The first object in a text, or Nothing.
Public Function ParseComponent(ByVal text As String) As WfcDavComponent
    Dim bytes() As Byte, all As Collection, problems As Collection
    If text = "" Then Exit Function
    bytes = Utf8Bytes(text)
    Set all = ParseComponents(bytes, UBound(bytes) + 1, problems)
    If all.Count > 0 Then Set ParseComponent = all(1)
End Function

Private Sub AddPiece(source() As Byte, ByVal first As Long, ByVal count As Long)
    Dim i As Long
    If count <= 0 Then Exit Sub
    If pieceSize + count > UBound(piece) Then ReDim Preserve piece(0 To (pieceSize + count) * 2)
    For i = 0 To count - 1
        piece(pieceSize + i) = source(first + i)
    Next
    pieceSize = pieceSize + count
End Sub

Private Function HasColon(source() As Byte, ByVal first As Long, ByVal last As Long) As Boolean
    Dim i As Long
    For i = first To last - 1
        If source(i) = 58 Then HasColon = True: Exit Function
    Next
End Function

Private Function ColonOfPiece() As Long
    Dim i As Long, quoted As Boolean, first As Long
    first = -1
    For i = 0 To pieceSize - 1
        If piece(i) = 34 Then
            quoted = Not quoted
        ElseIf piece(i) = 58 Then
            If first < 0 Then first = i
            If Not quoted Then ColonOfPiece = i: Exit Function
        End If
    Next
    ColonOfPiece = first    ' (a quote that never ends, or no colon: -1)
End Function

Private Function HeadHas(ByVal word As String) As Boolean
    Dim at As Long
    at = ColonOfPiece()
    If at > 0 Then HeadHas = InStr(UCase$(Utf8Text(piece, 0, at)), word) > 0
End Function

Private Sub TakeLine(stack As Collection, found As Collection, problems As Collection, _
        ByVal number As Long, legacy As Boolean)
    Dim at As Long, head As String, value As String, one As WfcDavLine, component As WfcDavComponent
    Dim name As String, i As Long
    at = ColonOfPiece()
    If at <= 0 Then
        head = Trim$(Utf8Text(piece, 0, IIf(pieceSize > 60, 60, pieceSize)))
        If head <> "" Then problems.Add "Line " & number & " is no property and was left out: " & head
        Exit Sub
    End If
    For i = 0 To at - 1
        If piece(i) < 32 And piece(i) <> 9 Then
            problems.Add "Line " & number & " has control characters in its name and was left out."
            Exit Sub
        End If
    Next
    head = Utf8Text(piece, 0, at)
    value = Utf8Text(piece, at + 1, pieceSize - at - 1)
    Set one = New WfcDavLine
    one.Load head, value
    name = one.LineName
    If name = "BEGIN" And one.Group = "" Then
        If stack.Count >= MostDepth Then
            problems.Add "Line " & number & ": too many objects inside each other."
            Exit Sub
        End If
        Set component = New WfcDavComponent
        component.ComponentName = UCase$(Trim$(value))
        If stack.Count > 0 Then
            If component.ComponentName = "VCARD" And stack(stack.Count).ComponentName = "VCARD" Then
                ' (Only AGENT of 2.1 has a card in a card. Else an END is missing.)
                If Not EndsWithAgent(stack(stack.Count)) Then
                    problems.Add "Line " & number & ": a VCARD begins before the last one has ended."
                    stack(1).Broken = True
                    found.Add stack(1)
                    Do While stack.Count > 0
                        stack.Remove stack.Count
                    Loop
                End If
            End If
        End If
        If stack.Count > 0 Then stack(stack.Count).Children.Add component Else legacy = False
        stack.Add component
    ElseIf name = "END" And one.Group = "" Then
        name = UCase$(Trim$(value))
        For i = stack.Count To 1 Step -1
            If stack(i).ComponentName = name Then Exit For
        Next
        If i = 0 Then
            problems.Add "Line " & number & ": END:" & Left$(name, 40) & " without its BEGIN."
            Exit Sub
        End If
        If i < stack.Count Then problems.Add "Line " & number & ": the END of a " & stack(stack.Count).ComponentName & " is missing."
        Do While stack.Count > i
            stack.Remove stack.Count
        Loop
        If i = 1 Then found.Add stack(1)
        stack.Remove i
    ElseIf stack.Count = 0 Then
        problems.Add "Line " & number & " stands outside of any object and was left out: " & Left$(head, 40)
    ElseIf name = "" Then
        problems.Add "Line " & number & " has no name and was left out."
    Else
        If name = "VERSION" Then legacy = Trim$(value) = "2.1"
        stack(stack.Count).Lines.Add one
    End If
End Sub

Private Function EndsWithAgent(ByVal component As WfcDavComponent) As Boolean
    If component.Lines.Count = 0 Then Exit Function
    EndsWithAgent = component.Lines(component.Lines.Count).LineName = "AGENT"
End Function

' Writes one line, folded after 75 bytes and never inside of a letter.
Public Sub AddFolded(ByVal out As WfcDavBuffer, ByVal text As String)
    Dim bytes() As Byte, size As Long, folded() As Byte, i As Long, n As Long, width As Long, cut As Long
    bytes = Utf8Bytes(text)
    size = UBound(bytes) + 1
    If size <= 75 Then
        out.AddBytes bytes, 0, size
        out.Add vbCrLf
        Exit Sub
    End If
    ReDim folded(0 To size + (size \ 70 + 2) * 3)
    width = 75
    Do While i < size
        cut = i + width
        If cut >= size Then
            cut = size
        Else
            Do While cut > i + 1 And (bytes(cut) And 192) = 128
                cut = cut - 1
            Loop
        End If
        Do While i < cut
            folded(n) = bytes(i)
            n = n + 1
            i = i + 1
        Loop
        folded(n) = 13
        folded(n + 1) = 10
        n = n + 2
        If i < size Then folded(n) = 32: n = n + 1
        width = 74
    Loop
    out.AddBytes folded, 0, n
End Sub

' ----- Escapes of values

Public Function EscapeText(ByVal plain As String) As String
    plain = Replace(plain, "\", "\\")
    plain = Replace(plain, ",", "\,")
    plain = Replace(plain, ";", "\;")
    plain = Replace(plain, vbCrLf, "\n")
    plain = Replace(plain, vbCr, "\n")
    EscapeText = Replace(plain, vbLf, "\n")
End Function

' Line breaks become CR LF, as the text boxes of Windows have them.
Public Function UnescapeText(ByVal value As String) As String
    Dim at As Long, start As Long, out As String, one As String
    at = InStr(value, "\")
    If at = 0 Then UnescapeText = value: Exit Function
    start = 1
    Do While at > 0
        one = Mid$(value, at + 1, 1)
        out = out & Mid$(value, start, at - start)
        Select Case one
            Case "n", "N": out = out & vbCrLf
            Case "\", ",", ";", ":": out = out & one
            Case Else: out = out & "\" & one    ' (no escape at all: it stays)
        End Select
        start = at + 2
        at = InStr(start, value, "\")
    Loop
    UnescapeText = out & Mid$(value, start)
End Function

' Cuts a value at each `mark` that is not escaped: N and ADR at ";", their
' parts and CATEGORIES at ",". The parts are still escaped.
Public Function SplitValue(ByVal value As String, ByVal mark As String) As String()
    Dim bytes() As Byte, parts() As String, i As Long, n As Long, start As Long, sign As Long
    ReDim parts(0 To 0)
    If InStr(value, mark) = 0 Then
        parts(0) = value
        SplitValue = parts
        Exit Function
    End If
    bytes = Utf8Bytes(value)
    sign = Asc(mark)
    ReDim parts(0 To 7)
    Do While i <= UBound(bytes)
        If bytes(i) = 92 Then
            i = i + 1
        ElseIf bytes(i) = sign Then
            If n + 1 > UBound(parts) Then ReDim Preserve parts(0 To n * 2)
            parts(n) = Utf8Text(bytes, start, i - start)
            n = n + 1
            start = i + 1
        End If
        i = i + 1
    Loop
    parts(n) = Utf8Text(bytes, start, UBound(bytes) + 1 - start)
    ReDim Preserve parts(0 To n)
    SplitValue = parts
End Function

' ----- Values of parameters

Public Function EncodeParameter(ByVal plain As String) As String
    Dim out As String
    out = Replace(plain, "^", "^^")
    out = Replace(out, vbCrLf, "^n")
    out = Replace(out, vbCr, "^n")
    out = Replace(out, vbLf, "^n")
    out = Replace(out, """", "^'")
    If InStr(out, ",") > 0 Or InStr(out, ";") > 0 Or InStr(out, ":") > 0 Then out = """" & out & """"
    EncodeParameter = out
End Function

Public Function DecodeParameter(ByVal raw As String) As String
    Dim at As Long, start As Long, out As String
    at = InStr(raw, "^")
    If at = 0 Then DecodeParameter = raw: Exit Function
    start = 1
    Do While at > 0
        out = out & Mid$(raw, start, at - start)
        Select Case Mid$(raw, at + 1, 1)
            Case "n": out = out & vbCrLf
            Case "^": out = out & "^"
            Case "'": out = out & """"
            Case Else: out = out & Mid$(raw, at, 2)
        End Select
        start = at + 2
        at = InStr(start, raw, "^")
    Loop
    DecodeParameter = out & Mid$(raw, start)
End Function

' ----- Quoted-printable (vCard 2.1)

Public Function QuotedPrintableBytes(ByVal text As String, size As Long) As Byte()
    Dim bytes() As Byte, i As Long, pair As String
    bytes = Utf8Bytes(text)
    size = 0
    If text = "" Then QuotedPrintableBytes = bytes: Exit Function
    Do While i <= UBound(bytes)
        bytes(size) = bytes(i)
        If bytes(i) = 61 And i + 2 <= UBound(bytes) Then
            pair = Chr$(bytes(i + 1)) & Chr$(bytes(i + 2))
            If pair Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
                bytes(size) = CLng("&H" & pair)
                i = i + 2
            End If
        End If
        size = size + 1
        i = i + 1
    Loop
    QuotedPrintableBytes = bytes
End Function
