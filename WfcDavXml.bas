Attribute VB_Name = "WfcDavXml"
Option Explicit

' Reads the XML of WebDAV answers into nodes: elements, attributes, text,
' CDATA, namespaces. A document type is refused, and with it all entities
' that a server could define; WebDAV needs none.

Private Const MostDepth As Long = 100

Private data() As Byte
Private total As Long
Private at As Long
Private prefixes(0 To 999) As String
Private spaces(0 To 999) As String
Private levels(0 To 999) As Long
Private spaceCount As Long

' The root element, or Nothing with the reason in `problem`.
Public Function ParseXml(bytes() As Byte, ByVal size As Long, problem As String) As WfcDavNode
    Dim stack As New Collection, root As WfcDavNode, node As WfcDavNode, start As Long, closed As Boolean
    Dim name As String
    problem = ""
    If size <= 0 Then problem = "The XML is empty.": Exit Function
    data = FileAsUtf8(bytes, size)
    total = UBound(data) + 1
    at = 0
    spaceCount = 0
    Do While at < total
        If data(at) <> 60 Then
            start = at
            Do While at < total
                If data(at) = 60 Then Exit Do
                at = at + 1
            Loop
            If stack.Count > 0 Then
                Set node = stack(stack.Count)
                node.Text = node.Text & PlainText(start, at - start)
            End If
        ElseIf Follows("<!--") Then
            If Not SkipPast("-->") Then problem = "A comment does not end.": Exit Function
        ElseIf Follows("<![CDATA[") Then
            start = at + 9
            If Not SkipPast("]]>") Then problem = "A CDATA section does not end.": Exit Function
            If stack.Count > 0 Then
                Set node = stack(stack.Count)
                node.Text = node.Text & Utf8Text(data, start, at - 3 - start)
            End If
        ElseIf Follows("<?") Then
            If Not SkipPast("?>") Then problem = "An instruction does not end.": Exit Function
        ElseIf Follows("<!") Then
            problem = "The XML has a document type, which is refused."
            Exit Function
        ElseIf Follows("</") Then
            at = at + 2
            name = TakeName()
            SkipBlanks
            If at >= total Then problem = "An end tag does not end.": Exit Function
            If data(at) <> 62 Or stack.Count = 0 Then problem = "The end of " & name & " is in a wrong place.": Exit Function
            at = at + 1
            If Mid$(name, InStr(name, ":") + 1) <> stack(stack.Count).LocalName Then problem = "The end of " & name & " is in a wrong place.": Exit Function
            stack.Remove stack.Count
            DropSpaces stack.Count
        Else
            at = at + 1
            If stack.Count >= MostDepth Then problem = "The XML is too deep.": Exit Function
            If stack.Count = 0 And Not root Is Nothing Then problem = "The XML has more than one root.": Exit Function
            Set node = TakeElement(stack.Count, closed, problem)
            If node Is Nothing Then Exit Function
            If stack.Count = 0 Then Set root = node Else stack(stack.Count).Children.Add node
            If closed Then DropSpaces stack.Count Else stack.Add node
        End If
    Loop
    If stack.Count > 0 Then problem = "The XML ends before the end of " & stack(stack.Count).LocalName & ".": Exit Function
    If root Is Nothing Then problem = "The XML has no element.": Exit Function
    Set ParseXml = root
End Function

Private Function TakeElement(ByVal depth As Long, closed As Boolean, problem As String) As WfcDavNode
    Dim node As New WfcDavNode, name As String, label As String, start As Long, quote As Long
    Dim value As String
    closed = False
    name = TakeName()
    If name = "" Then problem = "A tag has no name.": Exit Function
    Do
        SkipBlanks
        If at >= total Then problem = "The tag " & name & " does not end.": Exit Function
        If data(at) = 62 Then
            at = at + 1
            Exit Do
        ElseIf Follows("/>") Then
            at = at + 2
            closed = True
            Exit Do
        End If
        label = TakeName()
        SkipBlanks
        If label = "" Or at >= total - 1 Then problem = "The tag " & name & " is damaged.": Exit Function
        If data(at) <> 61 Then problem = "The tag " & name & " is damaged.": Exit Function
        at = at + 1
        SkipBlanks
        If at >= total Then problem = "The tag " & name & " is damaged.": Exit Function
        quote = data(at)
        If quote <> 34 And quote <> 39 Then problem = "The tag " & name & " is damaged.": Exit Function
        at = at + 1
        start = at
        Do While at < total
            If data(at) = quote Then Exit Do
            at = at + 1
        Loop
        If at >= total Then problem = "The tag " & name & " is damaged.": Exit Function
        value = PlainText(start, at - start)
        at = at + 1
        If label = "xmlns" Or Left$(label, 6) = "xmlns:" Then
            If spaceCount > UBound(spaces) Then problem = "The XML has too many namespaces.": Exit Function
            prefixes(spaceCount) = Mid$(label, 7)
            spaces(spaceCount) = value
            levels(spaceCount) = depth
            spaceCount = spaceCount + 1
        Else
            node.AddAttribute label, value
        End If
    Loop
    node.LocalName = Mid$(name, InStr(name, ":") + 1)
    node.Space = SpaceOf(IIf(InStr(name, ":") > 0, Left$(name, InStr(name & ":", ":") - 1), ""))
    Set TakeElement = node
End Function

Private Function SpaceOf(ByVal prefix As String) As String
    Dim i As Long
    For i = spaceCount - 1 To 0 Step -1
        If prefixes(i) = prefix Then SpaceOf = spaces(i): Exit Function
    Next
End Function

Private Sub DropSpaces(ByVal depth As Long)
    Do While spaceCount > 0
        If levels(spaceCount - 1) < depth Then Exit Do
        spaceCount = spaceCount - 1
    Loop
End Sub

Private Function Follows(ByVal mark As String) As Boolean
    Dim i As Long
    If at + Len(mark) > total Then Exit Function
    For i = 1 To Len(mark)
        If data(at + i - 1) <> Asc(Mid$(mark, i, 1)) Then Exit Function
    Next
    Follows = True
End Function

Private Function SkipPast(ByVal mark As String) As Boolean
    Dim first As Long
    first = Asc(mark)
    Do While at < total
        If data(at) = first Then If Follows(mark) Then at = at + Len(mark): SkipPast = True: Exit Function
        at = at + 1
    Loop
End Function

Private Sub SkipBlanks()
    Do While at < total
        If data(at) > 32 Then Exit Do
        at = at + 1
    Loop
End Sub

Private Function TakeName() As String
    Dim start As Long
    start = at
    Do While at < total
        Select Case data(at)
            Case 0 To 32, 34, 39, 47, 60, 61, 62: Exit Do
        End Select
        at = at + 1
    Loop
    TakeName = Utf8Text(data, start, at - start)
End Function

' Text with &lt; and its like undone, and line ends as single line feeds.
Private Function PlainText(ByVal start As Long, ByVal count As Long) As String
    Dim out() As Byte, i As Long, n As Long, last As Long, c As Long, mark As Long, name As String
    If count <= 0 Then Exit Function
    ReDim out(0 To count + 3)
    i = start
    last = start + count
    Do While i < last
        c = data(i)
        If c = 13 Then
            out(n) = 10
            n = n + 1
            If i + 1 < last Then If data(i + 1) = 10 Then i = i + 1
        ElseIf c = 38 Then
            mark = i + 1
            Do While mark < last And mark < i + 12
                If data(mark) = 59 Then Exit Do
                mark = mark + 1
            Loop
            name = ""
            If mark < last Then If data(mark) = 59 Then name = Utf8Text(data, i + 1, mark - i - 1)
            c = EntityCode(name)
            If c < 0 Then
                out(n) = 38     ' (not one of the five: left as it is)
                n = n + 1
            Else
                n = PutLetter(out, n, c)
                i = mark
            End If
        Else
            out(n) = c
            n = n + 1
        End If
        i = i + 1
    Loop
    PlainText = Utf8Text(out, 0, n)
End Function

Private Function EntityCode(ByVal name As String) As Long
    Dim digits As String
    EntityCode = -1
    Select Case name
        Case "amp": EntityCode = 38
        Case "lt": EntityCode = 60
        Case "gt": EntityCode = 62
        Case "quot": EntityCode = 34
        Case "apos": EntityCode = 39
        Case Else
            If Left$(name, 2) = "#x" Then
                digits = Mid$(name, 3)
                If digits = "" Or Len(digits) > 6 Or digits Like "*[!0-9A-Fa-f]*" Then Exit Function
                EntityCode = HexNumber(digits)
            ElseIf Left$(name, 1) = "#" Then
                digits = Mid$(name, 2)
                If digits = "" Or Len(digits) > 7 Or digits Like "*[!0-9]*" Then Exit Function
                EntityCode = CLng(digits)
            End If
            If EntityCode > &H10FFFF Or EntityCode = 0 Then EntityCode = &HFFFD&
    End Select
End Function

Private Function PutLetter(out() As Byte, ByVal n As Long, ByVal c As Long) As Long
    If c < 128 Then
        out(n) = c
        PutLetter = n + 1
    ElseIf c < 2048 Then
        out(n) = 192 Or (c \ 64)
        out(n + 1) = 128 Or (c And 63)
        PutLetter = n + 2
    ElseIf c < 65536 Then
        out(n) = 224 Or (c \ 4096)
        out(n + 1) = 128 Or ((c \ 64) And 63)
        out(n + 2) = 128 Or (c And 63)
        PutLetter = n + 3
    Else
        out(n) = 240 Or (c \ 262144)
        out(n + 1) = 128 Or ((c \ 4096) And 63)
        out(n + 2) = 128 Or ((c \ 64) And 63)
        out(n + 3) = 128 Or (c And 63)
        PutLetter = n + 4
    End If
End Function
