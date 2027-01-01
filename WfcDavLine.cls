VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WfcDavLine"
Option Explicit

' One content line of a vCard or iCalendar object, unfolded:
'
'     item1.TEL;TYPE=home,voice;PREF=1:+1 555 0100
'     group NAME parameters           value
'
' The line keeps the text it was read from, so what is not changed is written
' as it came. Names count without regard to capitals.

Private headText As String      ' all before the colon
Private valueText As String     ' all after it, still escaped
Private parsed As Boolean
Private groupText As String
Private nameText As String      ' in capitals
Private paramCount As Long
Private paramNames() As String  ' in capitals; "" for a bare word of vCard 2.1
Private paramTexts() As String  ' as written: quotes, commas and ^ included

Public Sub Load(ByVal head As String, ByVal value As String)
    headText = head
    valueText = value
    parsed = False
End Sub

Public Property Get Head() As String
    Head = headText
End Property

' The value as it stands in the file. See UnescapeText and SplitValue.
Public Property Get Value() As String
    Value = valueText
End Property

Public Property Let Value(ByVal text As String)
    valueText = Replace(Replace(text, vbCr, ""), vbLf, "")
End Property

' The value as text, with \n, \, and \; undone.
Public Property Get Text() As String
    Text = UnescapeText(valueText)
End Property

Public Property Let Text(ByVal plain As String)
    valueText = EscapeText(plain)
End Property

Public Property Get LineName() As String
    If Not parsed Then Parse
    LineName = nameText
End Property

Public Property Let LineName(ByVal name As String)
    If Not parsed Then Parse
    nameText = UCase$(name)
    Rebuild
End Property

Public Property Get Group() As String
    If Not parsed Then Parse
    Group = groupText
End Property

Public Property Let Group(ByVal name As String)
    If Not parsed Then Parse
    groupText = name
    Rebuild
End Property

' For comparing lines: the same text for the same meaning.
Public Property Get Key() As String
    Dim i As Long, out As String
    If Not parsed Then Parse
    out = UCase$(groupText) & "." & nameText
    For i = 0 To paramCount - 1
        out = out & ";" & paramNames(i) & "=" & paramTexts(i)
    Next
    Key = out & ":" & valueText
End Property

Public Function Copy() As WfcDavLine
    Set Copy = New WfcDavLine
    Copy.Load headText, valueText
End Function

' ----- Parameters

Public Property Get ParameterCount() As Long
    If Not parsed Then Parse
    ParameterCount = paramCount
End Property

Public Property Get ParameterName(ByVal index As Long) As String
    If Not parsed Then Parse
    ParameterName = paramNames(index)
End Property

' The parameter as written, quotes included.
Public Property Get ParameterRaw(ByVal index As Long) As String
    If Not parsed Then Parse
    ParameterRaw = paramTexts(index)
End Property

Public Function HasParameter(ByVal name As String) As Boolean
    Dim i As Long
    If Not parsed Then Parse
    For i = 0 To paramCount - 1
        If paramNames(i) = UCase$(name) Then HasParameter = True: Exit Function
    Next
End Function

' The first value of a parameter, "" for none.
Public Function Parameter(ByVal name As String) As String
    Dim values As Collection
    Set values = ParameterValues(name)
    If values.Count > 0 Then Parameter = values(1)
End Function

' All values, of `TYPE=home,work` as of `TYPE=home;TYPE=work`.
Public Function ParameterValues(ByVal name As String) As Collection
    Dim values As New Collection, i As Long
    If Not parsed Then Parse
    For i = 0 To paramCount - 1
        ' (TYPE="work,fax" are two values all the same: RFC 6350, 5.6.)
        If paramNames(i) = UCase$(name) Then AddParts IIf(paramNames(i) = "TYPE", Replace(paramTexts(i), """", ""), paramTexts(i)), values
    Next
    Set ParameterValues = values
End Function

' Whether a word is among the values, in any capitals.
Public Function HasValue(ByVal name As String, ByVal word As String) As Boolean
    Dim one As Variant
    For Each one In ParameterValues(name)
        If SameName(CStr(one), word) Then HasValue = True: Exit Function
    Next
End Function

' Sets a parameter to one value; "" takes it away.
Public Sub SetParameter(ByVal name As String, ByVal value As String)
    If value = "" Then RemoveParameter name Else SetParameterRaw name, EncodeParameter(value)
End Sub

' Sets a parameter to text that is encoded already: `home,work`.
Public Sub SetParameterRaw(ByVal name As String, ByVal raw As String)
    Dim i As Long, n As Long, done As Boolean
    If Not parsed Then Parse
    name = UCase$(name)
    For i = 0 To paramCount - 1
        If paramNames(i) <> name Or Not done Then
            If paramNames(i) = name Then
                paramTexts(i) = raw
                done = True
            End If
            paramNames(n) = paramNames(i)
            paramTexts(n) = paramTexts(i)
            n = n + 1
        End If
    Next
    paramCount = n
    If Not done Then AddParameter name, raw
    Rebuild
End Sub

Public Sub RemoveParameter(ByVal name As String)
    Dim i As Long, n As Long
    If Not parsed Then Parse
    For i = 0 To paramCount - 1
        If paramNames(i) <> UCase$(name) Then
            paramNames(n) = paramNames(i)
            paramTexts(n) = paramTexts(i)
            n = n + 1
        End If
    Next
    paramCount = n
    Rebuild
End Sub

Private Sub AddParameter(ByVal name As String, ByVal raw As String)
    If paramCount = 0 Then
        ReDim paramNames(0 To 3)
        ReDim paramTexts(0 To 3)
    ElseIf paramCount > UBound(paramNames) Then
        ReDim Preserve paramNames(0 To paramCount * 2)
        ReDim Preserve paramTexts(0 To paramCount * 2)
    End If
    paramNames(paramCount) = name
    paramTexts(paramCount) = raw
    paramCount = paramCount + 1
End Sub

Private Sub Rebuild()
    Dim i As Long
    headText = nameText
    If groupText <> "" Then headText = groupText & "." & nameText
    For i = 0 To paramCount - 1
        headText = headText & ";"
        If paramNames(i) <> "" Then headText = headText & paramNames(i) & "="
        headText = headText & paramTexts(i)
    Next
End Sub

Private Sub Parse()
    Dim parts As Collection, i As Long, at As Long, one As String
    parsed = True
    paramCount = 0
    Set parts = CutOutsideQuotes(headText, ";")
    one = parts(1)
    at = InStr(one, ".")
    If at > 0 Then groupText = Left$(one, at - 1) Else groupText = ""
    nameText = UCase$(Trim$(Mid$(one, at + 1)))
    For i = 2 To parts.Count
        one = parts(i)
        at = InStr(one, "=")
        If at > 0 And (InStr(one, """") = 0 Or InStr(one, """") > at) Then
            AddParameter UCase$(Trim$(Left$(one, at - 1))), Mid$(one, at + 1)
        ElseIf one <> "" Then
            AddParameter "", one
        End If
    Next
End Sub

Private Sub AddParts(ByVal raw As String, values As Collection)
    Dim one As Variant, text As String
    For Each one In CutOutsideQuotes(raw, ",")
        text = Trim$(one)
        If Len(text) >= 2 And Left$(text, 1) = """" And Right$(text, 1) = """" Then text = Mid$(text, 2, Len(text) - 2)
        values.Add DecodeParameter(text)
    Next
End Sub

Private Function CutOutsideQuotes(ByVal text As String, ByVal mark As String) As Collection
    Dim parts As New Collection, i As Long, start As Long, quoted As Boolean, one As String
    Set CutOutsideQuotes = parts
    If InStr(text, mark) = 0 Then parts.Add text: Exit Function
    start = 1
    For i = 1 To Len(text)
        one = Mid$(text, i, 1)
        If one = """" Then
            quoted = Not quoted
        ElseIf one = mark And Not quoted Then
            parts.Add Mid$(text, start, i - start)
            start = i + 1
        End If
    Next
    parts.Add Mid$(text, start)
End Function
