Attribute VB_Name = "WfcDavMerge"
Option Explicit

' Merges two changed versions of an object with the one both came from. The
' rules are in docs/design.md.

' Properties that say when or by what an object was written: never a conflict.
Private Const Stamps As String = " REV PRODID DTSTAMP LAST-MODIFIED CREATED SEQUENCE "

' True with the merged object in `merged`. False when both changed the same.
' `singles` names the properties that an object has just once, with spaces
' around each: " FN N BDAY ".
Public Function MergeComponents(ByVal base As WfcDavComponent, ByVal mine As WfcDavComponent, _
        ByVal theirs As WfcDavComponent, ByVal singles As String, merged As WfcDavComponent) As Boolean
    Dim names As New Collection, name As Variant, one As WfcDavLine, kept As Collection
    Dim out As WfcDavComponent
    Set merged = Nothing
    If base Is Nothing Or mine Is Nothing Or theirs Is Nothing Then Exit Function
    If mine.ComponentName <> theirs.ComponentName Then Exit Function
    If mine.TextOf("VERSION") <> theirs.TextOf("VERSION") Then Exit Function
    Set out = New WfcDavComponent
    out.ComponentName = mine.ComponentName
    CollectNames theirs, names
    CollectNames mine, names
    If GroupsClash(base, mine, theirs) Then Exit Function
    For Each name In names
        Set kept = MergeLines(base.All(name), mine.All(name), theirs.All(name), _
            InStr(singles, " " & name & " ") > 0, InStr(Stamps, " " & name & " ") > 0)
        If kept Is Nothing Then Exit Function
        For Each one In kept
            out.Lines.Add one.Copy()
        Next
    Next
    If Not MergeChildren(base, mine, theirs, singles, out) Then Exit Function
    Set merged = out
    MergeComponents = True
End Function

' Whether two objects say the same, whatever the order of their lines. Times
' of writing do not count.
Public Function SameComponents(ByVal first As WfcDavComponent, ByVal second As WfcDavComponent) As Boolean
    If first Is Nothing Or second Is Nothing Then Exit Function
    SameComponents = Fingerprint(first) = Fingerprint(second)
End Function

Private Function Fingerprint(ByVal component As WfcDavComponent) As String
    Dim keys() As String, n As Long, one As WfcDavLine, child As WfcDavComponent
    ReDim keys(0 To component.Lines.Count + component.Children.Count)
    For Each one In component.Lines
        If InStr(Stamps, " " & one.LineName & " ") = 0 Then keys(n) = one.Key: n = n + 1
    Next
    For Each child In component.Children
        keys(n) = Fingerprint(child)
        n = n + 1
    Next
    SortTexts keys, n
    Fingerprint = component.ComponentName & vbLf & Join(keys, vbLf)
End Function

Private Sub SortTexts(texts() As String, ByVal count As Long)
    Dim i As Long, k As Long, one As String
    For i = 1 To count - 1
        one = texts(i)
        k = i - 1
        Do While k >= 0
            If StrComp(texts(k), one, vbBinaryCompare) <= 0 Then Exit Do
            texts(k + 1) = texts(k)
            k = k - 1
        Loop
        texts(k + 1) = one
    Next
End Sub

Private Sub CollectNames(ByVal component As WfcDavComponent, names As Collection)
    Dim one As WfcDavLine, known As Variant, there As Boolean
    For Each one In component.Lines
        there = False
        For Each known In names
            If known = one.LineName Then there = True: Exit For
        Next
        If Not there Then names.Add one.LineName
    Next
End Sub

Private Function Holds(ByVal lines As Collection, ByVal key As String) As Boolean
    Dim one As WfcDavLine
    For Each one In lines
        If one.Key = key Then Holds = True: Exit Function
    Next
End Function

Private Function SameLines(ByVal first As Collection, ByVal second As Collection) As Boolean
    Dim one As WfcDavLine
    If first.Count <> second.Count Then Exit Function
    For Each one In first
        If Not Holds(second, one.Key) Then Exit Function
    Next
    SameLines = True
End Function

' The lines of one property, or Nothing for a conflict.
Private Function MergeLines(ByVal base As Collection, ByVal mine As Collection, _
        ByVal theirs As Collection, ByVal single_ As Boolean, ByVal stamp As Boolean) As Collection
    Dim out As New Collection, one As WfcDavLine, lostHere As Long, lostThere As Long, lostBoth As Long
    Dim newHere As Long, newThere As Long, added As Boolean
    If SameLines(mine, theirs) Or SameLines(mine, base) Then Set MergeLines = theirs: Exit Function
    If SameLines(theirs, base) Then Set MergeLines = mine: Exit Function
    If stamp Then
        ' (The later one: times are of the same length, SEQUENCE is a number.)
        Set MergeLines = theirs
        If mine.Count > 0 And theirs.Count > 0 Then
            If mine(1).LineName = "SEQUENCE" Then
                If Val(mine(1).Value) > Val(theirs(1).Value) Then Set MergeLines = mine
            ElseIf mine(1).Value > theirs(1).Value Then
                Set MergeLines = mine
            End If
        End If
        Exit Function
    End If
    If single_ Then Exit Function
    For Each one In base
        If Not Holds(mine, one.Key) Then
            lostHere = lostHere + 1
            If Not Holds(theirs, one.Key) Then lostBoth = lostBoth + 1
        End If
        If Not Holds(theirs, one.Key) Then lostThere = lostThere + 1
    Next
    For Each one In theirs
        If Holds(base, one.Key) Then
            If Holds(mine, one.Key) Then out.Add one
        Else
            out.Add one
            If Not Holds(mine, one.Key) Then newThere = newThere + 1
        End If
    Next
    For Each one In mine
        If Not Holds(base, one.Key) And Not Holds(theirs, one.Key) Then
            out.Add one
            newHere = newHere + 1
        End If
    Next
    ' A line that both replaced, or that one replaced and the other took away.
    If lostBoth > 0 And newHere + newThere > 0 Then Exit Function
    Set MergeLines = out
End Function

' Both sides gave new lines the same group name, such as `item2`.
Private Function GroupsClash(ByVal base As WfcDavComponent, ByVal mine As WfcDavComponent, _
        ByVal theirs As WfcDavComponent) As Boolean
    Dim one As WfcDavLine, other As WfcDavLine
    For Each one In mine.Lines
        If one.Group <> "" Then
            If Not Holds(base.Lines, one.Key) And Not Holds(theirs.Lines, one.Key) Then
                For Each other In theirs.Lines
                    If SameName(other.Group, one.Group) Then
                        If Not Holds(base.Lines, other.Key) And Not Holds(mine.Lines, other.Key) Then GroupsClash = True: Exit Function
                    End If
                Next
            End If
        End If
    Next
End Function

' ----- Components inside: events with their exceptions, alarms, time zones

Private Function ChildKey(ByVal child As WfcDavComponent, ByVal among As Collection) As String
    Dim other As WfcDavComponent, number As Long, key As String
    key = PlainChildKey(child)
    For Each other In among
        If other Is child Then Exit For
        If PlainChildKey(other) = key Then number = number + 1
    Next
    ChildKey = key & "|" & number
End Function

Private Function PlainChildKey(ByVal child As WfcDavComponent) As String
    PlainChildKey = child.ComponentName & "|" & child.TextOf("UID") & "|" & _
        child.TextOf("RECURRENCE-ID") & "|" & child.TextOf("TZID")
End Function

Private Function ChildOf(ByVal component As WfcDavComponent, ByVal key As String) As WfcDavComponent
    Dim child As WfcDavComponent
    For Each child In component.Children
        If ChildKey(child, component.Children) = key Then Set ChildOf = child: Exit Function
    Next
End Function

Private Function MergeChildren(ByVal base As WfcDavComponent, ByVal mine As WfcDavComponent, _
        ByVal theirs As WfcDavComponent, ByVal singles As String, ByVal out As WfcDavComponent) As Boolean
    Dim child As WfcDavComponent, key As String, b As WfcDavComponent, other As WfcDavComponent
    Dim both As WfcDavComponent
    For Each child In theirs.Children
        key = ChildKey(child, theirs.Children)
        Set b = ChildOf(base, key)
        Set other = ChildOf(mine, key)
        If other Is Nothing Then
            If b Is Nothing Then
                out.Children.Add child.Copy()           ' new there
            ElseIf Not SameComponents(b, child) Then
                Exit Function                           ' deleted here, changed there
            End If
        ElseIf SameComponents(other, child) Then
            out.Children.Add child.Copy()
        ElseIf b Is Nothing Then
            Exit Function                               ' new on both sides, not the same
        Else
            If Not MergeComponents(b, other, child, singles, both) Then Exit Function
            out.Children.Add both
        End If
    Next
    For Each child In mine.Children
        key = ChildKey(child, mine.Children)
        If ChildOf(theirs, key) Is Nothing Then
            Set b = ChildOf(base, key)
            If b Is Nothing Then
                out.Children.Add child.Copy()           ' new here
            ElseIf Not SameComponents(b, child) Then
                Exit Function                           ' changed here, deleted there
            End If
        End If
    Next
    MergeChildren = True
End Function
