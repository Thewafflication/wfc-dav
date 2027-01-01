Attribute VB_Name = "Checks"
Option Explicit

' Counts checks and prints those that fail.

Public Passed As Long
Public Failed As Long

Public Sub Check(ByVal name As String, ByVal got As Variant, ByVal wanted As Variant)
    If CStr(got) = CStr(wanted) Then
        Passed = Passed + 1
    Else
        Failed = Failed + 1
        Print "FAIL  " & name
        Print "  got    [" & Plain(CStr(got)) & "]"
        Print "  wanted [" & Plain(CStr(wanted)) & "]"
    End If
End Sub

Private Function Plain(ByVal text As String) As String
    text = Replace(Replace(text, vbCr, "<CR>"), vbLf, "<LF>")
    Plain = Left$(text, 600)
End Function

Public Sub Report()
    Print Passed & " passed, " & Failed & " failed"
End Sub
