Attribute VB_Name = "WfcDavWindows"
Option Explicit

' What the library needs of Windows: files with any letters in their names,
' secrets, DNS, random numbers. Another system gets a file with the same public
' procedures.
'
' WFC passes only 32 bits of an argument by value, and a copy of each array. So
' no pointer of 64-bit Windows can be given back to it directly. Pointers stay
' in the bytes where Windows wrote them, and CryptEncodeObject reads the memory
' that such a structure points to (PointedBytes).

Private Declare Function CreateFileW Lib "kernel32" ( _
    path As Byte, ByVal access As Long, ByVal share As Long, ByVal security As Long, _
    ByVal how As Long, ByVal flags As Long, ByVal template As Long) As Long
Private Declare Function ReadFile Lib "kernel32" ( _
    ByVal file As Long, bytes As Byte, ByVal size As Long, done As Long, ByVal overlapped As Long) As Long
Private Declare Function WriteFile Lib "kernel32" ( _
    ByVal file As Long, bytes As Byte, ByVal size As Long, done As Long, ByVal overlapped As Long) As Long
Private Declare Function SetFilePointer Lib "kernel32" ( _
    ByVal file As Long, ByVal distance As Long, ByVal high As Long, ByVal method As Long) As Long
Private Declare Function GetFileSize Lib "kernel32" (ByVal file As Long, ByVal high As Long) As Long
Private Declare Function FlushFileBuffers Lib "kernel32" (ByVal file As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function MoveFileExW Lib "kernel32" (source As Byte, target As Byte, ByVal flags As Long) As Long
Private Declare Function GetFileAttributesExW Lib "kernel32" ( _
    path As Byte, ByVal level As Long, result As Byte) As Long
Private Declare Function GetFileInformationByHandleEx Lib "kernel32" ( _
    ByVal file As Long, ByVal kind As Long, result As Byte, ByVal size As Long) As Long
Private Declare Function SHCreateDirectoryExW Lib "shell32" ( _
    ByVal window As Long, path As Byte, security As Byte) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    target As Byte, source As Byte, ByVal size As Long)
Private Declare Sub CopyToDouble Lib "kernel32" Alias "RtlMoveMemory" ( _
    target As Double, source As Byte, ByVal size As Long)
Private Declare Function BCryptGenRandom Lib "bcrypt" ( _
    ByVal algorithm As Long, result As Byte, ByVal size As Long, ByVal flags As Long) As Long
Private Declare Function CryptProtectData Lib "crypt32" ( _
    source As Byte, ByVal description As Long, ByVal entropy As Long, ByVal reserved As Long, _
    ByVal prompt As Long, ByVal flags As Long, result As Byte) As Long
Private Declare Function CryptUnprotectData Lib "crypt32" ( _
    source As Byte, ByVal description As Long, ByVal entropy As Long, ByVal reserved As Long, _
    ByVal prompt As Long, ByVal flags As Long, result As Byte) As Long
Private Declare Function CryptEncodeObject Lib "crypt32" ( _
    ByVal encoding As Long, ByVal kind As Long, source As Byte, result As Byte, size As Long) As Long
Private Declare Function RtlCreateUnicodeString Lib "ntdll" (target As Byte, source As Byte) As Long
Private Declare Sub RtlFreeUnicodeString Lib "ntdll" (target As Byte)
Private Declare Function WriteThere64 Lib "kernel32" Alias "WideCharToMultiByte" ( _
    ByVal page As Long, ByVal flags As Long, source As Byte, ByVal letters As Long, _
    ByVal target As Double, ByVal room As Long, ByVal default As Long, ByVal used As Long) As Long
Private Declare Function WriteThere32 Lib "kernel32" Alias "WideCharToMultiByte" ( _
    ByVal page As Long, ByVal flags As Long, source As Byte, ByVal letters As Long, _
    ByVal target As Long, ByVal room As Long, ByVal default As Long, ByVal used As Long) As Long
Private Declare Function DnsQuery_W Lib "dnsapi" ( _
    name As Byte, ByVal kind As Long, ByVal options As Long, ByVal extra As Long, _
    results As Byte, ByVal reserved As Long) As Long
Private Declare Sub SleepWindows Lib "kernel32" Alias "Sleep" (ByVal milliseconds As Long)

Private Const NoFile As Long = -1

Private Function Wide(ByVal text As String) As Byte()
    Dim bytes() As Byte
    bytes = text & vbNullChar
    Wide = bytes
End Function

Private Function LongAt(bytes() As Byte, ByVal at As Long) As Long
    LongAt = bytes(at) + bytes(at + 1) * 256& + bytes(at + 2) * 65536 + _
        (bytes(at + 3) And 127) * 16777216
    If bytes(at + 3) > 127 Then LongAt = LongAt Or &H80000000
End Function

Private Function WordAt(bytes() As Byte, ByVal at As Long) As Long
    WordAt = bytes(at) + bytes(at + 1) * 256&
End Function

Private Function PointerSize() As Long
    PointerSize = IIf(LCase$(Environ$("PROCESSOR_ARCHITECTURE")) = "x86", 4, 8)
End Function

' ----- Files

Public Function PathJoin(ByVal folder As String, ByVal name As String) As String
    If Right$(folder, 1) = "\" Then PathJoin = folder & name Else PathJoin = folder & "\" & name
End Function

Private Function AttributesOf(ByVal path As String) As Long
    Dim name() As Byte, result(0 To 35) As Byte
    AttributesOf = -1
    If path = "" Then Exit Function
    name = Wide(path)
    If GetFileAttributesExW(name(0), 0, result(0)) <> 0 Then AttributesOf = result(0)
End Function

Public Function FileThere(ByVal path As String) As Boolean
    Dim found As Long
    found = AttributesOf(path)
    FileThere = found <> -1 And (found And 16) = 0
End Function

Public Function FolderThere(ByVal path As String) As Boolean
    Dim found As Long
    found = AttributesOf(path)
    FolderThere = found <> -1 And (found And 16) <> 0
End Function

' Makes a folder and those above it. It wants a full path.
Public Function MakeFolder(ByVal path As String) As Boolean
    Dim name() As Byte, security(0 To 23) As Byte
    If Not FolderThere(path) Then
        name = Wide(Replace(path, "/", "\"))
        security(0) = IIf(PointerSize() = 8, 24, 12)
        SHCreateDirectoryExW 0, name(0), security(0)
    End If
    MakeFolder = FolderThere(path)
End Function

' Reads a whole file; `bytes` has one byte when the file is empty.
Public Function ReadFileBytes(ByVal path As String, bytes() As Byte, size As Long) As Boolean
    Dim file As Long, name() As Byte, all As Long
    size = 0
    ReDim bytes(0 To 0)
    name = Wide(path)
    file = CreateFileW(name(0), &H80000000, 7, 0, 3, 128, 0)
    If file = NoFile Then Exit Function
    all = GetFileSize(file, 0)
    If all > 0 Then
        ReDim bytes(0 To all - 1)
        ReadFile file, bytes(0), all, size, 0
    End If
    CloseHandle file
    ReadFileBytes = size = all
End Function

Public Function ReadFileText(ByVal path As String) As String
    Dim bytes() As Byte, size As Long
    If ReadFileBytes(path, bytes, size) Then ReadFileText = Utf8Text(bytes, 0, size)
End Function

' Writes a file so that at each moment the old one or the whole new one is
' there, also when the PC stops.
Public Function WriteFileBytes(ByVal path As String, bytes() As Byte, ByVal size As Long) As Boolean
    Dim file As Long, name() As Byte, target() As Byte, done As Long, ok As Boolean
    name = Wide(path & ".new")
    file = CreateFileW(name(0), &H40000000, 0, 0, 2, 128, 0)
    If file = NoFile Then Exit Function
    ok = True
    If size > 0 Then ok = WriteFile(file, bytes(0), size, done, 0) <> 0 And done = size
    If ok Then ok = FlushFileBuffers(file) <> 0
    CloseHandle file
    target = Wide(path)
    If ok Then WriteFileBytes = MoveFileExW(name(0), target(0), 9) <> 0
    If Not WriteFileBytes Then RemoveFile path & ".new"
End Function

Public Function WriteFileText(ByVal path As String, ByVal text As String) As Boolean
    Dim bytes() As Byte
    bytes = Utf8Bytes(text)
    WriteFileText = WriteFileBytes(path, bytes, IIf(text = "", 0, UBound(bytes) + 1))
End Function

Public Function AppendFileText(ByVal path As String, ByVal text As String) As Boolean
    Dim file As Long, name() As Byte, bytes() As Byte, done As Long
    If text = "" Then AppendFileText = True: Exit Function
    name = Wide(path)
    bytes = Utf8Bytes(text)
    file = CreateFileW(name(0), &H40000000, 1, 0, 4, 128, 0)
    If file = NoFile Then Exit Function
    SetFilePointer file, 0, 0, 2
    AppendFileText = WriteFile(file, bytes(0), UBound(bytes) + 1, done, 0) <> 0 And done = UBound(bytes) + 1
    CloseHandle file
End Function

Public Function MoveFile(ByVal source As String, ByVal target As String) As Boolean
    Dim a() As Byte, b() As Byte
    a = Wide(source)
    b = Wide(target)
    MoveFile = MoveFileExW(a(0), b(0), 9) <> 0
End Function

' True when there is no such file afterwards.
Public Function RemoveFile(ByVal path As String) As Boolean
    Dim name() As Byte, file As Long
    name = Wide(path)
    ' (Opened to be deleted when it is closed: WFC has a DeleteFile of its own.)
    file = CreateFileW(name(0), &H10000, 7, 0, 3, &H4000000, 0)
    If file <> NoFile Then CloseHandle file
    RemoveFile = Not FileThere(path)
End Function

' Takes an empty folder away.
Public Function RemoveFolder(ByVal path As String) As Boolean
    Dim name() As Byte, file As Long
    name = Wide(path)
    file = CreateFileW(name(0), &H10000, 7, 0, 3, &H6000000, 0)
    If file <> NoFile Then CloseHandle file
    RemoveFolder = Not FolderThere(path)
End Function

' The names in a folder, without `.` and `..`; folders end with a backslash.
Public Function FolderNames(ByVal path As String) As Collection
    Dim names As New Collection, file As Long, name() As Byte, result() As Byte
    Dim at As Long, size As Long, letters As Long, one As String
    Set FolderNames = names
    name = Wide(path)
    file = CreateFileW(name(0), 1, 7, 0, 3, &H2000000, 0)
    If file = NoFile Then Exit Function
    ReDim result(0 To 32767)
    ' (10: FileIdBothDirectoryInfo)
    Do While GetFileInformationByHandleEx(file, 10, result(0), 32768) <> 0
        at = 0
        Do
            letters = LongAt(result, at + 60)
            one = PartOf(result, at + 104, letters)
            If one <> "." And one <> ".." Then
                If (result(at + 56) And 16) <> 0 Then one = one & "\"
                names.Add one
            End If
            size = LongAt(result, at)
            at = at + size
        Loop While size <> 0
    Loop
    CloseHandle file
End Function

' Opens a file that nobody else can open meanwhile. 0 when somebody has it.
Public Function LockFile(ByVal path As String) As Long
    Dim name() As Byte, file As Long
    name = Wide(path)
    file = CreateFileW(name(0), &HC0000000, 0, 0, 4, &H4000000, 0)
    If file <> NoFile Then LockFile = file
End Function

Public Sub UnlockFile(ByVal file As Long)
    If file <> 0 Then CloseHandle file
End Sub

' ----- Random numbers and waiting

Public Function RandomBytes(ByVal count As Long) As Byte()
    Dim bytes() As Byte
    ReDim bytes(0 To count - 1)
    If BCryptGenRandom(0, bytes(0), count, 2) <> 0 Then Err.Raise vbObjectError + 513, "WfcDav", "Windows gives no random numbers."
    RandomBytes = bytes
End Function

Public Sub Rest(ByVal milliseconds As Long)
    SleepWindows milliseconds
End Sub

' ----- Secrets (DPAPI)

' Gives a text that only this Windows user on this PC can turn back; "" when it
' does not work. At most 2000 letters.
Public Function ProtectSecret(ByVal secret As String) As String
    Dim source(0 To 15) As Byte, result(0 To 15) As Byte, text() As Byte, bytes() As Byte, size As Long
    If secret = "" Or Len(secret) > 2000 Or InStr(secret, vbNullChar) > 0 Then Exit Function
    ' A UNICODE_STRING is a length and a pointer to a copy that Windows makes.
    ' Without its second length it is the DATA_BLOB that DPAPI wants.
    text = Wide(secret)
    If (RtlCreateUnicodeString(source(0), text(0)) And 255) = 0 Then Exit Function
    source(2) = 0
    source(3) = 0
    If CryptProtectData(source(0), 0, 0, 0, 0, 1, result(0)) <> 0 Then
        size = LongAt(result, 0)
        bytes = PointedBytes(result, size)
        If size > 0 Then ProtectSecret = Base64Text(bytes, size)
    End If
    WipePointed source, LongAt(source, 0)
    RtlFreeUnicodeString source(0)
End Function

' The secret again; "" when it was protected by somebody else or is damaged.
Public Function UnprotectSecret(ByVal text As String) As String
    Dim source(0 To 15) As Byte, result(0 To 15) As Byte, bytes() As Byte, size As Long, room() As Byte
    If text = "" Then Exit Function
    If Not Base64Bytes(text, bytes, size) Then Exit Function
    If size < 16 Or size > 20000 Then Exit Function
    ' (A text of this size makes Windows give the memory; then the bytes go in.)
    room = Wide(String$(size \ 2 + 1, "x"))
    If (RtlCreateUnicodeString(source(0), room(0)) And 255) = 0 Then Exit Function
    WritePointed source, bytes, size
    source(0) = size And 255
    source(1) = size \ 256
    source(2) = 0
    source(3) = 0
    If CryptUnprotectData(source(0), 0, 0, 0, 0, 1, result(0)) <> 0 Then
        size = LongAt(result, 0)
        bytes = PointedBytes(result, size)
        If size > 0 Then UnprotectSecret = bytes
        WipePointed result, size
    End If
    RtlFreeUnicodeString source(0)
End Function

' The `size` bytes that the pointer in a DATA_BLOB points to.
Private Function PointedBytes(blob() As Byte, size As Long) As Byte()
    Dim one(0 To 15) As Byte, out() As Byte, room As Long
    CopyMemory one(0), blob(0), 16
    PutLong one, 0, size
    room = size + 16
    ReDim out(0 To room - 1)
    ' (25: a string of bytes, written as it is behind a short head.)
    If CryptEncodeObject(1, 25, one(0), out(0), room) = 0 Or size = 0 Then
        size = 0
        ReDim out(0 To 0)
        PointedBytes = out
    Else
        PointedBytes = PartOf(out, room - size, size)
    End If
End Function

Private Sub WritePointed(blob() As Byte, bytes() As Byte, ByVal size As Long)
    Dim wideBytes() As Byte, i As Long, there As Double
    ReDim wideBytes(0 To size * 2 - 1)
    For i = 0 To size - 1
        wideBytes(i * 2) = bytes(i)
    Next
    ' (28591, ISO 8859-1: each letter below 256 is the byte with its number.)
    If PointerSize() = 8 Then
        CopyToDouble there, blob(8), 8
        WriteThere64 28591, 0, wideBytes(0), size, there, size, 0, 0
    Else
        WriteThere32 28591, 0, wideBytes(0), size, LongAt(blob, 4), size, 0, 0
    End If
End Sub

Private Sub WipePointed(blob() As Byte, ByVal size As Long)
    Dim nothing_() As Byte
    If size <= 0 Then Exit Sub
    ReDim nothing_(0 To size - 1)
    WritePointed blob, nothing_, size
End Sub

Private Sub PutLong(bytes() As Byte, ByVal at As Long, ByVal value As Long)
    bytes(at) = value And 255
    bytes(at + 1) = (value And &HFF00&) \ 256
    bytes(at + 2) = (value And &HFF0000) \ 65536
    bytes(at + 3) = ((value And &H7F000000) \ 16777216) Or IIf(value < 0, 128, 0)
End Sub

' ----- DNS

' The servers of a service such as `_carddavs._tcp.example.com` (RFC 2782),
' the best first, each as `host:port`. None when there are none or the domain
' says that it has no such service.
Public Function DnsServers(ByVal service As String) As Collection
    Dim found As New Collection, ranks As New Collection, one() As Byte, p As Long
    Dim host As String, rank As Double, i As Long, record As Variant
    Set DnsServers = found
    p = PointerSize()
    For Each record In DnsRecords(service, 33)
        one = record
        host = PointedText(one, p * 2 + 16)
        If host <> "" And host <> "." Then
            ' (The smallest priority first; in it the weight draws lots.)
            one = PartOf(one, p * 3 + 16, 6)
            rank = WordAt(one, 0) * 65536# - WordAt(one, 2) * Rnd
            For i = 1 To ranks.Count
                If ranks(i) > rank Then Exit For
            Next
            If i > ranks.Count Then
                ranks.Add rank
                found.Add host & ":" & WordAt(one, 4)
            Else
                ranks.Add rank, , i
                found.Add host & ":" & WordAt(one, 4), , i
            End If
        End If
    Next
End Function

' The path in the TXT record of a service (RFC 6764, section 4); "" for none.
Public Function DnsPath(ByVal service As String) As String
    Dim record As Variant, one() As Byte, p As Long, i As Long, text As String, pointers() As Byte
    p = PointerSize()
    For Each record In DnsRecords(service, 16)
        one = record
        ' (The pointers to the texts stand in the record, after their number.)
        pointers = one
        For i = 0 To LongAt(one, p * 2 + 16) - 1
            If p * 3 + 16 + (i + 1) * p > UBound(pointers) + 1 Then Exit For
            text = PointedText(pointers, p * 3 + 16 + i * p)
            If LCase$(Left$(text, 5)) = "path=" Then DnsPath = Mid$(text, 6): Exit Function
        Next
    Next
End Function

' The records of one kind as bytes, each as long as the longest we use.
Private Function DnsRecords(ByVal name As String, ByVal kind As Long) As Collection
    Dim all As New Collection, text() As Byte, first(0 To 15) As Byte, blob(0 To 15) As Byte
    Dim one() As Byte, p As Long, size As Long, known As Long
    Set DnsRecords = all
    p = PointerSize()
    text = Wide(name)
    If DnsQuery_W(text(0), kind, 0, 0, first(0), 0) <> 0 Then Exit Function
    CopyMemory blob(p), first(0), p
    Do
        known = 0
        For size = p To p + p - 1
            known = known Or blob(size)
        Next
        If known = 0 Or all.Count > 100 Then Exit Do
        ' The head says how long the rest is.
        size = p * 2 + 16
        one = PointedBytes(blob, size)
        If size = 0 Then Exit Do
        size = p * 2 + 16 + WordAt(one, p * 2 + 2)
        one = PointedBytes(blob, size)
        If size = 0 Then Exit Do
        If WordAt(one, p * 2) = kind And size >= p * 3 + 16 Then all.Add one
        CopyMemory blob(p), one(0), p
    Loop
End Function

' The text that the pointer at a place in a record points to.
Private Function PointedText(record() As Byte, ByVal at As Long) As String
    Dim blob(0 To 15) As Byte, one() As Byte, p As Long, size As Long, out As String
    p = PointerSize()
    CopyMemory blob(p), record(at), p
    Do While Len(out) < 1024
        size = 2
        one = PointedBytes(blob, size)
        If size = 0 Then Exit Do
        If one(0) = 0 And one(1) = 0 Then Exit Do
        out = out & ChrW$(WordAt(one, 0))
        AddTwo blob, p
    Loop
    PointedText = out
End Function

Private Sub AddTwo(blob() As Byte, ByVal at As Long)
    Dim i As Long, sum As Long
    sum = blob(at) + 2
    blob(at) = sum And 255
    For i = at + 1 To at * 2 - 1
        If sum < 256 Then Exit For
        sum = blob(i) + 1
        blob(i) = sum And 255
    Next
End Sub
