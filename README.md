# WFC DAV

WebDAV for Visual Basic 6 programs: finds the address books and calendars of a
user on a server, synchronizes them both ways without losing a change, and
reads and writes the lines that vCard and iCalendar are made of.
[WFC](https://github.com/Thewafflication/wfc) compiles it. You add the source
files to your project; there is no DLL.

It is the common part of a contacts program (CardDAV) and a calendar program
(CalDAV), and knows neither contacts nor events.

| File | What it is |
| --- | --- |
| `WfcDavClient.cls` | The server: sign-in, discovery, all requests |
| `WfcDavSync.cls` | Synchronizes one collection with your store |
| `WfcDavStore.cls` | Interface of your store: you implement it |
| `WfcDavItem.cls`, `WfcDavCollection.cls`, `WfcDavResource.cls` | One item here, one collection there, one answer |
| `WfcDavTransport.cls`, `WfcDavRequest.cls`, `WfcDavResponse.cls` | Interface for HTTP |
| `WfcDavWinHttp.cls` | ... with WinHTTP |
| `WfcDavLines.bas`, `WfcDavComponent.cls`, `WfcDavLine.cls` | Content lines: vCard and iCalendar |
| `WfcDavMerge.bas` | Merges two changed versions of an object |
| `WfcDavXml.bas`, `WfcDavNode.cls` | XML |
| `WfcDavText.bas`, `WfcDavBuffer.cls` | UTF-8, Base64, web addresses |
| `WfcDavWindows.bas` | Files with any letters in their names, protected passwords, DNS |

Add all of them. Take this repository as a submodule, or install the files with
[WPM](https://github.com/Thewafflication/wpm); each release is a signed WPM
repository:

```powershell
curl.exe -LO https://github.com/Thewafflication/wfc-dav/releases/latest/download/wfc-release.public
wpm trust add wfc-release.public
wpm repo add https://github.com/Thewafflication/wfc-dav/releases/latest/download
wpm update
wpm install wfc-dav
```

They are in `lib\wfcdav\<version>` of WFC then (`%WFC_HOME%`, else
`%ProgramFiles%\WFC`), or in `%LOCALAPPDATA%\Programs\WFC` if you may not write
there; WPM says which. A newer version gets a folder beside it, so your project
keeps the one it names until you change it.

[docs/design.md](docs/design.md) has the reasons and the rules
for conflicts.

## Find the collections of a user

```vb
Dim client As New WfcDavClient, book As WfcDavCollection
client.Service = "carddav"                  ' or "caldav"
client.UserName = "eva@example.com"
client.Password = password

Do Until client.Discover("eva@example.com")     ' or a domain, or https://...
    If client.AskForHost = "" Then MsgBox client.Problem: Exit Sub
    If MsgBox("Send the password to " & client.AskForHost & "?", vbYesNo) = vbNo Then Exit Sub
    client.TrustHost client.AskForHost
Loop
For Each book In client.Collections()
    Debug.Print book.DisplayName, book.Address, book.ReadOnly
Next
```

## Synchronize

```vb
Dim sync As New WfcDavSync
Set sync.Client = client
sync.Address = book.Address
If Not sync.Run(store) Then MsgBox sync.Problem
```

`store` is an object of yours with `Implements WfcDavStore`. The comments in
[`WfcDavStore.cls`](WfcDavStore.cls) say what each call means, and
[`tests/units/MemoryStore.cls`](tests/units/MemoryStore.cls) is a small complete
one. Set `client.Transport.WaitLively = True` in a program with windows, after
`Set client.Transport = New WfcDavWinHttp`; then they stay alive, and
`sync.Cancel` works.

## Read and write objects

```vb
Dim problems As Collection, card As WfcDavComponent, phone As WfcDavLine
For Each card In ParseComponents(bytes, size, problems)
    Debug.Print card.TextOf("FN")
    For Each phone In card.All("TEL")
        Debug.Print phone.Text, phone.HasValue("TYPE", "home")
    Next
Next
card.SetText "NOTE", "Two" & vbCrLf & "lines; with signs"
text = card.Format()
```

A line that you do not touch is written as it was read, whatever is in it.

## Passwords

```vb
saved = ProtectSecret(password)             ' text for a file of yours
password = UnprotectSecret(saved)           ' "" for another user or PC
```

## Standards

Checked at rfc-editor.org in December 2026.

| Standard | What is there |
| --- | --- |
| RFC 4918 WebDAV | PROPFIND, multistatus, ETags, conditional PUT and DELETE. No locks, COPY, MOVE or PROPPATCH |
| RFC 6352 CardDAV | Home sets, multiget, supported versions. No server-side search |
| RFC 4791 CalDAV | Home sets, multiget, component sets. Tested with Radicale 3.9.4 through the calendar suite; no calendar-query; making a calendar is not tested with a server |
| RFC 6578 sync-collection | Yes, with lists cut short (507) and forgotten tokens; level 1 |
| RFC 6764 discovery | SRV, TXT, `.well-known`. Not checked: SRV names in certificates; a host outside the domain is asked about instead |
| RFC 5397 | `current-user-principal` |
| RFC 5689 | New collections with MKCOL |
| RFC 7617, 7616 | Basic in UTF-8; Digest as far as WinHTTP has it. No OAuth |
| RFC 6350, 2426, 5545 | The lines: folding, groups, parameters, escapes; vCard 2.1 for reading |
| RFC 6868 | `^n`, `^^`, `^'` in parameters |

## Tests

```powershell
./tests/Run-Tests.ps1
```

They need WFC, Python 3 and openssl. The server is `tests/server.py`, which
listens on 127.0.0.1 only and has faults on request: lost answers, forgotten
tokens, changes in between, a bad certificate. `-Real` runs the exchange
against another CardDAV server.

## Limits

- Windows only for now: `WfcDavWinHttp.cls` and `WfcDavWindows.bas` are the two
  files to replace for another system.
- No OAuth, so no Google accounts.
- Plain `http` works only with this PC (`localhost`).
- The proxy is the one of WinHTTP (`netsh winhttp show proxy`), not that of
  the browser.
- The results of DNS queries and DPAPI calls stay in memory until the program
  ends, a few hundred bytes each, because a 64-bit WFC program cannot give
  them back. Passwords among them are overwritten with zeros.

## License

GNU General Public License, version 3: see [LICENSE](LICENSE).
