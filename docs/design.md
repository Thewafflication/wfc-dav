# Design

WFC DAV is the part that a contacts program and a calendar program share:
HTTP with WebDAV, the finding of a server, the synchronization of a collection,
and the text lines that vCard and iCalendar are made of. It knows nothing of
people or of events.

## Layers

```
 your program          implements WfcDavStore (where the items are kept)
 ------------------------------------------------------------------------
 WfcDavSync            two-way synchronization of one collection
 WfcDavClient          WebDAV requests, sign-in, redirects, discovery
 WfcDavTransport       interface: one HTTP request, one answer
 WfcDavWinHttp         ... with WinHTTP (Windows)
 ------------------------------------------------------------------------
 WfcDavXml, WfcDavNode            XML
 WfcDavLines, WfcDavLine, WfcDavComponent, WfcDavMerge    content lines
 WfcDavText, WfcDavBuffer         UTF-8, Base64, addresses of the web
 WfcDavWindows                    files, secrets, DNS, random numbers (Windows)
```

Only `WfcDavWinHttp.cls` and `WfcDavWindows.bas` call Windows. A build for
another system replaces these two files and keeps the rest.

## Decisions

**Sources, no DLL.** The files are added to the project that uses them, as with
WFC Setup. One program file results, and there is nothing to register.

**Bytes, not strings.** In WFC a `Mid$` in a long string takes time in
proportion to its length, so that a loop over the letters of a photo takes
minutes. All parsers work on arrays of UTF-8 bytes.

**WinHTTP through its COM object** (`WinHttp.WinHttpRequest.5.1`). WFC's
Winsock has no TLS. WinHTTP checks certificates with the store of Windows and
keeps TLS current with Windows Update. Its C interface does not work from a
64-bit WFC program, whose `Declare` passes only 32 bits of a handle.

**No way around certificates.** An error of the certificate ends the request.
There is no option to ignore it, neither in the library nor below it. A server
with a certificate of its own needs its root in the store of Windows.

**Plain `http` only on this PC** (`localhost`, `127.0.0.1`, `[::1]`), for
tests and for tunnels. Elsewhere the client refuses the address before it
connects.

**The password goes to one host.** Redirects are followed by the client, not
by WinHTTP. They never lead from `https` to `http`. They lead to the
same host or one below it (`example.com` to `dav.example.com`). To any other
host they lead only after the program has asked the user and called
`TrustHost`, even inside one domain: `a.co.uk` and `b.co.uk` are strangers,
and a name does not tell. The same holds for a server that DNS names
(RFC 6764, section 8).

**DPAPI for passwords.** `ProtectSecret` gives text that only the same Windows
user on the same PC can open. The program stores that text where it likes.

## Synchronization

For each item the store keeps the address on the server (`Href`), the version
that the server had (`ETag`), and whether it was changed or deleted here since.

1. Ask what changed: `sync-collection` with the saved token (RFC 6578). When
   the server has forgotten the token, or has no such report, list everything
   and compare the ETags.
2. Fetch the changed items in groups (`multiget`), and hand them to the store.
3. Save the token. Not before: after a crash the same changes come again.
4. Send deletions and changes from here, always with `If-Match`, and new items
   with `If-None-Match: *`. The server then refuses what would overwrite a
   change that we have not seen (RFC 6352, section 9.2). Fetch that change, let
   the store merge it, and send again.
5. When the answer to an upload has no strong ETag, the server stored something
   else than we sent: fetch it.

| Here | Server | Result |
| --- | --- | --- |
| changed | unchanged | upload |
| unchanged | changed | take over |
| changed | changed, other properties | merge, upload |
| changed | changed, same property | the server's stays in place, **ours is kept beside it** for the user to decide |
| deleted | changed | the contact comes back with the server's change |
| changed | deleted | ours is uploaded again |
| deleted | deleted | gone |

The last two rows but one prefer a contact too many over a lost change. An
item that the server removed goes to a folder for removed items, not away.

`MergeComponents` merges by property with three versions: the common one, ours
and theirs. When only one side touched a property, that side wins. When both
did, lines that were added on both sides stay all; only if both replaced the
same line, or both gave one value to a property that has just one, it is a
conflict.

## Releases

Raise `VERSION`, write `docs/releases/<version>.md`, and push a tag with the
version. The workflow Release tests the library on x86, x64 and ARM64, packs and
signs one package for all of them, installs it on clean machines and compiles a
program with the installed files, publishes with `index.json` and `SHA256SUMS`,
and does the same once more from the public address. Started by hand it
publishes nothing. The public key is in `release_keys`.
