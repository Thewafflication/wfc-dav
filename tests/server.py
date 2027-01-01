"""A CardDAV server for the tests, on 127.0.0.1 only, with faults on request.

    python server.py <file>      writes "<http port> <https port>" into the file

The first part of a path chooses how the server behaves, and each has data of
its own:

    plain     as it should be: sync-collection, multiget, strong ETags
    nosync    neither sync-collection nor multiget, only PROPFIND and GET
    rewrite   stores cards with a line of its own and gives no ETag for a PUT
    lost      does what a PUT asks for, but the first answer never arrives
    paged     gives at most three changes at a time (507)
    forget    forgets each sync-token at once
    race      somebody else changes a card just before the first PUT to it
    limited   takes no card of more than 2000 bytes, and none that says REFUSE
    digest    signs in with Digest instead of Basic
    old       takes only vCard 3.0
    oauth     offers only Bearer
    weak      the ETags have W/ in front

All the data are made up. The user is "eva", the password "Gr\u00fcn:7".
"""
import base64
import hashlib
import os
import re
import ssl
import subprocess
import sys
import tempfile
import threading
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import unquote
from xml.sax.saxutils import escape

USER, PASSWORD = "eva", "Gr\u00fcn:7"
D, C = "{DAV:}", "{urn:ietf:params:xml:ns:carddav}"
HEAD = ('<?xml version="1.0" encoding="utf-8"?>\n<d:multistatus xmlns:d="DAV:" '
        'xmlns:card="urn:ietf:params:xml:ns:carddav">')
lock = threading.RLock()


class Mode:
    def __init__(self, name):
        self.name, self.books, self.once = name, {"friends": Book(), "work": Book()}, set()


class Book:
    def __init__(self):
        self.cards, self.log, self.first = {}, [], 0

    def put(self, name, data):
        tag = '"%s"' % hashlib.sha256(data + str(len(self.log)).encode()).hexdigest()[:16]
        self.cards[name] = (tag, data)
        self.log.append(name)
        return tag

    def delete(self, name):
        del self.cards[name]
        self.log.append(name)


modes = {}


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, form, *args):
        if os.environ.get("DAV_LOG"):
            print(form % args, file=sys.stderr, flush=True)

    def answer(self, status, body=b"", kind="application/xml; charset=utf-8", **headers):
        if isinstance(body, str):
            body = body.encode()
        self.send_response(status)
        for key, value in headers.items():
            self.send_header(key.replace("_", "-"), value)
        if body:
            self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def signed_in(self, mode):
        given = self.headers.get("Authorization", "")
        if mode == "oauth":
            self.answer(401, WWW_Authenticate='Bearer realm="x"')
            return False
        if mode == "digest":
            part = dict(re.findall(r'(\w+)="?([^",]+)"?', given))
            if given.startswith("Digest"):
                one = hashlib.md5(f"{USER}:tests:digest7".encode()).hexdigest()
                two = hashlib.md5(f"{self.command}:{part['uri']}".encode()).hexdigest()
                wanted = hashlib.md5(f"{one}:{part['nonce']}:{part['nc']}:{part['cnonce']}:auth:{two}".encode()).hexdigest()
                if part["response"] == wanted:
                    return True
            self.answer(401, WWW_Authenticate='Digest realm="tests", nonce="abc", qop="auth", algorithm=MD5')
            return False
        if given == "Basic " + base64.b64encode(f"{USER}:{PASSWORD}".encode()).decode():
            return True
        self.answer(401, WWW_Authenticate='Basic realm="tests", charset="UTF-8"')
        return False

    def handle_dav(self):
        body = self.rfile.read(int(self.headers.get("Content-Length") or 0))
        parts = [unquote(p) for p in self.path.split("/")[1:]]
        if parts[0] == ".well-known":
            return self.answer(301, Location="/plain/")
        if parts[0] == "circle":
            return self.answer(302, Location="/circle/")
        if parts[0] == "offsite":
            return self.answer(301, Location="https://dav.example.invalid/")
        if parts[0] == "html":
            return self.answer(200, "<html>hello</html>", "text/html")
        if parts[0] == "moved":
            return self.answer(308, Location="/plain/" + "/".join(parts[1:]))
        if not self.signed_in(parts[0]):
            return None
        with lock:
            mode = modes.setdefault(parts[0], Mode(parts[0]))
            work = getattr(self, "on_" + self.command)
            return work(mode, parts[1:], body)

    do_PROPFIND = do_REPORT = do_GET = do_PUT = do_DELETE = do_MKCOL = handle_dav

    def tag(self, mode, tag):
        return "W/" + tag if mode.name == "weak" else tag

    def find(self, mode, parts):
        """The book and the name of a card in a path /mode/books/<book>/<card>."""
        if len(parts) == 3 and parts[0] == "books" and parts[1] in mode.books:
            return mode.books[parts[1]], parts[2]
        return None, ""

    def on_PROPFIND(self, mode, parts, body):
        root, deep = f"/{mode.name}/", self.headers.get("Depth") == "1"
        ok = "<d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response>"
        if parts in ([""], []):
            return self.answer(207, f"{HEAD}<d:response><d:href>{root}</d:href><d:propstat><d:prop><d:current-user-principal>"
                               f"<d:href>{root}eva%40home/</d:href></d:current-user-principal></d:prop>{ok}</d:multistatus>")
        if parts == ["eva@home", ""]:
            return self.answer(207, f"{HEAD}<d:response><d:href>{root}eva@home/</d:href><d:propstat><d:prop><card:addressbook-home-set>"
                               f"<d:href>{root}books/</d:href></card:addressbook-home-set></d:prop>{ok}</d:multistatus>")
        if parts == ["books", ""]:
            out = f"{HEAD}<d:response><d:href>{root}books/</d:href><d:propstat><d:prop><d:resourcetype><d:collection/></d:resourcetype></d:prop>{ok}"
            for name in mode.books:
                out += (f"<d:response><d:href>{root}books/{name}/</d:href><d:propstat><d:prop><d:resourcetype><d:collection/>"
                        f"<card:addressbook/></d:resourcetype><d:displayname>My {name} &amp; co</d:displayname>"
                        '<card:supported-address-data><card:address-data-type content-type="text/vcard" version="3.0"/>'
                        + ("" if mode.name == "old" else '<card:address-data-type content-type="text/vcard" version="4.0"/>') +
                        "</card:supported-address-data>"
                        f"</d:prop>{ok}")
            return self.answer(207, out + "</d:multistatus>")
        book, name = self.find(mode, parts)
        if book is None or name:
            return self.answer(404)
        here = f"{root}books/{parts[1]}/"
        token = "" if mode.name == "nosync" else f"<d:sync-token>urn:t:{len(book.log)}</d:sync-token>"
        out = f"{HEAD}<d:response><d:href>{here}</d:href><d:propstat><d:prop><d:resourcetype><d:collection/></d:resourcetype>{token}</d:prop>{ok}"
        if deep:
            for name, (tag, _) in book.cards.items():
                out += (f"<d:response><d:href>{here}{name}</d:href><d:propstat><d:prop><d:getetag>{escape(self.tag(mode, tag))}</d:getetag>"
                        f"<d:resourcetype/></d:prop>{ok}")
        return self.answer(207, out + "</d:multistatus>")

    def on_REPORT(self, mode, parts, body):
        book, _ = self.find(mode, parts)
        if book is None:
            return self.answer(404)
        root = ET.fromstring(body)
        here = "/" + mode.name + "/" + "/".join(parts[:2]) + "/"
        if mode.name == "nosync":
            return self.answer(403, '<d:error xmlns:d="DAV:"><d:supported-report/></d:error>')
        out = HEAD
        if root.tag == D + "sync-collection":
            token = root.findtext(D + "sync-token") or ""
            start = int(token.split(":")[-1]) if token else 0
            if token and mode.name == "forget":
                return self.answer(403, '<d:error xmlns:d="DAV:"><d:valid-sync-token/></d:error>')
            changed = list(dict.fromkeys(book.log[start:]))
            end = len(book.log)
            if mode.name == "paged" and len(changed) > 3:
                end = start
                while len(set(book.log[start:end])) < 3:
                    end += 1
                changed = list(dict.fromkeys(book.log[start:end]))
                out += f"<d:response><d:href>{here}</d:href><d:status>HTTP/1.1 507 Insufficient Storage</d:status></d:response>"
            for name in changed:
                if name in book.cards:
                    out += (f"<d:response><d:href>{here}{name}</d:href><d:propstat><d:prop><d:getetag>{escape(self.tag(mode, book.cards[name][0]))}"
                            "</d:getetag></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response>")
                elif token:
                    out += f"<d:response><d:href>{here}{name}</d:href><d:status>HTTP/1.1 404 Not Found</d:status></d:response>"
            out += f"<d:sync-token>urn:t:{end}</d:sync-token>"
        elif root.tag == C + "addressbook-multiget":
            if self.headers.get("Depth") != "0":
                return self.answer(400)
            for href in root.iter(D + "href"):
                name = unquote(href.text).split("/")[-1]
                if name in book.cards:
                    tag, data = book.cards[name]
                    text = escape(data.decode()).replace("\r", "&#13;")
                    out += (f"<d:response><d:href>{href.text}</d:href><d:propstat><d:prop><d:getetag>{escape(self.tag(mode, tag))}</d:getetag>"
                            f"<card:address-data>{text}</card:address-data></d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat></d:response>")
                else:
                    out += f"<d:response><d:href>{href.text}</d:href><d:status>HTTP/1.1 404 Not Found</d:status></d:response>"
        else:
            return self.answer(501)
        return self.answer(207, out + "</d:multistatus>")

    def on_GET(self, mode, parts, body):
        book, name = self.find(mode, parts)
        if book is None or name not in book.cards:
            return self.answer(404)
        tag, data = book.cards[name]
        return self.answer(200, data, "text/vcard; charset=utf-8", ETag=self.tag(mode, tag))

    def fits(self, book, name):
        """Whether If-Match and If-None-Match let a change happen."""
        wanted, unwanted = self.headers.get("If-Match"), self.headers.get("If-None-Match")
        if unwanted == "*" and name in book.cards:
            return False
        return not wanted or (name in book.cards and book.cards[name][0] == wanted)

    def on_PUT(self, mode, parts, body):
        book, name = self.find(mode, parts)
        if book is None:
            return self.answer(404)
        if mode.name == "race" and name in book.cards and name not in mode.once and self.headers.get("User-Agent") != "other":
            mode.once.add(name)
            book.put(name, book.cards[name][1].replace(b"END:VCARD", b"NOTE:somebody else\r\nEND:VCARD"))
        if not self.fits(book, name):
            return self.answer(412)
        if mode.name == "limited" and (len(body) > 2000 or b"REFUSE" in body):
            return self.answer(413 if len(body) > 2000 else 403)
        if b"UID:" not in body or mode.name == "old" and b"VERSION:3.0" not in body:
            return self.answer(403, '<d:error xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:carddav"><c:valid-address-data/></d:error>')
        uid = re.search(rb"\nUID:(.*?)\r?\n", body).group(1)
        for other, (_, data) in book.cards.items():
            if other != name and re.search(rb"\nUID:(.*?)\r?\n", data).group(1) == uid:
                return self.answer(409, '<d:error xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:carddav"><c:no-uid-conflict/></d:error>')
        status = 204 if name in book.cards else 201
        if mode.name == "rewrite" and b"X-SERVER" not in body:
            body = body.replace(b"END:VCARD", b"X-SERVER:was here\r\nEND:VCARD")
            book.put(name, body)
            return self.answer(status)
        tag = book.put(name, body)
        if mode.name == "lost" and name not in mode.once:
            mode.once.add(name)
            self.close_connection = True
            self.connection.close()
            return None
        return self.answer(status, ETag=self.tag(mode, tag))

    def on_DELETE(self, mode, parts, body):
        book, name = self.find(mode, parts)
        if book is None or name not in book.cards:
            return self.answer(404)
        if not self.fits(book, name):
            return self.answer(412)
        book.delete(name)
        return self.answer(204)

    def on_MKCOL(self, mode, parts, body):
        if len(parts) != 3 or parts[0] != "books" or parts[2]:
            return self.answer(403)
        mode.books[parts[1]] = Book()
        return self.answer(201)


def secure_server():
    """The same server behind a certificate that nobody trusts."""
    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    with tempfile.TemporaryDirectory() as folder:
        key, cert = os.path.join(folder, "key.pem"), os.path.join(folder, "cert.pem")
        subprocess.run(["openssl", "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-days", "2", "-subj", "/CN=localhost",
                        "-addext", "subjectAltName=DNS:localhost,IP:127.0.0.1", "-keyout", key, "-out", cert],
                       check=True, capture_output=True)
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        context.load_cert_chain(cert, key)
    server.socket = context.wrap_socket(server.socket, server_side=True)
    server.handle_error = lambda *args: None
    return server


if __name__ == "__main__":
    plain = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    if not os.environ.get("DAV_LOG"):
        plain.handle_error = lambda *args: None
    secure = secure_server()
    threading.Thread(target=secure.serve_forever, daemon=True).start()
    with open(sys.argv[1] + ".new", "w", encoding="ascii") as file:
        file.write(f"{plain.server_port} {secure.server_port}")
    os.replace(sys.argv[1] + ".new", sys.argv[1])
    plain.serve_forever()
