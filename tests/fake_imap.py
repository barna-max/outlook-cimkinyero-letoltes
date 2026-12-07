"""Helyben futó, szintetikus IMAP-szerver a tesztekhez (127.0.0.1, véletlen port, TLS nélkül).

Csak a programunk által használt parancsokat érti. Minden beérkezett parancsot naplóz,
így a tesztek ellenőrizhetik, hogy csak olvasó, csak fejléc-kérés (BODY.PEEK) ment ki.
A levelek teljes szöveget (tárgy, törzs) is tartalmaznak "trap" teszt-címekkel: a szerver a
HEADER.FIELDS listát betartja, ezért ezek csak akkor jutnának ki, ha a kliens rossz mezőt kérne.
Minden adat kitalált, csak example.* domainek.
"""

from __future__ import annotations

import re
import socketserver
import threading
from email.parser import BytesParser

USER = "iroda@example.hu"
PASSWORD = "Titkos-Jelszo-123 \"x\""

TRAP_SUBJECT = "targy-trap@example.net"
TRAP_BODY = "torzs-trap@example.net"


def msg(frm, to="", cc="", bcc="", reply_to="", date="Mon, 01 Jan 2024 10:00:00 +0100"):
    h = [f"From: {frm}"]
    if to:
        h.append(f"To: {to}")
    if cc:
        h.append(f"Cc: {cc}")
    if bcc:
        h.append(f"Bcc: {bcc}")
    if reply_to:
        h.append(f"Reply-To: {reply_to}")
    h.append(f"Date: {date}")
    h.append(f"Subject: Ajánlat {TRAP_SUBJECT}")
    h.append("Message-ID: <x@example.hu>")
    return ("\r\n".join(h) + f"\r\n\r\nKérem írjon a {TRAP_BODY} címre.\r\n").encode("utf-8")


DEFAULT_MAILBOXES = {
    "INBOX": [
        (1, msg("=?UTF-8?B?S292w6FjcyBBbm5h?= <Anna.Kovacs@Example.com>", to=USER,
                cc='"Nagy, Béla" <bela@example.org>', date="Fri, 01 Mar 2023 09:00:00 +0100")),
        (2, msg("=?iso-8859-2?Q?T=F3th_D=F3ra?= <dora@example.com>", to=USER,
                date="Sat, 15 Jun 2024 14:30:00 +0200")),
        (5, msg("noreply@example.com", to=USER)),
        (7, msg("anna.kovacs@example.com", to=USER, reply_to="valasz@example.com",
                date="Mon, 01 Jul 2024 12:00:00 +0200")),
        (8, msg("MAILER-DAEMON@example.com", to=USER)),
    ],
    "INBOX.Sent": [
        (3, msg(USER, to="Csaba <csaba@example.net>", bcc="titkos@example.org")),
    ],
    "Be&AOk-rkezett archiv": [
        (10, msg("archiv@example.com", to=USER, date="not a date")),
    ],
}


class _Handler(socketserver.StreamRequestHandler):
    def send(self, line):
        if isinstance(line, str):
            line = line.encode("utf-8")
        self.wfile.write(line + b"\r\n")

    def handle(self):  # noqa: C901 — egyszerű parancs-elosztó
        srv = self.server
        srv.connections += 1
        self.send("* OK [CAPABILITY IMAP4rev1 AUTH=PLAIN] Fake IMAP ready")
        selected = None
        authed = False
        while True:
            raw = self.rfile.readline()
            if not raw:
                return
            line = raw.decode("utf-8", "replace").rstrip("\r\n")
            srv.commands.append(line if not re.match(r"^\S+ LOGIN ", line, re.I) else
                                line.split(" ", 2)[0] + " LOGIN <rejtve>")
            m = re.match(r"^(\S+) (?:UID )?(\S+)(?: (.*))?$", line)
            if not m:
                continue
            tag, cmd, rest = m.group(1), m.group(2).upper(), m.group(3) or ""
            is_uid = line.split(" ", 2)[1].upper() == "UID"
            if cmd == "CAPABILITY":
                self.send("* CAPABILITY IMAP4rev1 AUTH=PLAIN")
                self.send(f"{tag} OK done")
            elif cmd == "LOGIN":
                parts = re.findall(r'"((?:[^"\\]|\\.)*)"|(\S+)', rest)
                vals = [re.sub(r"\\(.)", r"\1", q) if q else a for q, a in parts]
                if len(vals) == 2 and vals[0] == USER and vals[1] == srv.password:
                    authed = True
                    self.send(f"{tag} OK Logged in")
                else:
                    srv.failed_logins += 1
                    self.send(f"{tag} NO [AUTHENTICATIONFAILED] Authentication failed.")
            elif not authed and cmd != "LOGOUT":
                self.send(f"{tag} BAD not authenticated")
            elif cmd == "LIST":
                for name in srv.mailboxes:
                    self.send(f'* LIST (\\HasNoChildren) "." "{name}"')
                self.send('* LIST (\\Noselect \\HasChildren) "." "Csak-szulo"')
                self.send(f"{tag} OK List completed")
            elif cmd in ("EXAMINE", "SELECT"):
                name = re.sub(r"\\(.)", r"\1", rest.strip().strip('"'))
                if name not in srv.mailboxes or name in srv.broken:
                    self.send(f"{tag} NO Mailbox doesn't exist")
                    continue
                selected = name
                self.send(f"* {len(srv.mailboxes[name])} EXISTS")
                self.send(f"{tag} OK [{'READ-ONLY' if cmd == 'EXAMINE' else 'READ-WRITE'}] done")
            elif cmd == "SEARCH" and is_uid:
                uids = " ".join(str(u) for u, _ in srv.mailboxes[selected])
                self.send(f"* SEARCH {uids}".rstrip())
                self.send(f"{tag} OK Search completed")
            elif cmd == "FETCH" and is_uid:
                srv.fetches += 1
                if srv.drop_after_fetches and srv.fetches == srv.drop_after_fetches:
                    srv.drop_after_fetches = 0
                    return  # kapcsolat megszakítása
                uidset, items = rest.split(" ", 1)
                wanted = set()
                for part in uidset.split(","):
                    a, _, b = part.partition(":")
                    wanted.update(range(int(a), int(b or a) + 1))
                fm = re.search(r"HEADER\.FIELDS \(([^)]*)\)", items, re.I)
                fields = [f.lower() for f in fm.group(1).split()] if fm else []
                for seq, (uid, data) in enumerate(srv.mailboxes[selected], 1):
                    if uid not in wanted:
                        continue
                    parsed = BytesParser().parsebytes(data)
                    if fm:
                        out = b"".join(f"{k}: {v}\r\n".encode("utf-8") for k, v in parsed.items()
                                       if k.lower() in fields) + b"\r\n"
                    else:
                        out = data
                    sect = "BODY[HEADER.FIELDS (" + fm.group(1) + ")]" if fm else "BODY[]"
                    self.wfile.write(f"* {seq} FETCH (UID {uid} {sect} {{{len(out)}}}\r\n".encode() + out + b")\r\n")
                self.send(f"{tag} OK Fetch completed")
            elif cmd == "LOGOUT":
                self.send("* BYE Logging out")
                self.send(f"{tag} OK Logout completed")
                return
            else:
                self.send(f"{tag} BAD unknown command")


class FakeImapServer(socketserver.ThreadingTCPServer):
    daemon_threads = True
    allow_reuse_address = True

    def __init__(self, mailboxes=None, password=PASSWORD, drop_after_fetches=0, broken=()):
        super().__init__(("127.0.0.1", 0), _Handler)
        self.mailboxes = mailboxes if mailboxes is not None else DEFAULT_MAILBOXES
        self.password = password
        self.commands: list[str] = []
        self.connections = 0
        self.failed_logins = 0
        self.fetches = 0
        self.drop_after_fetches = drop_after_fetches
        self.broken = set(broken)
        self._t = threading.Thread(target=self.serve_forever, daemon=True)

    @property
    def port(self):
        return self.server_address[1]

    def __enter__(self):
        self._t.start()
        return self

    def __exit__(self, *exc):
        self.shutdown()
        self.server_close()
