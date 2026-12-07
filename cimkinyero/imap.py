"""IMAP-út: email-címek kinyerése közvetlenül a levelezőszerverről, csak fejlécből.

Adattakarékosság és biztonság:
- kizárólag ``BODY.PEEK[HEADER.FIELDS (FROM TO CC BCC REPLY-TO DATE)]`` kérés megy ki:
  levéltörzs, tárgy, csatolmány soha nem töltődik le;
- a mappák csak olvasásra nyílnak meg (``EXAMINE``), a ``PEEK`` miatt semmi nem lesz
  olvasottnak jelölve; a program a postafiókban semmit nem módosít;
- a jelszó csak a memóriában él a bejelentkezés idejére: fájlba, logba, diagnosztikába
  nem kerül.

Könyvtár: a Python beépített ``imaplib`` modulja (TLS, LIST, EXAMINE, UID SEARCH/FETCH
mind lefedett), külső függőség nincs.
"""

from __future__ import annotations

import imaplib
import re
import socket
import ssl
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from email.header import decode_header, make_header
from email.parser import HeaderParser
from email.utils import getaddresses, parsedate_to_datetime
from typing import Callable, Iterable, Optional

from .core import ROLE_BCC, ROLE_CC, ROLE_FROM, ROLE_TO, AddressBook

IMAPS_PORT = 993
CONNECT_TIMEOUT = 15
IO_TIMEOUT = 120
BATCH_SIZE = 500
MAX_LOGIN_ATTEMPTS = 3

HEADER_FIELDS = "FROM TO CC BCC REPLY-TO DATE"
FETCH_ITEMS = f"(UID BODY.PEEK[HEADER.FIELDS ({HEADER_FIELDS})])"

# Nagy postafióknál a UID SEARCH válasz egyetlen hosszú sor lehet.
imaplib._MAXLINE = max(getattr(imaplib, "_MAXLINE", 0), 50_000_000)

_HEADER_ROLES = (("from", ROLE_FROM), ("reply-to", ROLE_FROM), ("to", ROLE_TO),
                 ("cc", ROLE_CC), ("bcc", ROLE_BCC))


class LoginFailed(Exception):
    """A szerver elutasította a felhasználónév/jelszó párost."""


# --- TLS-környezet ----------------------------------------------------------

_MAC_ROOTS = "/System/Library/Keychains/SystemRootCertificates.keychain"
_mac_roots_cache: Optional[str] = None


def _mac_system_roots() -> str:
    """macOS gyökértanúsítványok PEM-ben a rendszer saját `security` eszközével.

    A telepítő nélküli (PyInstaller) binárisba csomagolt OpenSSL a build-gép CA-útvonalát
    keresné, ami a felhasználó gépén nincs meg; ezért a rendszer tárát töltjük be."""
    global _mac_roots_cache
    if _mac_roots_cache is None:
        _mac_roots_cache = ""
        try:
            import subprocess
            out = subprocess.run(["/usr/bin/security", "find-certificate", "-a", "-p", _MAC_ROOTS],
                                 capture_output=True, text=True, timeout=30)
            if out.returncode == 0 and "BEGIN CERTIFICATE" in out.stdout:
                _mac_roots_cache = out.stdout
        except Exception:
            pass
    return _mac_roots_cache


def make_ssl_context() -> ssl.SSLContext:
    """Tanúsítvány- és hostnév-ellenőrző TLS-környezet (ezt soha nem kapcsoljuk ki)."""
    ctx = ssl.create_default_context()
    if sys.platform == "darwin":
        pem = _mac_system_roots()
        if pem:
            try:
                ctx.load_verify_locations(cadata=pem)
            except (ssl.SSLError, ValueError):
                pass
    return ctx


# --- szerverkeresés + adatmentes ellenőrzés --------------------------------

def domain_of(email_address: str) -> Optional[str]:
    a = (email_address or "").strip().lower()
    if a.count("@") != 1:
        return None
    local, dom = a.split("@")
    if not local or "." not in dom or dom.startswith(".") or dom.endswith(".") or " " in dom:
        return None
    return dom


def candidate_hosts(domain: str) -> list[str]:
    """Sorrend: mail.<domain>, imap.<domain>, majd maga a domain.

    MX/SRV-lekérdezéshez a Python standard könyvtára nem ad eszközt; külső DNS-könyvtár
    vagy DNS-over-HTTPS helyett (ami harmadik félhez küldene adatot) ezt kihagyjuk,
    és kézi szerver-megadást kínálunk."""
    return [f"mail.{domain}", f"imap.{domain}", domain]


@dataclass
class ProbeResult:
    host: str
    port: int = IMAPS_PORT
    resolved: bool = False
    tcp_ok: bool = False
    tls_ok: bool = False
    cert_ok: bool = False
    banner_ok: bool = False
    server_kind: str = ""
    capabilities: list = field(default_factory=list)
    cert_subject: str = ""
    cert_expires: str = ""
    tls_version: str = ""
    error: str = ""
    seconds: float = 0.0

    @property
    def ok(self) -> bool:
        return self.tls_ok and self.cert_ok and self.banner_ok


def _cert_info(cert: dict) -> tuple[str, str]:
    subject = ""
    for rdn in cert.get("subject", ()):
        for k, v in rdn:
            if k == "commonName":
                subject = v
    return subject, cert.get("notAfter", "")


def probe_host(host: str, port: int = IMAPS_PORT, timeout: float = CONNECT_TIMEOUT,
               context: Optional[ssl.SSLContext] = None) -> ProbeResult:
    """DNS, TCP, TLS-kézfogás tanúsítvány-ellenőrzéssel, IMAP-üdvözlés. Bejelentkezés NINCS."""
    r = ProbeResult(host=host, port=port)
    t0 = time.monotonic()
    try:
        socket.getaddrinfo(host, port, type=socket.SOCK_STREAM)
        r.resolved = True
    except (socket.gaierror, UnicodeError, OSError) as exc:
        r.error = f"névfeloldás sikertelen ({type(exc).__name__})"
        r.seconds = time.monotonic() - t0
        return r
    try:
        raw = socket.create_connection((host, port), timeout=timeout)
        r.tcp_ok = True
    except OSError as exc:
        r.error = f"a {port}-es port nem érhető el ({type(exc).__name__})"
        r.seconds = time.monotonic() - t0
        return r
    ctx = context or make_ssl_context()
    try:
        with raw:
            try:
                tls = ctx.wrap_socket(raw, server_hostname=host)
            except ssl.SSLCertVerificationError as exc:
                r.tls_ok = True
                r.error = f"a tanúsítvány nem érvényes ehhez a címhez ({exc.verify_message or 'ellenőrzési hiba'})"
                return r
            except (ssl.SSLError, OSError) as exc:
                r.error = f"TLS-kapcsolat sikertelen ({type(exc).__name__})"
                return r
            with tls:
                r.tls_ok = r.cert_ok = True
                r.tls_version = tls.version() or ""
                r.cert_subject, r.cert_expires = _cert_info(tls.getpeercert() or {})
                tls.settimeout(timeout)
                banner = b""
                while not banner.endswith(b"\r\n") and len(banner) < 4096:
                    chunk = tls.recv(1024)
                    if not chunk:
                        break
                    banner += chunk
                line = banner.decode("ascii", "replace").strip()
                if line.upper().startswith("* OK"):
                    r.banner_ok = True
                    m = re.search(r"\[CAPABILITY ([^\]]*)\]", line, re.IGNORECASE)
                    if m:
                        r.capabilities = m.group(1).split()
                    r.server_kind = "Dovecot" if "dovecot" in line.lower() else (
                        "IMAP" if not r.capabilities else "IMAP (" + r.capabilities[0] + ")")
                else:
                    r.error = "a szerver nem IMAP-üdvözléssel válaszolt"
    except OSError as exc:
        r.error = r.error or f"kapcsolati hiba ({type(exc).__name__})"
    finally:
        r.seconds = time.monotonic() - t0
    return r


def discover(domain: str, probe: Callable[[str], ProbeResult] = probe_host) -> tuple[Optional[ProbeResult], list]:
    results = []
    for host in candidate_hosts(domain):
        res = probe(host)
        results.append(res)
        if res.ok:
            return res, results
    return None, results


def describe_probe(res: ProbeResult) -> list[str]:
    lines = [f"Szerver: {res.host}:{res.port}"]
    lines.append(f"  névfeloldás: {'igen' if res.resolved else 'nem'}"
                 + (f", TCP: {'igen' if res.tcp_ok else 'nem'}" if res.resolved else "")
                 + (f", TLS: {'igen' if res.tls_ok else 'nem'}" if res.tcp_ok else "")
                 + (f", tanúsítvány: {'érvényes' if res.cert_ok else 'NEM érvényes'}" if res.tls_ok else "")
                 + (f", IMAP-üdvözlés: {'igen' if res.banner_ok else 'nem'}" if res.cert_ok else ""))
    if res.cert_ok:
        lines.append(f"  TLS-verzió: {res.tls_version or '?'}, tanúsítvány: {res.cert_subject or '?'}, "
                     f"lejár: {res.cert_expires or '?'}")
    if res.banner_ok:
        lines.append(f"  szerver típusa: {res.server_kind or 'IMAP'}"
                     + (f", képességek: {' '.join(res.capabilities)}" if res.capabilities else ""))
    if res.error:
        lines.append(f"  hiba: {res.error}")
    lines.append(f"  időtartam: {res.seconds:.1f} mp")
    return lines


# --- kapcsolat + bejelentkezés --------------------------------------------

def connect(host: str, port: int = IMAPS_PORT, *, use_ssl: bool = True,
            timeout: float = IO_TIMEOUT) -> imaplib.IMAP4:
    if use_ssl:
        return imaplib.IMAP4_SSL(host, port, ssl_context=make_ssl_context(), timeout=timeout)
    return imaplib.IMAP4(host, port, timeout=timeout)  # csak a helyi tesztszerverhez


def _is_auth_failure(exc: Exception) -> bool:
    msg = str(exc).upper()
    return isinstance(exc, imaplib.IMAP4.error) and not isinstance(exc, imaplib.IMAP4.abort) and (
        "AUTHENTICATIONFAILED" in msg or "AUTHENTICATE" in msg or "LOGIN" in msg
        or "INVALID" in msg or "CREDENTIALS" in msg or "PASSWORD" in msg or "FAILED" in msg)


def login(conn: imaplib.IMAP4, username: str, password: str) -> None:
    try:
        caps = {c.upper() for c in (conn.capabilities or ())}
        if "LOGINDISABLED" in caps and "AUTH=PLAIN" in caps:
            conn.authenticate("PLAIN", lambda _: f"\0{username}\0{password}".encode("utf-8"))
        else:
            conn.login(username, password)
    except imaplib.IMAP4.abort:
        raise
    except imaplib.IMAP4.error as exc:
        if _is_auth_failure(exc):
            raise LoginFailed() from None
        raise


def safe_logout(conn) -> None:
    try:
        conn.logout()
    except Exception:
        pass


# --- mappák -----------------------------------------------------------------

_LIST_RE = re.compile(r'^\((?P<flags>[^)]*)\)\s+(?P<delim>NIL|"(?:[^"\\]|\\.)*")\s+(?P<name>.*)$', re.IGNORECASE)


def _unquote(s: str) -> str:
    s = s.strip()
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        return re.sub(r'\\(.)', r'\1', s[1:-1])
    return s


def decode_mutf7(name: str) -> str:
    """IMAP módosított UTF-7 (RFC 3501 5.1.3) -> olvasható mappanév."""
    import base64
    out, i = [], 0
    while i < len(name):
        c = name[i]
        if c == "&":
            j = name.find("-", i)
            if j == -1:
                out.append(name[i:])
                break
            chunk = name[i + 1:j]
            if not chunk:
                out.append("&")
            else:
                b64 = chunk.replace(",", "/")
                b64 += "=" * (-len(b64) % 4)
                try:
                    out.append(base64.b64decode(b64).decode("utf-16-be"))
                except Exception:
                    out.append(name[i:j + 1])
            i = j + 1
        else:
            out.append(c)
            i += 1
    return "".join(out)


@dataclass
class Folder:
    raw: str          # szerver-oldali (mUTF-7) név, ezt kell a parancsokba írni
    display: str      # dekódolt név a kimenethez
    flags: tuple = ()

    @property
    def selectable(self) -> bool:
        f = {x.lower() for x in self.flags}
        return "\\noselect" not in f and "\\nonexistent" not in f


def parse_list(data: list) -> list[Folder]:
    folders = []
    for item in data or []:
        if item is None:
            continue
        literal_name = None
        if isinstance(item, tuple):
            head, literal_name = item[0], item[1]
            line = head.decode("utf-8", "replace") if isinstance(head, bytes) else str(head)
            literal_name = literal_name.decode("utf-8", "replace") if isinstance(literal_name, bytes) \
                else str(literal_name)
        else:
            line = item.decode("utf-8", "replace") if isinstance(item, bytes) else str(item)
        m = _LIST_RE.match(line.strip())
        if not m:
            continue
        flags = tuple(m.group("flags").split())
        name = literal_name if literal_name is not None else _unquote(m.group("name"))
        folders.append(Folder(raw=name, display=decode_mutf7(name), flags=flags))
    return folders


def list_folders(conn: imaplib.IMAP4) -> list[Folder]:
    typ, data = conn.list()
    if typ != "OK":
        raise imaplib.IMAP4.error("LIST")
    return [f for f in parse_list(data) if f.selectable]


def quote_mailbox(name: str) -> str:
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


# --- fejlécek ---------------------------------------------------------------

def decode_name(name: str) -> str:
    if not name:
        return ""
    try:
        return str(make_header(decode_header(name))).strip()
    except Exception:
        return name.strip()


def _local_naive(dt: Optional[datetime]) -> Optional[datetime]:
    if dt is None:
        return None
    if dt.tzinfo is not None:
        try:
            dt = dt.astimezone().replace(tzinfo=None)
        except (OverflowError, OSError, ValueError):
            dt = dt.replace(tzinfo=None)
    return dt


def parse_header_block(raw: bytes) -> tuple[Optional[datetime], list]:
    """Egy levél fejléc-blokkjából: (dátum, [(szerep, cím, név), ...])."""
    raw = raw or b""
    try:
        text = raw.decode("utf-8")       # sok szerver nyers (8 bites) UTF-8 fejlécet ad
    except UnicodeDecodeError:
        text = raw.decode("latin-1")
    msg = HeaderParser().parsestr(text)
    when = None
    d = msg.get("date")
    if d:
        try:
            when = _local_naive(parsedate_to_datetime(str(d)))
        except (TypeError, ValueError, IndexError, OverflowError):
            when = None
    out = []
    for header, role in _HEADER_ROLES:
        values = [str(v) for v in (msg.get_all(header) or [])]
        if not values:
            continue
        for name, addr in getaddresses(values):
            if addr:
                out.append((role, addr, decode_name(name)))
    return when, out


def compress_uids(uids: list[int]) -> str:
    """[1,2,3,7,9,10] -> '1:3,7,9:10' (rövidebb parancssor)."""
    parts = []
    start = prev = None
    for u in uids:
        if start is None:
            start = prev = u
        elif u == prev + 1:
            prev = u
        else:
            parts.append(f"{start}:{prev}" if start != prev else str(start))
            start = prev = u
    if start is not None:
        parts.append(f"{start}:{prev}" if start != prev else str(start))
    return ",".join(parts)


def batches(uids: list[int], size: int = BATCH_SIZE) -> Iterable[list[int]]:
    for i in range(0, len(uids), size):
        yield uids[i:i + size]


_UID_RE = re.compile(rb"UID\s+(\d+)", re.IGNORECASE)


def fetch_folder(conn: imaplib.IMAP4, folder: Folder, book: AddressBook,
                 progress: Optional[Callable] = None, batch_size: int = BATCH_SIZE,
                 seen: Optional[set] = None) -> int:
    """Egy mappa összes levelének fejléce -> book. Visszaadja a feldolgozott levelek számát.

    seen: a mappában már feldolgozott UID-k (újracsatlakozás után ne számoljunk duplán)."""
    seen = set() if seen is None else seen
    typ, _ = conn.select(quote_mailbox(folder.raw), readonly=True)   # EXAMINE: csak olvasás
    if typ != "OK":
        raise imaplib.IMAP4.error("EXAMINE")
    typ, data = conn.uid("SEARCH", None, "ALL")
    if typ != "OK":
        raise imaplib.IMAP4.error("UID SEARCH")
    uids = sorted({int(x) for x in b" ".join(d for d in data if d).split() if x.isdigit()})
    total = len(uids)
    done = len([u for u in uids if u in seen])
    uids = [u for u in uids if u not in seen]
    if progress:
        progress(folder.display, 0, total)
    for chunk in batches(uids, batch_size):
        typ, data = conn.uid("FETCH", compress_uids(chunk), FETCH_ITEMS)
        if typ != "OK":
            raise imaplib.IMAP4.error("UID FETCH")
        for item in data or []:
            if isinstance(item, tuple) and len(item) >= 2:
                m = _UID_RE.search(item[0] if isinstance(item[0], bytes) else str(item[0]).encode())
                if m:
                    uid = int(m.group(1))
                    if uid in seen:
                        continue
                    seen.add(uid)
                when, addrs = parse_header_block(item[1])
                book.add_message(when, folder.display, addrs)
                done += 1
        if progress:
            progress(folder.display, min(done, total), total)
    return done


def extract(conn_factory: Callable[[], imaplib.IMAP4], username: str, password: str, book: AddressBook,
            progress: Optional[Callable] = None, batch_size: int = BATCH_SIZE,
            max_reconnects: int = 2, logged_in: Optional[imaplib.IMAP4] = None) -> dict:
    """Minden kijelölhető mappa bejárása. Megszakadt kapcsolatnál újracsatlakozik.

    logged_in: már bejelentkezett kapcsolat (ne kelljen újra belépni)."""
    info = {"folders": 0, "messages": 0, "errors": 0, "failed_folders": 0}
    if logged_in is not None:
        conn = logged_in
    else:
        conn = conn_factory()
        login(conn, username, password)
    reconnects = 0
    try:
        folders = list_folders(conn)
        info["folders"] = len(folders)
        i = 0
        seen: dict = {}
        while i < len(folders):
            f = folders[i]
            try:
                fetch_folder(conn, f, book, progress=progress, batch_size=batch_size,
                             seen=seen.setdefault(f.raw, set()))
                info["messages"] += len(seen[f.raw])
                i += 1
            except (imaplib.IMAP4.abort, OSError):
                if reconnects >= max_reconnects:
                    raise
                reconnects += 1
                safe_logout(conn)
                conn = conn_factory()
                login(conn, username, password)
            except imaplib.IMAP4.error:
                info["failed_folders"] += 1
                info["errors"] += 1
                i += 1
    finally:
        safe_logout(conn)
    return info
