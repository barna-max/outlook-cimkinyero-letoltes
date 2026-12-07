"""Szintetikus .olm-fixture és beépített önteszt (--selftest).

Minden adat kitalált; csak RFC 2606 szerinti example.* domaineket használunk.
A fixture szándékosan tartalmaz a levéltörzsben, a tárgyban és az
ExchangeExtracted* mezőkben "trap" teszt-címeket: ezek SOHA nem kerülhetnek a kimenetbe.
"""

from __future__ import annotations

import csv
import sys
import tempfile
import unicodedata
import zipfile
from pathlib import Path

TRAP_ADDRESSES = {"torzs-trap@example.net", "targy-trap@example.net", "kinyert-trap@example.net"}

ACCOUNT_A = "iroda@example.com"
ACCOUNT_B = "masik@example.org"


def _addr(addr, name=""):
    return (f'<emailAddress OPFContactEmailAddressAddress="{addr}" '
            f'OPFContactEmailAddressName="{name}" OPFContactEmailAddressType="0"/>')


def _message(sent, frm, to=(), cc=(), bcc=(), sender=None):
    def block(tag, items):
        if not items:
            return ""
        return f"<{tag}>" + "".join(_addr(a, n) for a, n in items) + f"</{tag}>"
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n<emails><email>'
        f'<OPFMessageCopySentTime xml:space="preserve">{sent}</OPFMessageCopySentTime>'
        f'<OPFMessageCopyReceivedTime xml:space="preserve">{sent}</OPFMessageCopyReceivedTime>'
        '<OPFMessageCopySubject xml:space="preserve">Ajánlat targy-trap@example.net</OPFMessageCopySubject>'
        + block("OPFMessageCopyFromAddresses", frm)
        + (block("OPFMessageCopySenderAddress", [sender]) if sender else "")
        + block("OPFMessageCopyToAddresses", to)
        + block("OPFMessageCopyCCAddresses", cc)
        + block("OPFMessageCopyBCCAddresses", bcc)
        + '<OPFMessageCopyBody xml:space="preserve">Kérem írjon a torzs-trap@example.net címre.</OPFMessageCopyBody>'
        '<ExchangeExtractedEmails><emailAddress OPFContactEmailAddressAddress="kinyert-trap@example.net"/>'
        '</ExchangeExtractedEmails>'
        '</email></emails>'
    )


def _contact(display, addrs):
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n<contacts><contact>'
        + "<OPFContactCopyEmailAddressList>"
        + "".join(f'<contactEmailAddress OPFContactEmailAddressAddress="{a}" OPFContactEmailAddressType="0"/>'
                  for a in addrs)
        + "</OPFContactCopyEmailAddressList>"
        + f"<OPFContactCopyDisplayName>{display}</OPFContactCopyDisplayName>"
        + "</contact></contacts>"
    )


def build_synthetic_olm(path) -> Path:
    path = Path(path)
    a = f"Accounts/{ACCOUNT_A}"
    b = f"Accounts/{ACCOUNT_B}"
    msgs = f"com.microsoft.__Messages"
    # Mac-en az archívum-nevek gyakran NFD (felbontott ékezet) formájúak.
    sub = unicodedata.normalize("NFD", "Ügyfelek")
    files = {
        f"{a}/{msgs}/Inbox/message_00001.xml": _message(
            "2023-03-01T09:00:00", [("Kovacs.Anna@Example.com", "Kovács Anna")],
            to=[(ACCOUNT_A, "Iroda")], cc=[("bela@example.org", "Nagy Béla")]),
        f"{a}/{msgs}/Inbox/message_00002.xml": _message(
            "2024-06-15T14:30:00", [("kovacs.anna@example.com", "Kovács Anna")],
            to=[(ACCOUNT_A, "")]),
        f"{a}/{msgs}/Inbox/message_00003.xml": _message(
            "2024-01-10T08:00:00", [("noreply@example.com", "Rendszer")], to=[(ACCOUNT_A, "")]),
        f"{a}/{msgs}/Inbox/message_00004.xml": _message(
            "2024-02-10T08:00:00", [("MAILER-DAEMON@example.com", "")], to=[(ACCOUNT_A, "")]),
        f"{a}/{msgs}/Inbox/{sub}/message_00005.xml": _message(
            "2022-11-20T10:00:00", [], sender=("csaba@example.net", "Szabó Csaba"),
            to=[(ACCOUNT_A, ""), (ACCOUNT_B, "")]),
        f"{a}/{msgs}/Sent Items/message_00006.xml": _message(
            "2024-07-01T12:00:00", [(ACCOUNT_A, "Iroda")],
            to=[("dora@example.com", "Tóth Dóra")], bcc=[("bela@example.org", "")]),
        f"{a}/{msgs}/Deleted Items/message_00007.xml": _message(
            "2024-07-02T12:00:00", [("torolt@example.com", "")], to=[(ACCOUNT_A, "")]),
        f"{a}/com.microsoft.__Contacts/Contacts/contact_00001.xml": _contact(
            "Varga Eszter", ["eszter@example.com"]),
        f"{a}/com.microsoft.__Contacts/Contacts/contact_00002.xml": _contact(
            "Kovács Anna (névjegy)", ["kovacs.anna@example.com"]),
        f"{b}/{msgs}/Inbox/message_00001.xml": _message(
            "2024-05-05T05:05:00", [("masik-fiok-partner@example.org", "")], to=[(ACCOUNT_B, "")]),
        f"{a}/com.microsoft.__Attachments/att_00001.bin": "nem olvasandó",
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in files.items():
            zf.writestr(name, content)
    return path


EXPECTED_ACCOUNT_A = {
    "kovacs.anna@example.com", "bela@example.org", "csaba@example.net",
    "dora@example.com", "eszter@example.com", "torolt@example.com",
}


def run_selftest(out=print) -> int:
    from . import __version__
    from .core import AddressBook, write_csv, write_xlsx
    from . import olm

    ok = True
    out(f"Outlook-címkinyerő {__version__} — önteszt")
    if sys.platform == "win32":
        try:
            import pythoncom  # noqa: F401
            import win32com.client  # noqa: F401
            out("  [OK] pywin32 (Outlook COM) betölthető")
        except Exception as exc:  # pragma: no cover - csak Windowson
            out(f"  [HIBA] pywin32 nem tölthető be: {exc}")
            ok = False
    with tempfile.TemporaryDirectory() as td:
        olm_path = build_synthetic_olm(Path(td) / "teszt.olm")
        accounts = olm.list_accounts(olm_path)
        acc = next(x for x in accounts if x.name == ACCOUNT_A)
        book = AddressBook(own_addresses=[x.name for x in accounts])
        olm.extract(olm_path, acc, book)
        got = set(book.entries)
        if got == EXPECTED_ACCOUNT_A:
            out("  [OK] .olm feldolgozás, szűrés, deduplikálás")
        else:
            out(f"  [HIBA] várt: {sorted(EXPECTED_ACCOUNT_A)}, kapott: {sorted(got)}")
            ok = False
        csv_path = write_csv(Path(td) / "ki.csv", book.rows())
        raw = csv_path.read_bytes()
        text = raw.decode("utf-8-sig")
        if raw.startswith(b"\xef\xbb\xbf") and not any(t in text for t in TRAP_ADDRESSES) \
                and "Kovács Anna" in text:
            out("  [OK] CSV (UTF-8 BOM), törzs/tárgy-adat nem szivárgott")
        else:
            out("  [HIBA] CSV-ellenőrzés")
            ok = False
        rows = list(csv.reader(text.splitlines(), delimiter=";"))
        if len(rows) != len(EXPECTED_ACCOUNT_A) + 1:
            out("  [HIBA] CSV sorszám")
            ok = False
        x = write_xlsx(Path(td) / "ki.xlsx", book.rows())
        out("  [OK] XLSX írás" if x else "  [--] XLSX kihagyva (openpyxl nincs telepítve)")
    try:
        import ssl
        from . import imap
        when, addrs = imap.parse_header_block(
            b"From: =?UTF-8?B?S292w6FjcyBBbm5h?= <anna@example.com>\r\n"
            b"Cc: =?iso-8859-2?Q?T=F3th_D=F3ra?= <dora@example.com>\r\n"
            b"Date: Fri, 01 Mar 2024 09:00:00 +0100\r\n\r\n")
        ctx = ssl.create_default_context()
        if when and ("from", "anna@example.com", "Kovács Anna") in addrs \
                and ("cc", "dora@example.com", "Tóth Dóra") in addrs and ctx.verify_mode == ssl.CERT_REQUIRED \
                and "PEEK" in imap.FETCH_ITEMS:
            out("  [OK] IMAP: fejléc-feldolgozás (RFC 2047), TLS-ellenőrzés bekapcsolva")
        else:
            out("  [HIBA] IMAP fejléc-feldolgozás")
            ok = False
    except Exception as exc:
        out(f"  [HIBA] IMAP-modul: {type(exc).__name__}")
        ok = False
    out("ÖNTESZT: SIKERES" if ok else "ÖNTESZT: HIBA")
    return 0 if ok else 1
