"""Mac Outlook exportfájl (.olm) feldolgozása.

Az .olm egy ZIP-archívum, benne levelenként egy XML:
  Accounts/<fiók>/com.microsoft.__Messages/<mappa>/<almappa>/message_00001.xml
  Accounts/<fiók>/com.microsoft.__Contacts/<mappa>/contact_00001.xml

Csak a fejléc-cím elemeket olvassuk (OPFMessageCopyFromAddresses / SenderAddress /
ToAddresses / CCAddresses / BCCAddresses) és a küldési/fogadási időt. A törzs
(OPFMessageCopyBody / HTMLBody), a tárgy, a csatolmányok, valamint az
ExchangeExtracted* mezők (ezek a levéltörzsből kinyert címek!) érintetlenek
maradnak: a streaming-parser eldobja őket anélkül, hogy bárhova kerülnének.
"""

from __future__ import annotations

import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Callable, Optional

from .core import (
    ROLE_BCC, ROLE_CC, ROLE_FROM, ROLE_TO, AddressBook, normalize_address,
    parse_iso_datetime,
)

MESSAGES_MARK = "com.microsoft.__Messages"
CONTACTS_MARK = "com.microsoft.__Contacts"

ADDR_ATTR = "OPFContactEmailAddressAddress"
NAME_ATTR = "OPFContactEmailAddressName"

ROLE_BY_CONTAINER = {
    "OPFMessageCopyFromAddresses": ROLE_FROM,
    "OPFMessageCopySenderAddress": "sender",
    "OPFMessageCopyToAddresses": ROLE_TO,
    "OPFMessageCopyCCAddresses": ROLE_CC,
    "OPFMessageCopyBCCAddresses": ROLE_BCC,
}
DATE_TAGS = ("OPFMessageCopySentTime", "OPFMessageCopyReceivedTime")

INBOX_NAMES = {"inbox", "beérkezett üzenetek", "beérkezett", "bejövő üzenetek", "bejövő"}
SENT_NAMES = {
    "sent items", "sent", "sent messages", "sent mail",
    "elküldött elemek", "elküldött üzenetek", "elküldött", "küldött elemek",
}
# Ha a Beérkezett/Elküldött nevét nem ismerjük fel, ezeket akkor is kihagyjuk.
EXCLUDE_NAMES = {
    "deleted items", "deleted messages", "trash", "junk", "junk email", "junk e-mail",
    "spam", "drafts", "outbox", "conversation history", "sync issues", "rss feeds",
    "törölt elemek", "törölt üzenetek", "kuka", "levélszemét", "levélszemét e-mail",
    "spam", "piszkozatok", "kimenő", "kimenő üzenetek", "beszélgetési előzmények",
}


def _nfc(s: str) -> str:
    return unicodedata.normalize("NFC", s)


def _local(tag) -> str:
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1]


@dataclass
class OlmAccount:
    key: str            # útvonal-előtag az archívumban (pl. "Accounts/iroda@cég.hu")
    name: str           # megjelenítendő név
    message_files: int = 0
    contact_files: int = 0
    folders: set = field(default_factory=set)

    @property
    def smtp(self) -> str:
        return normalize_address(self.name) or ""

    def label(self) -> str:
        return f"{self.name}  ({self.message_files} levél, {self.contact_files} névjegy)"


def _split(name: str):
    """(fiók-kulcs, fajta, mappa-részek) vagy None."""
    parts = _nfc(name).split("/")
    if not parts[-1].lower().endswith(".xml"):
        return None
    for mark, kind in ((MESSAGES_MARK, "msg"), (CONTACTS_MARK, "contact")):
        if mark in parts:
            i = parts.index(mark)
            return "/".join(parts[:i]), kind, parts[i + 1:-1]
    return None


def list_accounts(olm_path) -> list[OlmAccount]:
    accounts: dict[str, OlmAccount] = {}
    with zipfile.ZipFile(olm_path) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            sp = _split(info.filename)
            if not sp:
                continue
            key, kind, folder = sp
            acc = accounts.get(key)
            if acc is None:
                name = key.split("/")[-1] if key else "(helyi mappák)"
                acc = accounts[key] = OlmAccount(key=key, name=name)
            if kind == "msg":
                acc.message_files += 1
                if folder:
                    acc.folders.add(folder[0])
            else:
                acc.contact_files += 1
    return sorted(accounts.values(), key=lambda a: a.name.lower())


JUNK_NAMES = {"junk", "junk email", "junk e-mail", "spam", "levélszemét", "levélszemét e-mail",
              "sync issues", "szinkronizálási problémák", "conflicts", "ütközések"}


def _folder_selected(top: str, mode: str) -> bool:
    t = top.strip().lower()
    if mode == "all":
        return True
    if mode == "all-but-junk":
        return t not in JUNK_NAMES
    if mode == "all-but-excluded":
        return t not in EXCLUDE_NAMES
    return t in INBOX_NAMES or t in SENT_NAMES


def iter_message_headers(fileobj):
    """Egy levél-XML-ből (szerep, cím, név) listák + dátum, levelenként.

    Minden elemet a záró eseménynél azonnal kiürítünk; a törzs szövegét soha
    nem olvassuk ki.
    """
    stack: list[str] = []
    cur = None
    cur_depth = -1
    for event, elem in ET.iterparse(fileobj, events=("start", "end")):
        tag = _local(elem.tag)
        if event == "start":
            stack.append(tag)
            if cur is None and (tag == "email" or (len(stack) == 1 and tag != "emails")):
                cur = {"addrs": [], "sent": None, "recv": None}
                cur_depth = len(stack)
            continue
        # end
        depth = len(stack)
        stack.pop()
        if cur is not None:
            if ADDR_ATTR in elem.attrib:
                role = None
                for t in reversed(stack):
                    if t in ROLE_BY_CONTAINER:
                        role = ROLE_BY_CONTAINER[t]
                        break
                if role:
                    cur["addrs"].append((role, elem.attrib.get(ADDR_ATTR), elem.attrib.get(NAME_ATTR)))
            elif tag == DATE_TAGS[0]:
                cur["sent"] = elem.text
            elif tag == DATE_TAGS[1]:
                cur["recv"] = elem.text
            if depth == cur_depth:
                addrs = cur["addrs"]
                if any(r == ROLE_FROM for r, _, _ in addrs):
                    addrs = [x for x in addrs if x[0] != "sender"]
                else:
                    addrs = [(ROLE_FROM if r == "sender" else r, a, n) for r, a, n in addrs]
                when = parse_iso_datetime(cur["sent"] or "") or parse_iso_datetime(cur["recv"] or "")
                yield when, addrs
                cur = None
                cur_depth = -1
        elem.clear()


def iter_contact_addresses(fileobj):
    """Egy névjegy-XML-ből (cím, név) párok."""
    stack: list[str] = []
    cur = None
    cur_depth = -1
    for event, elem in ET.iterparse(fileobj, events=("start", "end")):
        tag = _local(elem.tag)
        if event == "start":
            stack.append(tag)
            if cur is None and (tag == "contact" or (len(stack) == 1 and tag != "contacts")):
                cur = {"addrs": [], "display": None}
                cur_depth = len(stack)
            continue
        depth = len(stack)
        stack.pop()
        if cur is not None:
            if ADDR_ATTR in elem.attrib:
                cur["addrs"].append((elem.attrib.get(ADDR_ATTR), elem.attrib.get(NAME_ATTR)))
            elif tag == "OPFContactCopyDisplayName":
                cur["display"] = (elem.text or "").strip()
            elif "EmailAddress" in tag and elem.text and normalize_address(elem.text):
                cur["addrs"].append((elem.text.strip(), None))
            if depth == cur_depth:
                for a, n in cur["addrs"]:
                    yield a, (n or cur["display"] or "")
                cur = None
                cur_depth = -1
        elem.clear()


def extract(olm_path, account: OlmAccount, book: AddressBook, *, all_folders: bool = True,
            progress: Optional[Callable[[str, int, int], None]] = None) -> dict:
    """A kiválasztott fiók levelezési mappái (alapból mind, Levélszemét nélkül) + Névjegyek."""
    info = {"mode": "all-but-junk" if all_folders else "inbox+sent", "folders": set(), "errors": 0}
    with zipfile.ZipFile(olm_path) as zf:
        msg_files, contact_files = [], []
        for zi in zf.infolist():
            if zi.is_dir():
                continue
            sp = _split(zi.filename)
            if not sp or sp[0] != account.key:
                continue
            _, kind, folder = sp
            (msg_files if kind == "msg" else contact_files).append((zi, folder))

        mode = "all-but-junk" if all_folders else "inbox+sent"
        selected = [(zi, f) for zi, f in msg_files
                    if (not f and all_folders) or (f and _folder_selected(f[0], mode))]
        if not selected and msg_files and not all_folders:
            # Ismeretlen (pl. más nyelvű) mappanevek: mindent, kivéve a kukát/spamet/piszkozatot.
            mode = "all-but-excluded"
            selected = [(zi, f) for zi, f in msg_files if not f or _folder_selected(f[0], mode)]
        info["mode"] = mode

        total = len(selected)
        for i, (zi, folder) in enumerate(selected, start=1):
            label = "/".join(folder) if folder else "(gyökér)"
            info["folders"].add(label)
            try:
                with zf.open(zi) as fh:
                    for when, addrs in iter_message_headers(fh):
                        book.add_message(when, label, addrs)
            except (ET.ParseError, zipfile.BadZipFile, OSError, KeyError):
                info["errors"] += 1
            if progress and (i % 250 == 0 or i == total):
                progress("levelek", i, total)

        total_c = len(contact_files)
        for i, (zi, folder) in enumerate(contact_files, start=1):
            label = "Névjegyek" + ("/" + "/".join(folder) if folder else "")
            try:
                with zf.open(zi) as fh:
                    for a, n in iter_contact_addresses(fh):
                        book.add_contact(label, a, n)
            except (ET.ParseError, zipfile.BadZipFile, OSError, KeyError):
                info["errors"] += 1
            if progress and (i % 250 == 0 or i == total_c):
                progress("névjegyek", i, total_c)
    return info
