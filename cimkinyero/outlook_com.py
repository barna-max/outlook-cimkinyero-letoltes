"""Windows, klasszikus Outlook: COM-automatizálás (pywin32).

A már beállított fiókokból olvas, bejelentkezés és jelszó nélkül. Csak a
feladó / címzett / másolat címét, nevét és a dátumot kérdezzük le; a .Body,
.HTMLBody, .Subject és .Attachments tulajdonságokat a kód SEHOL nem érinti.

Az "új Outlook for Windows" nem támogat COM-ot: ilyenkor OutlookUnavailable.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Callable, Optional

from .core import ROLE_BCC, ROLE_CC, ROLE_FROM, ROLE_TO, AddressBook, normalize_address

OL_FOLDER_SENT = 5
OL_FOLDER_INBOX = 6
OL_FOLDER_CONTACTS = 10
OL_FOLDER_SYNC_ISSUES = 20
OL_FOLDER_JUNK = 23
OL_MAIL_ITEM_TYPE = 0   # Folder.DefaultItemType levelezési mappánál

OL_MAIL = 43
OL_CONTACT = 40
# Értekezlet-kérés/-válasz elemeknek is van feladója és címzettje.
OL_MEETING_CLASSES = {53, 54, 55, 56, 57}
MAIL_LIKE = {OL_MAIL} | OL_MEETING_CLASSES

PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"

# Recipient.Type: levélnél 1=To, 2=CC, 3=BCC; értekezletnél 1=kötelező, 2=opcionális, 3=erőforrás.
RECIPIENT_ROLE = {1: ROLE_TO, 2: ROLE_CC, 3: ROLE_BCC}

INBOX_FALLBACK_NAMES = {"inbox", "beérkezett üzenetek", "beérkezett"}
SENT_FALLBACK_NAMES = {"sent items", "elküldött elemek", "elküldött üzenetek", "sent"}
CONTACT_FALLBACK_NAMES = {"contacts", "névjegyek", "partnerek"}
# Teljes kinyerésnél ezeket kihagyjuk: spam és rendszer-mappák.
SKIP_FOLDER_NAMES = {"junk e-mail", "junk email", "junk", "levélszemét", "levélszemét e-mail", "spam",
                     "sync issues", "szinkronizálási problémák", "conflicts", "ütközések",
                     "local failures", "helyi hibák", "server failures", "kiszolgálóhibák"}


class OutlookUnavailable(RuntimeError):
    pass


@dataclass
class ComAccount:
    display_name: str
    smtp: str
    store: Any

    def label(self) -> str:
        if self.smtp and self.smtp.lower() != self.display_name.lower():
            return f"{self.display_name}  <{self.smtp}>"
        return self.display_name or self.smtp


def _items(coll):
    """1-alapú COM-gyűjtemény bejárása."""
    try:
        n = coll.Count
    except Exception:
        return
    for i in range(1, n + 1):
        try:
            yield coll.Item(i)
        except Exception:
            continue


def _get(obj, attr, default=None):
    try:
        return getattr(obj, attr)
    except Exception:
        return default


def connect():
    """MAPI névtér a futó / alapértelmezett Outlook-profilból."""
    return connect_app()[1]


def connect_app():
    """(Application, MAPI névtér) pár."""
    try:
        import pythoncom  # noqa: F401
        import win32com.client
    except ImportError as exc:  # nem Windows, vagy hiányzik a pywin32
        raise OutlookUnavailable(
            "Ezen a gépen nem érhető el az Outlook COM-felülete (nem Windows, vagy hiányzó pywin32)."
        ) from exc
    try:
        pythoncom.CoInitialize()
        app = win32com.client.Dispatch("Outlook.Application")
        ns = app.GetNamespace("MAPI")
        _ = ns.Folders.Count  # kikényszeríti a profil betöltését
        return app, ns
    except Exception as exc:
        raise OutlookUnavailable(
            "Nem sikerült csatlakozni a klasszikus Outlookhoz. Ha az 'új Outlook' fut, "
            "kapcsolj vissza a klasszikus Outlookra (lásd README), vagy használj .olm exportfájlt."
        ) from exc


def list_accounts(ns) -> list[ComAccount]:
    out: list[ComAccount] = []
    seen_stores = set()
    for acc in _items(_get(ns, "Accounts")):
        store = _get(acc, "DeliveryStore")
        if store is None:
            continue
        sid = _get(store, "StoreID") or id(store)
        if sid in seen_stores:
            continue
        seen_stores.add(sid)
        out.append(ComAccount(
            display_name=str(_get(acc, "DisplayName", "") or ""),
            smtp=str(_get(acc, "SmtpAddress", "") or ""),
            store=store,
        ))
    # További tárolók (pl. megnyitott .pst, megosztott postafiók) is választhatók.
    for store in _items(_get(ns, "Stores")):
        sid = _get(store, "StoreID") or id(store)
        if sid in seen_stores:
            continue
        seen_stores.add(sid)
        out.append(ComAccount(str(_get(store, "DisplayName", "") or ""), "", store))
    return out


class ExchangeResolver:
    """Exchange-belső (EX típusú, /o=... formájú) címek feloldása SMTP-re, gyorsítótárral."""

    def __init__(self, ns=None):
        self.ns = ns
        self.cache: dict[str, Optional[str]] = {}
        self.unresolved = 0
        self.attempts = 0   # diagnosztikához: hány feloldási kísérlet (gyorsítótár nélkül)
        self.resolved = 0

    def _count(self, smtp) -> None:
        self.attempts += 1
        if smtp:
            self.resolved += 1
        else:
            self.unresolved += 1

    def _from_entry(self, ae) -> Optional[str]:
        if ae is None:
            return None
        smtp = None
        try:
            eu = ae.GetExchangeUser()
            if eu is not None:
                smtp = eu.PrimarySmtpAddress
        except Exception:
            smtp = None
        if not normalize_address(smtp):
            try:
                smtp = ae.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
            except Exception:
                smtp = None
        if not normalize_address(smtp):
            addr = _get(ae, "Address")
            smtp = addr if normalize_address(addr) else None
        return smtp

    def entry(self, raw: str, ae) -> Optional[str]:
        key = (raw or "").lower()
        if key and key in self.cache:
            return self.cache[key]
        smtp = self._from_entry(ae)
        if key:
            self.cache[key] = smtp
        self._count(smtp)
        return smtp

    def sender(self, item, raw: str) -> Optional[str]:
        key = (raw or "").lower()
        if key and key in self.cache:
            return self.cache[key]
        smtp = None
        try:
            smtp = item.PropertyAccessor.GetProperty(PR_SENDER_SMTP_ADDRESS)
        except Exception:
            smtp = None
        if not normalize_address(smtp):
            smtp = self._from_entry(_get(item, "Sender"))
        if key:
            self.cache[key] = smtp
        self._count(smtp)
        return smtp

    def by_name(self, raw: str) -> Optional[str]:
        key = (raw or "").lower()
        if key in self.cache:
            return self.cache[key]
        smtp = None
        if self.ns is not None and raw:
            try:
                r = self.ns.CreateRecipient(raw)
                r.Resolve()
                smtp = self._from_entry(_get(r, "AddressEntry"))
            except Exception:
                smtp = None
        self.cache[key] = smtp
        self._count(smtp)
        return smtp


def _needs_resolve(addr, typ) -> bool:
    return (str(typ or "").upper() == "EX") or not normalize_address(addr)


def item_headers(item, resolver: ExchangeResolver):
    """Egy levél-elem fejléc-adatai: (dátum, [(szerep, cím, név), ...])."""
    when = _get(item, "SentOn") or _get(item, "ReceivedTime")
    addrs = []
    s_addr = _get(item, "SenderEmailAddress")
    s_type = _get(item, "SenderEmailType")
    s_name = _get(item, "SenderName")
    if s_addr:
        if _needs_resolve(s_addr, s_type):
            s_addr = resolver.sender(item, s_addr)
        if s_addr:
            addrs.append((ROLE_FROM, s_addr, s_name))
    for r in _items(_get(item, "Recipients")):
        role = RECIPIENT_ROLE.get(_get(r, "Type"))
        if role is None:
            continue
        addr = _get(r, "Address")
        name = _get(r, "Name")
        ae = _get(r, "AddressEntry")
        if _needs_resolve(addr, _get(ae, "Type") if ae is not None else None):
            addr = resolver.entry(addr, ae)
        if addr:
            addrs.append((role, addr, name))
    return when, addrs


def _iter_folder_items(items):
    """Items bejárása GetFirst/GetNext-tel (nagy mappánál gyorsabb, mint Item(i))."""
    try:
        it = items.GetFirst()
    except Exception:
        return
    while it is not None:
        yield it
        try:
            it = items.GetNext()
        except Exception:
            return


def _walk(folder):
    yield folder
    for sub in _items(_get(folder, "Folders")):
        yield from _walk(sub)


def _folder_label(folder) -> str:
    path = _get(folder, "FolderPath") or _get(folder, "Name") or ""
    path = str(path).lstrip("\\")
    # "\\fiók\\Beérkezett\\Al" -> "Beérkezett/Al" (fióknevet elhagyjuk)
    parts = path.split("\\")
    return "/".join(parts[1:]) if len(parts) > 1 else path


def _default_folder(store, fid, fallback_names):
    try:
        f = store.GetDefaultFolder(fid)
        if f is not None:
            return f
    except Exception:
        pass
    root = None
    try:
        root = store.GetRootFolder()
    except Exception:
        return None
    for sub in _items(_get(root, "Folders")):
        if str(_get(sub, "Name", "")).strip().lower() in fallback_names:
            return sub
    return None


def _default_folder_only(store, fid):
    try:
        return store.GetDefaultFolder(fid)
    except Exception:
        return None


def _same_folder(a, b) -> bool:
    if a is b:
        return True
    ea, eb = _get(a, "EntryID"), _get(b, "EntryID")
    return bool(ea) and ea == eb


def _walk_mail(folder, skip):
    """Levelezési mappák rekurzívan; a Névjegyek, Levélszemét, szinkron-hiba mappák és a
    nem levelezési (naptár, feladat, jegyzet) mappák kimaradnak."""
    if any(_same_folder(folder, s) for s in skip):
        return
    if str(_get(folder, "Name", "") or "").strip().lower() in SKIP_FOLDER_NAMES:
        return
    if _get(folder, "DefaultItemType") in (None, OL_MAIL_ITEM_TYPE):
        yield folder
    for sub in _items(_get(folder, "Folders")):
        yield from _walk_mail(sub, skip)


def extract(ns, account: ComAccount, book: AddressBook, *, all_folders: bool = True,
            progress: Optional[Callable[[str, int, int], None]] = None) -> dict:
    """all_folders=True: a fiók minden levelezési mappája rekurzívan (Levélszemét nélkül);
    False: csak Beérkezett + Elküldött almappákkal. A Névjegyek mappa mindig."""
    resolver = ExchangeResolver(ns)
    store = account.store
    info = {"folders": [], "errors": 0}

    contacts_top = _default_folder(store, OL_FOLDER_CONTACTS, CONTACT_FALLBACK_NAMES)
    skip = [f for f in (contacts_top, _default_folder_only(store, OL_FOLDER_JUNK),
                        _default_folder_only(store, OL_FOLDER_SYNC_ISSUES)) if f is not None]
    if all_folders:
        roots = []
        try:
            roots = [store.GetRootFolder()]
        except Exception:
            roots = []
    else:
        roots = [f for f in (_default_folder(store, OL_FOLDER_INBOX, INBOX_FALLBACK_NAMES),
                             _default_folder(store, OL_FOLDER_SENT, SENT_FALLBACK_NAMES)) if f is not None]

    for top in roots:
        for folder in _walk_mail(top, skip):
            label = _folder_label(folder)
            items = _get(folder, "Items")
            if items is None:
                continue
            total = _get(items, "Count", 0) or 0
            info["folders"].append(label)
            done = 0
            for item in _iter_folder_items(items):
                done += 1
                try:
                    if _get(item, "Class") in MAIL_LIKE:
                        when, addrs = item_headers(item, resolver)
                        book.add_message(when, label, addrs)
                except Exception:
                    info["errors"] += 1
                if progress and (done % 200 == 0 or done == total):
                    progress(label, done, total)
            if progress and total == 0:
                progress(label, 0, 0)

    top = contacts_top
    if top is not None:
        for folder in _walk(top):
            label = _folder_label(folder) or "Névjegyek"
            items = _get(folder, "Items")
            if items is None:
                continue
            info["folders"].append(label)
            total = _get(items, "Count", 0) or 0
            done = 0
            for item in _iter_folder_items(items):
                done += 1
                try:
                    if _get(item, "Class") == OL_CONTACT:
                        for k in (1, 2, 3):
                            addr = _get(item, f"Email{k}Address")
                            if not addr:
                                continue
                            name = _get(item, "FullName") or _get(item, f"Email{k}DisplayName")
                            if _needs_resolve(addr, _get(item, f"Email{k}AddressType")):
                                addr = resolver.by_name(addr)
                            if addr:
                                book.add_contact(label, addr, name)
                except Exception:
                    info["errors"] += 1
                if progress and (done % 200 == 0 or done == total):
                    progress(label, done, total)

    book.stats["fel_nem_oldott_exchange_cim"] += resolver.unresolved
    return info
