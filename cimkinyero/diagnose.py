"""Adatmentes diagnosztika (--diagnose).

Célja: az első éles próbánál kiderüljön, működik-e a program a felhasználó
gépén, úgy, hogy a visszaküldött jelentésben SEMMILYEN személyes adat ne legyen.

A jelentésbe kerülhet: OS / verziók, igen-nem eredmények, darabszámok, időtartam,
hibák osztálya és kódja. Fiók-azonosítóként kizárólag a felhasználó SAJÁT
fiókjának címe jelenhet meg. Idegen email-cím, név, tárgy, levéltörzs, mappanév
(kivéve a szabványos Beérkezett/Elküldött/Névjegyek címkéket) SOHA.
Minden kiírt sort egy utolsó szűrő (scrub) is átenged: ami email-címnek látszik
és nem a felhasználó saját fiókja, azt kitakarja.
"""

from __future__ import annotations

import os
import platform
import re
import sys
import time
import traceback
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable, Optional

from . import __version__
from .core import normalize_address

_EMAIL_FIND_RE = re.compile(r"[^\s@<>()\[\],;:\"'=]+@[^\s@<>()\[\],;:\"'=]+\.[A-Za-z0-9-]{2,}")

SLOW_HEADER_READ_SEC = 3.0      # ennél lassabb mintaolvasás -> valószínű biztonsági kérdés
TIMEOUT_SUSPECT_SEC = 30.0
MAX_FOLDER_COUNT = 5000
SAMPLE_SCAN_LIMIT = 25
QUICK_OLM_FILES_PER_ACCOUNT = 300   # gyors ellenőrzésnél fiókonként ennyi levél-fájl

# Ismert COM HRESULT-ok (előjeles 32 bites egész).
HRESULT_HINTS = {
    -2147467260: "E_ABORT — a művelet megszakítva (pl. a biztonsági kérdésre 'Elutasítás' volt a válasz)",
    -2147024891: "E_ACCESSDENIED — hozzáférés megtagadva (biztonsági kérdés / házirend)",
    -2147221005: "CO_E_CLASSSTRING — nincs regisztrált Outlook.Application (nincs klasszikus Outlook)",
    -2147221164: "REGDB_E_CLASSNOTREG — az Outlook COM-osztály nincs regisztrálva",
    -2146959355: "CO_E_SERVER_EXEC_FAILURE — az Outlook nem indult el (pl. más jogosultsági szinten fut)",
    -2147023174: "RPC_S_SERVER_UNAVAILABLE — az Outlook nem válaszol",
    -2147417846: "RPC_E_SERVERCALL_RETRYLATER — az Outlook foglalt (pl. nyitott párbeszédablak)",
}

ACCOUNT_TYPES = {0: "Exchange", 1: "IMAP", 2: "POP3", 3: "HTTP", 4: "Exchange ActiveSync", 5: "egyéb"}
EXCHANGE_STORE_TYPES = {0: "Exchange-postafiók", 1: "megosztott postafiók", 2: "nyilvános mappák",
                        3: "nem Exchange", 4: "további Exchange-postafiók"}


class Report:
    """Sorok gyűjtése + élő kiírás, minden sor a scrub-szűrőn át."""

    def __init__(self, allowed_addresses: Iterable[str] = (), out: Optional[Callable[[str], None]] = print):
        self.outlook_version: Optional[str] = None
        self.lines: list[str] = []
        self.allowed: set[str] = set()
        self.out = out
        self.allow(allowed_addresses)
        self.problems: list[str] = []

    def allow(self, addresses: Iterable[str]) -> None:
        for a in addresses:
            n = normalize_address(a)
            if n:
                self.allowed.add(n)

    def scrub(self, text: str) -> str:
        def repl(m):
            return m.group(0) if m.group(0).lower() in self.allowed else "<email-cím kitakarva>"
        text = _EMAIL_FIND_RE.sub(repl, str(text))
        home = str(Path.home())
        if home and len(home) > 3:
            text = text.replace(home, "~")
        user = os.environ.get("USERNAME") or os.environ.get("USER")
        if user and len(user) >= 2:
            # csak útvonal-elemként (pl. C:\\Users\\<név>\\...), hogy a saját fiókcímet ne rontsa el
            text = re.sub(r"(?<=[\\/])" + re.escape(user) + r"(?=[\\/])", "<felhasználó>", text,
                          flags=re.IGNORECASE)
        return text

    def add(self, line: str = "") -> None:
        line = self.scrub(line)
        self.lines.append(line)
        if self.out:
            self.out(line)

    def problem(self, line: str) -> None:
        self.problems.append(self.scrub(line))
        self.add("  [!] " + line)

    def text(self) -> str:
        return "\n".join(self.lines) + "\n"


def error_class(exc: BaseException) -> str:
    """Hiba osztálya + (COM esetén) HRESULT, üzenet-tartalom nélkül."""
    name = type(exc).__name__
    hr = None
    args = getattr(exc, "args", ()) or ()
    if args and isinstance(args[0], int):
        hr = args[0]
    # com_error belső kivétel-információ (excepinfo[5] = scode)
    if len(args) >= 3 and isinstance(args[2], tuple) and len(args[2]) >= 6 and isinstance(args[2][5], int):
        inner = args[2][5]
        if inner and inner in HRESULT_HINTS:
            hr = inner
    if hr is None:
        return name
    hint = HRESULT_HINTS.get(hr, "")
    return f"{name} 0x{hr & 0xFFFFFFFF:08X}" + (f" ({hint})" if hint else "")


def _yn(v: Optional[bool]) -> str:
    return "igen" if v else ("nem" if v is not None else "ismeretlen")


def _header(rep: Report) -> None:
    rep.add(f"Outlook-címkinyerő diagnosztika — {__version__}")
    rep.add(f"Időpont: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    rep.add("Ez a jelentés nem tartalmaz email-címet (a saját fiókcímeden kívül), nevet, tárgyat vagy levélszöveget.")
    rep.add("")
    osname = platform.system()
    if sys.platform == "win32":
        rel, ver, _, _ = platform.win32_ver()
        osname = f"Windows {rel} ({ver})"
    elif sys.platform == "darwin":
        osname = f"macOS {platform.mac_ver()[0]}"
    rep.add(f"Operációs rendszer: {osname}, {platform.machine()}")
    rep.add(f"Program: {'telepítő nélküli bináris' if getattr(sys, 'frozen', False) else 'Python ' + platform.python_version()}")


# --- Windows ---------------------------------------------------------------

def windows_outlook_environment() -> dict:
    """Olcsó jelzők: fut-e az új Outlook (olk.exe), a klasszikus (OUTLOOK.EXE), registry-kapcsoló."""
    info = {"olk_running": None, "outlook_exe_running": None, "use_new_outlook": None, "classic_installed": None}
    if sys.platform != "win32":
        return info
    try:
        import subprocess
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        out = subprocess.run(["tasklist", "/FO", "CSV", "/NH"], capture_output=True, text=True,
                             timeout=20, creationflags=flags).stdout.lower()
        info["olk_running"] = '"olk.exe"' in out
        info["outlook_exe_running"] = '"outlook.exe"' in out
    except Exception:
        pass
    try:
        import winreg
        for sub in (r"Software\Microsoft\Office\16.0\Outlook\Preferences",):
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, sub) as k:
                    val, _ = winreg.QueryValueEx(k, "UseNewOutlook")
                    info["use_new_outlook"] = bool(val)
            except OSError:
                pass
        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE"):
                    info["classic_installed"] = True
                    break
            except OSError:
                info["classic_installed"] = info["classic_installed"] or False
    except Exception:
        pass
    return info


def _count_folders(folder, limit=MAX_FOLDER_COUNT) -> int:
    from .outlook_com import _get, _items
    n = 0
    stack = [folder]
    while stack and n < limit:
        f = stack.pop()
        n += 1
        stack.extend(_items(_get(f, "Folders")))
    return n


def _items_count(folder) -> tuple[Optional[int], Optional[int]]:
    """(csak a mappa, almappákkal együtt) elemszám."""
    from .outlook_com import _get, _walk
    try:
        top = _get(_get(folder, "Items"), "Count")
        total = 0
        for f in _walk(folder):
            total += _get(_get(f, "Items"), "Count", 0) or 0
        return top, total
    except Exception:
        return None, None


def diagnose_com_account(rep: Report, ns, acc, index: int, account_type: str) -> bool:
    """True, ha a fiók mappaszerkezete olvasható (kinyerésre alkalmas)."""
    from . import outlook_com as oc
    t0 = time.monotonic()
    ident = acc.smtp if normalize_address(acc.smtp) else f"#{index}"
    rep.add("")
    rep.add(f"--- Fiók {index}: {ident} — típus: {account_type}")
    store = acc.store
    readable = False
    try:
        root = store.GetRootFolder()
        rep.add(f"  Mappák száma: {_count_folders(root)}")
        readable = root is not None
    except Exception as exc:
        rep.problem(f"Mappák nem olvashatók: {error_class(exc)}")

    folders = {}
    for label, fid, names in (("Beérkezett", oc.OL_FOLDER_INBOX, oc.INBOX_FALLBACK_NAMES),
                              ("Elküldött", oc.OL_FOLDER_SENT, oc.SENT_FALLBACK_NAMES),
                              ("Névjegyek", oc.OL_FOLDER_CONTACTS, oc.CONTACT_FALLBACK_NAMES)):
        try:
            f = oc._default_folder(store, fid, names)
        except Exception as exc:
            f = None
            rep.problem(f"{label}: hiba ({error_class(exc)})")
        folders[label] = f
        if f is not None and label != "Névjegyek":
            readable = True
        if f is None:
            rep.add(f"  {label}: nem található")
            continue
        top, total = _items_count(f)
        rep.add(f"  {label}: {top if top is not None else '?'} elem"
                + (f" (almappákkal: {total})" if total is not None and total != top else ""))

    resolver = oc.ExchangeResolver(ns)
    sample_ok = None
    sample_time = None
    for label in ("Beérkezett", "Elküldött"):
        f = folders.get(label)
        if f is None or sample_ok:
            continue
        try:
            scanned = 0
            for item in oc._iter_folder_items(oc._get(f, "Items")):
                scanned += 1
                if scanned > SAMPLE_SCAN_LIMIT:
                    break
                if oc._get(item, "Class") not in oc.MAIL_LIKE:
                    continue
                t = time.monotonic()
                when, addrs = oc.item_headers(item, resolver)
                sample_time = time.monotonic() - t
                sample_ok = bool(addrs) or when is not None
                rep.add(f"  Minta-levél fejléce ({label}): {'sikeresen olvasva' if sample_ok else 'üres'}"
                        f" — {len(addrs)} cím a fejlécben, {sample_time:.1f} mp")
                break
        except Exception as exc:
            sample_ok = False
            rep.problem(f"Minta-levél fejléce ({label}) nem olvasható: {error_class(exc)}")
    if sample_ok is None:
        rep.add("  Minta-levél: nem volt levél a Beérkezett/Elküldött mappában")
    if sample_time is not None and sample_time >= SLOW_HEADER_READ_SEC:
        what = "időtúllépés-gyanú" if sample_time >= TIMEOUT_SUSPECT_SEC else "lassú"
        rep.problem(f"A fejléc olvasása {sample_time:.0f} mp-ig tartott ({what}): valószínűleg megjelent az "
                    "Outlook biztonsági kérdése ('Egy program hozzá akar férni…').")
    if resolver.attempts:
        rep.add(f"  Exchange-cím → SMTP feloldás: {'működik' if resolver.resolved else 'NEM működik'}"
                f" ({resolver.resolved}/{resolver.attempts} sikeres a mintában)")
    else:
        rep.add("  Exchange-cím → SMTP feloldás: nem volt Exchange-belső cím a mintában")
    rep.add(f"  Futási idő: {time.monotonic() - t0:.1f} mp")
    if not readable:
        rep.problem(f"Fiók {index}: nem olvasható (nincs elérhető mappa).")
    return readable


def diagnose_com(rep: Report, app, ns) -> list:
    """Fiókonkénti eredmény: [{"account": ComAccount, "type": str, "readable": bool}, ...]"""
    from . import outlook_com as oc
    try:
        rep.outlook_version = str(oc._get(app, 'Version', '?'))
        rep.add(f"Outlook verzió: {rep.outlook_version}")
    except Exception:
        pass
    accounts_raw = list(oc._items(oc._get(ns, "Accounts")))
    accs = oc.list_accounts(ns)
    rep.allow(a.smtp for a in accs)
    # típusok a fiókokhoz (Account.AccountType), a többi tárolóhoz Store-tulajdonság alapján
    type_by_store = {}
    for a in accounts_raw:
        store = oc._get(a, "DeliveryStore")
        if store is not None:
            type_by_store[oc._get(store, "StoreID") or id(store)] = ACCOUNT_TYPES.get(
                oc._get(a, "AccountType"), "ismeretlen")
    try:
        cu = ns.CurrentUser
        smtp = oc.ExchangeResolver(ns)._from_entry(oc._get(cu, "AddressEntry"))
        rep.add(f"Saját Exchange-cím feloldása (CurrentUser): {_yn(bool(smtp))}")
    except Exception as exc:
        rep.add(f"Saját Exchange-cím feloldása (CurrentUser): nem sikerült ({error_class(exc)})")
    rep.add(f"Fiókok / tárolók száma: {len(accs)}")
    results = []
    for i, acc in enumerate(accs, 1):
        original = acc
        sid = oc._get(acc.store, "StoreID") or id(acc.store)
        typ = type_by_store.get(sid)
        if typ is None:
            if oc._get(acc.store, "IsDataFileStore"):
                typ = "PST/adatfájl"
            else:
                typ = EXCHANGE_STORE_TYPES.get(oc._get(acc.store, "ExchangeStoreType"), "további tároló")
            # nem saját fiók: név nélkül, csak sorszám
            acc = oc.ComAccount(display_name="", smtp="", store=acc.store)
        try:
            ok = diagnose_com_account(rep, ns, acc, i, typ)
        except Exception as exc:
            ok = False
            rep.problem(f"Fiók {i}: váratlan hiba ({error_class(exc)})")
        results.append({"account": original, "type": typ, "readable": ok})
    return results


def _diagnose_windows(rep: Report):
    """None, ha az Outlook COM nem érhető el; különben (app, ns, fiók-eredmények)."""
    from . import outlook_com as oc
    env = windows_outlook_environment()
    rep.add("")
    rep.add("Outlook-környezet:")
    rep.add(f"  Klasszikus Outlook telepítve: {_yn(env['classic_installed'])}")
    rep.add(f"  Klasszikus Outlook (OUTLOOK.EXE) fut: {_yn(env['outlook_exe_running'])}")
    rep.add(f"  Új Outlook (olk.exe) fut: {_yn(env['olk_running'])}")
    rep.add(f"  'Új Outlook' kapcsoló bekapcsolva (registry): {_yn(env['use_new_outlook'])}")
    t = time.monotonic()
    try:
        app, ns = oc.connect_app()
    except oc.OutlookUnavailable as exc:
        cause = exc.__cause__
        rep.add(f"  Outlook COM elérhető: nem ({error_class(cause) if cause else 'OutlookUnavailable'})")
        if env["olk_running"] or env["use_new_outlook"]:
            rep.problem("Az 'új Outlook' fut, ami nem támogatja ezt a programot. Kapcsold ki az 'Új Outlook' "
                        "kapcsolót (jobb felső sarok), és futtasd újra a diagnosztikát.")
        elif env["classic_installed"] is False:
            rep.problem("Nem találtam klasszikus Outlookot ezen a gépen. Kérlek, jelezd annak, akitől a programot kaptad.")
        else:
            rep.problem("Nem sikerült csatlakozni az Outlookhoz. Indítsd el az Outlookot, várd meg, amíg betölt, "
                        "és futtasd újra a diagnosztikát.")
        if cause is not None:
            rep.add("")
            rep.add("Technikai részletek (személyes adat nélkül):")
            for line in traceback.format_exception(type(cause), cause, cause.__traceback__):
                for sub in line.rstrip().splitlines():
                    rep.add("  " + sub)
        return None
    rep.add(f"  Outlook COM elérhető: igen ({time.monotonic() - t:.1f} mp)")
    return app, ns, diagnose_com(rep, app, ns)


# --- .olm ------------------------------------------------------------------

def diagnose_olm(rep: Report, path: Path, quick: bool = False) -> bool:
    """True, ha az export érvényes és van benne kinyerhető cím. quick: fiókonként mintavétel."""
    from . import olm
    rep.add("")
    rep.add("Outlook-exportfájl (.olm):")
    p = Path(path)
    if not p.is_file():
        rep.problem("A megadott fájl nem található.")
        return False
    rep.add(f"  Méret: {p.stat().st_size / 1_048_576:.1f} MB")
    if not zipfile.is_zipfile(p):
        rep.problem("A fájl nem érvényes Outlook-export (nem ZIP-szerkezetű). Készítsd el újra az exportot.")
        return False
    t0 = time.monotonic()
    try:
        accounts = olm.list_accounts(p)
    except Exception as exc:
        rep.problem(f"Az export nem olvasható: {error_class(exc)}")
        return False
    rep.allow(a.smtp for a in accounts)
    rep.add(f"  Érvényes export: {'igen' if accounts else 'nem (nincs benne levél vagy névjegy)'}")
    rep.add(f"  Fiókok száma: {len(accounts)}")
    usable = False
    with zipfile.ZipFile(p) as zf:
        for i, acc in enumerate(accounts, 1):
            ta = time.monotonic()
            ident = acc.smtp or f"#{i}"
            rep.add("")
            rep.add(f"--- Fiók {i}: {ident}")
            known = sum(1 for f in acc.folders if olm._folder_selected(f, "inbox+sent"))
            rep.add(f"  Felső szintű levélmappák: {len(acc.folders)} (ebből felismert Beérkezett/Elküldött: {known})")
            msgs = with_addr = 0
            contacts = 0
            errors: Counter = Counter()
            files_msg = files_contact = 0
            sampled = False
            for zi in zf.infolist():
                if zi.is_dir():
                    continue
                sp = olm._split(zi.filename)
                if not sp or sp[0] != acc.key:
                    continue
                kind = sp[1]
                if quick and kind == "msg" and files_msg >= QUICK_OLM_FILES_PER_ACCOUNT:
                    sampled = True
                    continue
                try:
                    with zf.open(zi) as fh:
                        if kind == "msg":
                            files_msg += 1
                            for _, addrs in olm.iter_message_headers(fh):
                                msgs += 1
                                with_addr += 1 if addrs else 0
                        else:
                            files_contact += 1
                            for _ in olm.iter_contact_addresses(fh):
                                contacts += 1
                except ET.ParseError:
                    errors["XML-hiba (ParseError)"] += 1
                except zipfile.BadZipFile:
                    errors["sérült archívum-elem (BadZipFile)"] += 1
                except Exception as exc:
                    errors[type(exc).__name__] += 1
            rep.add(f"  Levél-fájlok{' (minta)' if sampled else ''}: {files_msg}, beolvasott levél: {msgs}, "
                    f"ebből címmel: {with_addr}")
            usable = usable or with_addr > 0 or contacts > 0
            rep.add(f"  Névjegy-fájlok: {files_contact}, névjegy-címek: {contacts}")
            if errors:
                rep.problem("Parse-hibák: " + ", ".join(f"{k}: {v}" for k, v in errors.most_common()))
            else:
                rep.add("  Parse-hibák: 0")
            if msgs and not with_addr:
                rep.problem("A levelekben nem találtam fejléc-címet — lehet, hogy az export formátuma eltér a várttól.")
            rep.add(f"  Futási idő: {time.monotonic() - ta:.1f} mp")
    rep.add(f"  Összes futási idő: {time.monotonic() - t0:.1f} mp")
    if accounts and not usable:
        rep.problem("Az exportban nem találtam kinyerhető email-címet.")
    return bool(accounts) and usable


# --- belépési pont ---------------------------------------------------------

def save_report(rep: Report, out_dir: Path, prefix: str = "diagnosztika") -> Optional[Path]:
    try:
        out_dir = Path(out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        path = out_dir / f"{prefix}_{datetime.now().strftime('%Y%m%d-%H%M%S')}.txt"
        path.write_text(rep.text(), encoding="utf-8-sig")
        return path
    except OSError:
        return None


def write_error_log(exc: BaseException, out_dir: Path, allowed: Iterable[str] = (),
                    context: str = "") -> Optional[Path]:
    """Hibanapló személyes adat nélkül: hibaosztály + kitakart stack trace."""
    rep = Report(allowed_addresses=allowed, out=None)
    _header(rep)
    rep.add("")
    if context:
        rep.add(f"Művelet: {context}")
    rep.problem(f"Hiba a kinyerés közben: {error_class(exc)}")
    rep.add("Technikai részletek (személyes adat nélkül):")
    for line in traceback.format_exception(type(exc), exc, exc.__traceback__):
        for sub in line.rstrip().splitlines():
            # a kivétel üzenete bármit tartalmazhat: csak az osztálya marad meg
            rep.add("  " + sub)
    # a kivétel-üzenet sorát (utolsó sor) cseréljük osztálynévre
    if rep.lines and str(exc):
        rep.lines = [ln.replace(rep.scrub(str(exc)), "<üzenet kitakarva>") for ln in rep.lines]
    return save_report(rep, out_dir, prefix="hibanaplo")

def run_diagnose(olm_path: Optional[Path], out_dir: Path, *, out=print,
                 olm_candidates: Optional[list] = None) -> tuple[Report, Optional[Path]]:
    rep = Report(out=out)
    try:
        _header(rep)
        if olm_path:
            diagnose_olm(rep, olm_path)
        elif sys.platform == "win32":
            _diagnose_windows(rep)
        else:
            rep.add("")
            rep.add("Klasszikus Outlook COM: ezen a rendszeren nem elérhető (csak Windowson).")
            n = len(olm_candidates or [])
            rep.add(f"Talált .olm exportfájlok az Asztalon/Letöltésekben/Dokumentumokban: {n}")
            if not n:
                rep.problem("Nincs .olm exportfájl. Készítsd el az Outlookban (Fájl → Exportálás), "
                            "majd futtasd újra a diagnosztikát.")
    except Exception as exc:  # a diagnosztika maga ne omoljon össze
        rep.problem(f"Váratlan hiba a diagnosztika közben: {error_class(exc)}")
        rep.add("Technikai részletek (személyes adat nélkül):")
        for line in traceback.format_exc().splitlines():
            rep.add("  " + line)
    rep.add("")
    if rep.problems:
        rep.add(f"ÖSSZEGZÉS: {len(rep.problems)} probléma — kérlek, küldd vissza ezt a fájlt annak, akitől a programot kaptad.")
    else:
        rep.add("ÖSSZEGZÉS: nem találtam problémát — küldd vissza ezt a fájlt annak, akitől a programot kaptad.")
    path = None
    try:
        out_dir = Path(out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        path = out_dir / f"diagnosztika_{datetime.now().strftime('%Y%m%d-%H%M')}.txt"
        path.write_text(rep.text(), encoding="utf-8-sig")
    except OSError:
        path = None
    return rep, path
