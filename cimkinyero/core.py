"""Közös logika: cím-normalizálás, szűrés, deduplikálás, kimenet (CSV / XLSX).

Adattakarékosság: ide kizárólag cím, megjelenített név, dátum, szerep és
mappanév érkezik. Levéltörzs, tárgy, csatolmány soha.
"""

from __future__ import annotations

import csv
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
from typing import Iterable, Optional

ROLE_FROM = "from"
ROLE_TO = "to"
ROLE_CC = "cc"
ROLE_BCC = "bcc"
ROLE_CONTACT = "contact"

ROLE_LABELS_HU = {
    ROLE_FROM: "feladó",
    ROLE_TO: "címzett",
    ROLE_CC: "másolat",
    ROLE_BCC: "titkos másolat",
    ROLE_CONTACT: "névjegy",
}
ROLE_ORDER = [ROLE_FROM, ROLE_TO, ROLE_CC, ROLE_BCC, ROLE_CONTACT]

COLUMNS = [
    "Email-cím",
    "Név",
    "Előfordulás",
    "Első dátum",
    "Utolsó dátum",
    "Szerep",
    "Feladóként",
    "Címzettként",
    "Másolatban",
    "Titkos másolatban",
    "Névjegyben",
    "Forrás-mappák",
]

# Szándékosan megengedő: a cél a nyilvánvaló szemét (Exchange-belső DN, üres,
# szóközös) kiszűrése, nem az RFC 5322 teljes validálása.
_EMAIL_RE = re.compile(r"^[^\s@<>()\[\],;:\"]+@[^\s@<>()\[\],;:\"]+\.[^\s@<>()\[\],;:\"]+$")

# Automatikus / rendszer-feladók (local part alapján).
_AUTOMATED_RE = re.compile(
    r"(no[-_.]?reply|do[-_.]?not[-_.]?reply|mailer[-_.]?daemon|postmaster|^bounces?([-+_.]|$))",
    re.IGNORECASE,
)

# Az Outlook a még el nem küldött elemeknél 4501-01-01 dátumot ad.
_OUTLOOK_NULL_YEAR = 4500


def normalize_address(raw: Optional[str]) -> Optional[str]:
    """Kisbetűs, megtisztított cím, vagy None, ha nem SMTP-cím (pl. /o=... DN)."""
    if not raw:
        return None
    a = str(raw).strip().strip("'\"").strip()
    if a.lower().startswith("mailto:"):
        a = a[7:]
    a = a.strip().strip("<>").strip()
    if not a or a.lower().startswith("/o="):
        return None
    a = a.lower()
    if not _EMAIL_RE.match(a):
        return None
    return a


def is_automated(address: str) -> bool:
    local = address.split("@", 1)[0]
    return bool(_AUTOMATED_RE.search(local))


def clean_datetime(value) -> Optional[datetime]:
    """Bármilyen datetime-szerű érték -> naiv datetime, vagy None."""
    if value is None:
        return None
    if isinstance(value, datetime):
        d = value
    elif isinstance(value, date):
        d = datetime.combine(value, time.min)
    elif isinstance(value, str):
        d = parse_iso_datetime(value)
        if d is None:
            return None
    else:
        return None
    if d.year >= _OUTLOOK_NULL_YEAR or d.year < 1980:
        return None
    if d.tzinfo is not None:
        # Az Outlook COM helyi időt ad vissza, de UTC-nek jelölve -> csak levesszük.
        d = d.replace(tzinfo=None)
    return d


def parse_iso_datetime(text: str) -> Optional[datetime]:
    t = (text or "").strip()
    if not t:
        return None
    if t.endswith("Z"):
        t = t[:-1] + "+00:00"
    try:
        d = datetime.fromisoformat(t)
    except ValueError:
        try:
            d = datetime.fromisoformat(t[:19])
        except ValueError:
            return None
    if d.tzinfo is not None:
        d = d.astimezone().replace(tzinfo=None)
    return d


@dataclass
class Entry:
    email: str
    names: Counter = field(default_factory=Counter)
    count: int = 0
    first: Optional[datetime] = None
    last: Optional[datetime] = None
    roles: Counter = field(default_factory=Counter)
    folders: set = field(default_factory=set)
    in_contacts: bool = False

    def best_name(self) -> str:
        for name, _ in self.names.most_common():
            if name:
                return name
        return ""


class AddressBook:
    """Deduplikált (kis-nagybetű független) címjegyzék gyűjtése."""

    def __init__(self, own_addresses: Iterable[str] = (), since: Optional[date] = None):
        self.own = {a for a in (normalize_address(x) for x in own_addresses) if a}
        self.since = datetime.combine(since, time.min) if since else None
        self.entries: dict[str, Entry] = {}
        self.stats: Counter = Counter()

    # --- bevitel -------------------------------------------------------
    def _accept(self, raw_address) -> Optional[str]:
        a = normalize_address(raw_address)
        if a is None:
            self.stats["kihagyva_ervenytelen"] += 1
            return None
        if a in self.own:
            self.stats["kihagyva_sajat"] += 1
            return None
        if is_automated(a):
            self.stats["kihagyva_automatikus"] += 1
            return None
        return a

    @staticmethod
    def _clean_name(name, address: str) -> str:
        n = (str(name).strip().strip("'\"").strip() if name else "")
        if n.lower() == address or normalize_address(n) == address:
            return ""
        return n

    def add_message(self, when, folder: str, addresses: Iterable[tuple]) -> bool:
        """addresses: (szerep, cím, név) hármasok egy levélből. True, ha bekerült."""
        d = clean_datetime(when)
        if self.since and d is not None and d < self.since:
            self.stats["kihagyva_datum_miatt"] += 1
            return False
        self.stats["level"] += 1
        seen = set()
        for role, raw, name in addresses:
            a = self._accept(raw)
            if a is None or (role, a) in seen:
                continue
            seen.add((role, a))
            e = self.entries.get(a)
            if e is None:
                e = self.entries[a] = Entry(a)
            e.count += 1
            e.roles[role] += 1
            e.names[self._clean_name(name, a)] += 1
            if folder:
                e.folders.add(folder)
            if d is not None:
                if e.first is None or d < e.first:
                    e.first = d
                if e.last is None or d > e.last:
                    e.last = d
        return True

    def add_contact(self, folder: str, raw_address, name) -> None:
        a = self._accept(raw_address)
        self.stats["nevjegy_cim"] += 1
        if a is None:
            return
        e = self.entries.get(a)
        if e is None:
            e = self.entries[a] = Entry(a)
        e.in_contacts = True
        e.roles[ROLE_CONTACT] += 1
        n = self._clean_name(name, a)
        if n:
            # A névjegyben rögzített név erősebb jelzés, mint egy fejléc.
            e.names[n] += 1000
        if folder:
            e.folders.add(folder)

    # --- kimenet -------------------------------------------------------
    def rows(self) -> list[list]:
        out = []
        for e in sorted(self.entries.values(), key=lambda x: (-x.count, x.email)):
            out.append([
                e.email,
                e.best_name(),
                e.count,
                _fmt(e.first),
                _fmt(e.last),
                "; ".join(ROLE_LABELS_HU[r] for r in ROLE_ORDER if e.roles.get(r)),
                e.roles.get(ROLE_FROM, 0),
                e.roles.get(ROLE_TO, 0),
                e.roles.get(ROLE_CC, 0),
                e.roles.get(ROLE_BCC, 0),
                "igen" if e.in_contacts else "nem",
                "; ".join(sorted(e.folders)),
            ])
        return out


def _fmt(d: Optional[datetime]) -> str:
    return d.strftime("%Y-%m-%d %H:%M") if d else ""


_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _safe_cell(v):
    """Excel-képlet-injekció elleni védelem (pl. '=HYPERLINK(...)' nevű feladó)."""
    if isinstance(v, str) and v.startswith(_FORMULA_PREFIXES):
        return "'" + v
    return v


def write_csv(path: Path, rows: list[list], delimiter: str = ";") -> Path:
    """UTF-8 BOM-mal; a magyar Excel alapból pontosvesszőt vár elválasztónak."""
    path = Path(path)
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh, delimiter=delimiter, quoting=csv.QUOTE_MINIMAL)
        w.writerow(COLUMNS)
        for r in rows:
            w.writerow([_safe_cell(v) for v in r])
    return path


def write_xlsx(path: Path, rows: list[list]) -> Optional[Path]:
    try:
        from openpyxl import Workbook
        from openpyxl.utils import get_column_letter
    except ImportError:
        return None
    wb = Workbook()
    ws = wb.active
    ws.title = "Email-címek"
    ws.append(COLUMNS)
    for r in rows:
        ws.append(r)
    # Szövegként tároljuk a képletnek látszó cellákat (ne fusson le semmi).
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith(_FORMULA_PREFIXES):
                cell.data_type = "s"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths = [34, 28, 12, 17, 17, 26, 11, 12, 11, 15, 11, 40]
    for i, wdt in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = wdt
    path = Path(path)
    wb.save(path)
    return path
