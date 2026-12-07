"""Parancssori / interaktív felület.

Dupla kattintásra a vezetett IMAP-folyamat indul (email-cím, ellenőrzés, jelszó, kinyerés).
Paraméterekkel a régi COM/.olm utak szkriptből is futtathatók (ezek nem nyitnak hálózati
kapcsolatot). Az IMAP-út kizárólag a felhasználó levelezőszerveréhez kapcsolódik.
"""

from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Optional

from . import __version__
from .core import AddressBook, write_csv, write_xlsx

EXIT_OK = 0
EXIT_ERROR = 1
EXIT_USAGE = 2
EXIT_OUTLOOK_UNAVAILABLE = 3
EXIT_NOTHING_FOUND = 4

LEGAL_NOTE = ("Figyelem: a kinyert lista marketingkampányhoz csak érvényes jogalappal "
              "(pl. hozzájárulással) használható.")


def _frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="outlook-cimkinyero",
        description=("Email-címek kinyerése egy Outlook-fiók levelezéséből (csak fejléc: cím, név, "
                     "dátum, szerep, mappa) Excelben megnyitható CSV/XLSX fájlba. Paraméter nélkül "
                     "a vezetett IMAP-folyamat indul. A program csak a saját levelezőszerveredhez kapcsolódik."),
    )
    p.add_argument("--source", choices=["auto", "outlook", "olm"], default="auto",
                   help="adatforrás: klasszikus Outlook (Windows, COM) vagy .olm exportfájl (alapért.: auto)")
    p.add_argument("--olm", metavar="FÁJL", help="Mac Outlook exportfájl (.olm) útvonala")
    p.add_argument("--account", metavar="FIÓK", action="append",
                   help="fiók email-címe vagy neve (részlet is elég); többször is megadható")
    p.add_argument("--list-accounts", action="store_true", help="csak a fiókok listázása, majd kilépés")
    p.add_argument("--since", metavar="ÉÉÉÉ-HH-NN", help="csak az ennél nem régebbi levelek")
    p.add_argument("--output", metavar="MAPPA", help="kimeneti mappa (alapért.: Asztal)")
    p.add_argument("--inbox-sent", action="store_true",
                   help="csak a Beérkezett + Elküldött mappa (almappákkal); alapból minden mappa")
    p.add_argument("--exclude", metavar="CÍM", action="append", default=[],
                   help="további saját cím, ami ne kerüljön a listára (többször is megadható)")
    p.add_argument("--delimiter", default=";", help="CSV elválasztó (alapért.: ; — magyar Excelhez)")
    p.add_argument("--no-xlsx", action="store_true", help="ne készüljön XLSX, csak CSV")
    p.add_argument("--no-open", action="store_true", help="ne nyissa meg a végén a kimeneti mappát")
    p.add_argument("--no-pause", action="store_true", help="ne várjon Enterre a végén")
    p.add_argument("--diagnose", action="store_true",
                   help="adatmentes diagnosztika (nem ír ki idegen címet, nevet, tárgyat); txt-fájlt is ment")
    p.add_argument("--email", metavar="CÍM",
                   help="--diagnose mellett: az IMAP-szerver keresése és TLS-ellenőrzése ehhez a címhez "
                        "(bejelentkezés és jelszó nélkül)")
    p.add_argument("--server", metavar="SZERVER",
                   help="--diagnose --email mellett: kézzel megadott IMAP-szerver (pl. mail.example.hu)")
    p.add_argument("--guided", action="store_true",
                   help="vezetett folyamat (ez fut dupla kattintásra is): ellenőrzés, fiókválasztás, kinyerés")
    p.add_argument("--selftest", action="store_true", help="beépített önteszt szintetikus adaton")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


# --- segédek --------------------------------------------------------------

def _desktop() -> Path:
    if sys.platform == "win32":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            # CSIDL_DESKTOPDIRECTORY = 0x10 (OneDrive-átirányítást is követi)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0 and buf.value:
                return Path(buf.value)
        except Exception:
            pass
    d = Path.home() / "Desktop"
    return d if d.is_dir() else Path.home()


def _slug(text: str) -> str:
    s = re.sub(r"[^A-Za-z0-9@._-]+", "_", text).strip("_")
    return s[:60] or "fiok"


def _parse_since(text: Optional[str]) -> Optional[date]:
    if not text:
        return None
    t = text.strip().replace(".", "-").rstrip("-")
    return datetime.strptime(t, "%Y-%m-%d").date()


def _clean_path_input(text: str) -> str:
    # Terminálba húzott fájl: idézőjelek és "\ " escape-ek eltávolítása.
    t = text.strip().strip("'\"").strip()
    return t.replace("\\ ", " ") if sys.platform != "win32" else t


def _find_olm_candidates() -> list[Path]:
    found = []
    home = Path.home()
    for base in (home / "Desktop", home / "Downloads", home / "Documents", home / "Letöltések"):
        if not base.is_dir():
            continue
        try:
            found += list(base.glob("*.olm")) + list(base.glob("*/*.olm"))
        except OSError:
            continue
    uniq = sorted({p.resolve() for p in found}, key=lambda p: p.stat().st_mtime, reverse=True)
    return uniq[:20]


def _ask(prompt: str) -> str:
    try:
        return input(prompt)
    except EOFError:
        return ""


def _choose(items, label_fn, interactive: bool, wanted: Optional[list], match_fn, single: bool = False):
    if wanted:
        chosen = []
        for w in wanted:
            hits = [it for it in items if match_fn(it, w)]
            if not hits:
                raise LookupError(f"Nincs ilyen fiók: {w!r}")
            if len(hits) > 1:
                exact = [it for it in hits if match_fn(it, w, exact=True)]
                hits = exact or hits
            if len(hits) > 1:
                raise LookupError(f"Több fiók is illeszkedik erre: {w!r} — pontosíts.")
            chosen.append(hits[0])
        return chosen
    if len(items) == 1 and not interactive:
        return items
    if not interactive:
        raise LookupError("Több fiók van; add meg az --account paraméterrel, melyiket dolgozzam fel.")
    while True:
        prompt = ("\nÍrd be a fiók sorszámát (csak egyet), majd Enter: " if single else
                  "\nÍrd be a fiók sorszámát (többet vesszővel, pl. 1,3), majd Enter: ")
        ans = _ask(prompt).strip()
        try:
            idx = [int(x) for x in re.split(r"[,\s;]+", ans) if x]
            if single and len(idx) > 1:
                print("  Próbakinyerésnél csak egy fiókot válassz.")
                continue
            if idx and all(1 <= i <= len(items) for i in idx):
                return [items[i - 1] for i in dict.fromkeys(idx)]
        except ValueError:
            pass
        print(f"  Kérlek 1 és {len(items)} közötti számot írj.")


def _account_match(acc, w: str, exact: bool = False) -> bool:
    w = w.strip().lower()
    fields = [str(getattr(acc, "smtp", "") or "").lower(), str(getattr(acc, "name", "") or "").lower(),
              str(getattr(acc, "display_name", "") or "").lower()]
    fields = [f for f in fields if f]
    return any(f == w for f in fields) if exact else any(w in f for f in fields)


class _Progress:
    def __init__(self):
        self.last_label = None

    def __call__(self, label, done, total):
        if label != self.last_label and self.last_label is not None:
            sys.stdout.write("\n")
        self.last_label = label
        pct = f"{(done * 100 // total):3d}%" if total else "  —"
        sys.stdout.write(f"\r  {label[:50]:<50} {done:>7}/{total:<7} {pct}")
        sys.stdout.flush()

    def finish(self):
        if self.last_label is not None:
            sys.stdout.write("\n")
            self.last_label = None


def _reveal(path: Path) -> None:
    try:
        if sys.platform == "win32":
            subprocess.Popen(["explorer", "/select,", str(path)])
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", str(path)])
    except Exception:
        pass


# --- fő folyamat -----------------------------------------------------------

def _process(source, handle, accounts, chosen, args, since, out_dir: Path) -> list[Path]:
    from . import olm, outlook_com

    own = [getattr(a, "smtp", "") for a in accounts] + list(args.exclude)
    written = []
    for acc in chosen:
        print(f"\n=== Feldolgozás: {acc.label()} ===")
        book = AddressBook(own_addresses=own, since=since)
        prog = _Progress()
        if source == "outlook":
            info = outlook_com.extract(handle, acc, book, all_folders=not args.inbox_sent, progress=prog)
        else:
            info = olm.extract(handle, acc, book, all_folders=not args.inbox_sent, progress=prog)
            if info.get("mode") == "all-but-excluded":
                prog.finish()
                print("  Megjegyzés: a Beérkezett/Elküldött mappát nem ismertem fel név alapján, ezért "
                      "minden mappát feldolgoztam a Törölt/Levélszemét/Piszkozat kivételével.")
        prog.finish()
        rows = book.rows()
        stamp = datetime.now().strftime("%Y%m%d-%H%M")
        name = _slug(getattr(acc, "smtp", "") or getattr(acc, "name", "") or getattr(acc, "display_name", ""))
        base = f"email-cimek_{name}_{stamp}"
        csv_path = write_csv(out_dir / (base + ".csv"), rows, delimiter=args.delimiter)
        written.append(csv_path)
        xlsx_path = None if args.no_xlsx else write_xlsx(out_dir / (base + ".xlsx"), rows)
        if xlsx_path:
            written.append(xlsx_path)
        st = book.stats
        print(f"  Feldolgozott levél: {st['level']}"
              + (f"  (dátum-szűrő miatt kihagyva: {st['kihagyva_datum_miatt']})" if since else ""))
        print(f"  Egyedi email-cím a listán: {len(rows)}")
        print(f"  Kiszűrve — saját cím: {st['kihagyva_sajat']}, automatikus (noreply stb.): "
              f"{st['kihagyva_automatikus']}, érvénytelen: {st['kihagyva_ervenytelen']}"
              + (f", fel nem oldott Exchange-cím: {st['fel_nem_oldott_exchange_cim']}"
                 if st.get("fel_nem_oldott_exchange_cim") else ""))
        if info.get("errors"):
            print(f"  Olvashatatlan elemek (kihagyva): {info['errors']}")
        print(f"  Kimenet: {csv_path}" + (f"\n          {xlsx_path}" if xlsx_path else ""))
    return written


GUIDED_IGNORED_ARGS = {"--no-pause", "--no-open"}


def _run_imap_diagnose(args) -> int:
    from . import imap
    from .diagnose import Report, _header, save_report
    domain = imap.domain_of(args.email)
    if not domain:
        print("Hibás email-cím a --email paraméterben (pl. valaki@example.hu).")
        return EXIT_USAGE
    rep = Report(out=print)
    _header(rep)
    rep.add("")
    rep.add("Út: IMAP — ellenőrzés bejelentkezés és jelszó nélkül.")
    rep.add(f"Domain: {domain}")
    if args.server:
        host, _, port = args.server.strip().partition(":")
        results = [imap.probe_host(host, int(port) if port.isdigit() else imap.IMAPS_PORT)]
        found = results[0] if results[0].ok else None
    else:
        found, results = imap.discover(domain)
    for res in results:
        for line in imap.describe_probe(res):
            rep.add(line)
    rep.add("")
    if found:
        rep.add(f"ÖSSZEGZÉS: elérhető IMAP-szerver: {found.host}:{found.port} — "
                "küldd vissza ezt a fájlt annak, akitől a programot kaptad.")
    else:
        rep.problem("Nem találtam elérhető, érvényes tanúsítványú IMAP-szervert.")
        rep.add("ÖSSZEGZÉS: probléma — kérlek, küldd vissza ezt a fájlt annak, akitől a programot kaptad.")
    out_dir = Path(args.output).expanduser() if args.output else _desktop()
    path = save_report(rep, out_dir)
    if path:
        print(f"\nA jelentés ide mentve: {path}")
    return EXIT_OK


def _run_diagnose(args, tty: bool) -> int:
    if args.email:
        return _run_imap_diagnose(args)
    from .diagnose import run_diagnose
    olm_path = args.olm
    cands = None
    if not olm_path and sys.platform != "win32":
        cands = _find_olm_candidates()
        if tty and cands:
            print("Ezeket az Outlook-exportfájlokat találtam:")
            for i, c in enumerate(cands, 1):
                print(f"  {i}. {c}")
            ans = _ask("\nMelyiket vizsgáljam? Sorszám, vagy húzd ide a fájlt (Enter = egyiket sem): ").strip()
            if ans.isdigit() and 1 <= int(ans) <= len(cands):
                olm_path = str(cands[int(ans) - 1])
            elif ans:
                olm_path = _clean_path_input(ans)
        elif tty:
            ans = _ask("Ha van .olm exportfájlod, húzd ide és nyomj Entert (Enter = kihagyás): ").strip()
            olm_path = _clean_path_input(ans) if ans else None
    out_dir = Path(args.output).expanduser() if args.output else _desktop()
    print("Diagnosztika indul…\n")
    rep, path = run_diagnose(Path(os.path.expanduser(olm_path)) if olm_path else None, out_dir,
                             olm_candidates=cands)
    if path:
        print(f"\nA jelentés ide mentve: {path}")
        print("Kérlek, ezt a fájlt küldd vissza annak, akitől a programot kaptad (emailben csatolva).")
        if tty and not args.no_open:
            _reveal(path)
    else:
        print("\nA jelentést nem sikerült fájlba menteni — kérlek, fotózd le vagy másold ki a fenti szöveget.")
    return EXIT_OK


def run(argv=None) -> int:
    raw = sys.argv[1:] if argv is None else list(argv)
    args = build_parser().parse_args(raw)
    if args.selftest:
        from .selftest import run_selftest
        return run_selftest()

    tty = sys.stdin is not None and sys.stdin.isatty()
    if args.guided or (tty and all(a in GUIDED_IGNORED_ARGS for a in raw)):
        from .guided import Guided
        out_dir = Path(args.output).expanduser() if args.output else _desktop()
        reveal = _reveal if (tty and not args.no_open) else None
        return Guided(out_dir, reveal=reveal, delimiter=args.delimiter, xlsx=not args.no_xlsx).run()

    if args.diagnose:
        return _run_diagnose(args, tty)

    interactive = tty and not args.account and not args.list_accounts
    try:
        since = _parse_since(args.since)
    except ValueError:
        print("Hibás dátum a --since paraméterben; formátum: ÉÉÉÉ-HH-NN (pl. 2023-01-01).")
        return EXIT_USAGE

    print(f"Outlook-címkinyerő {__version__}")
    print("Csak a levelek fejlécéből dolgozik (cím, név, dátum); a levelek szövegét, tárgyát, "
          "csatolmányait nem olvassa. Semmit nem küld az internetre.\n")

    from . import olm, outlook_com

    source = args.source
    handle = None
    accounts = []
    if args.olm:
        source = "olm"
    if source in ("auto", "outlook") and not args.olm and (source == "outlook" or sys.platform == "win32"):
        try:
            print("Csatlakozás az Outlookhoz…")
            handle = outlook_com.connect()
            accounts = outlook_com.list_accounts(handle)
            source = "outlook"
        except outlook_com.OutlookUnavailable as exc:
            print(f"\n{exc}\n")
            if args.source == "outlook" or not interactive:
                return EXIT_OUTLOOK_UNAVAILABLE
            source = "olm"
    if source in ("auto", "olm"):
        source = "olm"
        olm_path = args.olm
        if not olm_path:
            if not interactive:
                print("Add meg az .olm exportfájlt a --olm paraméterrel.")
                return EXIT_USAGE
            cands = _find_olm_candidates()
            if cands:
                print("Ezeket az Outlook-exportfájlokat találtam:")
                for i, c in enumerate(cands, 1):
                    print(f"  {i}. {c}")
                ans = _ask("\nÍrd be a sorszámot, vagy húzd ide a fájlt és nyomj Entert: ").strip()
                olm_path = str(cands[int(ans) - 1]) if ans.isdigit() and 1 <= int(ans) <= len(cands) \
                    else _clean_path_input(ans)
            else:
                print("Nem találtam .olm exportfájlt az Asztalon / Letöltések / Dokumentumok mappában.")
                olm_path = _clean_path_input(_ask("Húzd ide az .olm fájlt (vagy írd be az útvonalát), majd Enter: "))
        p = Path(os.path.expanduser(olm_path or ""))
        if not olm_path or not p.is_file():
            print(f"Nem található a fájl: {olm_path!r}")
            return EXIT_NOTHING_FOUND
        try:
            accounts = olm.list_accounts(p)
        except Exception:
            print("Ez a fájl nem olvasható Outlook-exportként (.olm).")
            return EXIT_NOTHING_FOUND
        handle = p

    if not accounts:
        print("Nem találtam egyetlen fiókot sem.")
        return EXIT_NOTHING_FOUND

    print("\nFiókok:")
    for i, a in enumerate(accounts, 1):
        print(f"  {i}. {a.label()}")
    if args.list_accounts:
        return EXIT_OK

    try:
        chosen = _choose(accounts, lambda a: a.label(), interactive, args.account, _account_match)
    except LookupError as exc:
        print(str(exc))
        return EXIT_USAGE

    if interactive and since is None:
        while True:
            ans = _ask("\nCsak egy adott dátum utáni levelek kellenek? Írd be (pl. 2023-01-01), "
                       "vagy nyomj Entert az összeshez: ").strip()
            if not ans:
                break
            try:
                since = _parse_since(ans)
                break
            except ValueError:
                print("  Formátum: ÉÉÉÉ-HH-NN, pl. 2023-01-01")

    out_dir = Path(args.output).expanduser() if args.output else _desktop()
    out_dir.mkdir(parents=True, exist_ok=True)
    written = _process(source, handle, accounts, chosen, args, since, out_dir)

    print("\nKész. " + LEGAL_NOTE)
    if written and interactive and not args.no_open:
        _reveal(written[-1])
    return EXIT_OK


def _setup_console() -> None:
    """Ékezetes kimenet ne okozzon hibát (pl. Windowson átirányított kimenetnél cp1252)."""
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is not None and not stream.isatty():
                stream.reconfigure(encoding="utf-8", errors="replace")
            elif stream is not None:
                stream.reconfigure(errors="replace")
        except Exception:
            pass


def main(argv=None) -> int:
    _setup_console()
    args_list = sys.argv[1:] if argv is None else argv
    pause = _frozen() and "--no-pause" not in args_list and sys.stdin is not None and sys.stdin.isatty() \
        and not any(a in args_list for a in ("--help", "-h", "--version", "--selftest"))
    try:
        code = run(argv)
    except KeyboardInterrupt:
        print("\nMegszakítva.")
        code = EXIT_ERROR
    except Exception as exc:  # barátságos hibaüzenet, az ablak ne tűnjön el
        print(f"\nVáratlan hiba: {type(exc).__name__}: {exc}")
        code = EXIT_ERROR
    if pause:
        _ask("\nNyomj Entert a kilépéshez…")
    return code
