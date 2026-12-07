"""Vezetett folyamat dupla kattintásra (paraméter nélkül).

Alapút (v0.2.0, Mac és Windows): IMAP
1. email-cím bekérése;
2. automatikus, adatmentes szerverkeresés + TLS-ellenőrzés (hiba esetén magyar üzenet,
   kézi szerver-megadás, diagnosztika_<dátum>.txt az Asztalra);
3. jelszó rejtett bevitellel (getpass), legfeljebb 3 próba; a jelszó sehova nem íródik ki;
4. teljes kinyerés: minden mappa, csak fejléc (BODY.PEEK), csak olvasásra nyitva;
5. CSV + XLSX az Asztalra; "Kérsz még egy fiókot? (i/n)".

Windowson menüből a klasszikus Outlook (COM) út is választható.
"""

from __future__ import annotations

import getpass
import os
import sys
from pathlib import Path
from typing import Callable, Optional

from . import __version__
from .core import AddressBook, write_csv, write_xlsx

SEND_BACK = "annak, akitől a programot kaptad"

EXIT_OK = 0
EXIT_OUTLOOK_UNAVAILABLE = 3
EXIT_NOTHING_FOUND = 4


def _default_ask(prompt: str) -> Optional[str]:
    try:
        return input(prompt)
    except EOFError:
        return None


def _default_ask_secret(prompt: str) -> Optional[str]:
    try:
        return getpass.getpass(prompt)
    except EOFError:
        return None


class Guided:
    def __init__(self, out_dir: Path, *, platform: Optional[str] = None,
                 ask: Callable[[str], Optional[str]] = _default_ask, out: Callable[[str], None] = print,
                 reveal: Optional[Callable[[Path], None]] = None, delimiter: str = ";", xlsx: bool = True,
                 ask_secret: Callable[[str], Optional[str]] = _default_ask_secret,
                 probe: Optional[Callable] = None, conn_factory: Optional[Callable] = None):
        self.ask_secret = ask_secret
        self.probe = probe            # tesztekhez: host -> ProbeResult
        self.conn_factory = conn_factory  # tesztekhez: (host, port) -> IMAP4
        self.out_dir = Path(out_dir)
        self.platform = platform or sys.platform
        self.ask = ask
        self.out = out
        self.reveal = reveal
        self.delimiter = delimiter
        self.xlsx = xlsx

    # --- bevitel ---------------------------------------------------------
    def ask_number(self, prompt: str, n: int) -> Optional[int]:
        while True:
            ans = self.ask(prompt)
            if ans is None:
                return None
            ans = ans.strip()
            if ans.isdigit() and 1 <= int(ans) <= n:
                return int(ans)
            self.out(f"  Érvénytelen válasz. Kérlek, 1 és {n} közötti számot írj.")

    def ask_yes_no(self, prompt: str) -> bool:
        while True:
            ans = self.ask(prompt)
            if ans is None:
                return False
            a = ans.strip().lower()
            if a in ("i", "igen", "y", "yes"):
                return True
            if a in ("n", "nem", "no"):
                return False
            self.out("  Kérlek, i (igen) vagy n (nem) betűt írj.")

    # --- közös lépések ----------------------------------------------------
    def report_failure(self, rep, intro: str) -> Optional[Path]:
        from .diagnose import save_report
        path = save_report(rep, self.out_dir)
        self.out("")
        self.out(intro)
        for p in rep.problems:
            self.out(f"  - {p}")
        if path:
            self.out(f"\nA részleteket ide mentettem: {path}")
            self.out(f"Kérlek, küldd vissza ezt a fájlt {SEND_BACK} (emailben csatolva).")
        else:
            self.out("\nA részleteket nem sikerült fájlba menteni — kérlek, fotózd le ezt az ablakot.")
        return path

    def extract_one(self, source: str, handle, acc, own: list) -> Optional[Path]:
        from . import olm, outlook_com
        from .cli import _Progress, _slug
        from .diagnose import write_error_log
        from datetime import datetime

        ident = getattr(acc, "smtp", "") or getattr(acc, "name", "") or getattr(acc, "display_name", "")
        self.out(f"\nKinyerés: {ident} — minden mappa és a Névjegyek. Nagy postafióknál ez sokáig tarthat.")
        book = AddressBook(own_addresses=own)
        prog = _Progress()
        try:
            if source == "outlook":
                info = outlook_com.extract(handle, acc, book, all_folders=True, progress=prog)
            else:
                info = olm.extract(handle, acc, book, all_folders=True, progress=prog)
            prog.finish()
            rows = book.rows()
            self.out_dir.mkdir(parents=True, exist_ok=True)
            base = f"email-cimek_{_slug(ident)}_{datetime.now().strftime('%Y%m%d-%H%M')}"
            csv_path = write_csv(self.out_dir / (base + ".csv"), rows, delimiter=self.delimiter)
            xlsx_path = write_xlsx(self.out_dir / (base + ".xlsx"), rows) if self.xlsx else None
        except Exception as exc:
            prog.finish()
            log = write_error_log(exc, self.out_dir, allowed=own, context="kinyerés")
            self.out("\nHiba történt a kinyerés közben, ezért ez a fiók nem készült el.")
            if log:
                self.out(f"A hibanaplót ide mentettem: {log}")
                self.out(f"Kérlek, küldd vissza ezt a fájlt {SEND_BACK} (emailben csatolva).")
            return None
        self.out(f"\nKész! Talált email-címek száma: {len(rows)}")
        self.out(f"A táblázat helye: {xlsx_path or csv_path}")
        if xlsx_path:
            self.out(f"           (ugyanez CSV-ben: {csv_path})")
        if info.get("errors"):
            self.out(f"  (Olvashatatlan, kihagyott elemek: {info['errors']})")
        if self.reveal:
            self.reveal(xlsx_path or csv_path)
        return csv_path


    # --- IMAP (alapút) ------------------------------------------------------
    def ask_email(self) -> Optional[str]:
        from .imap import domain_of
        while True:
            ans = self.ask("\nÍrd be az email-címet, amelyikből a címeket ki szeretnéd gyűjteni "
                           "(pl. valaki@example.hu), majd nyomj Entert: ")
            if ans is None or not ans.strip():
                return None
            email = ans.strip().strip("<>").lower()
            if domain_of(email):
                return email
            self.out("  Ez nem tűnik email-címnek. Írd be így: valaki@example.hu")

    def imap_diagnose(self, email: str):
        """(sikeres ProbeResult vagy None, Report)."""
        from .diagnose import Report, _header
        from . import imap
        domain = imap.domain_of(email)
        rep = Report(out=None)
        _header(rep)
        rep.add("")
        rep.add("Út: IMAP (közvetlen kapcsolat a levelezőszerverrel, csak fejléc).")
        rep.add(f"Domain: {domain}")
        rep.add("Ellenőrzés bejelentkezés nélkül: névfeloldás, 993-as port, TLS, tanúsítvány, IMAP-üdvözlés.")
        probe = self.probe or imap.probe_host
        self.out("\nA levelezőszerver keresése és ellenőrzése (adatok és jelszó nélkül)…")
        found, results = imap.discover(domain, probe=probe)
        for res in results:
            for line in imap.describe_probe(res):
                rep.add(line)
        while found is None:
            rep.problem("Nem találtam elérhető, érvényes tanúsítványú IMAP-szervert "
                        f"(próbált címek: {', '.join(r.host for r in results)}).")
            self.out("\nNem találtam meg automatikusan a levelezőszervert.")
            self.out("Ha tudod a bejövő (IMAP) szerver nevét (pl. a tárhely-szolgáltató levelében vagy a "
                     "levelezőprogram fiókbeállításaiban szerepel), írd be most.")
            ans = self.ask("Bejövő szerver neve (pl. mail.example.hu), vagy Enter a kilépéshez: ")
            if ans is None or not ans.strip():
                return None, rep
            host = ans.strip().lower()
            port = imap.IMAPS_PORT
            if ":" in host:
                host, _, p = host.rpartition(":")
                port = int(p) if p.isdigit() else imap.IMAPS_PORT
            self.out(f"Ellenőrzés: {host}…")
            res = probe(host) if port == imap.IMAPS_PORT else imap.probe_host(host, port)
            results.append(res)
            rep.add("Kézzel megadott szerver:")
            for line in imap.describe_probe(res):
                rep.add(line)
            if res.ok:
                found = res
        return found, rep

    def imap_login(self, host: str, port: int, email: str):
        """(kapcsolat, jelszó) vagy (None, None). Legfeljebb 3 jelszó-próba."""
        from . import imap
        factory = self.conn_factory or (lambda h, p: imap.connect(h, p))
        self.out("\nMost írd be az email-fiók jelszavát. Gépelés közben semmi nem jelenik meg "
                 "(ez így biztonságos), a végén nyomj Entert.")
        self.out("A jelszót a program nem menti el és sehova nem írja ki.")
        for attempt in range(1, imap.MAX_LOGIN_ATTEMPTS + 1):
            pw = self.ask_secret(f"Jelszó ({attempt}/{imap.MAX_LOGIN_ATTEMPTS}): ")
            if pw is None or pw == "":
                return None, None
            try:
                conn = factory(host, port)
            except Exception:
                return "connect-error", None
            try:
                imap.login(conn, email, pw)
                self.out("Bejelentkezés: rendben.")
                return conn, pw
            except imap.LoginFailed:
                imap.safe_logout(conn)
                left = imap.MAX_LOGIN_ATTEMPTS - attempt
                if left:
                    self.out(f"  A szerver nem fogadta el a jelszót. Próbáld újra (még {left} próba).")
                else:
                    self.out("  A szerver harmadszorra sem fogadta el a jelszót.")
            except Exception:
                imap.safe_logout(conn)
                return "connect-error", None
        return None, "bad-password"

    def imap_extract(self, host: str, port: int, email: str, conn, password: str) -> Optional[Path]:
        from . import imap
        from .cli import _Progress, _slug
        from .diagnose import write_error_log
        from datetime import datetime

        factory = self.conn_factory or (lambda h, p: imap.connect(h, p))

        self.out(f"\nKinyerés: {email} — minden mappa, csak a levelek fejléce. "
                 "Nagy postafióknál ez sokáig tarthat.")
        book = AddressBook(own_addresses=[email])
        prog = _Progress()
        try:
            info = imap.extract(lambda: factory(host, port), email, password, book, progress=prog,
                                logged_in=conn)
            prog.finish()
            rows = book.rows()
            self.out_dir.mkdir(parents=True, exist_ok=True)
            base = f"email-cimek_{_slug(email)}_{datetime.now().strftime('%Y%m%d-%H%M')}"
            csv_path = write_csv(self.out_dir / (base + ".csv"), rows, delimiter=self.delimiter)
            xlsx_path = write_xlsx(self.out_dir / (base + ".xlsx"), rows) if self.xlsx else None
        except Exception as exc:
            prog.finish()
            log = write_error_log(exc, self.out_dir, allowed=[], context="IMAP-kinyerés")
            self.out("\nHiba történt a kinyerés közben, ezért ez a fiók nem készült el.")
            if log:
                self.out(f"A hibanaplót ide mentettem: {log}")
                self.out(f"Kérlek, küldd vissza ezt a fájlt {SEND_BACK} (emailben csatolva).")
            return None
        self.out(f"\nKész! Átnézett mappák: {info['folders']}, levelek: {info['messages']}.")
        self.out(f"Talált email-címek száma: {len(rows)}")
        if xlsx_path:
            self.out(f"A táblázat helye: {xlsx_path}")
        self.out(f"CSV-ben: {csv_path}")
        if info.get("failed_folders"):
            self.out(f"  (Nem olvasható, kihagyott mappák: {info['failed_folders']})")
        if self.reveal:
            self.reveal(xlsx_path or csv_path)
        return csv_path

    def imap_one(self) -> tuple[int, bool]:
        """Egy fiók teljes köre. (kilépési kód, folytatható-e)."""
        from .diagnose import save_report
        email = self.ask_email()
        if email is None:
            return EXIT_OK, False
        found, rep = self.imap_diagnose(email)
        if found is None:
            self.report_failure(rep, "Az ellenőrzés problémát talált, a kinyerés nem indítható:")
            return EXIT_OUTLOOK_UNAVAILABLE, False
        self.out(f"Ellenőrzés: rendben — {found.host} ({found.server_kind or 'IMAP'}, "
                 f"titkosított kapcsolat, érvényes tanúsítvány).")
        conn, pw = self.imap_login(found.host, found.port, email)
        if conn is None:
            if pw == "bad-password":
                rep.problem("A bejelentkezés háromszor sikertelen volt (hibás jelszó vagy felhasználónév).")
                self.out("\nEllenőrizd a jelszót (például a webmailben), és próbáld újra.")
                path = save_report(rep, self.out_dir)
                if path:
                    self.out(f"Ha biztosan jó a jelszó, küldd vissza ezt a fájlt {SEND_BACK}: {path}")
                return EXIT_NOTHING_FOUND, True
            return EXIT_OK, False
        if conn == "connect-error":
            rep.problem("A bejelentkezéskor megszakadt a kapcsolat a szerverrel.")
            self.report_failure(rep, "Nem sikerült bejelentkezni:")
            return EXIT_OUTLOOK_UNAVAILABLE, True
        try:
            res = self.imap_extract(found.host, found.port, email, conn, pw)
        finally:
            pw = None  # noqa: F841 — a jelszó ne maradjon tovább a memóriában
        return (EXIT_OK if res else EXIT_NOTHING_FOUND), True

    def run_imap(self) -> int:
        while True:
            code, more = self.imap_one()
            if not more:
                return code
            if not self.ask_yes_no("\nKérsz még egy fiókot? (i/n): "):
                return code

    # --- Windows ----------------------------------------------------------
    def run_windows(self) -> int:
        from .diagnose import Report, _diagnose_windows, _header, save_report
        self.out("Ellenőrzés folyamatban (adatok nélkül)…")
        rep = Report(out=None)
        _header(rep)
        res = _diagnose_windows(rep)
        readable = [r for r in (res[2] if res else []) if r["readable"]]
        if res is None or not readable:
            if res is not None:
                rep.problem("Nem találtam olvasható fiókot az Outlookban.")
            self.report_failure(rep, "Az ellenőrzés problémát talált, a kinyerés nem indítható:")
            return EXIT_OUTLOOK_UNAVAILABLE if res is None else EXIT_NOTHING_FOUND
        _, ns, results = res
        self.out(f"Ellenőrzés: rendben — Outlook {rep.outlook_version or ''}, {len(readable)} olvasható fiók.")
        if rep.problems:
            path = save_report(rep, self.out_dir)
            self.out(f"  (Néhány fióknál figyelmeztetés volt; a részletek: {path})")
        own = [r["account"].smtp for r in results]
        while True:
            self.out("\nFiókok:")
            for i, r in enumerate(readable, 1):
                a = r["account"]
                self.out(f"  {i}. {a.smtp or a.display_name or '(név nélküli tároló)'}  ({r['type']})")
            n = self.ask_number("\nÍrd be a fiók sorszámát, majd nyomj Entert: ", len(readable))
            if n is None:
                return EXIT_OK
            self.extract_one("outlook", ns, readable[n - 1]["account"], own)
            if not self.ask_yes_no("\nKérsz még egy fiókot? (i/n): "):
                return EXIT_OK

    # --- Mac / .olm -------------------------------------------------------
    def ask_olm_path(self) -> Optional[Path]:
        from .cli import _clean_path_input, _find_olm_candidates
        cands = _find_olm_candidates()
        if cands:
            self.out("\nEzeket az Outlook-exportfájlokat találtam:")
            for i, c in enumerate(cands, 1):
                self.out(f"  {i}. {c.name}  ({c.parent})")
            prompt = "\nÍrd be a sorszámot, vagy húzd az ablakra az .olm fájlt, majd Enter: "
        else:
            prompt = "\nHúzd az ablakra az exportált .olm fájlt (vagy írd be az útvonalát), majd Enter: "
        while True:
            ans = self.ask(prompt)
            if ans is None or not ans.strip():
                return None
            ans = ans.strip()
            if cands and ans.isdigit() and 1 <= int(ans) <= len(cands):
                return cands[int(ans) - 1]
            p = Path(os.path.expanduser(_clean_path_input(ans)))
            if p.is_file():
                return p
            self.out("  Ezt a fájlt nem találom. Próbáld újra (vagy nyomj Entert a kilépéshez).")

    def run_olm(self) -> int:
        from . import olm
        from .diagnose import Report, _header, diagnose_olm
        code = EXIT_OK
        while True:
            path = self.ask_olm_path()
            if path is None:
                return code
            self.out("Ellenőrzés folyamatban (adatok nélkül)…")
            rep = Report(out=None)
            _header(rep)
            if not diagnose_olm(rep, path, quick=True):
                self.report_failure(rep, "Ez a fájl nem használható:")
                code = EXIT_NOTHING_FOUND
                if not self.ask_yes_no("\nPróbálsz másik fájlt? (i/n): "):
                    return code
                continue
            accounts = olm.list_accounts(path)
            self.out(f"Ellenőrzés: rendben — {len(accounts)} fiók az exportban.")
            acc = accounts[0]
            if len(accounts) > 1:
                self.out("\nFiókok az exportban:")
                for i, a in enumerate(accounts, 1):
                    self.out(f"  {i}. {a.label()}")
                n = self.ask_number("\nÍrd be a fiók sorszámát, majd nyomj Entert: ", len(accounts))
                if n is None:
                    return code
                acc = accounts[n - 1]
            self.extract_one("olm", path, acc, [a.smtp for a in accounts])
            code = EXIT_OK
            if not self.ask_yes_no("\nKérsz még egy fájlt vagy fiókot? (i/n): "):
                return code

    def run(self) -> int:
        self.out(f"Outlook-címkinyerő {__version__}")
        self.out("A levelek fejlécéből gyűjti ki az email-címeket. A levelek szövegét, tárgyát és "
                 "csatolmányait nem olvassa, a postafiókban semmit nem módosít, és csak a saját "
                 "levelezőszervereddel kommunikál.\n")
        if self.platform == "win32":
            self.out("Honnan gyűjtsük a címeket?")
            self.out("  1. Email-cím és jelszó megadásával (közvetlenül a levelezőszerverről) — ajánlott")
            self.out("  2. A gépen futó klasszikus Outlookból")
            n = self.ask_number("\nÍrd be a sorszámot (1 vagy 2), majd nyomj Entert: ", 2)
            if n is None:
                return EXIT_OK
            if n == 2:
                return self.run_windows()
        return self.run_imap()
