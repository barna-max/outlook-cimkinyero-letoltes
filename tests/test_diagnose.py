"""A diagnosztika adatmentességének bizonyítása szintetikus postafiókokon.

Elv: a kimenetben előforduló MINDEN email-címnek a felhasználó saját fiókjának
kell lennie; egyetlen idegen cím, név, tárgy, levélszöveg-részlet vagy egyedi
mappanév sem szerepelhet.
"""

import contextlib
import io
import re
import tempfile
import unittest
from pathlib import Path

from cimkinyero import cli
from cimkinyero.diagnose import Report, diagnose_com, error_class, run_diagnose
from cimkinyero.selftest import ACCOUNT_A, ACCOUNT_B, TRAP_ADDRESSES, build_synthetic_olm
from tests.test_com_fake import FORBIDDEN_ACCESSES, Obj, build_fake_ns, exchange_entry

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")

OLM_FOREIGN_ADDRESSES = {
    "kovacs.anna@example.com", "bela@example.org", "csaba@example.net", "dora@example.com",
    "eszter@example.com", "noreply@example.com", "mailer-daemon@example.com", "torolt@example.com",
    "masik-fiok-partner@example.org",
} | TRAP_ADDRESSES
OLM_FOREIGN_TEXT = ["Kovács Anna", "Nagy Béla", "Szabó Csaba", "Tóth Dóra", "Varga Eszter", "Rendszer",
                    "Ajánlat", "Kérem írjon", "Ügyfelek"]

COM_FOREIGN_ADDRESSES = {
    "anna@example.com", "bela@example.org", "kollega@example.com", "dora@example.com", "titkos@example.com",
    "eszter@example.com", "feloldott.nevjegy@example.com", "noreply@example.com", "ugyfel.titkos@example.com",
}
COM_FOREIGN_TEXT = ["Kovács Anna", "Nagy Béla", "Kolléga", "Tóth Dóra", "Varga Eszter", "Robot", "Titkos Ügyfél",
                    "Ügyfelek", "kollega", "/o=ExchangeLabs"]


class DiagnoseLeakTests(unittest.TestCase):
    def assert_no_leak(self, text, own, foreign_addresses, foreign_text):
        found = {m.lower() for m in EMAIL_RE.findall(text)}
        self.assertTrue(found <= own, f"idegen cím a kimenetben: {found - own}")
        for a in foreign_addresses:
            self.assertNotIn(a, text.lower())
        for t in foreign_text:
            self.assertNotIn(t, text, f"idegen tartalom a kimenetben: {t!r}")

    def test_olm_report_has_no_foreign_data(self):
        with tempfile.TemporaryDirectory() as td:
            olm_path = build_synthetic_olm(Path(td) / "t.olm")
            screen = []
            rep, path = run_diagnose(olm_path, Path(td) / "ki", out=screen.append)
            self.assertIsNotNone(path)
            file_text = path.read_text(encoding="utf-8-sig")
            self.assertTrue(path.name.startswith("diagnosztika_") and path.suffix == ".txt")
            for text in (file_text, "\n".join(screen)):
                self.assert_no_leak(text, {ACCOUNT_A, ACCOUNT_B}, OLM_FOREIGN_ADDRESSES, OLM_FOREIGN_TEXT)
            # érdemi tartalom is van
            self.assertIn("Érvényes export: igen", file_text)
            self.assertIn("beolvasott levél: 7, ebből címmel: 7", file_text)
            self.assertIn("Parse-hibák: 0", file_text)
            self.assertIn(ACCOUNT_A, file_text)  # saját fiók-azonosító megengedett

    def test_olm_parse_errors_reported_without_content(self):
        import zipfile
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "bad.olm"
            with zipfile.ZipFile(p, "w") as zf:
                zf.writestr("Accounts/sajat@example.com/com.microsoft.__Messages/Inbox/message_1.xml",
                            "<emails><email><OPFMessageCopySubject>Titkos tárgy idegen@example.net")
            rep, path = run_diagnose(p, Path(td), out=None)
            text = rep.text()
            self.assertIn("XML-hiba (ParseError): 1", text)
            self.assertNotIn("Titkos tárgy", text)
            self.assertNotIn("idegen@example.net", text)

    def test_invalid_file(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "nem.olm"
            p.write_text("nem zip")
            rep, _ = run_diagnose(p, Path(td), out=None)
            self.assertIn("nem érvényes Outlook-export", rep.text())

    def test_com_report_has_no_foreign_data(self):
        FORBIDDEN_ACCESSES.clear()
        ns = build_fake_ns(with_shared_store=True)
        ns.CurrentUser = Obj(AddressEntry=exchange_entry("iroda@example.com"))
        rep = Report(out=None)
        diagnose_com(rep, Obj(Version="16.0.17928.20114"), ns)
        text = rep.text()
        self.assert_no_leak(text, {"iroda@example.com", "masik@example.org"},
                            COM_FOREIGN_ADDRESSES, COM_FOREIGN_TEXT)
        self.assertEqual(FORBIDDEN_ACCESSES, [])  # tárgy / törzs / csatolmány soha
        self.assertIn("Outlook verzió: 16.0.17928.20114", text)
        self.assertIn("Fiók 1: iroda@example.com — típus: Exchange", text)
        self.assertIn("Fiók 2: masik@example.org — típus: IMAP", text)
        self.assertIn("Fiók 3: #3 — típus: megosztott postafiók", text)
        self.assertIn("Beérkezett: 3 elem (almappákkal: 4)", text)
        self.assertIn("Minta-levél fejléce (Beérkezett): sikeresen olvasva", text)
        self.assertIn("Exchange-cím → SMTP feloldás: működik", text)
        self.assertIn("Saját Exchange-cím feloldása (CurrentUser): igen", text)

    def test_scrub_and_error_class(self):
        rep = Report(allowed_addresses=["sajat@example.com"], out=None)
        home = str(Path.home())
        rep.add(f"x idegen@example.org y sajat@example.com {home}/titok")
        line = rep.lines[-1]
        self.assertNotIn("idegen@example.org", line)
        self.assertIn("sajat@example.com", line)
        self.assertNotIn(home, line)

        class FakeComError(Exception):
            pass
        self.assertIn("0x80070005", error_class(FakeComError(-2147024891, "Access denied", None, None)))
        self.assertEqual(error_class(ValueError("idegen@example.org")), "ValueError")


class DiagnoseCliTests(unittest.TestCase):
    def run_cli(self, argv):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = cli.main(argv)
        return code, buf.getvalue()

    def test_cli_diagnose_olm(self):
        with tempfile.TemporaryDirectory() as td:
            olm_path = build_synthetic_olm(Path(td) / "t.olm")
            code, text = self.run_cli(["--diagnose", "--olm", str(olm_path), "--output", td, "--no-open"])
            self.assertEqual(code, 0, text)
            self.assertEqual(len(list(Path(td).glob("diagnosztika_*.txt"))), 1)

    def test_cli_diagnose_without_source(self):
        with tempfile.TemporaryDirectory() as td:
            code, text = self.run_cli(["--diagnose", "--output", td, "--no-open"])
            self.assertEqual(code, 0, text)
            self.assertIn("ÖSSZEGZÉS", text)

    def test_cli_trial(self):
        with tempfile.TemporaryDirectory() as td:
            olm_path = build_synthetic_olm(Path(td) / "t.olm")
            code, text = self.run_cli(["--olm", str(olm_path), "--account", ACCOUNT_A, "--trial",
                                       "--output", td, "--no-xlsx"])
            self.assertEqual(code, 0, text)
            files = list(Path(td).glob("*_proba.csv"))
            self.assertEqual(len(files), 1)
            # a fixture levelei régiek (2022-2024): az utolsó 7 napból nincs levél-találat;
            # a névjegyeknek nincs dátuma, azok a dátum-szűrőtől függetlenül bekerülnek
            body = files[0].read_text(encoding="utf-8-sig")
            for a in ("bela@example.org", "csaba@example.net", "dora@example.com"):
                self.assertNotIn(a, body)
            self.assertIn("eszter@example.com", body)
            code, _ = self.run_cli(["--olm", str(olm_path), "--account", ACCOUNT_A, "--account", ACCOUNT_B,
                                    "--trial", "--output", td])
            self.assertEqual(code, cli.EXIT_USAGE)


if __name__ == "__main__":
    unittest.main()
