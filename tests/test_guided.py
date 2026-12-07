"""A dupla kattintásos (vezetett) folyamat tesztjei szimulált Outlookkal és szintetikus .olm-mel."""

import re
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from cimkinyero import guided as g
from cimkinyero import outlook_com as oc
from cimkinyero.selftest import ACCOUNT_A, ACCOUNT_B, build_synthetic_olm
from tests.test_com_fake import FORBIDDEN_ACCESSES, Obj, build_fake_ns

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
NO_ENV = {"olk_running": False, "outlook_exe_running": True, "use_new_outlook": False, "classic_installed": True}


class Script:
    """Előre megadott válaszok; ha elfogynak, EOF (None)."""

    def __init__(self, answers):
        self.answers = list(answers)
        self.prompts = []

    def __call__(self, prompt):
        self.prompts.append(prompt)
        return self.answers.pop(0) if self.answers else None


class GuidedWindowsTests(unittest.TestCase):
    def run_flow(self, answers, connect=None, extract=None):
        td = tempfile.mkdtemp()
        lines = []
        script = Script(["2"] + list(answers))  # menü: 2 = klasszikus Outlook
        ns = build_fake_ns(with_shared_store=True)
        patches = [mock.patch("cimkinyero.diagnose.windows_outlook_environment", return_value=NO_ENV),
                   mock.patch.object(oc, "connect_app",
                                     connect or (lambda: (Obj(Version="16.0.18025.20000"), ns)))]
        if extract:
            patches.append(mock.patch.object(oc, "extract", extract))
        for p in patches:
            p.start()
        try:
            code = g.Guided(Path(td), platform="win32", ask=script, out=lines.append).run()  # 1. válasz: menü
        finally:
            for p in patches:
                p.stop()
        return code, "\n".join(lines), Path(td), script

    def test_happy_path_invalid_input_and_another_account(self):
        FORBIDDEN_ACCESSES.clear()
        code, text, out, script = self.run_flow(["x", "9", "", "1", "talán", "i", "2", "n"])
        self.assertEqual(code, 0, text)
        self.assertIn("Ellenőrzés: rendben — Outlook 16.0.18025.20000", text)
        self.assertEqual(text.count("Érvénytelen válasz"), 3)
        self.assertIn("Kérlek, i (igen) vagy n (nem)", text)
        self.assertIn("1. iroda@example.com  (Exchange)", text)
        csvs = sorted(out.glob("email-cimek_*.csv"))
        self.assertEqual(len(csvs), 2, text)
        self.assertEqual(len(list(out.glob("email-cimek_*.xlsx"))), 2)
        first = next(c for c in csvs if "iroda@example.com" in c.name).read_text(encoding="utf-8-sig")
        self.assertIn("archiv@example.com", first)       # minden mappa
        self.assertNotIn("spam@example.com", first)      # Levélszemét kimarad
        self.assertIn("Talált email-címek száma: 8", text)
        self.assertEqual(sum("Kérsz még egy fiókot" in p for p in script.prompts), 3)
        self.assertEqual(FORBIDDEN_ACCESSES, [])
        # a nem olvasható fiók (masik) nem választható
        self.assertNotIn("masik@example.org  (IMAP)", text)

    def test_outlook_unavailable_branch(self):
        def fail():
            raise oc.OutlookUnavailable("nincs") from RuntimeError("com")
        code, text, out, _ = self.run_flow([], connect=fail)
        self.assertEqual(code, g.EXIT_OUTLOOK_UNAVAILABLE)
        self.assertIn("Az ellenőrzés problémát talált", text)
        self.assertIn("akitől a programot kaptad", text)
        txts = list(out.glob("diagnosztika_*.txt"))
        self.assertEqual(len(txts), 1)
        self.assertEqual(list(out.glob("email-cimek_*")), [])

    def test_no_readable_account_branch(self):
        empty = Obj(Accounts=None, Stores=None)
        code, text, out, _ = self.run_flow([], connect=lambda: (Obj(Version="16.0"), empty))
        self.assertEqual(code, g.EXIT_NOTHING_FOUND)
        self.assertIn("Nem találtam olvasható fiókot", text)
        self.assertEqual(len(list(out.glob("diagnosztika_*.txt"))), 1)

    def test_extraction_error_writes_scrubbed_log(self):
        def boom(*a, **k):
            raise RuntimeError("hiba Kovács Anna idegen@example.org /titkos/mappa")
        code, text, out, _ = self.run_flow(["1", "n"], extract=boom)
        self.assertEqual(code, 0)
        self.assertIn("Hiba történt a kinyerés közben", text)
        logs = list(out.glob("hibanaplo_*.txt"))
        self.assertEqual(len(logs), 1)
        body = logs[0].read_text(encoding="utf-8-sig")
        self.assertIn("RuntimeError", body)
        for leak in ("Kovács Anna", "idegen@example.org", "/titkos/mappa"):
            self.assertNotIn(leak, body)
        self.assertTrue({m.lower() for m in EMAIL_RE.findall(body)} <= {"iroda@example.com", "masik@example.org"})


class GuidedOlmTests(unittest.TestCase):
    def test_olm_flow_invalid_path_then_choose_account_and_repeat(self):
        with tempfile.TemporaryDirectory() as td:
            olm_path = build_synthetic_olm(Path(td) / "t.olm")
            out = Path(td) / "ki"
            lines = []
            script = Script(["/nincs/ilyen.olm", str(olm_path), "3", "1", "i", f"'{olm_path}'", "2", "n"])
            with mock.patch("cimkinyero.cli._find_olm_candidates", return_value=[]):
                code = g.Guided(out, platform="darwin", ask=script, out=lines.append).run_olm()
            text = "\n".join(lines)
            self.assertEqual(code, 0, text)
            self.assertIn("Ezt a fájlt nem találom", text)
            self.assertIn("Ellenőrzés: rendben — 2 fiók az exportban", text)
            self.assertIn("Érvénytelen válasz", text)
            names = sorted(p.name for p in out.glob("email-cimek_*.csv"))
            self.assertEqual(len(names), 2, text)
            self.assertTrue(any(ACCOUNT_A in n for n in names) and any(ACCOUNT_B in n for n in names))

    def test_olm_invalid_file_branch(self):
        with tempfile.TemporaryDirectory() as td:
            bad = Path(td) / "rossz.olm"
            bad.write_text("nem zip")
            lines = []
            with mock.patch("cimkinyero.cli._find_olm_candidates", return_value=[]):
                code = g.Guided(Path(td), platform="darwin", ask=Script([str(bad), "n"]),
                                out=lines.append).run_olm()
            self.assertEqual(code, g.EXIT_NOTHING_FOUND)
            self.assertIn("Ez a fájl nem használható", "\n".join(lines))
            self.assertEqual(len(list(Path(td).glob("diagnosztika_*.txt"))), 1)


if __name__ == "__main__":
    unittest.main()
