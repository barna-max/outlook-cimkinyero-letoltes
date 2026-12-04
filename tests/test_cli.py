import contextlib
import io
import tempfile
import unittest
from pathlib import Path

from cimkinyero import cli
from cimkinyero.selftest import ACCOUNT_A, EXPECTED_ACCOUNT_A, build_synthetic_olm


class CliTests(unittest.TestCase):
    def run_cli(self, argv):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = cli.main(argv)
        return code, buf.getvalue()

    def test_end_to_end_olm(self):
        with tempfile.TemporaryDirectory() as td:
            olm_path = build_synthetic_olm(Path(td) / "t.olm")
            out = Path(td) / "ki"
            code, text = self.run_cli(["--olm", str(olm_path), "--account", "iroda@", "--output", str(out),
                                       "--no-pause", "--no-open", "--no-xlsx"])
            self.assertEqual(code, 0, text)
            files = list(out.glob("email-cimek_iroda@example.com_*.csv"))
            self.assertEqual(len(files), 1, text)
            body = files[0].read_text(encoding="utf-8-sig")
            for a in EXPECTED_ACCOUNT_A:
                self.assertIn(a, body)
            self.assertIn("jogalappal", text)

    def test_list_accounts_and_since(self):
        with tempfile.TemporaryDirectory() as td:
            olm_path = build_synthetic_olm(Path(td) / "t.olm")
            code, text = self.run_cli(["--olm", str(olm_path), "--list-accounts"])
            self.assertEqual(code, 0)
            self.assertIn(ACCOUNT_A, text)
            code, text = self.run_cli(["--olm", str(olm_path), "--account", ACCOUNT_A, "--since", "2024-06-01",
                                       "--output", td, "--no-xlsx"])
            self.assertEqual(code, 0, text)
            body = next(Path(td).glob("*.csv")).read_text(encoding="utf-8-sig")
            self.assertIn("kovacs.anna@example.com", body)
            self.assertNotIn("csaba@example.net", body)  # 2022-es levél kiszűrve

    def test_errors(self):
        code, _ = self.run_cli(["--olm", "/nincs/ilyen.olm", "--account", "x"])
        self.assertEqual(code, cli.EXIT_NOTHING_FOUND)
        code, _ = self.run_cli(["--since", "tegnap", "--olm", "x"])
        self.assertEqual(code, cli.EXIT_USAGE)
        with tempfile.TemporaryDirectory() as td:
            olm_path = build_synthetic_olm(Path(td) / "t.olm")
            code, text = self.run_cli(["--olm", str(olm_path), "--account", "example"])
            self.assertEqual(code, cli.EXIT_USAGE)  # kétértelmű

    def test_outlook_source_unavailable_off_windows(self):
        import sys
        if sys.platform == "win32":
            self.skipTest("Windowson a valódi COM-ot próbálná")
        code, text = self.run_cli(["--source", "outlook", "--list-accounts"])
        self.assertEqual(code, cli.EXIT_OUTLOOK_UNAVAILABLE)


if __name__ == "__main__":
    unittest.main()
