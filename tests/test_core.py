import csv
import tempfile
import unittest
from datetime import date, datetime, timezone
from pathlib import Path

from cimkinyero.core import (
    COLUMNS, ROLE_CC, ROLE_FROM, ROLE_TO, AddressBook, clean_datetime, is_automated,
    normalize_address, write_csv, write_xlsx,
)


class NormalizeTests(unittest.TestCase):
    def test_lowercase_and_trim(self):
        self.assertEqual(normalize_address("  <Anna.Kovacs@Example.COM> "), "anna.kovacs@example.com")
        self.assertEqual(normalize_address("mailto:x@example.org"), "x@example.org")

    def test_rejects_exchange_dn_and_garbage(self):
        self.assertIsNone(normalize_address("/o=ExchangeLabs/ou=Exchange/cn=Recipients/cn=abc"))
        self.assertIsNone(normalize_address("Kovács Anna"))
        self.assertIsNone(normalize_address(""))
        self.assertIsNone(normalize_address(None))
        self.assertIsNone(normalize_address("a b@example.com"))

    def test_automated(self):
        for a in ["noreply@example.hu", "no-reply@example.hu", "do_not_reply@example.hu", "mailer-daemon@example.hu",
                  "postmaster@example.hu", "bounce@example.hu", "bounces+123@example.hu", "info-noreply@example.hu"]:
            self.assertTrue(is_automated(a), a)
        for a in ["anna@example.hu", "replyto@example.hu", "bouncer.bela@example.hu"]:
            self.assertFalse(is_automated(a), a)


class DateTests(unittest.TestCase):
    def test_outlook_null_date(self):
        self.assertIsNone(clean_datetime(datetime(4501, 1, 1)))

    def test_tz_stripped(self):
        d = clean_datetime(datetime(2024, 1, 2, 3, 4, tzinfo=timezone.utc))
        self.assertEqual(d, datetime(2024, 1, 2, 3, 4))

    def test_iso_string(self):
        self.assertEqual(clean_datetime("2023-05-06T07:08:09"), datetime(2023, 5, 6, 7, 8, 9))


class AddressBookTests(unittest.TestCase):
    def test_dedup_roles_dates_and_filters(self):
        b = AddressBook(own_addresses=["Iroda@Example.com"])
        b.add_message(datetime(2023, 1, 1), "Inbox", [
            (ROLE_FROM, "Anna@Example.com", "Anna"),
            (ROLE_TO, "iroda@example.com", "Iroda"),
            (ROLE_CC, "noreply@example.com", ""),
            (ROLE_CC, "/o=ex/cn=xyz", "Belső"),
        ])
        b.add_message(datetime(2024, 6, 1), "Sent Items", [
            (ROLE_TO, "anna@example.com", "anna@example.com"),
            (ROLE_TO, "ANNA@example.com", "Anna"),  # ugyanabban a levélben duplán -> 1
        ])
        b.add_contact("Névjegyek", "anna@example.com", "Kovács Anna")
        self.assertEqual(list(b.entries), ["anna@example.com"])
        e = b.entries["anna@example.com"]
        self.assertEqual(e.count, 2)
        self.assertEqual(e.roles[ROLE_FROM], 1)
        self.assertEqual(e.roles[ROLE_TO], 1)
        self.assertEqual(e.first, datetime(2023, 1, 1))
        self.assertEqual(e.last, datetime(2024, 6, 1))
        self.assertEqual(e.best_name(), "Kovács Anna")
        self.assertTrue(e.in_contacts)
        self.assertEqual(b.stats["kihagyva_sajat"], 1)
        self.assertEqual(b.stats["kihagyva_automatikus"], 1)
        self.assertEqual(b.stats["kihagyva_ervenytelen"], 1)
        row = b.rows()[0]
        self.assertEqual(row[0], "anna@example.com")
        self.assertEqual(row[5], "feladó; címzett; névjegy")
        self.assertEqual(row[11], "Inbox; Névjegyek; Sent Items")

    def test_since_filter(self):
        b = AddressBook(since=date(2024, 1, 1))
        self.assertFalse(b.add_message(datetime(2023, 12, 31, 23, 59), "Inbox", [(ROLE_FROM, "a@example.hu", "")]))
        self.assertTrue(b.add_message(datetime(2024, 1, 1), "Inbox", [(ROLE_FROM, "b@example.hu", "")]))
        self.assertEqual(set(b.entries), {"b@example.hu"})
        self.assertEqual(b.stats["kihagyva_datum_miatt"], 1)


class OutputTests(unittest.TestCase):
    def _book(self):
        b = AddressBook()
        b.add_message(datetime(2024, 1, 1), "Beérkezett", [(ROLE_FROM, "x@example.com", "=HYPERLINK(\"a\")")])
        b.add_message(datetime(2024, 1, 2), "Beérkezett", [(ROLE_FROM, "arvizturo@example.com", "Árvíztűrő Tükörfúrógép")])
        return b

    def test_csv_bom_semicolon_and_formula_guard(self):
        with tempfile.TemporaryDirectory() as td:
            p = write_csv(Path(td) / "o.csv", self._book().rows())
            raw = p.read_bytes()
            self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))
            rows = list(csv.reader(raw.decode("utf-8-sig").splitlines(), delimiter=";"))
            self.assertEqual(rows[0], COLUMNS)
            names = {r[0]: r[1] for r in rows[1:]}
            self.assertEqual(names["arvizturo@example.com"], "Árvíztűrő Tükörfúrógép")
            self.assertTrue(names["x@example.com"].startswith("'="))

    def test_xlsx(self):
        try:
            import openpyxl
        except ImportError:
            self.skipTest("openpyxl nincs telepítve")
        with tempfile.TemporaryDirectory() as td:
            p = write_xlsx(Path(td) / "o.xlsx", self._book().rows())
            ws = openpyxl.load_workbook(p).active
            self.assertEqual([c.value for c in ws[1]], COLUMNS)
            vals = {ws.cell(r, 1).value: ws.cell(r, 2) for r in range(2, ws.max_row + 1)}
            self.assertEqual(vals["x@example.com"].data_type, "s")  # nem képlet
            self.assertEqual(vals["arvizturo@example.com"].value, "Árvíztűrő Tükörfúrógép")


if __name__ == "__main__":
    unittest.main()
