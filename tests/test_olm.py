import io
import tempfile
import unittest
import zipfile
from pathlib import Path

from cimkinyero import olm
from cimkinyero.core import AddressBook
from cimkinyero.selftest import (
    ACCOUNT_A, ACCOUNT_B, EXPECTED_ACCOUNT_A, TRAP_ADDRESSES, build_synthetic_olm, run_selftest,
)


class OlmTests(unittest.TestCase):
    def setUp(self):
        self.td = tempfile.TemporaryDirectory()
        self.path = build_synthetic_olm(Path(self.td.name) / "t.olm")

    def tearDown(self):
        self.td.cleanup()

    def test_list_accounts(self):
        accs = olm.list_accounts(self.path)
        self.assertEqual([a.name for a in accs], [ACCOUNT_A, ACCOUNT_B])
        a = accs[0]
        self.assertEqual(a.message_files, 7)
        self.assertEqual(a.contact_files, 2)
        self.assertEqual(a.smtp, ACCOUNT_A)

    def test_extract_account_a(self):
        accs = olm.list_accounts(self.path)
        book = AddressBook(own_addresses=[x.name for x in accs])
        info = olm.extract(self.path, accs[0], book)
        self.assertEqual(set(book.entries), EXPECTED_ACCOUNT_A)
        self.assertEqual(info["mode"], "all-but-junk")
        # NFD -> NFC normalizált almappa-név
        self.assertIn("Inbox/Ügyfelek", info["folders"])
        self.assertIn("Deleted Items", info["folders"])  # teljes kinyerés: minden mappa
        book2 = AddressBook(own_addresses=[x.name for x in accs])
        info2 = olm.extract(self.path, accs[0], book2, all_folders=False)
        self.assertEqual(info2["mode"], "inbox+sent")
        self.assertNotIn("torolt@example.com", book2.entries)
        anna = book.entries["kovacs.anna@example.com"]
        self.assertEqual(anna.count, 2)
        self.assertTrue(anna.in_contacts)
        self.assertEqual(anna.best_name(), "Kovács Anna (névjegy)")
        bela = book.entries["bela@example.org"]
        self.assertEqual(bela.roles["cc"], 1)
        self.assertEqual(bela.roles["bcc"], 1)
        csaba = book.entries["csaba@example.net"]
        self.assertEqual(csaba.roles["from"], 1)  # Sender-tartalék, ha nincs From
        self.assertEqual(book.stats["kihagyva_automatikus"], 2)

    def test_never_leaks_body_subject_or_extracted(self):
        accs = olm.list_accounts(self.path)
        book = AddressBook()
        olm.extract(self.path, accs[0], book, all_folders=True)
        self.assertFalse(TRAP_ADDRESSES & set(book.entries))
        self.assertIn("torolt@example.com", book.entries)  # all_folders -> Törölt is

    def test_account_isolation(self):
        accs = olm.list_accounts(self.path)
        book = AddressBook(own_addresses=[x.name for x in accs])
        olm.extract(self.path, accs[1], book)
        self.assertEqual(set(book.entries), {"masik-fiok-partner@example.org"})

    def test_unknown_folder_names_fallback(self):
        p = Path(self.td.name) / "lang.olm"
        msg = ('<emails><email><OPFMessageCopySentTime>2024-01-01T00:00:00</OPFMessageCopySentTime>'
               '<OPFMessageCopyFromAddresses><emailAddress OPFContactEmailAddressAddress="p@example.com"/>'
               '</OPFMessageCopyFromAddresses></email></emails>')
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr("Accounts/x@example.com/com.microsoft.__Messages/Posteingang/message_1.xml", msg)
            zf.writestr("Accounts/x@example.com/com.microsoft.__Messages/Papierkorb/message_2.xml",
                        msg.replace("p@example", "kuka@example"))
            zf.writestr("Accounts/x@example.com/com.microsoft.__Messages/Trash/message_3.xml",
                        msg.replace("p@example", "trash@example"))
        acc = olm.list_accounts(p)[0]
        book = AddressBook()
        info = olm.extract(p, acc, book, all_folders=False)
        self.assertEqual(info["mode"], "all-but-excluded")
        self.assertIn("p@example.com", book.entries)
        self.assertNotIn("trash@example.com", book.entries)

    def test_multiple_emails_per_file_and_bad_xml(self):
        xml = ('<emails>'
               '<email><OPFMessageCopyToAddresses><emailAddress OPFContactEmailAddressAddress="a@example.com"/>'
               '</OPFMessageCopyToAddresses></email>'
               '<email><OPFMessageCopyCCAddresses><emailAddress OPFContactEmailAddressAddress="b@example.com"/>'
               '</OPFMessageCopyCCAddresses></email></emails>').encode()
        got = list(olm.iter_message_headers(io.BytesIO(xml)))
        self.assertEqual([a for _, a in got], [[("to", "a@example.com", None)], [("cc", "b@example.com", None)]])
        p = Path(self.td.name) / "bad.olm"
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr("Accounts/x@example.com/com.microsoft.__Messages/Inbox/message_1.xml", "<emails><email>")
        info = olm.extract(p, olm.list_accounts(p)[0], AddressBook())
        self.assertEqual(info["errors"], 1)

    def test_selftest_passes(self):
        lines = []
        self.assertEqual(run_selftest(out=lines.append), 0, "\n".join(lines))


if __name__ == "__main__":
    unittest.main()
