"""IMAP-út: szerverkeresés, TLS-hiba-ágak, bejelentkezés (3 próba), mappák, kötegelés,
RFC 2047, PEEK/EXAMINE, és hogy a jelszó / idegen adat sehol nem jelenik meg."""

import imaplib
import re
import socket
import socketserver
import ssl
import tempfile
import threading
import unittest
from pathlib import Path

from cimkinyero import guided as g
from cimkinyero import imap
from cimkinyero.core import AddressBook
from tests.fake_imap import PASSWORD, TRAP_BODY, TRAP_SUBJECT, USER, FakeImapServer

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
EXPECTED = {"anna.kovacs@example.com", "bela@example.org", "dora@example.com", "valasz@example.com",
            "csaba@example.net", "titkos@example.org", "archiv@example.com"}


class Script:
    def __init__(self, answers):
        self.answers = list(answers)
        self.prompts = []

    def __call__(self, prompt):
        self.prompts.append(prompt)
        return self.answers.pop(0) if self.answers else None


def ok_probe(host, port=imap.IMAPS_PORT):
    return imap.ProbeResult(host=host, port=port, resolved=True, tcp_ok=True, tls_ok=True, cert_ok=True,
                            banner_ok=True, server_kind="Dovecot")


def dead_probe(host, port=imap.IMAPS_PORT):
    return imap.ProbeResult(host=host, port=port, error="névfeloldás sikertelen (gaierror)")


class DiscoveryTests(unittest.TestCase):
    def test_domain_and_candidates(self):
        self.assertEqual(imap.domain_of(" Valaki@Example.HU "), "example.hu")
        for bad in ("", "valaki", "a@b", "@example.hu", "a@@example.hu", "a@example.hu."):
            self.assertIsNone(imap.domain_of(bad), bad)
        self.assertEqual(imap.candidate_hosts("example.hu"), ["mail.example.hu", "imap.example.hu", "example.hu"])

    def test_discover_order_and_stop_on_first_ok(self):
        called = []

        def probe(host):
            called.append(host)
            return ok_probe(host) if host.startswith("imap.") else dead_probe(host)
        found, results = imap.discover("example.hu", probe=probe)
        self.assertEqual(found.host, "imap.example.hu")
        self.assertEqual(called, ["mail.example.hu", "imap.example.hu"])
        self.assertEqual(len(results), 2)

    def test_unresolvable_host(self):
        r = imap.probe_host("nincs-ilyen.example.invalid", timeout=3)
        self.assertFalse(r.resolved)
        self.assertFalse(r.ok)
        self.assertIn("névfeloldás", r.error)

    def test_tls_failure_branch_against_plain_server(self):
        class Plain(socketserver.BaseRequestHandler):
            def handle(self):
                self.request.sendall(b"* OK plain text, not TLS\r\n")
                try:
                    self.request.recv(1024)
                except OSError:
                    pass
        srv = socketserver.TCPServer(("127.0.0.1", 0), Plain)
        t = threading.Thread(target=srv.serve_forever, daemon=True)
        t.start()
        try:
            r = imap.probe_host("127.0.0.1", srv.server_address[1], timeout=5)
        finally:
            srv.shutdown()
            srv.server_close()
        self.assertTrue(r.resolved and r.tcp_ok)
        self.assertFalse(r.tls_ok)
        self.assertFalse(r.ok)
        self.assertIn("TLS", r.error)

    def test_closed_port(self):
        s = socket.socket()
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]
        s.close()
        r = imap.probe_host("127.0.0.1", port, timeout=3)
        self.assertTrue(r.resolved)
        self.assertFalse(r.tcp_ok)
        self.assertIn(str(port), r.error)

    def test_certificate_error_branch(self):
        class Ctx:
            def wrap_socket(self, sock, server_hostname=None):
                err = ssl.SSLCertVerificationError("cert")
                err.verify_message = "hostname mismatch"
                raise err
        with socket.socket() as lsock:
            lsock.bind(("127.0.0.1", 0))
            lsock.listen(1)
            r = imap.probe_host("127.0.0.1", lsock.getsockname()[1], timeout=3, context=Ctx())
        self.assertTrue(r.tls_ok)
        self.assertFalse(r.cert_ok)
        self.assertFalse(r.ok)
        self.assertIn("tanúsítvány", r.error)
        self.assertTrue(any("NEM érvényes" in ln for ln in imap.describe_probe(r)))


class TlsContextTests(unittest.TestCase):
    def test_context_always_verifies(self):
        ctx = imap.make_ssl_context()
        self.assertEqual(ctx.verify_mode, ssl.CERT_REQUIRED)
        self.assertTrue(ctx.check_hostname)


class ParsingTests(unittest.TestCase):
    def test_rfc2047_and_roles(self):
        raw = (b"From: =?UTF-8?B?S292w6FjcyBBbm5h?= <anna@example.com>\r\n"
               b"To: =?iso-8859-2?Q?T=F3th_D=F3ra?= <dora@example.com>, b@example.org\r\n"
               b"Cc: \"Nagy, B\xc3\xa9la\" <bela@example.org>\r\n"
               b"Reply-To: valasz@example.com\r\n"
               b"Date: Fri, 01 Mar 2023 09:00:00 +0000\r\n\r\n")
        when, addrs = imap.parse_header_block(raw)
        self.assertIsNotNone(when)
        self.assertIn(("from", "anna@example.com", "Kovács Anna"), addrs)
        self.assertIn(("to", "dora@example.com", "Tóth Dóra"), addrs)
        self.assertIn(("to", "b@example.org", ""), addrs)
        self.assertIn(("cc", "bela@example.org", "Nagy, Béla"), addrs)
        self.assertIn(("from", "valasz@example.com", ""), addrs)

    def test_bad_date_is_none(self):
        when, addrs = imap.parse_header_block(b"From: a@example.com\r\nDate: holnap\r\n\r\n")
        self.assertIsNone(when)
        self.assertEqual(addrs, [("from", "a@example.com", "")])

    def test_mutf7_and_list_parsing(self):
        self.assertEqual(imap.decode_mutf7("Be&AOk-rkezett"), "Beérkezett")
        self.assertEqual(imap.decode_mutf7("A&-B"), "A&B")
        data = [b'(\\HasNoChildren) "." "INBOX.Sent"', b'(\\Noselect) "/" Szulo',
                b'(\\HasNoChildren) NIL INBOX', (b'(\\HasNoChildren) "/" {8}', b'Lit "x"')]
        fs = imap.parse_list(data)
        self.assertEqual([f.raw for f in fs], ["INBOX.Sent", "Szulo", "INBOX", 'Lit "x"'])
        self.assertEqual([f.selectable for f in fs], [True, False, True, True])
        self.assertEqual(imap.quote_mailbox('Lit "x"'), '"Lit \\"x\\""')

    def test_uid_batching(self):
        self.assertEqual(imap.compress_uids([1, 2, 3, 7, 9, 10]), "1:3,7,9:10")
        self.assertEqual(list(imap.batches(list(range(1, 1201)), 500))[-1], list(range(1001, 1201)))
        self.assertEqual(len(list(imap.batches(list(range(1, 1201)), 500))), 3)


class ExtractionTests(unittest.TestCase):
    def factory(self, srv):
        return lambda: imaplib.IMAP4("127.0.0.1", srv.port, timeout=10)

    def assert_read_only(self, commands):
        joined = "\n".join(commands).upper()
        for bad in ("STORE", "COPY", "MOVE", "EXPUNGE", "DELETE", "APPEND", "RFC822", " SELECT ",
                    "BODY[]", "BODY[TEXT", "ENVELOPE", "SUBJECT"):
            self.assertNotIn(bad, joined, bad)
        fetches = [c for c in commands if " FETCH " in c.upper()]
        self.assertTrue(fetches)
        for c in fetches:
            self.assertIn("BODY.PEEK[HEADER.FIELDS (FROM TO CC BCC REPLY-TO DATE)]", c)
        self.assertTrue(any(" EXAMINE " in c.upper() for c in commands))

    def test_full_extraction_batching_peek(self):
        with FakeImapServer() as srv:
            book = AddressBook(own_addresses=[USER])
            seen_progress = []
            info = imap.extract(self.factory(srv), USER, PASSWORD, book, batch_size=2,
                                progress=lambda l, d, t: seen_progress.append((l, d, t)))
        self.assertEqual(set(book.entries), EXPECTED)
        self.assertEqual(info["folders"], 3)          # a \Noselect mappa kimarad
        self.assertEqual(info["messages"], 7)
        anna = book.entries["anna.kovacs@example.com"]
        self.assertEqual(anna.count, 2)
        self.assertEqual(anna.best_name(), "Kovács Anna")
        self.assertIn("Beérkezett archiv", book.entries["archiv@example.com"].folders)
        self.assertEqual(book.entries["titkos@example.org"].roles["bcc"], 1)
        self.assertEqual(book.stats["kihagyva_automatikus"], 2)
        # kötegelés: INBOX 5 levél / 2 = 3 FETCH, a többi 1-1
        inbox_fetches = [c for c in srv.commands if " FETCH " in c.upper()]
        self.assertEqual(len(inbox_fetches), 5)
        self.assertTrue(any(" FETCH 1:2 " in c for c in inbox_fetches))
        self.assertTrue(any(" FETCH 5,7 " in c for c in inbox_fetches))
        self.assertIn(("INBOX", 5, 5), seen_progress)
        self.assert_read_only(srv.commands)
        self.assertNotIn(PASSWORD, "\n".join(srv.commands))
        for e in book.entries.values():
            self.assertNotIn(TRAP_SUBJECT, e.email)
            self.assertNotIn(TRAP_BODY, e.email)

    def test_reconnect_without_double_counting(self):
        with FakeImapServer(drop_after_fetches=2) as srv:
            book = AddressBook(own_addresses=[USER])
            info = imap.extract(self.factory(srv), USER, PASSWORD, book, batch_size=2)
            self.assertEqual(srv.connections, 2)
        self.assertEqual(set(book.entries), EXPECTED)
        self.assertEqual(book.entries["anna.kovacs@example.com"].count, 2)
        self.assertEqual(info["messages"], 7)

    def test_unreadable_folder_is_skipped(self):
        with FakeImapServer(broken={"INBOX.Sent"}) as srv:
            book = AddressBook(own_addresses=[USER])
            info = imap.extract(self.factory(srv), USER, PASSWORD, book)
        self.assertEqual(info["failed_folders"], 1)
        self.assertNotIn("csaba@example.net", book.entries)

    def test_wrong_password_raises_loginfailed(self):
        with FakeImapServer() as srv:
            conn = imaplib.IMAP4("127.0.0.1", srv.port, timeout=10)
            with self.assertRaises(imap.LoginFailed) as cm:
                imap.login(conn, USER, "rossz-jelszo")
            imap.safe_logout(conn)
        self.assertNotIn("rossz-jelszo", str(cm.exception))


class GuidedImapTests(unittest.TestCase):
    def run_flow(self, answers, secrets, probe=ok_probe, srv_kwargs=None):
        td = Path(tempfile.mkdtemp())
        lines = []
        script, secret = Script(answers), Script(secrets)
        with FakeImapServer(**(srv_kwargs or {})) as srv:
            gd = g.Guided(td, platform="darwin", ask=script, out=lines.append, ask_secret=secret,
                          probe=probe, conn_factory=lambda h, p: imaplib.IMAP4("127.0.0.1", srv.port, timeout=10))
            code = gd.run()
            commands = list(srv.commands)
        return code, "\n".join(lines), td, script, secret, commands

    def all_output(self, text, out_dir):
        blobs = [text]
        for f in out_dir.iterdir():
            if f.suffix == ".xlsx":
                import zipfile
                with zipfile.ZipFile(f) as z:
                    blobs += [z.read(n).decode("utf-8", "replace") for n in z.namelist()]
            else:
                blobs.append(f.read_text(encoding="utf-8-sig", errors="replace"))
        return "\n".join(blobs)

    def test_happy_path_two_wrong_passwords_then_ok(self):
        code, text, out, script, secret, cmds = self.run_flow(
            ["nem-email", USER, "n"], ["rossz1", "rossz2", PASSWORD])
        self.assertEqual(code, 0, text)
        self.assertIn("Ez nem tűnik email-címnek", text)
        self.assertEqual(text.count("A szerver nem fogadta el a jelszót"), 2)
        self.assertIn("Bejelentkezés: rendben", text)
        self.assertIn("Talált email-címek száma: 7", text)
        self.assertEqual(len(secret.prompts), 3)
        self.assertTrue(any("Kérsz még egy fiókot" in p for p in script.prompts))
        csvs = list(out.glob("email-cimek_*.csv"))
        self.assertEqual(len(csvs), 1)
        self.assertIn("iroda@example.hu", csvs[0].name)
        raw = csvs[0].read_bytes()
        self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))
        body = raw.decode("utf-8-sig")
        for a in EXPECTED:
            self.assertIn(a, body)
        self.assertIn("Kovács Anna", body)
        self.assertEqual(len(list(out.glob("email-cimek_*.xlsx"))), 1)
        everything = self.all_output(text, out)
        for secret_text in (PASSWORD, "rossz1", "rossz2", TRAP_SUBJECT, TRAP_BODY):
            self.assertNotIn(secret_text, everything)
        self.assertNotIn(PASSWORD, "\n".join(cmds))
        self.assertEqual([p.name for p in out.glob("diagnosztika_*")], [])

    def test_three_wrong_passwords(self):
        code, text, out, _, secret, _ = self.run_flow([USER, "n"], ["r1", "r2", "r3", "soha"])
        self.assertEqual(code, g.EXIT_NOTHING_FOUND)
        self.assertEqual(len(secret.prompts), 3)
        self.assertIn("harmadszorra sem fogadta el", text)
        diags = list(out.glob("diagnosztika_*.txt"))
        self.assertEqual(len(diags), 1)
        d = diags[0].read_text(encoding="utf-8-sig")
        self.assertIn("háromszor sikertelen", d)
        for s in ("r1", "r2", "r3"):
            self.assertNotRegex(d, rf"\b{s}\b")
        self.assertEqual(list(out.glob("email-cimek_*")), [])

    def test_discovery_fails_manual_server_then_quit(self):
        code, text, out, script, secret, _ = self.run_flow(["valaki@example.hu", "kezi.example.hu", ""], [],
                                                            probe=dead_probe)
        self.assertEqual(code, g.EXIT_OUTLOOK_UNAVAILABLE)
        self.assertIn("Nem találtam meg automatikusan", text)
        self.assertEqual(sum("Bejövő szerver" in p for p in script.prompts), 2)
        self.assertEqual(secret.prompts, [])           # jelszót nem kért
        self.assertIn("akitől a programot kaptad", text)
        self.assertFalse(any("Kérsz még egy fiókot" in p for p in script.prompts))
        diags = list(out.glob("diagnosztika_*.txt"))
        self.assertEqual(len(diags), 1)
        d = diags[0].read_text(encoding="utf-8-sig")
        self.assertIn("mail.example.hu", d)
        self.assertIn("kezi.example.hu", d)
        self.assertEqual(EMAIL_RE.findall(d), [])      # még a saját cím sem kerül bele
        self.assertNotIn(str(Path.home()), d)

    def test_manual_server_succeeds(self):
        def probe(host, port=imap.IMAPS_PORT):
            return ok_probe(host) if host == "kezi.example.hu" else dead_probe(host)
        code, text, out, _, _, _ = self.run_flow([USER, "kezi.example.hu", "n"], [PASSWORD], probe=probe)
        self.assertEqual(code, 0, text)
        self.assertIn("Ellenőrzés: rendben — kezi.example.hu", text)
        self.assertEqual(len(list(out.glob("email-cimek_*.csv"))), 1)

    def test_windows_menu_choice_imap(self):
        td = Path(tempfile.mkdtemp())
        lines = []
        with FakeImapServer() as srv:
            code = g.Guided(td, platform="win32", ask=Script(["1", USER, "n"]), out=lines.append,
                            ask_secret=Script([PASSWORD]), probe=ok_probe,
                            conn_factory=lambda h, p: imaplib.IMAP4("127.0.0.1", srv.port, timeout=10)).run()
        self.assertEqual(code, 0, "\n".join(lines))
        self.assertEqual(len(list(td.glob("email-cimek_*.xlsx"))), 1)


if __name__ == "__main__":
    unittest.main()
