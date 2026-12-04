"""A COM-út logikája hamis (fake) Outlook-objektumokkal.

Ez NEM helyettesíti a valódi Outlookkal való tesztet: csak azt igazolja, hogy
a szerep-hozzárendelés, az EX->SMTP feloldás, a mappa-bejárás és a névjegy-
feldolgozás a feltételezett objektummodellen helyesen működik.
"""

import unittest
from datetime import datetime

from cimkinyero import outlook_com as oc
from cimkinyero.core import AddressBook


class Coll:
    def __init__(self, items):
        self._items = list(items)
        self._pos = 0

    @property
    def Count(self):
        return len(self._items)

    def Item(self, i):
        return self._items[i - 1]

    def GetFirst(self):
        self._pos = 0
        return self.GetNext()

    def GetNext(self):
        if self._pos >= len(self._items):
            return None
        self._pos += 1
        return self._items[self._pos - 1]


class Obj:
    def __init__(self, **kw):
        self.__dict__.update(kw)


FORBIDDEN_NAMES = ("Body", "HTMLBody", "Subject", "Attachments", "RTFBody", "ConversationTopic")
FORBIDDEN_ACCESSES = []


class Forbidden(Obj):
    """Ha a kód valaha a törzshöz/tárgyhoz/csatolmányhoz nyúlna, a teszt elbukik
    (a hozzáférést naplózzuk, mert a kód a COM-hibákat szándékosan elnyeli)."""

    def __getattr__(self, name):
        if name in FORBIDDEN_NAMES:
            FORBIDDEN_ACCESSES.append(name)
        raise AttributeError(name)


class PA:
    def __init__(self, props):
        self.props = props

    def GetProperty(self, name):
        if name in self.props:
            return self.props[name]
        raise Exception("no prop")


def exchange_entry(smtp):
    return Obj(Type="EX", Address="/o=ExchangeLabs/cn=" + smtp.split("@")[0],
               GetExchangeUser=lambda: Obj(PrimarySmtpAddress=smtp), PropertyAccessor=PA({}))


def mail(sent, sender, stype, sname, recips, sender_smtp=None):
    return Forbidden(Class=43, SentOn=sent, ReceivedTime=sent, SenderEmailAddress=sender,
                     SenderEmailType=stype, SenderName=sname,
                     PropertyAccessor=PA({oc.PR_SENDER_SMTP_ADDRESS: sender_smtp} if sender_smtp else {}),
                     Recipients=Coll(recips))


def recip(addr, typ, name, ae=None):
    return Obj(Address=addr, Type=typ, Name=name, AddressEntry=ae or Obj(Type="SMTP"))


def folder(path, items, subs=()):
    return Obj(FolderPath=path, Name=path.split("\\")[-1], Items=Coll(items), Folders=Coll(subs))


class FakeNS:
    def __init__(self, stores_accounts):
        self.Accounts = Coll(stores_accounts)

    def CreateRecipient(self, raw):
        r = Obj(AddressEntry=exchange_entry("feloldott.nevjegy@example.com"))
        r.Resolve = lambda: True
        return r


def build_fake_ns(with_shared_store=False):
    sub = folder("\\\\iroda@example.com\\Beérkezett üzenetek\\Ügyfelek", [
        mail(datetime(2023, 2, 2), "/o=ExchangeLabs/cn=kollega", "EX", "Kolléga", [
            recip("iroda@example.com", 1, "Iroda")], sender_smtp="kollega@example.com"),
    ])
    inbox = folder("\\\\iroda@example.com\\Beérkezett üzenetek", [
        mail(datetime(2024, 1, 5), "Anna@Example.com", "SMTP", "Kovács Anna", [
            recip("iroda@example.com", 1, "Iroda"),
            recip("/o=ExchangeLabs/cn=bela", 2, "Nagy Béla", exchange_entry("bela@example.org")),
        ]),
        Forbidden(Class=46),  # kézbesítési jelentés: kihagyandó
        mail(datetime(4501, 1, 1), "noreply@example.com", "SMTP", "Robot", []),
    ], subs=[sub])
    sent = folder("\\\\iroda@example.com\\Elküldött elemek", [
        mail(datetime(2024, 3, 3), "iroda@example.com", "SMTP", "Iroda", [
            recip("dora@example.com", 1, "Tóth Dóra"), recip("titkos@example.com", 3, "")]),
    ])
    contacts = folder("\\\\iroda@example.com\\Névjegyek", [
        Forbidden(Class=40, FullName="Varga Eszter", Email1Address="eszter@example.com",
                  Email1AddressType="SMTP", Email2Address="/o=ex/cn=eszter2", Email2AddressType="EX"),
        Forbidden(Class=69),  # terjesztési lista: kihagyandó
    ])
    defaults = {oc.OL_FOLDER_INBOX: inbox, oc.OL_FOLDER_SENT: sent, oc.OL_FOLDER_CONTACTS: contacts}
    junk = folder("\\\\iroda@example.com\\Levélszemét", [
        mail(datetime(2024, 5, 5), "spam@example.com", "SMTP", "Spam", [])])
    calendar = folder("\\\\iroda@example.com\\Naptár", [
        mail(datetime(2024, 5, 6), "naptar@example.com", "SMTP", "Naptár", [])])
    calendar.DefaultItemType = 1
    archive = folder("\\\\iroda@example.com\\Archívum", [
        mail(datetime(2021, 1, 1), "archiv@example.com", "SMTP", "Archív Partner", [])])
    root = folder("\\\\iroda@example.com", [], subs=[inbox, sent, contacts, junk, calendar, archive])
    store = Obj(StoreID="S1", DisplayName="iroda@example.com", GetDefaultFolder=lambda i: defaults[i],
                GetRootFolder=lambda: root)
    other_store = Obj(StoreID="S2", DisplayName="masik", GetDefaultFolder=lambda i: (_ for _ in ()).throw(
        AssertionError("a másik fiókhoz nem nyúlhat")))
    ns = FakeNS([
        Obj(DisplayName="Iroda", SmtpAddress="iroda@example.com", DeliveryStore=store, AccountType=0),
        Obj(DisplayName="Másik", SmtpAddress="masik@example.org", DeliveryStore=other_store, AccountType=1),
    ])
    if with_shared_store:
        # megosztott postafiók egy MÁSIK személyé: a neve sehol nem jelenhet meg a diagnosztikában
        shared_inbox = folder("\\\\Kovács Anna\\Beérkezett üzenetek", [
            mail(datetime(2024, 4, 4), "anna@example.com", "SMTP", "Kovács Anna", [
                recip("ugyfel.titkos@example.com", 1, "Titkos Ügyfél")])])
        shared = Obj(StoreID="S3", DisplayName="Kovács Anna", ExchangeStoreType=1, IsDataFileStore=False,
                     GetDefaultFolder=lambda i: shared_inbox if i == oc.OL_FOLDER_INBOX else None,
                     GetRootFolder=lambda: folder("\\\\Kovács Anna", [], subs=[shared_inbox]))
        ns.Stores = Coll([store, other_store, shared])
    return ns


class ComFakeTests(unittest.TestCase):
    def build(self):
        return build_fake_ns()

    def test_list_and_extract(self):
        FORBIDDEN_ACCESSES.clear()
        ns = self.build()
        accs = oc.list_accounts(ns)
        self.assertEqual([a.smtp for a in accs], ["iroda@example.com", "masik@example.org"])
        book = AddressBook(own_addresses=[a.smtp for a in accs])
        info = oc.extract(ns, accs[0], book)
        self.assertEqual(set(book.entries), {
            "anna@example.com", "bela@example.org", "kollega@example.com", "dora@example.com",
            "titkos@example.com", "eszter@example.com", "feloldott.nevjegy@example.com",
            "archiv@example.com",  # teljes kinyerés: a Beérkezett/Elküldött-en kívüli mappa is
        })
        self.assertEqual(book.entries["bela@example.org"].roles["cc"], 1)
        self.assertEqual(book.entries["titkos@example.com"].roles["bcc"], 1)
        self.assertEqual(book.entries["kollega@example.com"].roles["from"], 1)
        self.assertIn("Beérkezett üzenetek/Ügyfelek", book.entries["kollega@example.com"].folders)
        self.assertTrue(book.entries["eszter@example.com"].in_contacts)
        self.assertEqual(book.entries["eszter@example.com"].best_name(), "Varga Eszter")
        self.assertEqual(book.stats["kihagyva_automatikus"], 1)
        self.assertEqual(info["errors"], 0)
        # gyökér + Beérkezett + almappa + Elküldött + Archívum + Névjegyek; Levélszemét és Naptár kimarad
        self.assertEqual(len(info["folders"]), 6)
        book2 = AddressBook(own_addresses=[a.smtp for a in accs])
        oc.extract(ns, accs[0], book2, all_folders=False)
        self.assertNotIn("archiv@example.com", book2.entries)
        self.assertEqual(FORBIDDEN_ACCESSES, [])


if __name__ == "__main__":
    unittest.main()
