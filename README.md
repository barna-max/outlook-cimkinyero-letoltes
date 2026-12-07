# Outlook-címkinyerő

Kigyűjti egy email-fiók leveleiből az email-címeket egy Excel-táblázatba. A program közvetlenül a
levelezőszerverhez kapcsolódik (IMAP, titkosítva), és csak a levelek fejlécét olvassa (feladó,
címzett, másolat, dátum). A levelek szövegét, tárgyát és csatolmányait nem tölti le, a postafiókban
semmit nem módosít (nem jelöl olvasottnak semmit), és semmit nem küld máshova.

## Letöltés

- **Mac, újabb (Apple M1/M2/M3/M4 chip):** [outlook-cimkinyero-mac-arm64.zip](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-mac-arm64.zip)
- **Mac, régebbi (Intel processzor):** [outlook-cimkinyero-mac-intel.zip](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-mac-intel.zip)
- **Windows:** [outlook-cimkinyero-windows.exe](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-windows.exe)

(Nem tudod, milyen Maced van? Bal felső sarok, alma ikon → **Erről a Macről** → „Chip” vagy „Processzor”.)

---

## Használat — Mac

1. **Letöltés.** Kattints a fenti Mac-linkre. A fájl a **Letöltések** mappába kerül. Kattints duplán a
   `.zip` fájlra: megjelenik egy **`outlook-cimkinyero`** mappa, benne az **`outlook-cimkinyero`** programmal.
2. **Első indítás.** Kattints duplán az `outlook-cimkinyero` programra. A Mac figyelmeztet, hogy nem tudja
   ellenőrizni a programot (a program nincs fizetős Apple-tanúsítvánnyal aláírva, nem vírus).
   Zárd be ezt az ablakot a **Kész** gombbal (a Kukába helyező gombot NE válaszd).
3. **Engedélyezés.** Alma menü → **Rendszerbeállítások** → bal oldalt **Adatvédelem és biztonság** →
   görgess le a **Biztonság** részhez. Ott egy üzenet szól az „outlook-cimkinyero” programról.
   Mellette kattints a **Megnyitás mindenképp** gombra, add meg a Mac bejelentkezési jelszavát, majd **OK**.
   - A gomb az indítási kísérlet után **kb. egy óráig** látható. Ha nincs ott, ismételd meg a 2. lépést.
   - A régi „jobb klikk → Megnyitás” trükk az újabb macOS-en (15-ös verziótól) már nem működik.
4. **Indítás.** Kattints újra duplán a programra. Ha még egyszer rákérdez, válaszd a
   **Megnyitás mindenképp** gombot. Megnyílik egy Terminál-ablak (fekete vagy fehér szöveges ablak).
5. **Email-cím.** Írd be annak a fióknak a címét, amelyikből a címeket ki szeretnéd gyűjteni
   (pl. `valaki@example.hu`), majd nyomj **Entert**.
6. **Automatikus ellenőrzés.** A program magától megkeresi a levelezőszervert és ellenőrzi a titkosított
   kapcsolatot (ehhez nem kell jelszó, és nem olvas ki adatot).
   - Ha nem találja: megkérdezi a **bejövő (IMAP) szerver nevét**. Ha tudod (pl. a tárhely-szolgáltató
     levelében vagy a levelezőprogram fiókbeállításaiban szerepel), írd be; ha nem, nyomj **Entert**.
     Ekkor egy `diagnosztika_….txt` fájlt ment az **Asztalra** (jelszó és személyes adat nélkül).
     Ezt küldd vissza annak, akitől a programot kaptad, majd nyomj **Entert** a kilépéshez.
7. **Jelszó.** Írd be az email-fiók jelszavát, majd **Enter**. Gépelés közben semmi nem jelenik meg,
   ez így rendben van. Ha elgépelted, újra kéri (legfeljebb 3-szor). A jelszót a program nem menti el.
8. **Kész fájl az Asztalon.** A program átnézi az összes mappát, és közben mutatja, hol tart. A végén
   kiírja, **hány címet talált**, és hová mentette: az **Asztalra**, `email-cimek_<cím>_<dátum>.xlsx`
   (és ugyanez `.csv`) néven. Az `.xlsx` fájlt nyisd meg Excellel vagy Numbersszel.
9. **„Kérsz még egy fiókot? (i/n)”**: `i` = újabb email-cím, `n` = vége. Utána nyomj **Entert**, és
   zárd be az ablakot.

---

## Használat — Windows

1. Kattints duplán a letöltött **`outlook-cimkinyero-windows.exe`** fájlra.
2. Ha kék ablak jelenik meg („A Windows megvédte a számítógépet”): **„További információ”** →
   **„Futtatás mégis”**. (A program nincs fizetős tanúsítvánnyal aláírva. Nem vírus.)
3. Válaszd az **1**-est (email-cím és jelszó), és kövesd a Mac-leírás 5–9. lépését.
   - A **2**-es a gépen futó klasszikus Outlookból dolgozik (a régi mód): ekkor indítsd el előtte
     az Outlookot, és a program kiírja a fiókjaidat sorszámmal.

---

## Mit csinál a program?

- Az email-cím alapján megkeresi a levelezőszervert (`mail.<domain>`, `imap.<domain>`, majd maga a
  domain), és ellenőrzi a titkosított kapcsolatot (993-as port, érvényes tanúsítvány).
- Bejelentkezés után a fiók **összes mappáját** átnézi, és mappánként csak a fejléc-mezőket kéri le
  (feladó, címzett, másolat, titkos másolat, válaszcím, dátum), 500-as csomagokban.
- A mappákat csak olvasásra nyitja meg; semmit nem töröl, nem mozgat, nem jelöl olvasottnak.
- A táblázatba csak ennyi kerül: email-cím, név, hányszor szerepelt, első és utolsó dátum, szerep
  (feladó / címzett / másolat), mappa.
- A saját címedet és a gépi címeket (pl. `noreply`, `mailer-daemon`, `postmaster`) kihagyja, és minden
  címet csak egyszer ír ki.
- Az eredmény **csak a te gépeden** marad. A program csak a saját levelezőszerveredhez kapcsolódik.
- Ha kinyerés közben hiba történik, egy `hibanaplo_….txt` fájlt ment az Asztalra (személyes adat és
  jelszó nélkül) — ezt is küldd vissza annak, akitől a programot kaptad.

**A CSV-ben minden egy oszlopban van?** Nyisd meg inkább az `.xlsx` fájlt.

---

## Támogatáshoz (parancssor)

```
outlook-cimkinyero --diagnose --email valaki@example.hu                 (szerverkeresés + TLS, jelszó nélkül)
outlook-cimkinyero --diagnose --email valaki@example.hu --server mail.example.hu
outlook-cimkinyero --guided                                             (a dupla kattintásos folyamat)
outlook-cimkinyero --selftest
outlook-cimkinyero --help
```

Python-ból is futtatható (Python 3.9+): `python3 outlook_cimkinyero.py`. Az IMAP-út csak a Python
beépített könyvtárait használja (`imaplib`, `ssl`, `email`); XLSX-hez `openpyxl` kell. A régi utak
(Windows klasszikus Outlook: `--source outlook`, Mac `.olm` export: `--olm FÁJL`) parancssorból
továbbra is elérhetők.

---

A kinyert lista marketingkampányhoz csak érvényes jogalappal (pl. a címzettek hozzájárulásával) használható.
