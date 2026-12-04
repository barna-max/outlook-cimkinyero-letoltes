# Outlook-címkinyerő

## Letöltés

Kattints a gépednek megfelelő linkre (a letöltés azonnal indul):

- **Windows:** [outlook-cimkinyero-windows.exe](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-windows.exe)
- **Mac, újabb (Apple M1/M2/M3/M4 chip):** [outlook-cimkinyero-mac-arm64.zip](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-mac-arm64.zip)
- **Mac, régebbi (Intel processzor):** [outlook-cimkinyero-mac-intel.zip](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-mac-intel.zip)

Utána kövesd a lenti „Próbafuttatás” lépéseit.

---

## Próbafuttatás — először ezt csináld!

Mielőtt a program bármilyen email-címet kigyűjtene, egy rövid **próbát** kérünk. Az első lépés
(diagnosztika) **semmilyen adatot nem gyűjt**: csak azt nézi meg, hogy a program működik-e a gépeden.

1. **Töltsd le** a gépednek megfelelő fájlt (a fenti „Letöltés” linkekről):
   - Windows: **`outlook-cimkinyero-windows.exe`**
   - Mac (újabb, M1/M2/M3/M4 chip): **`outlook-cimkinyero-mac-arm64.zip`**
   - Mac (régebbi, Intel): **`outlook-cimkinyero-mac-intel.zip`**
2. **Windowson:** indítsd el az Outlookot, és várd meg, amíg betölt.
   **Macen:** előbb készíts exportfájlt az Outlookból (lásd lent: [B/1) rész](#b1-exportfájl-készítése)).
3. **Kattints duplán** a letöltött fájlra (Macen előbb a `.zip`-re, majd a megjelenő
   `outlook-cimkinyero` fájlra jobb gombbal → **Megnyitás**). Ha figyelmeztetés jelenik meg, lásd
   lent az [A/1) rész](#a1-klasszikus-outlook-a-legtöbb-gépen-ez-van) 4. lépését (Windows) vagy a
   [B/2) rész](#b2-a-program-futtatása) 3. lépését (Mac).
4. Megjelenik egy menü. Írd be: **`1`** (Diagnosztika, adatok nélkül), és nyomj **Entert**.
   (Macen megkérdezi az exportfájlt is: írd be a sorszámát, vagy húzd az ablakra, és nyomj Entert.)
5. Várd meg, amíg kiírja: **„A jelentés ide mentve: … diagnosztika_….txt”**. A fájl az
   **Asztalon** van. Nyomj **Entert** a kilépéshez.
6. **Küldd vissza** ezt a `diagnosztika_….txt` fájlt annak, akitől a programot kaptad, emailben, csatolmányként.
   Nyugodtan belenézhetsz: nincs benne más email-címe, neve, se levéltárgy vagy levélszöveg.
7. **Várd meg a választ.** Csak ha azt kapod, hogy minden rendben:
   indítsd el újra a programot, és írd be: **`2`** (Próbakinyerés — egy fiók, csak az utolsó 7 nap).
   Válaszd ki a fiókot, és küldd el annak, akitől a programot kaptad, az Asztalra mentett `..._proba.xlsx` fájlt.
8. Ha a próbakinyerést is rendben találták: indítsd el újra, és írd be: **`3`** (Teljes kinyerés).
   Ennek a lépései lent, az [A)](#a-windows) (Windows) és [B)](#b-mac) (Mac) részben vannak.

---

## Mit csinál a program?

Ez a kis program kigyűjti egy kiválasztott Outlook-fiókod levelezéséből az email-címeket, és egy
Excelben megnyitható táblázatba menti őket.

**Mit ír a táblázatba?** Csak ennyit: email-cím, név, hányszor szerepelt, első és utolsó dátum,
milyen szerepben (feladó / címzett / másolat / névjegy), és melyik mappában.

**Mit NEM olvas és NEM ír ki?** A levelek szövegét, tárgyát és csatolmányait soha.

**Hová kerül az eredmény?** Csak a te gépedre (alapból az Asztalra). A program **semmit nem küld
az internetre**, nincs benne semmilyen adatküldés vagy statisztika-gyűjtés. A többi Outlook-fiókodhoz
nem nyúl, csak ahhoz, amelyiket kiválasztod.

A program a Beérkezett és az Elküldött mappát (az almappáikkal együtt), valamint a fiók Névjegyek
mappáját nézi át. A saját címeidet és a gépi címeket (pl. `noreply`, `mailer-daemon`, `postmaster`)
automatikusan kihagyja, és minden címet csak egyszer ír ki.

---

## Melyik részt olvasd?

- **Windows-os géped van** → [A) rész](#a-windows)
- **Mac-ed van** → [B) rész](#b-mac)

Nem tudod, melyik Outlookod van Windowson? Nézd meg az Outlook ablakának jobb felső sarkát: ha ott
egy **„Új Outlook”** kapcsoló van bekapcsolva, akkor az új Outlookot használod — ehhez lásd az
[A/2) részt](#a2-ha-az-uj-outlookot-hasznalod).

---

## A) Windows

### A/1) Klasszikus Outlook (a legtöbb gépen ez van)

1. Töltsd le az **`outlook-cimkinyero-windows.exe`** fájlt (lásd a „Letöltés” részt
   a leírás elején).
2. Indítsd el az Outlookot a szokásos módon, és várd meg, amíg betölt.
3. Kattints duplán a letöltött **`outlook-cimkinyero-windows.exe`** fájlra. (A menüben majd a
   **`3`**-ast válaszd: Teljes kinyerés.)
4. Ha kék ablak jelenik meg „A Windows megvédte a számítógépet” felirattal:
   kattints a **„További információ”** feliratra, majd a **„Futtatás mégis”** gombra.
   (Ez azért jelenik meg, mert a program nincs fizetős tanúsítvánnyal aláírva. Nem vírus.)
5. Megnyílik egy fekete ablak egy menüvel. Írd be: **`3`**, és nyomj **Entert**. Ezután kiírja az Outlookban beállított fiókjaidat, sorszámmal, például:
   ```
   1. Iroda  <iroda@...>
   2. Saját név  <nev@...>
   ```
6. Írd be annak a fióknak a **sorszámát**, amelyiket fel akarod dolgozni, és nyomj **Entert**.
   Ha kettőt is szeretnél egyszerre, írd így: `1,2`
7. A program megkérdezi, csak egy adott dátum utáni levelek kellenek-e. Ha mindegyik kell, csak
   nyomj **Entert**. Ha csak pl. 2023 eleje óta, írd be: `2023-01-01`, majd Enter.
8. Várj. Nagy postafióknál ez akár 10–30 perc is lehet; a program közben százalékban mutatja,
   hol tart. Ezalatt az Outlook használható, de lassabb lehet.
9. Ha az Outlook megkérdezi, hogy „Egy program megpróbál hozzáférni az e-mail címekhez…”:
   pipáld be a **„Hozzáférés engedélyezése”** lehetőséget, válaszd a leghosszabb időt
   (10 perc), és kattints az **Engedélyezés** gombra. Ha a feldolgozás tovább tart, a kérdés
   újra megjelenhet.
10. A végén kiírja: **„Kész.”**, és megnyitja a mappát, ahová a fájlt mentette (alapból az
    **Asztal**). A fájl neve így kezdődik: `email-cimek_...`
    - `.xlsx` → ezt nyisd meg Excellel (dupla kattintás)
    - `.csv` → ugyanaz a tartalom, egyszerű táblázat-formátumban (Excel ezt is megnyitja)
11. Nyomj **Entert** a kilépéshez (a fekete ablak bezárul).

### A/2) Ha az „új Outlookot” használod

Az új Outlook nem engedi, hogy más program olvassa. Két megoldás van:

1. **Visszaváltás a klasszikus Outlookra (ajánlott):** az Outlook jobb felső sarkában kapcsold ki
   az **„Új Outlook”** kapcsolót. Az Outlook újraindul a régi kinézettel. Ezután kövesd az
   [A/1) részt](#a1-klasszikus-outlook-a-legtöbb-gépen-ez-van). Utána nyugodtan visszakapcsolhatod.
   (Ha nincs ilyen kapcsoló, vagy a klasszikus Outlook nincs telepítve a gépen, szólj annak, akitől a programot kaptad.)
2. **Ha van Mac-ed is ugyanazzal a fiókkal:** ott készíts exportfájlt, lásd a [B) részt](#b-mac).

---

## B) Mac

A Mac-es Outlookból először egy **exportfájlt** kell készíteni (ez egy `.olm` végű fájl), és a
program ebből dolgozik.

### B/1) Exportfájl készítése

1. Nyisd meg az Outlookot.
2. A felső menüsorban kattints: **Fájl → Exportálás…** (régebbi Outlookban: **Eszközök → Exportálás**).
   Ha nem találod a menüpontot, az **Outlook** menüben kapcsold ki az **„Új Outlook”** lehetőséget,
   és próbáld újra.
3. Jelöld be a **Levelek** és a **Névjegyek** lehetőséget (a többi nem kell), majd **Folytatás**.
4. Mentsd el az **Asztalra** vagy a **Letöltések** mappába. Nagy fióknál ez eltarthat egy ideig.
   A kész fájl neve valami ilyesmi: `Outlook for Mac Archive.olm`

### B/2) A program futtatása

1. Töltsd le a géped típusának megfelelő fájlt:
   - Újabb Mac (Apple M1/M2/M3/M4 chip): **`outlook-cimkinyero-mac-arm64.zip`**
   - Régebbi, Intel processzoros Mac: **`outlook-cimkinyero-mac-intel.zip`**

   (Nem tudod, melyik? Bal felső sarok, Apple-menü (alma ikon) → **Erről a Macről** → „Chip” vagy „Processzor”.)
2. Kattints duplán a letöltött `.zip` fájlra. Megjelenik mellette egy **`outlook-cimkinyero`** nevű fájl.
3. Kattints rá a **jobb egérgombbal** (vagy Control + kattintás), és válaszd a **Megnyitás** menüpontot,
   majd a felugró ablakban újra **Megnyitás**.
   - Ha ehelyett csak annyit ír, hogy „nem nyitható meg”, és nincs Megnyitás gomb: nyisd meg a
     **Rendszerbeállítások → Adatvédelem és biztonság** oldalt, görgess le, és kattints a
     **„Megnyitás mégis”** gombra az `outlook-cimkinyero` mellett. Utána ismételd meg ezt a lépést.
   - (Ez azért kell, mert a program nincs fizetős Apple-tanúsítvánnyal aláírva. Nem vírus.)
4. Megnyílik egy Terminál-ablak egy menüvel. Írd be: **`3`** (Teljes kinyerés), és nyomj **Entert**.
   A program ezután megkeresi az Asztalon / Letöltésekben / Dokumentumokban
   lévő exportfájlokat, és sorszámmal kiírja őket. Írd be a sorszámot, és nyomj **Entert**.
   Ha nem találta meg: **húzd rá az egérrel** az `.olm` fájlt a Terminál-ablakra, és nyomj **Entert**.
5. Kiírja az exportban lévő fiókokat, sorszámmal. Írd be a kívánt fiók **sorszámát** (kettőt így: `1,2`),
   és nyomj **Entert**.
6. A dátum-kérdésnél nyomj **Entert**, ha minden levél kell (vagy írd be pl. `2023-01-01`).
7. Várd meg a **„Kész.”** feliratot. A program megnyitja a Findert az eredménnyel (alapból az **Asztalon**,
   `email-cimek_...` kezdetű `.xlsx` és `.csv` fájl).
8. Nyomj **Entert**, majd zárd be a Terminál-ablakot.

Ha a program azt írja, hogy nem ismerte fel a Beérkezett/Elküldött mappát, akkor minden mappát
átnézett, kivéve a Törölt elemeket, a Levélszemetet és a Piszkozatokat. Ez rendben van.

---

## Gyakori kérdések

**Hol a fájl?** Az Asztalon, `email-cimek_<fiók>_<dátum>.xlsx` és `.csv` néven.

**A CSV-ben minden egy oszlopban van.** Nyisd meg inkább az `.xlsx` fájlt.

**Mit jelentenek az oszlopok?**
`Előfordulás` = hány levélben szerepelt; `Szerep` = feladóként, címzettként, másolatban vagy a
névjegyek között szerepelt; `Forrás-mappák` = melyik mappákban találta.

**Valami hibát ír ki.** Fotózd le vagy másold ki a fekete ablak szövegét, és küldd el annak, akitől a programot kaptad.

---

## Haladóknak (parancssor)

```
outlook-cimkinyero --diagnose            (adatmentes diagnosztika, txt az Asztalra)
outlook-cimkinyero --trial               (egy fiók, utolsó 7 nap)
outlook-cimkinyero --list-accounts
outlook-cimkinyero --account iroda@example.com --since 2023-01-01 --output C:\Export
outlook-cimkinyero --olm "Outlook for Mac Archive.olm" --account example.com
outlook-cimkinyero --help
```

Python-ból is futtatható (Python 3.9+): `python3 outlook_cimkinyero.py` — az `.olm`-feldolgozás
csak a Python beépített könyvtárait használja; XLSX-hez `openpyxl`, Windows-Outlookhoz `pywin32` kell.

`.pst` fájlt a program közvetlenül nem olvas. Windowson a klasszikus Outlookban nyisd meg
(**Fájl → Megnyitás és exportálás → Outlook-adatfájl megnyitása**), és utána fiókként megjelenik a listában.

---

A kinyert lista marketingkampányhoz csak érvényes jogalappal (pl. a címzettek hozzájárulásával) használható.
