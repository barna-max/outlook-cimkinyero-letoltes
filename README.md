# Outlook-címkinyerő

## Letöltés

Kattints a gépednek megfelelő linkre (a letöltés azonnal indul):

- **Windows:** [outlook-cimkinyero-windows.exe](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-windows.exe)
- **Mac, újabb (Apple M1/M2/M3/M4 chip):** [outlook-cimkinyero-mac-arm64.zip](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-mac-arm64.zip)
- **Mac, régebbi (Intel processzor):** [outlook-cimkinyero-mac-intel.zip](https://github.com/barna-max/outlook-cimkinyero-letoltes/releases/latest/download/outlook-cimkinyero-mac-intel.zip)

(Nem tudod, milyen Maced van? Bal felső sarok, alma ikon → **Erről a Macről** → „Chip” vagy „Processzor”.)

---

## Használat — Windows

1. Indítsd el az **Outlookot**, és várd meg, amíg betölt.
2. Kattints duplán a letöltött **`outlook-cimkinyero-windows.exe`** fájlra.
3. Ha kék ablak jelenik meg („A Windows megvédte a számítógépet”): kattints a **„További információ”**
   feliratra, majd a **„Futtatás mégis”** gombra. (A program nincs fizetős tanúsítvánnyal aláírva. Nem vírus.)
4. A program először **magától ellenőrzi** a gépet (ehhez nem olvas ki adatot).
   - Ha **hibát** ír ki: a részleteket egy `diagnosztika_….txt` fájlba menti az **Asztalra**.
     Ezt a fájlt küldd vissza annak, akitől a programot kaptad, majd nyomj **Entert** a kilépéshez.
5. Ha minden rendben, kiírja a fiókjaidat sorszámmal, például: `1. nev@ceg.hu  (Exchange)`.
   Írd be a kívánt fiók **sorszámát**, és nyomj **Entert**.
6. Várj, amíg végez. Nagy postafióknál ez akár fél óra is lehet; közben százalékban mutatja, hol tart.
   - Ha az Outlook megkérdezi, hogy „Egy program megpróbál hozzáférni az e-mail címekhez…”:
     pipáld be a **„Hozzáférés engedélyezése”** lehetőséget, válaszd a **10 percet**, és kattints az
     **Engedélyezés** gombra. Hosszabb futásnál a kérdés újra megjelenhet.
7. A végén kiírja, **hány címet talált**, és **hová mentette** a táblázatot (az **Asztalra**,
   `email-cimek_<fiók>_<dátum>.xlsx` néven). Ezt nyisd meg Excellel.
8. Megkérdezi: **„Kérsz még egy fiókot? (i/n)”**. Írj **`i`**-t, ha egy másik fiókot is szeretnél
   (vissza az 5. lépéshez), vagy **`n`**-t, ha végeztél. Utána nyomj **Entert** a kilépéshez.

**Ha az „új Outlookot” használod** (jobb felső sarokban bekapcsolt „Új Outlook” kapcsoló), a program
ezt jelzi. Kapcsold ki az „Új Outlook” kapcsolót, várd meg, amíg a klasszikus Outlook elindul, és
futtasd újra a programot. (Ha nincs ilyen kapcsoló, küldd vissza a diagnosztika-fájlt.)

---

## Használat — Mac

**Előtte: exportfájl készítése az Outlookból**

1. Nyisd meg az Outlookot. Menü: **Fájl → Exportálás…** (régebbi Outlookban: **Eszközök → Exportálás**).
   Ha nincs ilyen menüpont, az **Outlook** menüben kapcsold ki az **„Új Outlook”** lehetőséget.
2. Jelöld be a **Levelek** és a **Névjegyek** lehetőséget, majd **Folytatás**.
3. Mentsd az **Asztalra**. A fájl neve `….olm` végű lesz. Nagy fióknál ez eltarthat egy ideig.

**A program futtatása**

1. Kattints duplán a letöltött `.zip` fájlra. Megjelenik egy **`outlook-cimkinyero`** nevű fájl.
2. Kattints rá **jobb egérgombbal** (vagy Control + kattintás) → **Megnyitás** → a felugró ablakban
   újra **Megnyitás**.
   - Ha nincs Megnyitás gomb: **Rendszerbeállítások → Adatvédelem és biztonság** → görgess le →
     **„Megnyitás mégis”**. Utána ismételd meg ezt a lépést. (A program nincs fizetős Apple-tanúsítvánnyal
     aláírva. Nem vírus.)
3. Megnyílik egy Terminál-ablak. Írd be a felkínált exportfájl **sorszámát**, vagy **húzd rá az ablakra**
   az `.olm` fájlt, és nyomj **Entert**.
4. A program **ellenőrzi** a fájlt (ehhez nem olvas ki adatot). Ha hibát talál, egy `diagnosztika_….txt`
   fájlt ment az Asztalra — ezt küldd vissza annak, akitől a programot kaptad.
5. Ha az exportban több fiók van, írd be a kívánt fiók **sorszámát**, és nyomj **Entert**.
6. A végén kiírja, **hány címet talált**, és **hová mentette** a táblázatot (az **Asztalra**,
   `email-cimek_….xlsx`).
7. **„Kérsz még egy fájlt vagy fiókot? (i/n)”**: `i` = újra a 3. lépéstől, `n` = vége.
   Utána nyomj **Entert**, és zárd be az ablakot.

---

## Mit csinál a program?

- A kiválasztott fiók **összes levelezési mappáját** (almappákkal együtt, a Levélszemét kivételével) és a
  **Névjegyek** mappát nézi át.
- A táblázatba csak ennyi kerül: email-cím, név, hányszor szerepelt, első és utolsó dátum, szerep
  (feladó / címzett / másolat / névjegy), mappa.
- A levelek **szövegét, tárgyát és csatolmányait soha nem olvassa**.
- A saját címeidet és a gépi címeket (pl. `noreply`, `mailer-daemon`, `postmaster`) kihagyja, és minden
  címet csak egyszer ír ki.
- Az eredmény **csak a te gépeden** marad. A program **semmit nem küld az internetre**.
- Ha kinyerés közben hiba történik, egy `hibanaplo_….txt` fájlt ment az Asztalra (személyes adat nélkül) —
  ezt is küldd vissza annak, akitől a programot kaptad.

**A CSV-ben minden egy oszlopban van?** Nyisd meg inkább az `.xlsx` fájlt.

---

## Támogatáshoz (parancssor)

```
outlook-cimkinyero --diagnose                 (csak ellenőrzés, txt az Asztalra)
outlook-cimkinyero --list-accounts
outlook-cimkinyero --account nev@example.com --since 2023-01-01 --output C:\Export
outlook-cimkinyero --olm "Outlook for Mac Archive.olm" --account example.com
outlook-cimkinyero --inbox-sent               (csak Beérkezett + Elküldött)
outlook-cimkinyero --help
```

Python-ból is futtatható (Python 3.9+): `python3 outlook_cimkinyero.py`. Az `.olm`-feldolgozás csak a
Python beépített könyvtárait használja; XLSX-hez `openpyxl`, Windows-Outlookhoz `pywin32` kell.
`.pst` fájlt a program közvetlenül nem olvas; Windowson nyisd meg a klasszikus Outlookban
(**Fájl → Megnyitás és exportálás → Outlook-adatfájl megnyitása**), és fiókként megjelenik a listában.

---

A kinyert lista marketingkampányhoz csak érvényes jogalappal (pl. a címzettek hozzájárulásával) használható.
