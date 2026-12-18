# iktatomd

Az iktatomd Word-dokumentumokat, PDF-fájlokat és e-maileket alakít át Markdown-formátumba. A program a fájl kiterjesztése alapján automatikusan kiválasztja a megfelelő átalakítási módot, és egyetlen fájl mellett teljes mappák feldolgozására is használható. Az átalakítás a saját gépen történik, külső szolgáltatások igénybevétele nélkül.

A program elsősorban a nyelvi modellekkel végzett munkához készült. A Markdown jól áttekinthető, könnyen feldolgozható formátum, amelyben a dokumentumok szövege és szerkezete a modellek számára is értelmezhető módon jeleníthető meg. Az iktatomd ezért nemcsak a szöveget alakítja át, hanem a Word-dokumentumok megjegyzéseit és változáskövetéssel rögzített módosításait, valamint az e-mailek csatolmányait és beágyazott leveleit is feldolgozza. Így ezek kinyeréséhez nincs szükség külön lépésekre a nyelvi modellel végzett munka során. Az így előállított szöveges fájlok anonimizálása is egyszerűbb lehet, mert a dokumentum tartalma és a hozzá tartozó kiegészítő információk egységes formátumban dolgozhatók fel.

A program parancssorból használható, de agentek munkafolyamataiba, például egy skillbe is beépíthető. Egységes formátumban teszi elérhetővé a különböző dokumentumok tartalmát, így az agent közvetlenül a feldolgozott szöveggel dolgozhat, anélkül hogy minden feladatnál külön kellene megoldania a fájlok beolvasását.

## Támogatott formátumok

**Word (.docx)**

A program a dokumentum szövegét és táblázatait a változáskövetéssel rögzített módosításokkal és a megjegyzésekkel együtt alakítja át. A beszúrások és a törlések a pandoc saját jelölésével jelennek meg, a módosítás szerzőjének és időpontjának feltüntetésével. A beszúrások például így szerepelnek:

```
[beszúrt szöveg]{.insertion author="Lektor" date="2026-12-01T10:00:00Z"}
```

A törléseket ugyanez a jelölés mutatja, `.deletion` megjelöléssel. A megjegyzések a szerzőjük és a dátumuk feltüntetésével, a hozzájuk tartozó válaszokkal együtt a Markdown-fájl végére kerülnek.

**PDF (.pdf)**

A program a PDF szövegrétegét dolgozza fel, és a címsorokat, valamint a felismert táblázatokat is igyekszik megőrizni Markdown-formátumban. Szkennelt, kizárólag képként tárolt PDF-ekből nem tud szöveget kinyerni, mivel nem végez OCR-t. Ilyen fájl esetén hibát jelez.

**E-mail (.eml, .msg)**

Minden e-mailből külön Markdown-fájl készül, amely tartalmazza a feladót, a címzetteket, a dátumot, a levél szövegét és a csatolmányok listáját. A csatolmányokat a program a levéllel azonos nevű mappába menti.

A csatolmányként érkező beágyazott leveleket is kibontja, mindegyiket saját mappába. A feldolgozás alapértelmezés szerint három szintig terjed.

## Telepítés

A program használatához Python 3.10 vagy újabb verzió szükséges. A Word-dokumentumok átalakításához a [pandoc](https://pandoc.org) telepítése is szükséges.

```bash
git clone https://github.com/faragotamas-ubui/iktatomd
cd iktatomd
pip install .
```

## Használat

```bash
iktatomd szerzodes.docx                # szerzodes.md a fájl mellé
iktatomd jelentes.pdf -o kimenet.md    # megadott kimeneti fájl
iktatomd level.eml                     # level.md és a level mappa a csatolmányokkal
iktatomd level.msg -a                  # a levél Word- és PDF-csatolmányait is átalakítja
iktatomd iratok                        # a mappa minden támogatott fájlja
iktatomd iratok kimenet -r             # alkönyvtárakkal együtt, külön kimeneti mappába
```

A program kihagyja azokat a fájlokat, amelyekhez már létezik Markdown-kimenet. Így ugyanaz a mappa többször is feldolgozható anélkül, hogy a korábban elkészült fájlokat újra létre kellene hozni. A `--force` kapcsolóval a meglévő kimeneti fájlok is újra elkészíthetők.

### Kapcsolók

| Kapcsoló | Leírás |
|---|---|
| `-o kimenet` | A kimenet helye. Egyetlen Word- vagy PDF-fájl esetén `.md` fájl is megadható, egyébként mappa. |
| `-r`, `--recursive` | Mappa feldolgozásakor az alkönyvtárakat is bejárja. |
| `-f`, `--force` | A már létező Markdown-fájlokat is újra elkészíti. |
| `-a`, `--attachments` | A levelek Word- és PDF-csatolmányait is átalakítja. A Markdown-fájl az eredeti csatolmány mellé kerül, például `szerzodes.pdf.md` néven. |
| `--max-depth N` | A beágyazott levelek feldolgozásának maximális mélysége. Az alapérték 3, az 1 csak a kiinduló levelet dolgozza fel. |
| `--engine` | A PDF-ek átalakításához használt eszköz: `pymupdf4llm` vagy `pdftotext`. |

Ha egy mappában több forrásfájlnak azonos az alapneve, például `ugy.eml` és `ugy.pdf`, a program a kimeneti fájlok nevébe a kiterjesztést is beilleszti (`ugy-eml.md` és `ugy-pdf.md`), hogy ne írják felül egymást.

## Függőségek

A PDF-ek átalakításához a program alapértelmezés szerint a [pymupdf4llm](https://github.com/pymupdf/pymupdf4llm) könyvtárat használja, amely AGPL-3.0 licenc alatt érhető el. Ha ez nincs telepítve, a gépen elérhető `pdftotext` programmal dolgozik, amely a szöveget egyszerű bekezdésekként adja vissza, a táblázatok szerkezetének megőrzése nélkül.

Az Outlook `.msg` fájljainak feldolgozásához az [extract-msg](https://pypi.org/project/extract-msg/) könyvtárat használja, amely GPL-3.0 licenc alatt érhető el. Az `.eml` fájlok feldolgozásához nincs szükség további külső könyvtárra.

## Licenc

Az iktatomd MIT licenc alatt érhető el.
