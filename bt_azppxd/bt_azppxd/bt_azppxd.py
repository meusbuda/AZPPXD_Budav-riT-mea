from pathlib import Path
from datetime import datetime
from threading import Lock
import os
import secrets
from flask import (
    Flask, render_template, request, session,
    redirect, url_for, render_template_string
)
from openpyxl import Workbook, load_workbook
from werkzeug.datastructures import MultiDict
app = Flask(__name__)
app.secret_key = secrets.token_hex(32)
app.config["MAX_CONTENT_LENGTH"] = 128 * 1024
ALAP = Path(__file__).resolve().parent
EXCEL = ALAP / "valaszok.xlsx"
MENTES_ZAR = Lock()
class BTKerdoiv:
    def __init__(self):
        self.kerdesek = []

    def bt_kerdes_hozzaadasa(self, kerdes):
        self.kerdesek.append(kerdes)
bt_kerdoiv = BTKerdoiv()
kerdesek = bt_kerdoiv.kerdesek
def bt_valasztas(azon, cim, opciok, maximum=None,
              egyeb=False, kizaro=None, kotelezo=True):
    tipus = "checkbox" if maximum is not None else "radio"
    if tipus == "radio":
        utmutato = "Egy válasz jelölhető."
    elif maximum == 99:
        utmutato = "Több válasz jelölhető."
    else:
        utmutato = f"Legfeljebb {maximum} válasz jelölhető."
    if not kotelezo:
        utmutato = "Opcionális. " + utmutato
    bt_kerdoiv.bt_kerdes_hozzaadasa({
        "id": azon,
        "cim": cim,
        "tipus": tipus,
        "opciok": opciok,
        "maximum": maximum,
        "egyeb": egyeb,
        "kizaro": kizaro or [],
        "kotelezo": kotelezo,
        "utmutato": utmutato,
    })
def skala(azon, cim, sorok, opciok):
    bt_kerdoiv.bt_kerdes_hozzaadasa({
        "id": azon,
        "cim": cim,
        "tipus": "skala",
        "sorok": sorok,
        "opciok": opciok,
        "kotelezo": True,
        "utmutato": "Soronként egy válasz jelölhető.",
    })
def szoveg(azon, cim):
    bt_kerdoiv.bt_kerdes_hozzaadasa({
        "id": azon,
        "cim": cim,
        "tipus": "szoveg",
        "kotelezo": False,
        "utmutato": "Opcionális, rövid szöveges válasz.",
    })
bt_valasztas(
    1,
    "Mióta dolgozol banki értékesítési területen?",
    [
        "Kevesebb mint 1 éve",
        "Legalább 1 éve, de kevesebb mint 3 éve",
        "Legalább 3 éve, de kevesebb mint 5 éve",
        "Legalább 5 éve, de kevesebb mint 10 éve",
        "Legalább 10 éve, de kevesebb mint 20 éve",
        "Legalább 20 éve",
        "Jelenleg nem dolgozom, és korábban sem dolgoztam ezen a területen",
    ],
)
bt_valasztas(
    2,
    "Melyik banki értékesítési területen dolgozol jelenleg, "
    "vagy dolgoztál legutóbb?",
    [
        "Lakossági termékek értékesítése",
        "Vállalkozási/vállalati termékek értékesítése",
        "Lakossági és vállalkozási/vállalati termékek értékesítése egyaránt",
        "Egyéb banki értékesítési terület",
        "Nem dolgoztam banki értékesítési területen",
    ],
)
skala(
    3,
    "Mennyire érzed magad magabiztosnak az alábbi feladatokban?",
    [
        "Vállalkozás alapadatainak és tevékenységének áttekintése",
        "Éves beszámoló értelmezése",
        "Főkönyvi kivonat értelmezése",
        "Pénzügyi mutatók értelmezése",
        "Pénzügyi adatok alapján ügyféligények felismerése",
        "Az ügyféligényekhez illeszkedő banki termékek azonosítása",
    ],
    [
        "1 – Egyáltalán nem",
        "2 – Inkább nem",
        "3 – Közepesen",
        "4 – Inkább igen",
        "5 – Teljes mértékben",
        "Nem releváns / nincs tapasztalatom",
    ],
)
bt_valasztas(
    4,
    "Mely tevékenységek jelentik számodra a legnagyobb "
    "nehézséget egy vállalati ügyfél megismerése során?",
    [
        "Megbízható, naprakész cégadatok összegyűjtése",
        "A különböző forrásokból származó adatok összevetése",
        "Beszámoló és főkönyvi kivonat értelmezése",
        "Pénzügyi mutatók kiszámítása és értelmezése",
        "Kockázatok, kedvezőtlen változások felismerése",
        "Ügyféligények és fejlesztési tervek feltárása",
        "Lehetséges értékesítési irányok meghatározása",
        "Ügyféltalálkozóra való felkészülés",
        "Nem tapasztalok jelentős nehézséget",
        "Nincs ilyen tapasztalatom",
        "Egyéb",
    ],
    maximum=3,
    egyeb=True,
    kizaro=[
        "Nem tapasztalok jelentős nehézséget",
        "Nincs ilyen tapasztalatom",
    ],
)

bt_valasztas(
    5,
    "Átlagosan mennyi időt fordítasz egy vállalkozás előzetes "
    "megismerésére és az ügyféltalálkozóra való felkészülésre?",
    [
        "Kevesebb mint 15 perc",
        "15–30 perc",
        "31–60 perc",
        "61–120 perc",
        "Több mint 120 perc",
        "Nem végzek ilyen feladatot",
        "Nem tudom megbecsülni",
    ],
)
kerdesek[-1]["utmutato"] = (
    "A cégadatok és a rendelkezésre álló pénzügyi információk "
    "áttekintését is számítsd bele. Egy válasz jelölhető."
)

bt_valasztas(
    6,
    "Milyen forrásokat vagy eszközöket használsz jelenleg ehhez a munkához?",
    [
        "Belső banki rendszerek, CRM",
        "Külső céginformációs adatbázisok",
        "Nyilvános cégnyilvántartások, közzétett beszámolók",
        "Az ügyféltől bekért dokumentumok",
        "Excel vagy saját számítási táblázat",
        "Belső termékleírások, szabályzatok",
        "Kollégák vagy szakértők segítsége",
        "Mesterséges intelligencián alapuló eszköz",
        "Nem használok ilyen forrást vagy eszközt",
        "Egyéb",
    ],
    maximum=99,
    egyeb=True,
    kizaro=["Nem használok ilyen forrást vagy eszközt"],
)
skala(
    7,
    "Mennyire tartanád hasznosnak az alábbi funkciókat a saját munkádban?",
    [
        "Cégadatok lekérdezése adószám alapján",
        "Több év pénzügyi adatainak összehasonlítása",
        "Pénzügyi mutatók automatikus kiszámítása",
        "A pénzügyi helyzet rövid, közérthető összefoglalása",
        "Hiányzó, elavult vagy ellentmondó adatok jelzése",
        "Lehetséges banki termékek és értékesítési irányok "
        "megjelenítése, indoklással",
        "Ügyféltalálkozóhoz javasolt kérdések összeállítása",
        "Pénzügyi fogalmak és összefüggések helyben elérhető magyarázata",
        "Ügyféltalálkozóra készített összefoglaló exportálása",
    ],
    [
        "1 – Egyáltalán nem hasznos",
        "2 – Inkább nem hasznos",
        "3 – Közepesen hasznos",
        "4 – Inkább hasznos",
        "5 – Nagyon hasznos",
        "Nem tudom megítélni / nem releváns",
    ],
)

bt_valasztas(
    8,
    "Melyik 3 funkció kerüljön be mindenképpen az alkalmazás első változatába?",
    [
        "Cégadatok lekérdezése",
        "Többéves pénzügyi összehasonlítás",
        "Pénzügyi mutatók kiszámítása",
        "Szöveges pénzügyi összefoglaló",
        "Adatminőségi figyelmeztetések",
        "Indokolt termék- és értékesítési javaslatok",
        "Ügyféltalálkozóhoz javasolt kérdések",
        "Oktatási magyarázatok",
        "Exportálható összefoglaló",
        "Egyiket sem tartom szükségesnek",
    ],
    maximum=3,
    kizaro=["Egyiket sem tartom szükségesnek"],
)

bt_valasztas(
    9,
    "Mely kiegészítő információk bevonását tartanád a "
    "legfontosabbnak az éves beszámoló adatain túl?",
    [
        "Évközi főkönyvi kivonat",
        "Üzleti terv és pénzügyi előrejelzés",
        "Tervezett beruházások, fejlesztések",
        "Meglévő hitelek és törlesztési kötelezettségek",
        "Számlaforgalom és pénzforgalmi szokások",
        "Vevői és szállítói követelések, tartozások",
        "Szezonalitás és ágazati sajátosságok",
        "Az ügyfél által megfogalmazott célok, finanszírozási igények",
        "Nem tudom megítélni",
        "Egyéb",
    ],
    maximum=3,
    egyeb=True,
    kizaro=["Nem tudom megítélni"],
)
bt_valasztas(
    10,
    "Milyen módon lenne számodra megfelelő a kiegészítő adatok bevitele?",
    [
        "Rövid, kézzel kitölthető adatlap",
        "Excel- vagy CSV-fájl feltöltése",
        "PDF-dokumentum feltöltése, a felismert adatok ellenőrzésével",
        "Adatátvétel meglévő rendszerekből, megfelelő jogosultsággal",
        "Nem szeretnék kiegészítő adatokat megadni",
        "Nem tudom megítélni",
    ],
    maximum=2,
    kizaro=[
        "Nem szeretnék kiegészítő adatokat megadni",
        "Nem tudom megítélni",
    ],
)

bt_valasztas(
    11,
    "Milyen segítséget igényelnél leginkább a pénzügyi "
    "elemzéshez és a szakmai fejlődéshez?",
    [
        "Pénzügyi fogalmak rövid magyarázata",
        "Mutatók képlete és számítási példája",
        "A mutatók értelmezése konkrét vállalkozás adatain",
        "Az elemzés lépésein végigvezető útmutató",
        "Gyakorlati esettanulmányok",
        "Rövid önellenőrző kérdések, visszajelzéssel",
        "Ügyféligényekhez kapcsolódó termékismereti példák",
        "Saját kérdés feltevésének lehetősége",
        "Nem igényelnék oktatási segítséget",
        "Egyéb",
    ],
    maximum=3,
    egyeb=True,
    kizaro=["Nem igényelnék oktatási segítséget"],
)

skala(
    12,
    "Mennyire lennél nyitott arra, hogy az alkalmazás "
    "mesterséges intelligenciát használjon az alábbi feladatokra?",
    [
        "Pénzügyi adatok szöveges összefoglalása",
        "Pénzügyi fogalmak és összefüggések magyarázata",
        "Ügyféltalálkozóhoz kérdések javaslata",
        "Lehetséges értékesítési irányok ajánlása",
    ],
    [
        "1 – Egyáltalán nem lennék nyitott",
        "2 – Inkább nem",
        "3 – Bizonytalan vagyok",
        "4 – Inkább igen",
        "5 – Teljes mértékben",
        "Nem tudom megítélni",
    ],
)

bt_valasztas(
    13,
    "Mely feltételeket tartanád a legfontosabbnak ahhoz, hogy "
    "használni tudd az alkalmazás elemzéseit és javaslatait?",
    [
        "Az adatok forrásának és frissességének feltüntetése",
        "A számítások és a javaslatok indoklásának megjelenítése",
        "A bizonytalanságok és hiányzó adatok egyértelmű jelzése",
        "A felismert vagy bevitt adatok javíthatósága",
        "Az eredmények ügyintézői ellenőrzése, jóváhagyása",
        "Banki adatvédelmi és információbiztonsági elvárások teljesítése",
        "Szakmailag ellenőrzött oktatási tartalom",
        "Egyéb",
    ],
    maximum=3,
    egyeb=True,
)

bt_valasztas(
    14,
    "Milyen aggályaid lennének az alkalmazás használatával kapcsolatban?",
    [
        "Hibás vagy elavult adatok",
        "Téves elemzések vagy termékjavaslatok",
        "Bizalmas adatok kezelése",
        "Túlzott ráhagyatkozás az automatikus eredményekre",
        "Többlet-adminisztráció",
        "Nehézkes illeszkedés a meglévő munkafolyamatokhoz",
        "Bonyolult kezelhetőség",
        "Nincs különösebb aggályom",
        "Nem tudom megítélni",
        "Egyéb",
    ],
    maximum=3,
    egyeb=True,
    kizaro=["Nincs különösebb aggályom", "Nem tudom megítélni"],
)

skala(
    15,
    "Mennyire fontosak számodra az alábbi felületi megoldások?",
    [
        "Rövid áttekintő oldal a legfontosabb adatokkal",
        "Részletes adatok fokozatos megnyitása",
        "Grafikonok és időbeli összehasonlítások",
        "Jól olvasható, szemkímélő megjelenés",
        "A magyarázatok elérése közvetlenül az adott adat mellett",
        "Az ügyfélmegismerés lépésein végigvezető munkafolyamat",
    ],
    [
        "1 – Egyáltalán nem fontos",
        "2 – Inkább nem fontos",
        "3 – Közepesen fontos",
        "4 – Inkább fontos",
        "5 – Nagyon fontos",
        "Nem tudom megítélni",
    ],
)
szoveg(
    16,
    "Van olyan további funkció, elvárás vagy javaslat, "
    "amelyet fontosnak tartasz?",
)


def ellenorzes(adatok):
    hibak = []

    for k in kerdesek:
        nev = f"q{k['id']}"
        elotag = f"{k['id']}. kérdés: "

        if k["tipus"] == "skala":
            for sorszam, sor in enumerate(k["sorok"], 1):
                ertekek = adatok.getlist(f"{nev}_{sorszam}")
                if len(ertekek) != 1 or ertekek[0] not in k["opciok"]:
                    hibak.append(elotag + f"válassz ennél a sornál: {sor}.")
            continue

        if k["tipus"] == "szoveg":
            if len(adatok.get(nev, "")) > 2000:
                hibak.append(elotag + "legfeljebb 2000 karakter írható.")
            continue

        valaszok = adatok.getlist(nev)

        if k["kotelezo"] and not valaszok:
            hibak.append(elotag + "jelölj meg legalább egy választ.")
            continue

        if any(v not in k["opciok"] for v in valaszok):
            hibak.append(elotag + "érvénytelen válasz.")

        if len(valaszok) != len(set(valaszok)):
            hibak.append(elotag + "ismétlődő válasz.")

        if k["tipus"] == "radio" and len(valaszok) > 1:
            hibak.append(elotag + "csak egy válasz jelölhető.")

        if k["tipus"] == "checkbox":
            if len(valaszok) > k["maximum"]:
                hibak.append(
                    elotag + f"legfeljebb {k['maximum']} válasz jelölhető."
                )

            if len(valaszok) > 1 and any(
                v in k["kizaro"] for v in valaszok
            ):
                hibak.append(
                    elotag + "a „nem”, „nincs” vagy „nem tudom” "
                    "jellegű választ önmagában jelöld."
                )

        if k.get("egyeb"):
            egyeb = adatok.get(nev + "_egyeb", "").strip()

            if "Egyéb" in valaszok and not egyeb:
                hibak.append(elotag + "írd be az egyéb válaszodat.")

            if egyeb and "Egyéb" not in valaszok:
                hibak.append(elotag + "jelöld az Egyéb lehetőséget is.")

            if len(egyeb) > 500:
                hibak.append(elotag + "az egyéb válasz legfeljebb 500 karakter.")
    return hibak
def excel_sor(adatok, tema, token):
    fejlec = ["Beküldés azonosító", "Beküldés ideje", "Megjelenés"]
    sor = [token, datetime.now().isoformat(timespec="seconds"), tema]
    for k in kerdesek:
        nev = f"q{k['id']}"
        cim = f"{k['id']}. {k['cim']}"

        if k["tipus"] == "skala":
            for sorszam, feladat in enumerate(k["sorok"], 1):
                fejlec.append(cim + " – " + feladat)
                sor.append(adatok.get(f"{nev}_{sorszam}", ""))

        elif k["tipus"] == "checkbox":
            for opcio in k["opciok"]:
                fejlec.append(cim + " – " + opcio)
                sor.append(1 if opcio in adatok.getlist(nev) else 0)

        else:
            fejlec.append(cim)
            sor.append(adatok.get(nev, "").strip())

        if k.get("egyeb"):
            fejlec.append(cim + " – Egyéb szövege")
            sor.append(adatok.get(nev + "_egyeb", "").strip())

    return fejlec, sor


def mentes(adatok, tema, token):
    fejlec, sor = excel_sor(adatok, tema, token)

    with MENTES_ZAR:
        if EXCEL.exists():
            munkafuzet = load_workbook(EXCEL)
            lap = munkafuzet.active

            tenyleges = [c.value for c in lap[1]]
            if tenyleges != fejlec:
                munkafuzet.close()
                raise ValueError("Az Excel oszlopai eltérnek a kérdőívtől.")

            # Ugyanazt a beküldést ne tároljuk kétszer.
            if any(
                ertek == token
                for (ertek,) in lap.iter_rows(
                    min_row=2, max_col=1, values_only=True
                )
            ):
                munkafuzet.close()
                return
        else:
            munkafuzet = Workbook()
            lap = munkafuzet.active
            lap.title = "Válaszok"
            lap.append(fejlec)
            lap.freeze_panes = "D2"

        kovetkezo = lap.max_row + 1

        for oszlop, ertek in enumerate(sor, 1):
            cella = lap.cell(kovetkezo, oszlop)
            cella.value = ertek

            # A szöveges válaszokat Excel-képlet helyett szövegként tároljuk.
            if isinstance(ertek, str):
                cella.data_type = "s"

        lap.auto_filter.ref = lap.dimensions

        atmeneti = EXCEL.with_name("valaszok_atmeneti.xlsx")

        try:
            munkafuzet.save(atmeneti)
            os.replace(atmeneti, EXCEL)
        finally:
            munkafuzet.close()
            if atmeneti.exists():
                atmeneti.unlink()


@app.route("/")
def kezdo():
    return render_template("index.html")


@app.route("/kerdoiv", methods=["GET", "POST"])
def kerdoiv():
    tema = request.args.get("tema", "pasztell")
    if tema not in {"sotet", "pasztell", "szines"}:
        tema = "pasztell"

    hibak = []
    adatok = MultiDict()

    if request.method == "GET":
        if "token" not in session:
            session["token"] = secrets.token_hex(24)

    else:
        adatok = request.form
        token = adatok.get("token", "")

        if not token or token != session.get("token"):
            hibak.append(
                "A beküldési munkamenet lejárt. "
                "A válaszaid megmaradtak az oldalon; küldd be újra."
            )
            session["token"] = secrets.token_hex(24)
        else:
            hibak = ellenorzes(adatok)

            if not hibak:
                try:
                    mentes(adatok, tema, token)
                except PermissionError:
                    hibak.append(
                        "Nem sikerült menteni. Ha a valaszok.xlsx "
                        "meg van nyitva Excelben, zárd be, majd "
                        "próbáld meg újra a beküldést."
                    )
                except Exception:
                    app.logger.exception("Excel-mentési hiba")
                    hibak.append(
                        "A mentés nem sikerült. A válaszaid még "
                        "itt vannak; a részletek a konzolablakban láthatók."
                    )
                else:
                    session.pop("token", None)
                    session["sikeres"] = True
                    return redirect(url_for("koszonet"))

    return render_template(
        "kerdoiv.html",
        tema=tema,
        kerdesek=kerdesek,
        valaszok=adatok,
        hibak=hibak,
        token=session["token"],
    )
@app.route("/koszonet")
def koszonet():
    if not session.get("sikeres"):
        return redirect(url_for("kezdo"))
    return render_template_string("""
        <!DOCTYPE html>
        <html lang="hu">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport"
                  content="width=device-width, initial-scale=1">
            <title>Köszönöm a kitöltést!</title>
        </head>
        <body style="font-family:Arial,sans-serif;
                     background:#eef4ec;color:#253044;
                     padding:40px;line-height:1.6;">
            <h1>Köszönöm a kitöltést!</h1>
            <p>A válaszokat sikeresen elmentettük.</p>
            <p>Köszönöm, hogy segítetted a szakdolgozatomat
               és az alkalmazás megtervezését!</p>
            <a href="{{ url_for('kezdo') }}">Vissza a kezdőoldalra</a>
        </body>
        </html>
    """)
if __name__ == "__main__":
    app.run(debug=True, use_reloader=False)