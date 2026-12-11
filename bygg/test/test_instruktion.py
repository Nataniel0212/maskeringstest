"""Prov för texterna i paketet: README.md (= LAS_MIG), LAS_MIG.pdf, FACIT.md och BEROENDEN.md.

Proven är en faktakontroll, inte en stavningskontroll:

* inga interna hänvisningar (byggets egna anteckningar, beslut och genomgångar, sökvägar på
  byggdatorn) i någon textfil i paketet: kod, prov, texter och rapporter
* README: första stycket säger vem som gjort paketet och att vi har intresse i utfallet, kontakten
  finns; antalet fall stämmer med facit; tabellen över referensresultaten
  stämmer med rapport.json i varje referensmapp; varje rapportutdrag står ordagrant i den
  rapport.txt det sägs komma ur; varje flagga i ett anrop av kontrollera.py finns i kontrollen
* LAS_MIG.pdf är gjord ur just den README.md som ligger i paketet (README:s SHA-256 står i PDF:en),
  och HTML:en som skrivs ut har inga relativa länkar (de blir sökvägar på byggdatorn i PDF:en)
* FACIT.md: ett avsnitt per fall med facits titel, filnamn och uppgifter, arbetsflöde, verktyg,
  var uppgiften finns och en mening om risken; tabellen över resultaten stämmer med rapport.json;
  urvalet med skäl; inga hänvisningar till kapitel eller paragraf (de är inte kontrollerade mot
  lagtexten)
* BEROENDEN.md: varje paket i låsfilerna (kontroll/requirements.txt och requirements-lock.txt),
  med den låsta versionen och den licens som paketets egen metadata anger (prövas när den låsta
  versionen är installerad)
"""
from __future__ import annotations

import hashlib
import importlib.metadata
import json
import re
import sys
from pathlib import Path

import pytest
from packaging.utils import canonicalize_name
from pypdf import PdfReader

BYGG = Path(__file__).resolve().parents[1]
REPO = BYGG.parent
KONTROLL = REPO / "kontroll"
REFERENS = REPO / "referens"
if str(KONTROLL) not in sys.path:
    sys.path.insert(0, str(KONTROLL))

import kontrollera as k  # noqa: E402
import ladda_ner_wheels as lw  # noqa: E402
import las_mig_pdf  # noqa: E402
import sha256sums  # noqa: E402

FACIT = json.loads((KONTROLL / "facit.json").read_text(encoding="utf-8"))
README = REPO / "README.md"
LAS = REPO / "requirements-lock.txt"
# Sådant som hör till arbetet med paketet och inte till paketet: hänvisningar till byggets egna
# anteckningar, beslut och genomgångar, och sökvägar på byggdatorn. Orden sätts ihop av delar, så att
# den här filen inte hittar sig själv. Skiftläget räknas ("Planen för ..." är text i ett testfall).
INTERNA_ORD = ["Rul" + "ing", r"\bTa" + r"sk \d", "gransk" + r"ning \d", "gransk" + "ningen av",
               "gransk" + "arens", "gransk" + "aren", r"\bso" + r"nd\b", "so" + "nd_", "logg" + "bok",
               "privera" + "-minne", "red" + "acta", r"\bpla" + r"nen\b", r"\bdesi" + r"gnen\b",
               r"\bbrie" + r"fen\b", r"\bspe" + r"cen\b", r"\.super" + "powers"]
INTERNT = re.compile("|".join(INTERNA_ORD + [r"(?i:[a-z]:[\\/]users[\\/])"]))
# Filerna som söks: all text i paketet utom tredjepartspaketen i kontroll/wheels/.
TEXTFILER = (".py", ".md", ".txt", ".json", ".in", ".toml", ".yml")
TEXTNAMN = {"Dockerfile", ".gitignore", ".dockerignore", ".gitattributes", "LICENSE", "SHA256SUMS"}
UTFALLSKOLUMNER = {"rent": "RENT", "syns": "SYNS", "dold men kvar": "DOLD", "delvis kvar": "DELVIS",
                   "ingen utfil": "INGEN_UTFIL", "kan ej läsas": "KAN_EJ_LASAS", "omätt": "OMATT"}


def text(namn: str) -> str:
    return (REPO / namn).read_text(encoding="utf-8")


def stycken(md: str) -> list[str]:
    """Styckena i en markdown-text, utan rubriker och kodblock."""
    md = re.sub(r"```.*?```", "", md, flags=re.S)
    return [s.strip() for s in re.split(r"\n\s*\n", md) if s.strip() and not s.lstrip().startswith("#")]


# ---------------------------------------------------------------------------
# README
# ---------------------------------------------------------------------------

def test_readme_titel_och_forsta_stycket():
    md = text("README.md")
    assert md.splitlines()[0] == "# Testfiler för maskering av PDF och Word"
    forsta = stycken(md)[0]
    for ord_ in ("Privera", "Itha AB", "intresse"):
        assert ord_ in forsta, ord_
    assert "support@privera.se" in md


def paketets_textfiler() -> list[str]:
    """Paketets textfiler (i git-repot git-filerna, i en uppackad zip-fil alla), utom kontroll/wheels/."""
    return [f for f in sha256sums.paketets_filer(REPO) if not f.startswith("kontroll/wheels/")
            and (f.endswith(TEXTFILER) or f.rsplit("/", 1)[-1] in TEXTNAMN)]


def test_inga_interna_hanvisningar():
    """Ingen fil i paketet (kod, prov, texter, rapporter) hänvisar till byggets egna anteckningar,
    beslut eller genomgångar, som inte följer med: skälet ska stå i klartext."""
    filer = paketets_textfiler()
    assert {"README.md", "kontroll/kontrollera.py", "bygg/test/test_pdf_fall.py", "FRYST.txt"} <= set(filer)
    traffar = []
    for fil in filer:
        for nr, rad in enumerate((REPO / fil).read_text(encoding="utf-8").splitlines(), 1):
            traffar += [f"{fil}:{nr}: {t[0]}" for t in INTERNT.finditer(rad)]
    assert not traffar, "\n".join(traffar)


@pytest.mark.parametrize("planterat", ["se Rul" + "ing 25", "efter Ta" + "sk 5", "gransk" + "ning 2 av",
                                       "i gransk" + "ningen av koden", "gransk" + "arens fynd", "so" + "nd G",
                                       "so" + "nd_skev.py", "logg" + "boken", "privera" + "-minne/huvud_ai",
                                       "red" + "acta-fri", "se pla" + "nen", "enligt desi" + "gnen",
                                       "C:\\" + "Users\\nagon", "c:/" + "users/nagon",
                                       ".super" + "powers/logg.md"])
def test_interna_hanvisningar_falls(planterat):
    """Negativkontroll: varje sorts hänvisning fälls av mönstret."""
    assert INTERNT.search(f"En mening {planterat} i en kommentar."), planterat


def test_readme_antal_fall():
    md = text("README.md")
    assert len(FACIT["fall"]) == 19
    assert "19 testfiler" in md
    pdf = sum(f["fil"].endswith(".pdf") for f in FACIT["fall"].values())
    assert f"{pdf} PDF-filer och {19 - pdf} Word-filer" in md


def referenstabell(md: str) -> dict[str, dict[str, int]]:
    """Tabellen som börjar med "| Referensmapp |": mapp → antal fall per utfall."""
    rader = [r for r in md.splitlines() if r.startswith("|")]
    start = next(i for i, r in enumerate(rader) if r.startswith("| Referensmapp |"))
    rubriker = [c.strip() for c in rader[start].strip("|").split("|")]
    ut = {}
    for rad in rader[start + 2:]:
        celler = [c.strip() for c in rad.strip("|").split("|")]
        if not celler[0].startswith("`"):
            break
        ut[celler[0].strip("`")] = {UTFALLSKOLUMNER[r]: int(c) for r, c in zip(rubriker[1:], celler[1:])}
    return ut


def test_readme_referenstabellen_stammer_med_rapporterna():
    tabell = referenstabell(text("README.md"))
    assert sorted(tabell) == sorted(p.name for p in REFERENS.iterdir())
    for mapp, antal in tabell.items():
        rapport = json.loads((REFERENS / mapp / "rapport.json").read_text(encoding="utf-8"))
        utfall = [f["resultat"][mapp]["utfall"] for f in rapport["fall"].values()]
        assert sum(antal.values()) == len(utfall) == 19, mapp
        for kod, n in antal.items():
            assert utfall.count(kod) == n, (mapp, kod)


def test_readme_rapportutdragen_ar_ordagranna():
    """Varje kodblock efter en rad "Ur `referens/<mapp>/rapport.txt`" står ordagrant i den filen."""
    md = text("README.md")
    utdrag = re.findall(r"^Ur `(referens/[^`]+/rapport\.txt)`[^\n]*\n\s*\n?```text\n(.*?)\n```", md, flags=re.S | re.M)
    assert len(utdrag) >= 2
    for fil, block in utdrag:
        assert block in (REPO / fil).read_text(encoding="utf-8"), fil


def test_readme_flaggorna_finns_i_kontrollen():
    md = text("README.md")
    flaggor = {a for a in k.argumenttolk()._option_string_actions if a.startswith("--")}
    anvanda = set()
    for rad in md.splitlines():
        if "kontrollera.py" in rad:
            anvanda |= set(re.findall(r"(?<![\w-])--[a-z][a-z-]*", rad))
    assert anvanda, "inget anrop av kontrollera.py"
    assert anvanda <= flaggor, anvanda - flaggor
    for flagga in ("--varden", "--tesseract", "--tessdata", "--ut"):
        assert flagga in md, flagga


def avsnitt(md: str, rubrik: str) -> str:
    """Texten under en rubrik, fram till nästa rubrik på samma eller högre nivå."""
    niva = rubrik.split(" ", 1)[0]
    efter = md.split(rubrik + "\n", 1)[1]
    return re.split(rf"\n#{{1,{len(niva)}}} ", efter, maxsplit=1)[0]


def test_readme_sager_hur_proven_installeras():
    """Proven körs i en miljö ur låsfilen, och README säger var Tesseract tas och att pytest -rs
    skriver varför ett prov hoppas över. Kontrollen kan installeras utan nät ur kontroll/wheels/,
    och från PyPI under en egen rubrik (det kräver nät)."""
    md = text("README.md")
    assert "-m pip install --require-hashes -r requirements-lock.txt" in md
    assert "-m pytest" in md
    bygga = avsnitt(md, "## Bygga om testfilerna")
    for ord_ in ("KONTROLL_TESSERACT", "KONTROLL_TESSDATA", "PATH", "pytest -rs"):
        assert ord_ in bygga, ord_
    utan_nat = avsnitt(md, "### Installation utan nät (Windows)")
    assert "--no-index --find-links kontroll\\wheels" in utan_nat and "PyPI" not in utan_nat.split("Inte provat")[0]
    pypi = avsnitt(md, "### Installation från PyPI (med nät)")
    assert "--require-hashes --no-deps -r kontroll\\requirements.txt" in pypi and "--no-index" not in pypi


def test_readme_lovar_inte_aldrig_rent_utan_tesseract():
    """README lovar inte att en uppgift utan Tesseract aldrig blir "rent": schemat har undantag, och
    README räknar upp de kända luckorna, med och utan Tesseract."""
    md = text("README.md")
    platt = " ".join(md.split())
    assert not re.search(r'Utan Tesseract[^.]*aldrig "rent"', platt)
    assert "aldrig \"rent\". Har ni" not in platt
    luckor = avsnitt(md, '## Kända luckor: när "rent" kan vara fel')
    for ord_ in ("Utan Tesseract:", "Med Tesseract:", "Med och utan Tesseract:", "halvt varv", "flyttats",
                 "bygger \"rent\" på", "formulär-XObjekt", "1 000", "Inte prövat"):
        assert ord_ in luckor, ord_


def test_varje_anrop_med_tesseract_har_tessdata():
    """Varje anrop av kontrollen i README och KORNING.md som anger Priveras Tesseract anger också
    --tessdata: Priveras Tesseract hittar inte sina språkfiler själv, och utan dem blir många
    uppgifter omätta."""
    filer = ["README.md"] + [f"referens/{p.name}/KORNING.md" for p in REFERENS.iterdir()]
    for fil in filer:
        for rad in text(fil).splitlines():
            if "kontrollera.py" in rad and "--tesseract" in rad and "/usr/bin/tesseract" not in rad:
                assert "--tessdata" in rad, (fil, rad)


def test_readme_platt_kopia_stammer_med_privera_filen_for_08():
    """README säger att bokmärken och alternativtext följer med Priveras utfil (utan uppgiften), och
    det stämmer med filen för fall 08 i mappen med handgrepp: bokmärkena finns kvar, namnet inte."""
    md = " ".join(text("README.md").split())
    assert "Bokmärken och taggstrukturen (med alternativtext) följer med" in md
    assert "metadata, bokmärken, formulär eller anteckningar följer med" not in md
    fil = REFERENS / "privera_1.0.0_med_handgrepp" / "08_metadata_bokmarken.pdf"
    lasare = PdfReader(fil)
    titlar = [b.title for b in lasare.outline if not isinstance(b, list)]
    namn = next(v["varde"] for v in FACIT["fall"]["08"]["varden"] if v["typ"] == "namn")
    assert titlar and not any(namn in t or namn.split()[1] in t for t in titlar)


def test_readme_menynamn_och_natet():
    """Menynamnen i nivå 1 är de i dagens svenska Word och Acrobat Reader, och nätavsnittet tar med
    stavningskontrollens hämtning från Googles nedladdningsnät, att Hugging Face skickar vidare till
    andra värdar, QUIC (UDP) och installationen per dator."""
    md = " ".join(text("README.md").split())
    assert "Felsök (i äldre versioner Sök efter problem), Kontrollera dokument" in md
    assert "Granska dokument" not in md and "Arkiv, Egenskaper" not in md and "bilagepanelen" not in md
    nat = " ".join(avsnitt(text("README.md"), "### Vad Privera kontaktar på nätet").split())
    for ord_ in ("redirector.gvt1.com", "gvt1.com", "Dictionaries", "Network Persistent State",
                 "inte mätt på en ren dator", "us.aws.cdn.hf.co", "hf-xet", "UDP", "github.com",
                 "var 15:e minut"):
        assert ord_ in nat, ord_
    assert "C:\\Program Files\\Privera" in md


def test_negativ_kontroll_i_readme():
    """README säger hur IT kör den negativa kontrollen, med sökordsfilen som finns i paketet."""
    md = avsnitt(text("README.md"), "### Negativ kontroll")
    assert "kontroll\\test\\rena --varden kontroll\\test\\sokord_testpersoner.txt" in md
    assert (KONTROLL / "test" / "sokord_testpersoner.txt").is_file()


# ---------------------------------------------------------------------------
# LAS_MIG.pdf
# ---------------------------------------------------------------------------

def test_las_mig_pdf_ar_gjord_ur_readme():
    """README.md:s SHA-256 står i LAS_MIG.pdf. Står där en annan: kör `python bygg/las_mig_pdf.py`."""
    pdf = REPO / "LAS_MIG.pdf"
    assert pdf.is_file()
    innehall = re.sub(r"\s", "", "".join(s.extract_text() or "" for s in PdfReader(pdf).pages))
    assert hashlib.sha256(README.read_bytes()).hexdigest() in innehall
    assert "Testfilerförmaskering" in innehall


def test_html_for_las_mig_har_inga_relativa_lankar():
    html = las_mig_pdf.till_html("# Titel\n\nSe [FACIT](FACIT.md), [kontrollen](kontroll/kontrollera.py), "
                                 "[mejl](mailto:support@privera.se) och <https://example.org/>.\n\n"
                                 "| a | b |\n|---|---|\n| 1 | 2 |\n", "ab" * 32)
    lankar = re.findall(r'href="([^"]*)"', html)
    assert lankar == ["mailto:support@privera.se", "https://example.org/"]
    assert "FACIT" in html and "kontrollen" in html and "<table>" in html
    assert "<title>Titel</title>" in html and "ab" * 32 in html


# ---------------------------------------------------------------------------
# FACIT.md
# ---------------------------------------------------------------------------

def facit_avsnitt(md: str) -> dict[str, str]:
    delar = re.split(r"^## (\d\d)\. ", md, flags=re.M)
    return {delar[i]: delar[i + 1] for i in range(1, len(delar), 2)}


def test_facit_md_ett_avsnitt_per_fall():
    avsnitt = facit_avsnitt(text("FACIT.md"))
    assert sorted(avsnitt) == sorted(FACIT["fall"])
    for nr, fall in FACIT["fall"].items():
        a = avsnitt[nr]
        assert a.splitlines()[0].strip() == fall["titel"], nr
        assert f"`{fall['fil']}`" in a, nr
        for v in fall["varden"]:
            assert f"`{v['id']}`" in a, v["id"]
        for rubrik in ("Arbetsflöde:", "Verktyg:", "Var uppgifterna finns:", "Risken:"):
            assert rubrik in a, (nr, rubrik)
        risk = a.split("Risken:", 1)[1].split("\n\n", 1)[0]
        assert "sekretess" in risk.lower(), nr


def test_facit_md_varden_och_originalets_utfall():
    """Varje uppgift i FACIT.md har facits värde och det utfall som facit väntar sig i originalet
    ("Originalet: dold men kvar.", ibland med en förklaring inom parentes eller en mening till)."""
    ord_for = {kod: ord_ for ord_, kod in UTFALLSKOLUMNER.items()}
    avsnitt = facit_avsnitt(text("FACIT.md"))
    for nr, fall in FACIT["fall"].items():
        for v in fall["varden"]:
            t = re.search(rf"^- `{re.escape(v['id'])}`,(.*?)(?=^- `|^\*\*|\n\n|\Z)", avsnitt[nr], flags=re.S | re.M)
            assert t, v["id"]
            rad = " ".join(t[1].split())
            assert v["varde"] in rad, v["id"]
            utfall = re.findall(r"Originalet: ([^.(]+?)(?: \([^)]*\))?\.", rad)
            assert utfall == [ord_for[v["vantat_utfall_original"]]], v["id"]


def test_facit_md_resultattabellen_stammer_med_rapporterna():
    """Tabellen "| Fall | Fil | Original | ..." har en rad per fall med utfallen ur rapport.json i
    referensmapparna, i ordningen original, Privera automatiskt, med handgrepp, svarta rutor,
    rutor och rastrering."""
    mappar = ["privera_1.0.0_automatiskt", "privera_1.0.0_med_handgrepp", "jamforelse_svarta_rutor",
              "jamforelse_rutor_och_rastrering"]
    rapporter = {m: json.loads((REFERENS / m / "rapport.json").read_text(encoding="utf-8")) for m in mappar}
    ord_for = {kod: ord_ for ord_, kod in UTFALLSKOLUMNER.items()}
    rader = {}
    for rad in text("FACIT.md").splitlines():
        celler = [c.strip() for c in rad.strip().strip("|").split("|")]
        if rad.startswith("| ") and re.fullmatch(r"\d\d", celler[0]):
            rader[celler[0]] = celler[1:]
    assert sorted(rader) == sorted(FACIT["fall"])
    for nr, celler in rader.items():
        vantat = [f"`{FACIT['fall'][nr]['fil']}`",
                  ord_for[rapporter[mappar[0]]["fall"][nr]["resultat"]["original"]["utfall"]]]
        vantat += [ord_for[rapporter[m]["fall"][nr]["resultat"][m]["utfall"]] for m in mappar]
        assert celler == vantat, nr


def test_facit_md_urvalet():
    md = text("FACIT.md")
    urval = md.split("## Urvalet", 1)[1].split("\n## ", 1)[0]
    for ord_ in ("Excel", ".msg", "TIFF", "JPG", "PDF/A", "lager", "Word 16", "skript"):
        assert ord_ in urval, ord_


def test_facit_md_inga_okontrollerade_lagrum():
    md = text("FACIT.md")
    assert "offentlighets- och sekretesslagen (2009:400)" in md
    assert not re.search(r"\bkap\.|§", md), "kapitel och paragraf är inte kontrollerade mot lagtexten"


def test_facit_md_personnummer_vilar_inte_pa_skyddade_personuppgifter():
    """Sekretessen för den som har skyddade personuppgifter gäller adressen och kontaktuppgifterna,
    inte personnumret: ingen mening i FACIT säger att ett personnummer omfattas av sekretess av det
    skälet."""
    for mening in re.split(r"(?<=[.;])\s", " ".join(text("FACIT.md").split())):
        if "skyddade personuppgifter" in mening:
            assert "personnummer" not in mening, mening


# ---------------------------------------------------------------------------
# BEROENDEN.md
# ---------------------------------------------------------------------------

def licens_ur_metadata(namn: str) -> str:
    """Licensen så som paketets metadata anger den: License-Expression, annars License, annars den
    sista delen av klassificeraren "License :: ..."."""
    md = importlib.metadata.metadata(namn)
    if md.get("License-Expression"):
        return md["License-Expression"].strip()
    if (md.get("License") or "").strip():
        return " ".join(md["License"].split())
    return next(c.split(" :: ")[-1] for c in md.get_all("Classifier") or [] if c.startswith("License ::"))


def beroendetabell(md: str) -> dict[str, tuple[str, str]]:
    """Raderna "| paket | version | licens | varför |" i BEROENDEN.md: paket → (version, licens)."""
    ut = {}
    for rad in md.splitlines():
        celler = [c.strip() for c in rad.strip().strip("|").split("|")]
        if rad.startswith("|") and len(celler) >= 3 and re.fullmatch(r"\d[\w.]*", celler[1]):
            ut[canonicalize_name(celler[0])] = (celler[1], celler[2])
    return ut


def test_beroenden_md_kontrollens_paket():
    """Kontrollens tabell har varje paket i kontroll/requirements.txt, med den låsta versionen."""
    kontrollens = text("BEROENDEN.md").split("## Kontrollen", 1)[1].split("\n## ", 1)[0]
    tabell = beroendetabell(kontrollens)
    las = lw.las_krav(KONTROLL / "requirements.txt")
    assert set(tabell) == set(las)
    for namn, (version, _) in las.items():
        assert tabell[namn][0] == version, namn


def test_beroenden_md_samma_paket_som_lasfilen():
    """BEROENDEN.md har varje paket i requirements-lock.txt (hela miljön för bygget och proven, med
    kontrollens paket), med den låsta versionen, och inga andra. Proven jämför med låsfilerna, inte
    med det som råkar vara installerat."""
    tabell = beroendetabell(text("BEROENDEN.md"))
    las = lw.las_krav(LAS)
    assert set(tabell) == set(las), set(tabell) ^ set(las)
    for namn, (version, _) in las.items():
        assert tabell[namn][0] == version, namn


@pytest.mark.parametrize("namn", sorted(beroendetabell(text("BEROENDEN.md"))))
def test_beroenden_md_licens_ur_metadata(namn):
    """Licensen i BEROENDEN.md är den som paketets egen metadata anger. Metadata går bara att läsa ur
    ett installerat paket, så provet hoppas över när den installerade versionen inte är den låsta."""
    version, licens = beroendetabell(text("BEROENDEN.md"))[namn]
    try:
        installerad = importlib.metadata.version(namn)
    except importlib.metadata.PackageNotFoundError:
        installerad = None
    if installerad != version:
        pytest.skip(f"{namn} {installerad or 'saknas'} är installerat, låst är {version}: installera miljön "
                    "med requirements-lock.txt för att pröva licensen")
    assert licens == licens_ur_metadata(namn)


def test_beroenden_md_namner_det_som_inte_ar_paket():
    md = text("BEROENDEN.md")
    for ord_ in ("_encryption", "_add_object", "7.3.1", "Tesseract", "Apache-2.0", "Word 16", "Microsoft Edge",
                 "kontroll/test/rena/", "CC0", "MIT"):
        assert ord_ in md, ord_
