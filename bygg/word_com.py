"""Word 16 via COM (pywin32): öppna, skriva, spara som PDF eller docx och stänga.

Bygget startar alltid en egen, osynlig Word (DispatchEx), så att en Word som användaren har öppen
inte påverkas, och stänger den i `finally`, också när ett fel kastas. Inga inställningar i Word
ändras (användarnamnet i Word lämnas orört; dokumentets författare sätts per dokument).

Allt arbete i Word görs i en funktion som `kor` anropar:

    def skriv_beslut(app):
        dok = nytt_dokument(app)
        skriv_stycke(dok, "Exempelby kommun", fet=True, storlek=14)
        ...
        spara_pdf(dok, Path("ut.pdf"))
        stang(dok)
    kor(skriv_beslut)

Då släpps funktionens Word-objekt (dokument, stycken, former) när den returnerar, medan Word
fortfarande är igång (kor kör också skräpsamlaren innan Word stängs). Släpps de först efter att
Word har stängts går anropet till en process som inte finns kvar, och Windows rapporterar ett
RPC-fel (0x800706BE eller 0x800706BA), som pytest skriver ut.

Samma sak gäller själva Word-objektet (`app`). Efter Quit hinner Word ibland avsluta innan
objektet släpps (mätt: 2 av ungefär 60 körningar). kor stänger därför Word genom dess dolda
huvudfönster (WM_CLOSE, som när man stänger fönstret) först när alla objekt är släppta och alla
dokument stängda utan att sparas. Går fönstret inte att hitta, eller är ett dokument fortfarande
öppet, används Quit(spara inte) som förut.

Sedan väntar kor (VANTA_PA_WORD sekunder) på att byggets egen WINWORD.EXE avslutas. Finns den kvar
(Word svarar inte, till exempel för att en dold dialog har dykt upp) avslutas processen med
TerminateProcess, och kor skriver det på stderr. Kan kor inte avgöra vilken process som är byggets
(fler än en ny WINWORD.EXE startade samtidigt) avslutas ingen; finns någon av dem kvar kastar kor
ett fel som säger det. Ingen Word blir alltså kvar tyst.

MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import functools
import gc
import subprocess
import sys
import traceback
import types
from pathlib import Path

# Words konstanter (ur Words objektmodell).
WD_FORMAT_PDF = 17                      # wdExportFormatPDF
WD_FORMAT_DOCX = 16                     # wdFormatDocumentDefault
WD_INTE_SPARA = 0                       # wdDoNotSaveChanges
WD_VARNINGAR_AV = 0                     # wdAlertsNone
WD_X_PA_SIDAN = 5                       # wdHorizontalPositionRelativeToPage
WD_Y_PA_SIDAN = 6                       # wdVerticalPositionRelativeToPage
WD_RELATIVT_SIDAN = 1                   # wdRelativeHorizontalPositionPage / wdRelativeVerticalPositionPage
WD_FRAMFOR_TEXTEN = 3                   # wdWrapFront
MSO_REKTANGEL = 1                       # msoShapeRectangle
WD_BOKMARKEN_RUBRIKER = 1               # wdExportCreateHeadingBookmarks
WD_INGA_BOKMARKEN = 0                   # wdExportCreateNoBookmarks
WD_RUBRIK_1 = -2                        # wdStyleHeading1
WD_NORMAL = -1                          # wdStyleNormal
WD_BORJAN = 1                           # wdCollapseStart
WM_STANG = 0x0010                       # WM_CLOSE: stäng fönstret (Windows)
VANTA_PA_WORD = 60                      # sekunder som kor väntar på att Word avslutas (brukar ta 2–3 s)
SYNKRONISERA, AVSLUTA = 0x00100000, 0x0001          # SYNCHRONIZE, PROCESS_TERMINATE
AVSLUTAD = 0                                        # WAIT_OBJECT_0


@functools.cache
def windows() -> types.SimpleNamespace:
    """user32 och kernel32 med argument- och svarstyper för anropen här. Egna instanser (inte
    ctypes.windll), så att typerna inte ändras för annan kod i samma process. Utan typer gör ctypes
    om ett fönsterhandtag till en C-int och kastar OverflowError för värden över 2^31."""
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    varje_fonster = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    for funktion, argtyper, svarstyp in (
            (user32.EnumWindows, [varje_fonster, wintypes.LPARAM], wintypes.BOOL),
            (user32.GetWindowThreadProcessId, [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)], wintypes.DWORD),
            (user32.GetClassNameW, [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int], ctypes.c_int),
            (user32.PostMessageW, [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM], wintypes.BOOL),
            (kernel32.OpenProcess, [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD], wintypes.HANDLE),
            (kernel32.WaitForSingleObject, [wintypes.HANDLE, wintypes.DWORD], wintypes.DWORD),
            (kernel32.TerminateProcess, [wintypes.HANDLE, wintypes.UINT], wintypes.BOOL),
            (kernel32.CloseHandle, [wintypes.HANDLE], wintypes.BOOL)):
        funktion.argtypes, funktion.restype = argtyper, svarstyp
    return types.SimpleNamespace(user32=user32, kernel32=kernel32, varje_fonster=varje_fonster)


def word_processer() -> set[int]:
    """PID för de WINWORD.EXE som körs just nu."""
    svar = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                          capture_output=True, text=True, check=False)
    return {int(rad.split('","')[1]) for rad in svar.stdout.splitlines() if rad.upper().startswith('"WINWORD')}


def oppna_process(pid: int) -> int | None:
    """Ett handtag till processen, för att vänta på den och kunna avsluta den, eller None. Så länge
    handtaget är öppet kan processens PID inte återanvändas av en annan process."""
    return windows().kernel32.OpenProcess(SYNKRONISERA | AVSLUTA, False, pid) or None


def vanta_eller_avsluta(handtag: dict[int, int | None], sekunder: float, avsluta: bool = True) -> set[int]:
    """Väntar tills processerna (PID → handtag ur oppna_process) har avslutats. En som finns kvar
    efter `sekunder` avslutas med TerminateProcess om `avsluta`; ger PID för dem. Finns en process
    ändå kvar (avsluta=False, eller den gick inte att avsluta) kastas RuntimeError. Handtagen stängs."""
    kernel32 = windows().kernel32
    avslutade, kvar = set(), set()
    try:
        for pid, h in handtag.items():
            if h is None:                   # handtaget gick inte att öppna: finns processen kvar?
                if pid in word_processer():
                    kvar.add(pid)
                continue
            if kernel32.WaitForSingleObject(h, int(sekunder * 1000)) == AVSLUTAD:
                continue
            if avsluta and kernel32.TerminateProcess(h, 1) and kernel32.WaitForSingleObject(h, 10_000) == AVSLUTAD:
                avslutade.add(pid)
            else:
                kvar.add(pid)
    finally:
        for h in handtag.values():
            if h is not None:
                kernel32.CloseHandle(h)
    if kvar:
        skal = ("och gick inte att avsluta" if avsluta else "(fler än en Word startade samtidigt, så det går "
                "inte att avgöra vilken som är byggets; stäng den själv)")
        raise RuntimeError(f"WINWORD.EXE (PID {', '.join(map(str, sorted(kvar)))}) finns kvar {sekunder:g} s "
                           f"efter bygget {skal}")
    return avslutade


def words_fonster(pid: int) -> list[int]:
    """Words huvudfönster (fönsterklassen OpusApp, också dolda) i processen `pid`."""
    import ctypes
    from ctypes import wintypes
    w = windows()
    hittade = []

    def varje(hwnd, _):
        process, klass = wintypes.DWORD(), ctypes.create_unicode_buffer(32)
        w.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(process))
        w.user32.GetClassNameW(hwnd, klass, 32)
        if process.value == pid and klass.value == "OpusApp":
            hittade.append(hwnd)
        return True
    w.user32.EnumWindows(w.varje_fonster(varje), 0)
    return hittade


def kor(funktion, *argument):
    """Kör funktion(app, *argument) i en egen, osynlig Word och ger funktionens svar, som inte får
    vara ett Word-objekt. Word stängs i `finally`, också när funktionen kastar ett fel, och har
    avslutats när kor returnerar. Dokumenten stängs utan att sparas; Word stängs genom sitt fönster
    när alla Word-objekt är släppta, annars med Quit, och processen avslutas om den inte har gjort
    det inom VANTA_PA_WORD sekunder (se modulens början)."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app, fore, egna, fonster, handtag = None, word_processer(), set(), [], {}
    try:
        app = win32com.client.DispatchEx("Word.Application")
        egna = word_processer() - fore
        handtag = {pid: oppna_process(pid) for pid in egna}
        app.Visible = False
        app.DisplayAlerts = WD_VARNINGAR_AV
        return funktion(app, *argument)
    except BaseException as fel:
        # Ramarna i felets traceback håller kvar funktionens Word-objekt; de släpps nu, innan Word stängs.
        traceback.clear_frames(fel.__traceback__)
        raise
    finally:
        gc.collect()                        # Word-objekt i referenscykler släpps nu, medan Word är igång
        if app is not None:
            try:
                for i in range(app.Documents.Count, 0, -1):
                    app.Documents(i).Close(WD_INTE_SPARA)
                stangda = app.Documents.Count == 0
            except Exception:
                stangda = False
            # Fönstret bara när processen är säkert vår (en ny WINWORD.EXE) och inget dokument är öppet.
            fonster = words_fonster(next(iter(egna))) if stangda and len(egna) == 1 else []
            if not fonster:
                try:
                    app.Quit(WD_INTE_SPARA)
                except Exception:
                    pass
        app = None                          # släpps innan COM avslutas, och (med fönstret) medan Word är igång
        pythoncom.CoUninitialize()
        for hwnd in fonster:
            windows().user32.PostMessageW(hwnd, WM_STANG, 0, 0)
        # Avslutas bara när processen säkert är byggets egen (exakt en ny WINWORD.EXE).
        for pid in vanta_eller_avsluta(handtag, VANTA_PA_WORD, avsluta=len(egna) == 1):
            print(f"word_com: Word (PID {pid}) avslutades inte inom {VANTA_PA_WORD} s efter bygget och har "
                  "avslutats med TerminateProcess", file=sys.stderr)


def nytt_dokument(app, typsnitt: str = "Calibri", storlek: float = 11):
    """Ett tomt A4-dokument med 2,5 cm marginaler och ett typsnitt för hela texten."""
    dok = app.Documents.Add()
    sida = dok.PageSetup
    sida.PageWidth, sida.PageHeight = 595.3, 841.9
    sida.TopMargin = sida.BottomMargin = sida.LeftMargin = sida.RightMargin = 70.9
    for stil in (WD_NORMAL, WD_RUBRIK_1):
        dok.Styles(stil).Font.Name = typsnitt
    dok.Styles(WD_NORMAL).Font.Size = storlek
    dok.Styles(WD_NORMAL).ParagraphFormat.SpaceAfter = 6
    return dok


def skriv_stycke(dok, text: str, fet: bool = False, storlek: float | None = None, rubrik: bool = False):
    """Lägger till ett stycke sist i dokumentet och ger dess Range."""
    slut = dok.Content
    if slut.Text.strip():                   # dokumentet har redan text: ett nytt stycke efter den
        slut.InsertParagraphAfter()
    stycke = dok.Paragraphs(dok.Paragraphs.Count)
    stycke.Range.Text = text
    stycke = dok.Paragraphs(dok.Paragraphs.Count)
    stycke.Style = dok.Styles(WD_RUBRIK_1 if rubrik else WD_NORMAL)
    stycke.Range.Font.Reset()               # inget teckenformat ärvt från stycket före
    stycke.Range.Font.Bold = fet
    if storlek:
        stycke.Range.Font.Size = storlek
    return stycke.Range


def sidfot(dok, text: str, storlek: float = 8) -> None:
    """Sidfoten på varje sida."""
    fot = dok.Sections(1).Footers(1).Range
    fot.Text = text
    fot.Font.Size = storlek


def egenskaper(dok, titel: str, forfattare: str) -> None:
    """Titel och författare. Författaren sätts alltid, så att Words standard (användarnamnet på
    datorn där filen byggs) aldrig följer med."""
    dok.BuiltInDocumentProperties("Title").Value = titel
    dok.BuiltInDocumentProperties("Author").Value = forfattare


def position(dok, tecken: int) -> tuple[float, float]:
    """Var tecknet med index `tecken` står, i punkter från sidans övre vänstra hörn."""
    r = dok.Range(tecken, tecken)
    return float(r.Information(WD_X_PA_SIDAN)), float(r.Information(WD_Y_PA_SIDAN))


def svart_rektangel(dok, vanster: float, topp: float, bredd: float, hojd: float, ankare):
    """En svart rektangel (form) framför texten, placerad i punkter från sidans övre vänstra hörn."""
    form = dok.Shapes.AddShape(MSO_REKTANGEL, vanster, topp, bredd, hojd, ankare)
    form.RelativeHorizontalPosition = WD_RELATIVT_SIDAN
    form.RelativeVerticalPosition = WD_RELATIVT_SIDAN
    form.Left, form.Top = vanster, topp
    form.WrapFormat.Type = WD_FRAMFOR_TEXTEN
    form.Fill.Visible = True
    form.Fill.Solid()
    form.Fill.ForeColor.RGB = 0
    form.Line.Visible = True
    form.Line.ForeColor.RGB = 0
    return form


def bild(dok, fil: Path, ankare, alt_text: str = "", titel: str = ""):
    """En bild i texten (InlineShape) i början av `ankare`, med alternativtext."""
    plats = ankare.Duplicate
    plats.Collapse(WD_BORJAN)               # annars ersätter bilden ankarets text
    form = dok.InlineShapes.AddPicture(str(Path(fil).resolve()), False, True, plats)
    if alt_text:
        form.AlternativeText = alt_text
    if titel:
        form.Title = titel
    return form


def spara_pdf(dok, pdf: Path, bokmarken: bool = False) -> None:
    """Spara som PDF, taggad (dokumentstruktur med alternativtext) och med dokumentegenskaperna."""
    dok.ExportAsFixedFormat(OutputFileName=str(Path(pdf).resolve()), ExportFormat=WD_FORMAT_PDF,
                            OpenAfterExport=False, OptimizeFor=0, Range=0, Item=0, IncludeDocProps=True,
                            KeepIRM=True,
                            CreateBookmarks=WD_BOKMARKEN_RUBRIKER if bokmarken else WD_INGA_BOKMARKEN,
                            DocStructureTags=True, BitmapMissingFonts=True, UseISO19005_1=False)


def spara_docx(dok, fil: Path) -> None:
    """Spara som Word-dokument (.docx)."""
    dok.SaveAs2(str(Path(fil).resolve()), WD_FORMAT_DOCX)


def stang(dok) -> None:
    dok.Close(WD_INTE_SPARA)
