"""Gör LAS_MIG.pdf ur README.md: markdown → HTML → utskrift till PDF med Microsoft Edge.

    python bygg/las_mig_pdf.py [--ut LAS_MIG.pdf]

README.md är instruktionen (GitHub visar den), och LAS_MIG.pdf är samma text som PDF för den som
får paketet som zip. Sist i PDF:en står README.md:s SHA-256, så att det går att se att PDF:en är
gjord ur just den README.md som ligger i paketet (bygg/test/test_instruktion.py prövar det).

Länkar till andra filer i paketet blir vanlig text i PDF:en: Edge skulle annars göra dem till
sökvägar på den dator där PDF:en skrevs ut. Edge körs utan nät (en proxy som inte finns), utan
tillägg, med en egen tom profil och utan sidhuvud och sidfot.

Kräver Windows med Microsoft Edge och paketet Markdown (requirements-bygg.txt). MIT-licens, se
LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import hashlib
import html
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import markdown

from pdf_fall import edge

REPO = Path(__file__).resolve().parents[1]
README = REPO / "README.md"
LAS_MIG = REPO / "LAS_MIG.pdf"

CSS = """
@page { size: A4; margin: 18mm 17mm 18mm 17mm; }
body { font-family: "Segoe UI", Arial, sans-serif; font-size: 10pt; line-height: 1.4; color: #111; }
h1 { font-size: 18pt; margin: 0 0 10pt 0; }
h2 { font-size: 13.5pt; margin: 18pt 0 6pt 0; border-bottom: 1px solid #999; padding-bottom: 2pt;
     break-after: avoid; }
h3 { font-size: 11pt; margin: 12pt 0 4pt 0; break-after: avoid; }
p, li { margin: 0 0 5pt 0; }
p:has(+ pre), p:has(+ table) { break-after: avoid; }
code { font-family: Consolas, "Courier New", monospace; font-size: 8.8pt; }
pre { font-family: Consolas, "Courier New", monospace; font-size: 7.6pt; line-height: 1.25;
      background: #f3f3f3; border: 1px solid #ddd; padding: 5pt 6pt; white-space: pre-wrap;
      overflow-wrap: anywhere; break-inside: avoid; }
pre code { font-size: inherit; }
table { border-collapse: collapse; margin: 4pt 0 8pt 0; font-size: 9pt; break-inside: avoid; }
th, td { border: 1px solid #999; padding: 2pt 5pt; text-align: left; vertical-align: top; }
th { background: #eee; }
.kalla { margin-top: 18pt; font-size: 8pt; color: #444; border-top: 1px solid #999; padding-top: 4pt; }
.kalla code { overflow-wrap: anywhere; font-size: 8pt; }
"""


def till_html(md_text: str, readme_sha256: str) -> str:
    """README som en fristående HTML-sida, med README:s SHA-256 sist."""
    kropp = markdown.markdown(md_text, extensions=["tables", "fenced_code", "sane_lists"])
    # Länkar till filer i paketet (allt som inte är http, https eller mailto) blir text.
    kropp = re.sub(r'<a href="(?!https?://|mailto:)[^"]*"[^>]*>(.*?)</a>', r"\1", kropp, flags=re.S)
    rubrik = re.search(r"^# (.+)$", md_text, flags=re.M)
    titel = html.escape(rubrik[1].strip() if rubrik else "LAS_MIG")
    kalla = (f'<p class="kalla">Den här PDF-filen är README.md i paketet, utskriven med '
             f"<code>bygg/las_mig_pdf.py</code>. README.md har SHA-256 <code>{readme_sha256}</code>.</p>")
    return (f'<!DOCTYPE html>\n<html lang="sv"><head><meta charset="utf-8"><title>{titel}</title>'
            f"<style>{CSS}</style></head><body>\n{kropp}\n{kalla}\n</body></html>\n")


def skriv_ut(html_text: str, ut: Path) -> None:
    exe = edge()
    if exe is None:
        raise RuntimeError("Microsoft Edge saknas")
    with tempfile.TemporaryDirectory(prefix="maskeringstest-lasmig-") as tmp:
        arbete = Path(tmp)
        html_fil, pdf, profil = arbete / "las_mig.html", arbete / "LAS_MIG.pdf", arbete / "edge-profil"
        html_fil.write_text(html_text, encoding="utf-8", newline="\n")
        argument = [str(exe), "--headless", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
                    "--disable-extensions", "--disable-sync", "--disable-background-networking",
                    "--disable-component-update", "--proxy-server=127.0.0.1:9", "--proxy-bypass-list=<-loopback>",
                    f"--user-data-dir={profil}", "--no-pdf-header-footer", "--print-to-pdf-no-header",
                    f"--print-to-pdf={pdf}", html_fil.resolve().as_uri()]
        subprocess.run(argument, capture_output=True, timeout=180, check=False)
        if not pdf.is_file():
            raise RuntimeError("Edge skrev ingen PDF")
        shutil.copyfile(pdf, ut)


def main(argv: list[str] | None = None) -> int:
    tolk = argparse.ArgumentParser(description="Gör LAS_MIG.pdf ur README.md.")
    tolk.add_argument("--ut", default=str(LAS_MIG), help="PDF-filen (standard: LAS_MIG.pdf i paketets rot)")
    arg = tolk.parse_args(argv)
    data = README.read_bytes()
    skriv_ut(till_html(data.decode("utf-8"), hashlib.sha256(data).hexdigest()), Path(arg.ut))
    print(f"{arg.ut} gjord ur README.md (SHA-256 {hashlib.sha256(data).hexdigest()}).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
