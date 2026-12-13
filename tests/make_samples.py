"""Fabrique les PDF de test. Tout le contenu est fictif.

    python tests/make_samples.py <dossier>
"""
import sys
from pathlib import Path

import pymupdf

CSS = """
body { font-family: sans-serif; font-size: 10.5pt; }
h1 { font-size: 20pt; color: #1f4e79; } h2 { font-size: 14pt; color: #2e75b6; }
table { border-collapse: collapse; width: 100%; }
td, th { border: 1px solid #444; padding: 4px; } th { background-color: #d9e8f6; }
"""
A4 = pymupdf.paper_rect("a4")

PAGE_TEXT = """
<h1>Rapport d'exemple</h1>
<p>Texte normal, <b>gras</b>, <i>italique</i>, <u>souligné</u> et
<span style="color:#c00000">rouge</span>. Accents : é è ê à ç ù œ €.</p>
<h2>Listes</h2>
<ul><li>Premier point</li><li>Deuxième point</li></ul>
<ol><li>Étape une</li><li>Étape deux</li></ol>
"""
PAGE_TABLE = """
<h2>Ventes par région</h2>
<table>
<tr><th>Région</th><th>Janvier</th><th>Février</th><th>Total</th></tr>
<tr><td>Tunis</td><td>1 250,500</td><td>1 310,000</td><td>2 560,500</td></tr>
<tr><td>Sousse</td><td>840,000</td><td>905,250</td><td>1 745,250</td></tr>
<tr><td>Sfax</td><td>990,750</td><td>1 020,000</td><td>2 010,750</td></tr>
</table>
"""
PAGE_ARABIC = """
<div dir="rtl" style="text-align:right">
<h2>تقرير تجريبي</h2><p>هذا نص عربي للتجربة يحتوي على الرقم 2026 وكلمة PDF.</p></div>
"""


def _merged_table(page, top):
    """Tableau tracé à la main avec une cellule fusionnée sur deux colonnes et une sur deux lignes."""
    x = [60, 180, 300, 420, 535]
    y = [top + 26 * i for i in range(5)]
    line = lambda a, b: page.draw_line(a, b, color=(0, 0, 0), width=0.8)
    for i, yy in enumerate(y):
        line((x[1] if i == 3 else x[0], yy), (x[4], yy))
    for i, xx in enumerate(x):
        line((xx, y[1] if i == 2 else y[0]), (xx, y[4]))
    cells = [
        (0, 0, "Produit"), (1, 0, "Quantités fusionnées"), (3, 0, "Prix"),
        (0, 1, "Alpha"), (1, 1, "10"), (2, 1, "20"), (3, 1, "15,000"),
        (0, 2, "Fusion verticale"), (1, 2, "30"), (2, 2, "40"), (3, 2, "18,500"),
        (1, 3, "50"), (2, 3, "60"), (3, 3, "21,750"),
    ]
    for col, row, text in cells:
        page.insert_text((x[col] + 5, y[row] + 17), text, fontsize=10)


def _picture():
    pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 240, 120))
    for i in range(6):
        pix.set_rect(pymupdf.IRect(i * 40, 0, i * 40 + 40, 120), (40 * i, 110, 220 - 30 * i))
    return pix


def make_complete(path):
    doc = pymupdf.open()
    body = pymupdf.Rect(60, 70, 535, 780)

    page = doc.new_page(width=A4.width, height=A4.height)
    page.insert_htmlbox(body, PAGE_TEXT, css=CSS)
    page.insert_image(pymupdf.Rect(60, 420, 300, 540), pixmap=_picture())
    page.insert_text((60, 580), "Site de démonstration", fontsize=11, color=(0, 0, 0.8))
    page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(60, 568, 180, 584),
                      "uri": "https://example.com/"})

    page = doc.new_page(width=A4.width, height=A4.height)
    page.insert_htmlbox(body, PAGE_TABLE, css=CSS)
    page.insert_text((60, 330), "Tableau avec cellules fusionnées", fontsize=14)
    _merged_table(page, 345)

    page = doc.new_page(width=A4.width, height=A4.height)
    left = "Colonne gauche : " + "ce paragraphe remplit la première colonne. " * 12
    right = "Colonne droite : " + "ce paragraphe remplit la seconde colonne. " * 12
    page.insert_htmlbox(pymupdf.Rect(60, 70, 285, 500), f"<p>{left}</p>", css=CSS)
    page.insert_htmlbox(pymupdf.Rect(310, 70, 535, 500), f"<p>{right}</p>", css=CSS)

    page = doc.new_page(width=A4.width, height=A4.height)
    page.insert_htmlbox(body, PAGE_ARABIC, css=CSS)

    page = doc.new_page(width=A4.height, height=A4.width)
    page.insert_text((60, 80), "Page en paysage", fontsize=16)

    for i, page in enumerate(doc, start=1):
        page.insert_text((60, 40), "Document fictif", fontsize=8)
        page.insert_text((60, page.rect.height - 25), f"Page {i} / {doc.page_count}", fontsize=8)
    doc.save(path)


def make_scanned(path):
    doc = pymupdf.open()
    doc.new_page().insert_image(pymupdf.Rect(60, 60, 500, 280), pixmap=_picture())
    doc.save(path)


def make_protected(path):
    doc = pymupdf.open()
    doc.new_page().insert_text((60, 60), "Secret")
    doc.save(path, encryption=pymupdf.PDF_ENCRYPT_AES_256, owner_pw="test", user_pw="test")


def make_all(folder):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    make_complete(folder / "exemple complet été.pdf")
    make_scanned(folder / "scan.pdf")
    make_protected(folder / "protege.pdf")
    (folder / "casse.pdf").write_bytes(b"pas un pdf")


if __name__ == "__main__":
    make_all(sys.argv[1])
