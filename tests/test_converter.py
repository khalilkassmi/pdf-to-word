import sys
import tempfile
from pathlib import Path

import docx
import pymupdf
import pytest

sys.path.insert(0, str(Path(__file__).parent))
sys.path.insert(0, str(Path(__file__).parents[1]))
import make_samples
from make_samples import make_all
from pdf_to_word import converter as c


def word_can_save_docx():
    """Word peut être installé mais refuser d'enregistrer en .docx (stratégie d'entreprise...)."""
    if not c.word_available():
        return False
    with tempfile.TemporaryDirectory() as tmp:
        make_all(tmp)
        try:
            c.convert(next(Path(tmp).glob("exemple*.pdf")), tmp, c.WORD)
            return True
        except c.ConversionError:
            return False


needs_word = pytest.mark.skipif(not word_can_save_docx(), reason="Word absent ou bloqué")


@pytest.fixture(autouse=True)
def reset_word_state(monkeypatch):
    monkeypatch.setattr(c, "_word_failed", False)


@pytest.fixture(scope="module")
def samples(tmp_path_factory):
    folder = tmp_path_factory.mktemp("pdf")
    make_all(folder)
    return folder


def all_text(document):
    """Tout le texte, tableaux et zones de texte compris."""
    return "".join(t.text or "" for t in document.element.body.iter(docx.oxml.ns.qn("w:t")))


@pytest.mark.parametrize("engine", [c.BUILTIN, pytest.param(c.WORD, marks=needs_word)])
def test_complete_document(samples, tmp_path, engine):
    result = c.convert(samples / "exemple complet été.pdf", tmp_path, engine)
    target = result.path
    assert result.engine == engine
    assert result.warnings == (["texte arabe à vérifier"] if engine == c.BUILTIN else [])
    assert target.name == "exemple complet été.docx"
    document = docx.Document(target)

    rows = [[cell.text.strip() for cell in row.cells] for t in document.tables for row in t.rows]
    assert ["Région", "Janvier", "Février", "Total"] in rows
    assert ["Sfax", "990,750", "1 020,000", "2 010,750"] in [
        [cell.replace("\xa0", " ") for cell in row] for row in rows]
    assert ["Produit", "Quantités fusionnées", "Quantités fusionnées", "Prix"] in rows
    assert ["Fusion verticale", "50", "60", "21,750"] in rows

    text = all_text(document).replace("\xa0", " ")
    for expected in ("Rapport d'exemple", "souligné", "Deuxième point", "Étape deux",
                     "Colonne gauche", "Colonne droite", "Page en paysage"):
        assert expected in text
    assert document.element.body.xpath(".//pic:pic")
    assert any(r.reltype.endswith("/hyperlink") and "example.com" in r.target_ref
               for r in document.part.rels.values())


@needs_word
def test_arabic_with_word(samples, tmp_path):
    target = c.convert(samples / "exemple complet été.pdf", tmp_path, c.WORD).path
    assert "تجريبي" in all_text(docx.Document(target))


@pytest.mark.parametrize("name, message", [
    ("scan.pdf", "scanné"), ("protege.pdf", "mot de passe"), ("casse.pdf", "PDF")])
def test_refused(samples, tmp_path, name, message):
    with pytest.raises(c.ConversionError, match=message):
        c.convert(samples / name, tmp_path)
    assert list(tmp_path.iterdir()) == []


def test_never_overwrites(tmp_path):
    (tmp_path / "a.docx").write_text("important")
    assert c.output_path("x/a.pdf", tmp_path).name == "a (1).docx"


def test_auto_falls_back_when_word_fails(samples, tmp_path, monkeypatch):
    calls = []

    def broken(pdf, docx):
        calls.append(pdf)
        raise RuntimeError("Word indisponible")
    monkeypatch.setattr(c, "word_available", lambda: True)
    monkeypatch.setattr(c, "_convert_with_word", broken)
    for _ in range(2):
        assert c.convert(samples / "exemple complet été.pdf", tmp_path).engine == c.BUILTIN
    assert len(calls) == 1


def test_page_without_text_is_reported(tmp_path):
    doc = pymupdf.open()
    doc.new_page().insert_text((60, 60), "Bonjour")
    doc.new_page().insert_image(pymupdf.Rect(60, 60, 500, 280), pixmap=make_samples._picture())
    doc.save(tmp_path / "mixte.pdf")
    result = c.convert(tmp_path / "mixte.pdf", tmp_path, c.BUILTIN)
    assert result.warnings == ["page(s) 2 sans texte (image)"]
