"""Conversion PDF -> DOCX, avec Microsoft Word ou avec pdf2docx."""
import re
import shutil
import tempfile
import winreg
from dataclasses import dataclass
from pathlib import Path

import pymupdf

AUTO = "auto"
WORD = "word"
BUILTIN = "builtin"

WD_FORMAT_DOCX = 12
WD_DO_NOT_SAVE = 0
WD_ALERTS_NONE = 0
MSO_SECURITY_FORCE_DISABLE = 3

ARABIC = re.compile("[\u0600-\u06ff\u0750-\u077f\ufb50-\ufdff\ufe70-\ufeff]")

# Passe à True si Word échoue : inutile de le relancer pour chaque fichier.
_word_failed = False


class ConversionError(Exception):
    """Erreur dont le message peut être montré tel quel à l'utilisateur."""


@dataclass
class Result:
    path: Path
    engine: str
    warnings: list


def word_available():
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"))
        return True
    except OSError:
        return False


def output_path(pdf, folder):
    """Chemin .docx libre dans `folder` : un fichier existant n'est jamais écrasé."""
    folder = Path(folder)
    stem = Path(pdf).stem
    candidate = folder / f"{stem}.docx"
    n = 1
    while candidate.exists():
        candidate = folder / f"{stem} ({n}).docx"
        n += 1
    return candidate


def check_pdf(pdf):
    """Refuse les PDF non convertibles. Renvoie (pages sans texte, contient de l'arabe)."""
    try:
        doc = pymupdf.open(pdf)
    except Exception as exc:
        raise ConversionError("Fichier illisible ou PDF endommagé") from exc
    with doc:
        if not doc.is_pdf:
            raise ConversionError("Ce fichier n'est pas un PDF")
        if doc.needs_pass:
            raise ConversionError("PDF protégé par un mot de passe")
        if doc.page_count == 0:
            raise ConversionError("PDF sans aucune page")
        texts = [page.get_text().strip() for page in doc]
        if not any(texts):
            raise ConversionError("PDF scanné : aucun texte à convertir (OCR non pris en charge)")
        without_text = [
            i for i, (page, text) in enumerate(zip(doc, texts), start=1)
            if not text and (page.get_images() or page.get_drawings())
        ]
    return without_text, any(ARABIC.search(text) for text in texts)


def _convert_with_word(pdf, docx):
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = doc = None
    try:
        # DispatchEx lance un Word séparé : les documents ouverts par
        # l'utilisateur ne sont pas touchés.
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = WD_ALERTS_NONE
        word.AutomationSecurity = MSO_SECURITY_FORCE_DISABLE
        doc = word.Documents.Open(
            str(pdf), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False
        )
        doc.SaveAs2(str(docx), FileFormat=WD_FORMAT_DOCX, AddToRecentFiles=False)
        doc.Close(WD_DO_NOT_SAVE)
    finally:
        # Libérer les objets COM avant de quitter Word et de fermer COM.
        doc = None
        if word is not None:
            word.Quit(WD_DO_NOT_SAVE)
            word = None
        pythoncom.CoUninitialize()


def _convert_with_builtin(pdf, docx):
    from pdf2docx import Converter

    converter = Converter(str(pdf))
    try:
        # Par défaut pdf2docx saute en silence les pages en erreur : on préfère échouer.
        converter.convert(str(docx), raw_exceptions=True, ignore_page_error=False)
    finally:
        converter.close()


def convert(pdf, folder, engine=AUTO):
    """Convertit `pdf` dans `folder`. Renvoie un Result."""
    global _word_failed
    pdf = Path(pdf).resolve()
    without_text, arabic = check_pdf(pdf)

    if engine == AUTO:
        engines = [WORD, BUILTIN] if word_available() and not _word_failed else [BUILTIN]
    else:
        engines = [engine]

    # On travaille dans un dossier temporaire : jamais de .docx à moitié écrit
    # dans le dossier de l'utilisateur, ni de souci avec un chemin réseau ou long.
    with tempfile.TemporaryDirectory(prefix="pdf-to-word-", ignore_cleanup_errors=True) as tmp:
        source = Path(tmp) / "source.pdf"
        shutil.copyfile(pdf, source)
        error = None
        for name in engines:
            result = Path(tmp) / f"{name}.docx"
            try:
                (_convert_with_word if name == WORD else _convert_with_builtin)(source, result)
            except Exception as exc:
                error = exc
                _word_failed = _word_failed or name == WORD
                continue
            if result.exists():
                target = output_path(pdf, folder)
                try:
                    shutil.copyfile(result, target)
                except OSError as exc:
                    raise ConversionError(f"Impossible d'écrire dans {folder}") from exc
                warnings = []
                if without_text:
                    pages = ", ".join(map(str, without_text))
                    warnings.append(f"page(s) {pages} sans texte (image)")
                if arabic and name == BUILTIN:
                    warnings.append("texte arabe à vérifier")
                return Result(target, name, warnings)
        raise ConversionError(f"Échec de la conversion : {error}") from error
