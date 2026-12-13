import sys
import time
from pathlib import Path

import pytest
from tkinterdnd2 import TkinterDnD

sys.path.insert(0, str(Path(__file__).parent))
sys.path.insert(0, str(Path(__file__).parents[1]))
from make_samples import make_all
from pdf_to_word.app import App


@pytest.fixture
def root():
    root = TkinterDnD.Tk()
    yield root
    root.destroy()


def test_convert_a_list_of_files(root, tmp_path):
    make_all(tmp_path)
    app = App(root, sorted(map(str, tmp_path.glob("*.pdf"))))
    app.add([str(tmp_path / "scan.pdf"), str(tmp_path / "absent.pdf")])
    assert len(app.files) == 4  # ni doublon ni fichier absent

    app.convert_button.invoke()
    assert str(app.convert_button["state"]) == "disabled"
    end = time.time() + 180
    while app.running and time.time() < end:
        root.update()
        time.sleep(0.05)

    states = {path.name: app.list.item(row) for row, path in app.files.items()}
    assert states["exemple complet été.pdf"]["tags"][0] in ("ok", "warning")
    assert "exemple complet été.docx" in states["exemple complet été.pdf"]["values"][0]
    assert "scanné" in states["scan.pdf"]["values"][0]
    assert "mot de passe" in states["protege.pdf"]["values"][0]
    assert states["casse.pdf"]["tags"] == ["error"]
    assert app.progress["value"] == 4
    assert str(app.convert_button["state"]) == "normal"
    assert str(app.open_button["state"]) == "normal"
    assert [p.name for p in tmp_path.glob("*.docx")] == ["exemple complet été.docx"]
