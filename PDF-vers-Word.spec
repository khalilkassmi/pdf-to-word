# PyInstaller : un seul fichier PDF-vers-Word.exe
from PyInstaller.utils.hooks import collect_all, collect_data_files

dnd_datas, dnd_binaries, dnd_imports = collect_all("tkinterdnd2")

a = Analysis(
    ["main.py"],
    datas=dnd_datas + collect_data_files("pdf2docx"),
    binaries=dnd_binaries,
    hiddenimports=dnd_imports,
    excludes=["onnxruntime", "pymupdf4llm", "pymupdf.layout", "pytest"],
)

# Inutiles ici : modèles d'analyse de PyMuPDF et lecture vidéo d'OpenCV.
def wanted(entry):
    name = entry[0].replace("\\", "/")
    return not (name.startswith("pymupdf/layout/") or "opencv_videoio_ffmpeg" in name)

a.datas = [e for e in a.datas if wanted(e)]
a.binaries = [e for e in a.binaries if wanted(e)]

exe = EXE(PYZ(a.pure), a.scripts, a.binaries, a.datas,
          name="PDF-vers-Word", console=False, upx=False)
