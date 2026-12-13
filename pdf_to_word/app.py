"""Fenêtre de l'application."""
import os
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from tkinterdnd2 import DND_FILES, TkinterDnD

from . import converter

ENGINES = {
    "Automatique": converter.AUTO,
    "Microsoft Word": converter.WORD,
    "Intégré (sans Word)": converter.BUILTIN,
}
ENGINE_NAMES = {converter.WORD: "Word", converter.BUILTIN: "moteur intégré"}
SAME_FOLDER = "À côté de chaque PDF"


class App:
    def __init__(self, root, files=()):
        self.root = root
        self.files = {}  # identifiant de ligne -> chemin du PDF
        self.folder = None  # None : à côté de chaque PDF
        self.last_folder = None
        self.events = queue.Queue()
        self.running = False

        root.title("PDF vers Word")
        root.geometry("760x460")
        root.minsize(620, 360)
        frame = ttk.Frame(root, padding=14)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)

        top = ttk.Frame(frame)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.add_button = ttk.Button(top, text="Ajouter des PDF…", command=self.choose_files)
        self.add_button.pack(side="left")
        self.clear_button = ttk.Button(top, text="Vider la liste", command=self.clear)
        self.clear_button.pack(side="left", padx=8)
        ttk.Label(top, text="ou glissez les fichiers dans la liste").pack(side="left")

        table = ttk.Frame(frame)
        table.grid(row=1, column=0, sticky="nsew")
        self.list = ttk.Treeview(table, columns=("state",), selectmode="none")
        self.list.heading("#0", text="Fichier", anchor="w")
        self.list.heading("state", text="État", anchor="w")
        self.list.column("#0", width=270)
        self.list.column("state", width=430)
        self.list.tag_configure("ok", foreground="#1a7f37")
        self.list.tag_configure("warning", foreground="#9a6700")
        self.list.tag_configure("error", foreground="#cf222e")
        scroll = ttk.Scrollbar(table, command=self.list.yview)
        self.list.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.list.pack(side="left", fill="both", expand=True)

        options = ttk.Frame(frame)
        options.grid(row=2, column=0, sticky="ew", pady=10)
        options.columnconfigure(1, weight=1)
        ttk.Label(options, text="Enregistrer :").grid(row=0, column=0, sticky="w")
        self.folder_text = tk.StringVar(value=SAME_FOLDER)
        ttk.Label(options, textvariable=self.folder_text).grid(row=0, column=1, sticky="w", padx=8)
        self.folder_button = ttk.Button(options, text="Changer…", command=self.choose_folder)
        self.folder_button.grid(row=0, column=2)
        ttk.Label(options, text="Moteur :").grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.engine = ttk.Combobox(options, values=list(ENGINES), state="readonly", width=22)
        self.engine.current(0)
        self.engine.grid(row=1, column=1, sticky="w", padx=8, pady=(6, 0))

        bottom = ttk.Frame(frame)
        bottom.grid(row=3, column=0, sticky="ew")
        self.open_button = ttk.Button(bottom, text="Ouvrir le dossier", command=self.open_folder,
                                      state="disabled")
        self.open_button.pack(side="right")
        self.convert_button = ttk.Button(bottom, text="Convertir", command=self.start)
        self.convert_button.pack(side="right", padx=8)
        self.progress = ttk.Progressbar(bottom)
        self.progress.pack(side="left", fill="x", expand=True)

        root.drop_target_register(DND_FILES)
        root.dnd_bind("<<Drop>>", lambda e: self.add(root.tk.splitlist(e.data)))
        root.protocol("WM_DELETE_WINDOW", self.close)
        self.add(files)

    def add(self, paths):
        if self.running:
            return
        for path in map(Path, paths):
            if path.suffix.lower() == ".pdf" and path.is_file() and path not in self.files.values():
                row = self.list.insert("", "end", text=path.name, values=("En attente",))
                self.files[row] = path

    def choose_files(self):
        self.add(filedialog.askopenfilenames(filetypes=[("Fichiers PDF", "*.pdf")]))

    def clear(self):
        self.list.delete(*self.files)
        self.files.clear()
        self.progress["value"] = 0

    def choose_folder(self):
        folder = filedialog.askdirectory(mustexist=True)
        self.folder = Path(folder) if folder else None
        self.folder_text.set(str(self.folder) if folder else SAME_FOLDER)

    def open_folder(self):
        os.startfile(self.last_folder)

    def set_running(self, running):
        self.running = running
        state = "disabled" if running else "normal"
        for button in (self.add_button, self.clear_button, self.folder_button, self.convert_button):
            button["state"] = state
        self.engine["state"] = "disabled" if running else "readonly"

    def start(self):
        # Les fichiers déjà convertis ne sont pas refaits.
        jobs = [(row, pdf) for row, pdf in self.files.items()
                if not {"ok", "warning"} & set(self.list.item(row, "tags"))]
        if not jobs:
            messagebox.showinfo("PDF vers Word", "Ajoutez d'abord un fichier PDF à convertir.")
            return
        self.set_running(True)
        self.progress.configure(maximum=len(jobs), value=0)
        engine = ENGINES[self.engine.get()]
        threading.Thread(target=self.work, args=(jobs, self.folder, engine), daemon=True).start()
        self.poll()

    def work(self, jobs, folder, engine):
        """Thread de conversion : ne touche jamais aux widgets, il passe par la file."""
        for row, pdf in jobs:
            self.events.put((row, "Conversion…", "", None))
            try:
                result = converter.convert(pdf, folder or pdf.parent, engine)
            except converter.ConversionError as exc:
                self.events.put((row, str(exc), "error", None))
            except Exception as exc:
                self.events.put((row, f"Erreur : {exc}", "error", None))
            else:
                text = f"{result.path.name} ({ENGINE_NAMES[result.engine]})"
                if result.warnings:
                    text += " – " + ", ".join(result.warnings)
                tag = "warning" if result.warnings else "ok"
                self.events.put((row, text, tag, result.path.parent))
        self.events.put(None)

    def poll(self):
        while not self.events.empty():
            event = self.events.get()
            if event is None:
                self.set_running(False)
                return
            row, text, tag, folder = event
            self.list.item(row, values=(text,), tags=(tag,) if tag else ())
            self.list.see(row)
            if tag:
                self.progress["value"] += 1
            if folder:
                self.last_folder = folder
                self.open_button["state"] = "normal"
        self.root.after(100, self.poll)

    def close(self):
        if self.running and not messagebox.askyesno(
                "PDF vers Word", "Une conversion est en cours. Quitter quand même ?"):
            return
        self.root.destroy()


def main():
    root = TkinterDnD.Tk()
    App(root, sys.argv[1:])
    root.mainloop()
