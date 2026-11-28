"""Desktop interface for local PDF table conversion."""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from pdf_tools.conversion.pdf2xlsx import (
    find_inputs,
    find_tesseract,
    tesseract_languages,
)
from pdf_tools.paths import ROOT


def initial_ocr_settings():
    executable = find_tesseract()
    if executable:
        try:
            installed = tesseract_languages(executable)
        except (OSError, subprocess.CalledProcessError):
            installed = set()
        default_languages = [
            language for language in ("pol", "eng") if language in installed
        ]
        if default_languages:
            return "tesseract", "+".join(default_languages)
    return "rapidocr", "eng"


class ConverterApp(ttk.Frame):
    def __init__(self, window):
        super().__init__(window, padding=24)
        self.grid(sticky="nsew")
        self.columnconfigure(1, weight=1)
        self.rowconfigure(6, weight=1)

        self.source = tk.StringVar()
        self.output = tk.StringVar(value=str(ROOT / "output"))
        engine, languages = initial_ocr_settings()
        self.engine = tk.StringVar(value=engine)
        self.languages = tk.StringVar(value=languages)
        self.debug = tk.BooleanVar()
        self.status = tk.StringVar(value="Wybierz PDF lub folder z plikami PDF.")
        self.events = queue.Queue()
        self.running = False

        ttk.Label(self, text="PDF → Excel", font=("Segoe UI", 22, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 16)
        )
        self.path_row(
            1,
            "Wejście",
            self.source,
            ("Plik…", self.choose_file),
            ("Folder…", self.choose_source_folder),
        )
        self.path_row(
            2,
            "Zapis do",
            self.output,
            ("Folder…", self.choose_output_folder),
        )

        options = ttk.Frame(self)
        options.grid(row=3, column=0, columnspan=3, sticky="w", pady=12)
        ttk.Label(options, text="Silnik OCR").pack(side="left")
        engine_selector = ttk.Combobox(
            options,
            textvariable=self.engine,
            state="readonly",
            width=12,
            values=("tesseract", "easyocr", "rapidocr"),
        )
        engine_selector.pack(side="left", padx=(8, 20))
        ttk.Label(options, text="Języki OCR").pack(side="left")
        language_field = ttk.Frame(options)
        language_field.pack(side="left", padx=8)
        self.language_entry = ttk.Entry(
            language_field, textvariable=self.languages, width=14
        )
        self.rapidocr_note = ttk.Label(language_field, text="angielski", width=14)
        engine_selector.bind("<<ComboboxSelected>>", self.update_languages)
        self.update_languages()
        ttk.Checkbutton(
            options, text="Zapisz diagnostykę OCR", variable=self.debug
        ).pack(side="left", padx=(12, 0))

        actions = ttk.Frame(self)
        actions.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(4, 12))
        self.convert = ttk.Button(actions, text="Konwertuj", command=self.start)
        self.convert.pack(side="left")
        self.open_output = ttk.Button(
            actions, text="Otwórz wyniki", command=self.show_output, state="disabled"
        )
        self.open_output.pack(side="left", padx=8)
        self.progress = ttk.Progressbar(actions, mode="indeterminate", length=120)
        self.progress.pack(side="right")

        ttk.Label(self, textvariable=self.status, wraplength=620).grid(
            row=5, column=0, columnspan=3, sticky="w", pady=(0, 8)
        )
        self.log = tk.Text(
            self, height=12, wrap="word", state="disabled", padx=8, pady=8
        )
        self.log.grid(row=6, column=0, columnspan=3, sticky="nsew")
        scroll = ttk.Scrollbar(self, command=self.log.yview)
        scroll.grid(row=6, column=3, sticky="ns")
        self.log.configure(yscrollcommand=scroll.set)
        window.protocol("WM_DELETE_WINDOW", self.close)

    def update_languages(self, event=None):
        if self.engine.get() == "rapidocr":
            self.language_entry.pack_forget()
            self.rapidocr_note.pack()
        else:
            self.rapidocr_note.pack_forget()
            self.language_entry.pack()

    def path_row(self, row, label, value, *buttons):
        ttk.Label(self, text=label).grid(row=row, column=0, sticky="w", padx=(0, 16))
        ttk.Entry(self, textvariable=value).grid(row=row, column=1, sticky="ew", pady=4)
        controls = ttk.Frame(self)
        controls.grid(row=row, column=2, sticky="w")
        for caption, command in buttons:
            ttk.Button(controls, text=caption, command=command).pack(
                side="left", padx=(6, 0)
            )

    def choose_file(self):
        path = filedialog.askopenfilename(filetypes=[("Dokumenty PDF", "*.pdf")])
        if path:
            self.source.set(path)

    def choose_source_folder(self):
        path = filedialog.askdirectory()
        if path:
            self.source.set(path)

    def choose_output_folder(self):
        path = filedialog.askdirectory()
        if path:
            self.output.set(path)

    def start(self):
        source = self.source.get().strip()
        output = self.output.get().strip()
        engine = self.engine.get()
        languages = "eng" if engine == "rapidocr" else self.languages.get().strip()
        if not source or not find_inputs(Path(source).expanduser()):
            self.status.set("Wybierz plik PDF lub folder zawierający pliki PDF.")
            return
        if not output or not all(part.strip() for part in languages.split("+")):
            self.status.set("Wpisz folder wynikowy i języki OCR, np. pol+eng.")
            return

        source_path = Path(source).expanduser().resolve()
        self.result_dir = Path(output).expanduser().resolve()
        command = [
            sys.executable,
            "-u",
            "-m",
            "pdf_tools.conversion.pdf2xlsx",
            str(source_path),
            "-o",
            str(self.result_dir),
            "--engine",
            engine,
            "--languages",
            languages,
        ]
        if self.debug.get():
            command.append("--debug")

        self.running = True
        self.convert.configure(state="disabled")
        self.open_output.configure(state="disabled")
        self.status.set("Trwa konwersja…")
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.progress.start()
        threading.Thread(
            target=self.run_conversion, args=(command,), daemon=True
        ).start()
        self.after(75, self.read_events)

    def run_conversion(self, command):
        try:
            with subprocess.Popen(
                command,
                cwd=ROOT,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                env={**os.environ, "PYTHONUTF8": "1"},
                creationflags=subprocess.CREATE_NO_WINDOW,
            ) as process:
                for line in process.stdout:
                    self.events.put(("log", line))
                self.events.put(("done", process.wait()))
        except OSError as exc:
            self.events.put(("log", f"Błąd uruchomienia: {exc}\n"))
            self.events.put(("done", 1))

    def read_events(self):
        for _ in range(100):
            try:
                kind, value = self.events.get_nowait()
            except queue.Empty:
                break
            if kind == "log":
                self.log.configure(state="normal")
                self.log.insert("end", value)
                self.log.see("end")
                self.log.configure(state="disabled")
                continue
            self.running = False
            self.progress.stop()
            self.convert.configure(state="normal")
            if self.result_dir.is_dir():
                self.open_output.configure(state="normal")
            self.status.set(
                "Gotowe. Pliki XLSX i JSON są w folderze wynikowym."
                if value == 0
                else "Konwersja zakończyła się z błędem lub zapisała część wyników. Sprawdź dziennik."
            )
            return
        self.after(75, self.read_events)

    def show_output(self):
        try:
            os.startfile(str(self.result_dir))
        except OSError as exc:
            messagebox.showerror("Folder wynikowy", str(exc))

    def close(self):
        if self.running:
            messagebox.showinfo("Trwa konwersja", "Poczekaj na zakończenie konwersji.")
            return
        self.winfo_toplevel().destroy()


def main():
    window = tk.Tk()
    window.title("PDF → Excel")
    window.minsize(700, 430)
    window.columnconfigure(0, weight=1)
    window.rowconfigure(0, weight=1)
    ConverterApp(window)
    window.mainloop()


if __name__ == "__main__":
    main()
