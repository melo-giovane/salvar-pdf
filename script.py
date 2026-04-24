import os
import threading
import tkinter as tk
from tkinter import Label, StringVar, Button, filedialog, messagebox
import pythoncom
from win32com.client import Dispatch

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ModuleNotFoundError:
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False

root = TkinterDnD.Tk() if HAS_DND else tk.Tk()
root.title("DOC/DOCX → PDF Converter")
root.geometry("500x300")

status_text = StringVar()
if HAS_DND:
    status_text.set("Arraste arquivos ou pasta")
else:
    status_text.set("tkinterdnd2 nao instalado: use os botoes para selecionar arquivos")

output_dir = StringVar()
output_dir.set(os.getcwd())


def is_word_file(filename):
    return filename.lower().endswith((".doc", ".docx"))


def set_status(message):
    root.after(0, lambda: status_text.set(message))


def process_files(files):
    if not files:
        set_status("Nenhum arquivo encontrado.")
        return

    files = list(files)
    total = len(files)
    converted = 0
    failed = []
    word = None

    pythoncom.CoInitialize()

    try:
        try:
            word = Dispatch("Word.Application")
            word.Visible = False
        except Exception as e:
            set_status("Falha ao abrir Microsoft Word.")
            root.after(
                0,
                lambda: messagebox.showerror(
                    "Erro",
                    f"Nao foi possivel iniciar o Microsoft Word.\n\nDetalhe: {e}",
                ),
            )
            return

        for i, file in enumerate(files, 1):
            filename = os.path.basename(file)

            output_file = os.path.join(
                output_dir.get(),
                f"{os.path.splitext(filename)[0]}.pdf",
            )

            set_status(f"Convertendo ({i}/{total}): {filename}")

            try:
                input_abs = os.path.abspath(file)
                output_abs = os.path.abspath(output_file)

                doc = word.Documents.Open(input_abs)
                doc.SaveAs(output_abs, FileFormat=17)
                doc.Close(False)
                converted += 1
            except Exception as e:
                failed.append(f"{filename}: {e}")

    finally:
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()

    if failed:
        summary = f"Concluido com erros: {converted} convertido(s), {len(failed)} falha(s)."
        set_status(summary)
        root.after(
            0,
            lambda: messagebox.showerror(
                "Erros na conversao",
                f"{summary}\n\nPrimeiro erro:\n{failed[0]}",
            ),
        )
    else:
        set_status(f"Conversao concluida! {converted} arquivo(s) convertido(s).")


def start_conversion(files):
    thread = threading.Thread(target=process_files, args=(files,))
    thread.start()


def handle_drop(event):
    paths = root.tk.splitlist(event.data)
    files = []

    for path in paths:
        path = path.strip("{}")

        if os.path.isdir(path):
            for f in os.listdir(path):
                if is_word_file(f):
                    files.append(os.path.join(path, f))
        elif is_word_file(path):
            files.append(path)

    start_conversion(files)


def select_files():
    files = filedialog.askopenfilenames(
        filetypes=[("Word files", "*.doc;*.docx")]
    )
    start_conversion(files)


def select_folder():
    folder = filedialog.askdirectory()
    if folder:
        files = [
            os.path.join(folder, f)
            for f in os.listdir(folder)
            if is_word_file(f)
        ]
        start_conversion(files)


def choose_output():
    folder = filedialog.askdirectory()
    if folder:
        output_dir.set(folder)


# UI
Label(root, text="Arraste arquivos ou pasta", font=("Arial", 14)).pack(pady=20)

Label(root, textvariable=status_text).pack(pady=10)

Button(root, text="Selecionar arquivos", command=select_files).pack(pady=5)
Button(root, text="Selecionar pasta", command=select_folder).pack(pady=5)
Button(root, text="Escolher destino", command=choose_output).pack(pady=5)

Label(root, textvariable=output_dir, wraplength=400).pack(pady=10)

if HAS_DND:
    root.drop_target_register(DND_FILES)
    root.dnd_bind("<<Drop>>", handle_drop)

root.mainloop()