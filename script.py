import os
import threading
import datetime
import tkinter as tk
from tkinter import Label, StringVar, Button, filedialog, messagebox, ttk
import pythoncom
from win32com.client import Dispatch

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ModuleNotFoundError:
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False

def get_desktop_path():
    return os.path.join(os.path.expanduser("~"), "Desktop")

def get_output_folder():
    today = datetime.datetime.now().strftime("%d-%m-%Y")
    folder_name = f"Docs {today}"
    output_path = os.path.join(get_desktop_path(), folder_name)
    os.makedirs(output_path, exist_ok=True)
    return output_path

output_dir = get_output_folder()

root = TkinterDnD.Tk() if HAS_DND else tk.Tk()
root.title("DOC/DOCX → PDF")
root.geometry("450x380")
root.resizable(False, False)
root.configure(bg="#f0f0f0")

status_text = StringVar(value="Arraste arquivos ou clique nos botoes abaixo")
progress_var = StringVar(value="")

style = ttk.Style()
style.theme_use("clam")
style.configure("TButton", padding=10, font=("Segoe UI", 10))
style.configure("TProgressbar", thickness=20)

def is_word_file(filename):
    return filename.lower().endswith((".doc", ".docx"))

def set_status(message, progress=None):
    root.after(0, lambda: status_text.set(message))
    if progress is not None:
        root.after(0, lambda: progress_var.set(progress))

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
            set_status("Erro ao abrir Word")
            root.after(0, lambda: messagebox.showerror("Erro", f"Microsoft Word nao encontrado.\n{e}"))
            return

        for i, file in enumerate(files, 1):
            filename = os.path.basename(file)
            progress_pct = int((i / total) * 100)
            
            output_file = os.path.join(
                output_dir,
                f"{os.path.splitext(filename)[0]}.pdf",
            )

            set_status(f"Convertendo ({i}/{total})", f"{progress_pct}%")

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

    set_status("Conversao concluida!", "100%")
    
    if failed:
        msg = f"{converted}/{total} convertidos. {len(failed)} falha(s)."
        root.after(0, lambda: messagebox.showwarning("Aviso", msg + f"\n\n{failed[0]}"))
    else:
        root.after(0, lambda: messagebox.showinfo("Sucesso", f"{converted} arquivo(s) salvos em:\n{output_dir}"))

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
    files = filedialog.askopenfilenames(filetypes=[("Word files", "*.doc;*.docx")])
    start_conversion(files)

def select_folder():
    folder = filedialog.askdirectory()
    if folder:
        files = [os.path.join(folder, f) for f in os.listdir(folder) if is_word_file(f)]
        start_conversion(files)

main_frame = tk.Frame(root, bg="#f0f0f0")
main_frame.pack(expand=True, fill="both", padx=30, pady=30)

icon_label = Label(main_frame, text="📄", font=("Arial", 48), bg="#f0f0f0")
icon_label.pack(pady=(0, 10))

title = Label(main_frame, text="Convert DOC/DOCX para PDF", font=("Segoe UI", 16, "bold"), bg="#f0f0f0", fg="#333")
title.pack(pady=(0, 5))

status = Label(main_frame, textvariable=status_text, font=("Segoe UI", 10), bg="#f0f0f0", fg="#666")
status.pack(pady=(0, 15))

progress = Label(main_frame, textvariable=progress_var, font=("Segoe UI", 9), bg="#f0f0f0", fg="#888")
progress.pack(pady=(0, 5))

bar = ttk.Progressbar(main_frame, mode="indeterminate", length=300)
bar.pack(pady=(0, 20))
bar.start(10)

btn_frame = tk.Frame(main_frame, bg="#f0f0f0")
btn_frame.pack(pady=10)

btn_files = Button(btn_frame, text="Selecionar Arquivos", command=select_files, width=20, height=2, bg="#4CAF50", fg="white", font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2")
btn_files.pack(pady=5)

btn_folder = Button(btn_frame, text="Selecionar Pasta", command=select_folder, width=20, height=2, bg="#2196F3", fg="white", font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2")
btn_folder.pack(pady=5)

info = Label(main_frame, text=f"Saida: Desktop\\Docs DD-MM-AAAA", font=("Segoe UI", 8), bg="#f0f0f0", fg="#999")
info.pack(pady=(15, 0))

if HAS_DND:
    root.drop_target_register(DND_FILES)
    root.dnd_bind("<<Drop>>", handle_drop)

root.mainloop()