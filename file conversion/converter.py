import csv
import os
import queue
import subprocess
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

DOCS = {".docx", ".doc", ".rtf", ".txt", ".pdf"}
IMAGES = {".jpg", ".jpeg", ".png", ".webp", ".bmp"}
TABLES = {".xlsx", ".csv"}
AUDIO = {".mp3", ".wav", ".ogg", ".flac", ".m4a"}
VIDEO = {".mp4", ".avi", ".mkv", ".mov", ".webm"}


def targets(ext):
    """Во что можно преобразовать файл с таким расширением."""
    if ext in DOCS:
        result = ["pdf", "docx", "txt"]
    elif ext in IMAGES:
        result = ["jpg", "png", "webp", "pdf"]
    elif ext in TABLES:
        result = ["xlsx", "csv"]
    elif ext in AUDIO:
        result = ["mp3", "wav", "ogg", "flac"]
    elif ext in VIDEO:
        result = ["mp4", "avi", "mkv", "mp3", "wav"]
    else:
        result = []
    return [t for t in result if "." + t != ext]


def free_name(folder, stem, ext):
    """Имя, которое не перезапишет существующий файл."""
    path = folder / f"{stem}.{ext}"
    number = 1
    while path.exists():
        path = folder / f"{stem} ({number}).{ext}"
        number += 1
    return path


def text_encoding(path):
    try:
        path.read_text(encoding="utf-8-sig")
        return "utf-8-sig"
    except UnicodeDecodeError:
        return "cp1251"


def convert_document(src, folder, ext):
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        options = dict(ConfirmConversions=False, ReadOnly=True,
                       AddToRecentFiles=False)
        if src.suffix.lower() == ".txt":
            options["Encoding"] = 1251 if text_encoding(src) == "cp1251" else 65001
        doc = word.Documents.Open(str(src), **options)
        out = free_name(folder, src.stem, ext)
        if ext == "pdf":
            doc.SaveAs2(str(out), FileFormat=17)
        elif ext == "docx":
            doc.SaveAs2(str(out), FileFormat=16)
        else:
            doc.SaveAs2(str(out), FileFormat=2, Encoding=65001)
    finally:
        if doc is not None:
            doc.Close(False)
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()


def convert_image(src, folder, ext):
    from PIL import Image, ImageOps

    with Image.open(src) as original:
        image = ImageOps.exif_transpose(original)
        if ext in ("jpg", "pdf"):
            # прозрачный фон заменяется белым
            image = image.convert("RGBA")
            back = Image.new("RGB", image.size, "white")
            back.paste(image, mask=image.getchannel("A"))
            image = back
        image.save(free_name(folder, src.stem, ext))


def cell_value(text):
    """Числа из CSV становятся числами, коды с нулём впереди остаются текстом."""
    plain = text.replace(",", ".", 1)
    digits = plain.lstrip("-")
    if digits.replace(".", "", 1).isdigit() and len(digits) <= 15:
        if not (len(digits) > 1 and digits[0] == "0" and digits[1] != "."):
            return float(plain) if "." in plain else int(plain)
    return text


def convert_table(src, folder, ext):
    import openpyxl

    if ext == "xlsx":
        book = openpyxl.Workbook()
        sheet = book.active
        with open(src, encoding=text_encoding(src), newline="") as file:
            first = file.readline()
            file.seek(0)
            delimiter = max(";,\t", key=first.count)
            for r, row in enumerate(csv.reader(file, delimiter=delimiter), 1):
                for c, text in enumerate(row, 1):
                    cell = sheet.cell(r, c, cell_value(text))
                    if isinstance(cell.value, str):
                        cell.data_type = "s"  # не считать текст формулой
        book.save(free_name(folder, src.stem, ext))
    else:
        book = openpyxl.load_workbook(src, data_only=True)
        for sheet in book.worksheets:
            stem = src.stem
            if len(book.worksheets) > 1:
                stem += "_" + "".join("_" if ch in '<>"|' else ch for ch in sheet.title)
            out = free_name(folder, stem, ext)
            with open(out, "w", encoding="utf-8-sig", newline="") as file:
                writer = csv.writer(file, delimiter=";")
                for row in sheet.iter_rows(values_only=True):
                    writer.writerow(row)


def convert_media(src, folder, ext):
    import imageio_ffmpeg

    out = free_name(folder, src.stem, ext)
    command = [imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-i", str(src)]
    if "." + ext in AUDIO:
        command.append("-vn")  # только звук
    command.append(str(out))
    done = subprocess.run(command, capture_output=True,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if done.returncode != 0:
        out.unlink(missing_ok=True)
        lines = done.stderr.decode("utf-8", "replace").strip().splitlines()
        raise RuntimeError(lines[-1] if lines else "ошибка ffmpeg")


def convert(src, folder, ext):
    kind = src.suffix.lower()
    if kind in DOCS:
        convert_document(src, folder, ext)
    elif kind in IMAGES:
        convert_image(src, folder, ext)
    elif kind in TABLES:
        convert_table(src, folder, ext)
    else:
        convert_media(src, folder, ext)


class App:
    def __init__(self, root):
        self.root = root
        self.files = []
        self.folder = None
        self.busy = False
        self.messages = queue.Queue()
        root.title("Конвертер файлов")
        root.geometry("640x420")
        root.minsize(560, 360)

        top = ttk.Frame(root, padding=10)
        top.pack(fill="x")
        ttk.Button(top, text="Добавить файлы", command=self.add).pack(side="left")
        ttk.Button(top, text="Убрать выбранные", command=self.remove).pack(side="left", padx=6)
        ttk.Button(top, text="Очистить", command=self.clear).pack(side="left")

        self.listbox = tk.Listbox(root, selectmode="extended")
        self.listbox.pack(fill="both", expand=True, padx=10)

        middle = ttk.Frame(root, padding=10)
        middle.pack(fill="x")
        ttk.Label(middle, text="Преобразовать в").pack(side="left")
        self.format = ttk.Combobox(middle, state="readonly", width=8)
        self.format.pack(side="left", padx=6)
        ttk.Button(middle, text="Папка для результата", command=self.choose).pack(side="left")
        self.button = ttk.Button(middle, text="Конвертировать", command=self.start)
        self.button.pack(side="right")

        self.status = tk.StringVar(value="Результат сохранится рядом с исходным файлом")
        ttk.Label(root, textvariable=self.status, padding=10, wraplength=600).pack(fill="x")

    def add(self):
        if self.busy:
            return
        known = DOCS | IMAGES | TABLES | AUDIO | VIDEO
        mask = " ".join("*" + e for e in sorted(known))
        for name in filedialog.askopenfilenames(filetypes=[("Поддерживаемые", mask)]):
            path = Path(name).resolve()
            if path.suffix.lower() in known and path not in self.files:
                self.files.append(path)
                self.listbox.insert("end", str(path))
        self.update_formats()

    def remove(self):
        if self.busy:
            return
        for index in reversed(self.listbox.curselection()):
            self.listbox.delete(index)
            del self.files[index]
        self.update_formats()

    def clear(self):
        if self.busy:
            return
        self.files.clear()
        self.listbox.delete(0, "end")
        self.update_formats()

    def update_formats(self):
        common = None
        for path in self.files:
            options = targets(path.suffix.lower())
            common = options if common is None else [t for t in common if t in options]
        self.format["values"] = common or []
        self.format.set(common[0] if common else "")
        if self.files and not common:
            self.status.set("У этих файлов нет общего формата. Добавьте файлы одного типа.")
        else:
            self.status.set(f"Файлов в списке {len(self.files)}")

    def choose(self):
        name = filedialog.askdirectory()
        if name:
            self.folder = Path(name).resolve()
            self.status.set(f"Результат сохранится в {self.folder}")

    def start(self):
        if self.busy:
            return
        ext = self.format.get()
        if not self.files or not ext:
            messagebox.showinfo("Конвертер", "Добавьте файлы и выберите формат.")
            return
        self.busy = True
        self.button.config(state="disabled")
        args = (list(self.files), self.folder, ext)
        threading.Thread(target=self.work, args=args, daemon=True).start()
        self.root.after(100, self.poll)

    def work(self, files, folder, ext):
        errors = []
        for number, path in enumerate(files, 1):
            self.messages.put(("status", f"{number} из {len(files)}. {path.name}"))
            try:
                convert(path, folder or path.parent, ext)
            except Exception as error:
                errors.append(f"{path.name}. {error}")
        self.messages.put(("done", (len(files) - len(errors), errors)))

    def poll(self):
        while not self.messages.empty():
            kind, data = self.messages.get()
            if kind == "status":
                self.status.set(data)
                continue
            good, errors = data
            self.busy = False
            self.button.config(state="normal")
            self.status.set(f"Готово. Преобразовано файлов {good}")
            if errors:
                messagebox.showerror("Не получилось", "\n\n".join(errors[:5]))
        if self.busy:
            self.root.after(100, self.poll)


if __name__ == "__main__":
    window = tk.Tk()
    App(window)
    window.mainloop()
