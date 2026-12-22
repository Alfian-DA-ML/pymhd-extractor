import os
import queue
import multiprocessing as mp

import customtkinter as ctk
from tkinter import messagebox, filedialog

from script.convert_files import convert_file, detect_report_type, REPORT_LABELS

APP_TITLE = "PYBYMHD Extractor v1.0"


# Jalan di proses terpisah supaya UI tidak freeze
def run_job(file_path, report_type, output_dir, q):
    try:
        log = lambda m: q.put(("log", m))
        out, result = convert_file(file_path, report_type, output_dir, log=log)
        q.put(("done", str(out), result.get("has_warning", False)))
    except Exception as e:
        q.put(("error", str(e)))


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("640x520")
        self.resizable(False, False)

        container = ctk.CTkFrame(self, fg_color="transparent")
        container.pack(fill="both", expand=True)
        container.grid_rowconfigure(0, weight=1)
        container.grid_columnconfigure(0, weight=1)

        self.pages = {}
        for Page in (HomePage, ExtractPage):
            page = Page(container, self)
            page.grid(row=0, column=0, sticky="nsew")
            self.pages[Page.__name__] = page

        self.show("HomePage")

    def show(self, name):
        self.pages[name].tkraise()


class HomePage(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color="transparent")

        ctk.CTkLabel(self, text="PYBYMHD Extractor",
                     font=ctk.CTkFont(size=26, weight="bold")).pack(pady=(100, 6))
        ctk.CTkLabel(self, text="Convert PDF laporan menjadi Excel siap olah",
                     text_color="gray").pack(pady=(0, 40))

        ctk.CTkButton(self, text="Extract Data", width=260, height=50,
                      font=ctk.CTkFont(size=16, weight="bold"),
                      command=lambda: app.show("ExtractPage")).pack(pady=10)

        ctk.CTkLabel(self, text=APP_TITLE, text_color="gray",
                     font=ctk.CTkFont(size=11)).pack(side="bottom", pady=10)


class ExtractPage(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color="transparent")
        self.file_path = None
        self.output_dir = None
        self.proc = None
        self.label_to_key = {v: k for k, v in REPORT_LABELS.items()}

        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=20, pady=(15, 5))
        ctk.CTkButton(header, text="Kembali", width=90, fg_color="gray",
                      command=lambda: app.show("HomePage")).pack(side="left")
        ctk.CTkLabel(header, text="Extract Data (PDF ke Excel)",
                     font=ctk.CTkFont(size=20, weight="bold")).pack(side="left", padx=15)

        box = ctk.CTkFrame(self)
        box.pack(fill="x", padx=20, pady=10)
        ctk.CTkButton(box, text="Pilih PDF", width=120,
                      command=self.pick_file).grid(row=0, column=0, padx=12, pady=10)
        self.file_label = ctk.CTkLabel(box, text="Belum ada file dipilih",
                                       text_color="gray", anchor="w")
        self.file_label.grid(row=0, column=1, sticky="w")

        ctk.CTkLabel(box, text="Jenis laporan:").grid(row=1, column=0, padx=12, pady=(0, 10))
        self.type_menu = ctk.CTkOptionMenu(box, values=list(REPORT_LABELS.values()), width=300)
        self.type_menu.grid(row=1, column=1, sticky="w", pady=(0, 10))

        actions = ctk.CTkFrame(self, fg_color="transparent")
        actions.pack(fill="x", padx=20)
        self.run_btn = ctk.CTkButton(actions, text="Convert", command=self.start, state="disabled")
        self.run_btn.pack(side="left")
        self.open_btn = ctk.CTkButton(actions, text="Buka Folder Hasil", fg_color="green",
                                      state="disabled", command=self.open_folder)
        self.open_btn.pack(side="left", padx=10)

        self.progress = ctk.CTkProgressBar(self, mode="indeterminate")
        self.progress.set(0)
        self.progress.pack(fill="x", padx=20, pady=15)

        self.log_box = ctk.CTkTextbox(self, state="disabled")
        self.log_box.pack(fill="both", expand=True, padx=20, pady=(0, 20))

    def pick_file(self):
        path = filedialog.askopenfilename(title="Pilih PDF", filetypes=[("PDF files", "*.pdf")])
        if not path:
            return
        self.file_path = path
        name = os.path.basename(path)
        self.file_label.configure(text=name, text_color=("black", "white"))
        detected = detect_report_type(name)
        if detected:
            self.type_menu.set(REPORT_LABELS[detected])
        self.run_btn.configure(state="normal")

    def log(self, msg):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def start(self):
        output_dir = filedialog.askdirectory(title="Pilih folder untuk menyimpan hasil")
        if not output_dir:
            return
        report_type = self.label_to_key[self.type_menu.get()]

        self.run_btn.configure(state="disabled", text="Memproses...")
        self.open_btn.configure(state="disabled")
        self.progress.start()
        self.log("-" * 40)

        self.queue = mp.Queue()
        self.proc = mp.Process(target=run_job, daemon=True,
                               args=(self.file_path, report_type, output_dir, self.queue))
        self.proc.start()
        self.after(100, self._poll)

    # Cek pesan dari proses convert tiap 100 ms
    def _poll(self):
        try:
            while True:
                msg = self.queue.get_nowait()
                if msg[0] == "log":
                    self.log(msg[1])
                elif msg[0] == "done":
                    self.output_dir = msg[1]
                    self._reset()
                    self._done(msg[2])
                    return
                elif msg[0] == "error":
                    self.log(f"ERROR: {msg[1]}")
                    self._reset()
                    messagebox.showerror("Gagal", msg[1])
                    return
        except queue.Empty:
            pass

        if self.proc.is_alive():
            self.after(100, self._poll)
        else:
            self._reset()
            messagebox.showerror("Gagal", "Proses berhenti tanpa hasil.")

    def _done(self, warn):
        if warn:
            messagebox.showwarning("Selesai", "Ada selisih/nilai kosong. Periksa sheet Validasi.")
        else:
            messagebox.showinfo("Selesai", "File berhasil diproses.")

    def _reset(self):
        self.progress.stop()
        self.progress.set(0)
        self.run_btn.configure(state="normal", text="Convert")
        if self.output_dir:
            self.open_btn.configure(state="normal")

    def open_folder(self):
        if self.output_dir:
            os.startfile(self.output_dir)


if __name__ == "__main__":
    mp.freeze_support()
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    App().mainloop()