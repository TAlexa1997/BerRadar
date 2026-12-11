import os
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

SCRIPTS = [
    ("Összefűzés", [
        "1_sablon_keszito.py",
        "2_osszefuzo_normal.py",
        "3_osszefuzo_problemas.py",
        "4_struktura_ellenorzo.py"
    ]),
    ("Név elemzés ", "5_nev_elemzes.py"),
    ("Költségplafon vizsgálat ", "6_koltsegplafon.py"),
    ("Átfedés vizsgálat – Több projekt ", "7_atfedes_tobb_projekt.py"),
    ("Átfedés vizsgálat – Azonos projekt, eltérő jogcím", "8_atfedes_azonos_projekt.py"),
    ("Heti 48 órás limit vizsgálat", "9_48_oras_limit.py")
]


def _decode_console_line(raw_line: bytes) -> str:
    if not raw_line:
        return ""
    for enc in ("utf-8", "cp1250", "cp850"):
        try:
            return raw_line.decode(enc).rstrip("\r\n")
        except UnicodeDecodeError:
            continue
    return raw_line.decode("utf-8", errors="replace").rstrip("\r\n")


class BervizsgalatDashboard:
    def __init__(self, root):
        self.root = root
        self.root.title("BérRadar – Központi Vezérlőpult")
        self.root.geometry("1040x810")
        self.root.configure(bg="#f4f6f8")

        self._icon_photo = None
        self.set_window_icon()

        self.bg_color = "#f4f6f8"
        self.card_bg = "#ffffff"
        self.text_dark = "#2d3748"
        self.btn_green = "#2e7d32"
        self.btn_green_hover = "#1b5e20"
        self.btn_blue = "#1565c0"
        self.btn_blue_hover = "#0d47a1"

        title_frame = tk.Frame(root, bg=self.bg_color)
        title_frame.pack(fill=tk.X, padx=20, pady=(15, 10))

        tk.Label(
            title_frame, text="BérRadar",
            font=("Segoe UI", 16, "bold"), bg=self.bg_color, fg="#1a237e"
        ).pack(anchor="w")

        tk.Label(
                    title_frame, text="Központi vezérlőpult bérvizsgálat automatizációhoz",
                    font=("Segoe UI", 9), bg=self.bg_color, fg="#718096"
                ).pack(anchor="w")

        folder_frame = tk.LabelFrame(
            root, text=" Munkamappák és konfiguráció ",
            font=("Segoe UI", 10, "bold"), bg=self.card_bg, fg=self.text_dark,
            bd=1, relief="solid", padx=15, pady=10
        )
        folder_frame.pack(fill=tk.X, padx=20, pady=5)
        folder_frame.grid_columnconfigure(1, weight=1)

        self.input_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.feor_var = tk.StringVar()

        def create_path_row(parent, row_idx, label_text, text_var, command):
            tk.Label(
                parent, text=label_text, font=("Segoe UI", 9),
                bg=self.card_bg, fg=self.text_dark
            ).grid(row=row_idx, column=0, sticky="w", pady=5)
            entry = tk.Entry(
                parent, textvariable=text_var, font=("Segoe UI", 9),
                bg="#f7fafc", fg="#2d3748", bd=1, relief="solid", state="readonly"
            )
            entry.grid(row=row_idx, column=1, padx=10, pady=5, sticky="ew")
            btn = tk.Button(
                parent, text="Tallózás...", font=("Segoe UI", 9, "bold"),
                bg="#e2e8f0", fg="#2d3748", activebackground="#cbd5e0",
                bd=0, relief="flat", padx=12, pady=4, cursor="hand2", command=command
            )
            btn.grid(row=row_idx, column=2, pady=5)

        create_path_row(folder_frame, 0, "Vizsgált fájlok :", self.input_var, self.browse_input)
        create_path_row(folder_frame, 1, "Mentés helye (Eredmények):", self.output_var, self.browse_output)
        create_path_row(folder_frame, 2, "FEOR ellenőrző lista (Opcionális Excel):", self.feor_var, self.browse_feor)

        main_frame = tk.Frame(root, bg=self.bg_color)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        left_panel = tk.Frame(main_frame, bg=self.card_bg, bd=1, relief="solid", padx=15, pady=15)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))

        tk.Label(
            left_panel, text="Válaszd ki a futtatandó lépést:",
            font=("Segoe UI", 10, "bold"), bg=self.card_bg, fg=self.text_dark
        ).pack(anchor="w", pady=(0, 8))

        self.buttons = []
        for text, script in SCRIPTS:
            btn = tk.Button(
                left_panel, text=text, font=("Segoe UI", 9, "bold"),
                bg=self.btn_green, fg="white", activebackground=self.btn_green_hover,
                activeforeground="white", bd=0, relief="flat", width=46, height=2,
                cursor="hand2", command=lambda s=script: self.run_script_thread(s)
            )
            btn.pack(pady=3)
            self.buttons.append(btn)

        tk.Frame(left_panel, height=1, bg="#e2e8f0").pack(fill=tk.X, pady=10)

        self.btn_run_all = tk.Button(
            left_panel, text="ÖSSZES LÉPÉS FUTTATÁSA SORBAN ",
            font=("Segoe UI", 9, "bold"), bg=self.btn_blue, fg="white",
            activebackground=self.btn_blue_hover, activeforeground="white",
            bd=0, relief="flat", width=46, height=2, cursor="hand2",
            command=self.run_all_scripts_thread
        )
        self.btn_run_all.pack(pady=2)

        right_panel = tk.Frame(main_frame, bg=self.card_bg, bd=1, relief="solid", padx=15, pady=15)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        tk.Label(
            right_panel, text="Napló és eredmények:",
            font=("Segoe UI", 10, "bold"), bg=self.card_bg, fg=self.text_dark
        ).pack(anchor="w", pady=(0, 5))

        progress_frame = tk.Frame(right_panel, bg=self.card_bg)
        progress_frame.pack(fill=tk.X, pady=(0, 8))

        self.progress_var = tk.DoubleVar(value=0)
        self.progress_bar = ttk.Progressbar(
            progress_frame, orient="horizontal", length=100,
            mode="determinate", variable=self.progress_var
        )
        self.progress_bar.pack(fill=tk.X, side=tk.TOP, pady=(0, 3))

        self.progress_label = tk.Label(
            progress_frame, text="Készenlét (0%)",
            font=("Segoe UI", 9), bg=self.card_bg, fg="#4a5568"
        )
        self.progress_label.pack(anchor="e")

        self.console = scrolledtext.ScrolledText(
            right_panel, wrap=tk.WORD, font=("Consolas", 9),
            bg="#1e1e1e", fg="#d4d4d4", insertbackground="white", bd=0, relief="flat"
        )
        self.console.pack(fill=tk.BOTH, expand=True)

    def set_window_icon(self):
        if getattr(sys, "frozen", False):
            base_dir = os.path.dirname(os.path.abspath(sys.executable))
            meipass_dir = getattr(sys, "_MEIPASS", base_dir)
            candidates = [
                os.path.join(base_dir, "img", "icon.png"),
                os.path.join(meipass_dir, "img", "icon.png"),
            ]
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
            candidates = [os.path.join(base_dir, "img", "icon.png")]

        for icon_path in candidates:
            if os.path.exists(icon_path):
                try:
                    if HAS_PIL:
                        img = Image.open(icon_path)
                        self._icon_photo = ImageTk.PhotoImage(img)
                    else:
                        self._icon_photo = tk.PhotoImage(file=icon_path)
                    self.root.iconphoto(True, self._icon_photo)
                    return
                except Exception:
                    pass

    def browse_input(self):
        folder = filedialog.askdirectory(title="Válassza ki a bemeneti mappát")
        if folder:
            self.input_var.set(folder)

    def browse_output(self):
        folder = filedialog.askdirectory(title="Válassza ki a kimeneti mappát")
        if folder:
            self.output_var.set(folder)

    def browse_feor(self):
        file_path = filedialog.askopenfilename(
            title="Válassza ki a FEOR ellenőrző lista Excel fájlt",
            filetypes=[("Excel fájlok", "*.xlsx *.xls"), ("Minden fájl", "*.*")]
        )
        if file_path:
            self.feor_var.set(file_path)

    def log(self, message):
        self.console.insert(tk.END, message + "\n")
        self.console.see(tk.END)
        self.root.update_idletasks()

    def set_buttons_state(self, state):
        for btn in self.buttons:
            btn.config(state=state)
        self.btn_run_all.config(state=state)

    def validate_folders(self, script_name=None):
        if not self.input_var.get() or not self.output_var.get():
            messagebox.showwarning(
                "Hiányzó adatok",
                "Kérlek, add meg a BEMENETI és a KIMENETI mappát is!"
            )
            return False

        scripts_to_check = (
            script_name if isinstance(script_name, (list, tuple)) else [script_name]
        )
        if "9_48_oras_limit.py" in scripts_to_check and not self.feor_var.get():
            messagebox.showwarning(
                "Hiányzó FEOR fájl",
                "A 9. lépéshez (48 órás limit) ki kell választani a FEOR Excel fájlt!"
            )
            return False
        return True

    def execute_script(self, script_name):
        base_name = os.path.splitext(script_name)[0]
        exe_filename = base_name + ".exe"

        if getattr(sys, "frozen", False):
            base_dir = os.path.dirname(os.path.abspath(sys.executable))
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))

        exe_path = os.path.join(base_dir, "exe", exe_filename)

        if not os.path.exists(exe_path):
            self.log(f"[HIBA] Az al-program nem található: {exe_path}\n")
            return False

        self.log(f">>> INDÍTÁS: {exe_filename} ...")

        env = os.environ.copy()
        env["BER_INPUT_DIR"] = self.input_var.get()
        env["BER_OUTPUT_DIR"] = self.output_var.get()
        env["BER_FEOR_FILE"] = self.feor_var.get()
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"

        startupinfo = None
        creationflags = 0
        if os.name == "nt":
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            creationflags = subprocess.CREATE_NO_WINDOW

        try:
            process = subprocess.Popen(
                [exe_path],
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=False, bufsize=1, env=env,
                startupinfo=startupinfo, creationflags=creationflags
            )
            for raw_line in process.stdout:
                decoded = _decode_console_line(raw_line).strip()
                if decoded:
                    self.log(decoded)
            process.wait()

            if process.returncode == 0:
                self.log(f"--- SIKERES BEFEJEZÉS: {exe_filename} ---\n")
                return True
            else:
                self.log(f"--- HIBA TÖRTÉNT A FUTÁS SORÁN (Kód: {process.returncode}) ---\n")
                return False
        except Exception as e:
            self.log(f"[KRITIKUS HIBA] {e}\n")
            return False

    def run_script_thread(self, script_name):
        if not self.validate_folders(script_name):
            return

        def target():
            self.set_buttons_state(tk.DISABLED)
            self.console.delete(1.0, tk.END)

            sub_scripts = (
                script_name if isinstance(script_name, (list, tuple)) else [script_name]
            )
            total = len(sub_scripts)

            self.progress_bar.config(maximum=total, mode="determinate")

            for idx, s in enumerate(sub_scripts):
                self.progress_var.set(idx)
                percent = int((idx / total) * 100)
                self.progress_label.config(
                    text=f"Futás alatt: {idx+1}/{total}. lépés ({percent}%) – {s}"
                )
                self.root.update_idletasks()

                success = self.execute_script(s)
                if not success:
                    self.progress_label.config(text="Hiba történt a folyamatban.")
                    self.set_buttons_state(tk.NORMAL)
                    return

            self.progress_var.set(total)
            self.progress_label.config(text="Kész! (100%)")
            self.set_buttons_state(tk.NORMAL)
            messagebox.showinfo(
                "Kész",
                "A kiválasztott folyamatcsoport futtatása befejeződött."
            )

        threading.Thread(target=target, daemon=True).start()

    def run_all_scripts_thread(self):
        if not self.validate_folders("ALL"):
            return

        if not self.feor_var.get():
            valasz = messagebox.askyesno(
                "Nincs kiválasztva FEOR fájl",
                "Nem választottál ki FEOR listát. A 9. lépés (48 órás limit) "
                "így kihagyhatja a FEOR-alapú számítást.\n\n"
                "Biztosan folytatni akarod az összes lépést?"
            )
            if not valasz:
                return

        def target():
            self.set_buttons_state(tk.DISABLED)
            self.console.delete(1.0, tk.END)
            self.log("TELJES AUTOMATIZÁCIÓ INDÍTÁSA")
            self.log("Célmunkafüzetek a kimeneti mappában:")
            self.log("  1) BerRadar_osszesitett_jelentes.xlsx (1–5. lépés lapjai)")
            self.log("  2) vizsgálati_eredmények.xlsx (6–9. lépés lapjai)\n")

            all_individual_scripts = []
            for _, item in SCRIPTS:
                if isinstance(item, (list, tuple)):
                    all_individual_scripts.extend(item)
                else:
                    all_individual_scripts.append(item)

            total_steps = len(all_individual_scripts)
            self.progress_bar.config(maximum=total_steps, mode="determinate")

            current_step = 1
            for _, item in SCRIPTS:
                sub_scripts = item if isinstance(item, (list, tuple)) else [item]
                for script in sub_scripts:
                    percent = int(((current_step - 1) / total_steps) * 100)
                    self.progress_var.set(current_step - 1)
                    self.progress_label.config(
                        text=(
                            f"Folyamatban: {current_step}/{total_steps}. lépés "
                            f"({percent}%) – {script}"
                        )
                    )
                    self.root.update_idletasks()

                    success = self.execute_script(script)
                    if not success:
                        self.progress_label.config(text="Megszakítva hiba miatt.")
                        self.log("=== AZ AUTOMATIZÁCIÓ MEGSZAKADT EGY HIBA MIATT ===")
                        self.set_buttons_state(tk.NORMAL)
                        return
                    current_step += 1

            self.progress_var.set(total_steps)
            self.progress_label.config(text="Minden folyamat sikeresen lefutott! (100%)")
            self.log("=== MINDEN FOLYAMAT SIKERESEN LEFUTOTT ===")
            self.set_buttons_state(tk.NORMAL)
            messagebox.showinfo(
                "Siker!",
                "Az összes lépés sikeresen lefutott!\n\n"
                "Elkészült munkafüzetek:\n"
                "• BerRadar_osszesitett_jelentes.xlsx\n"
                "• vizsgálati_eredmények.xlsx"
            )

        threading.Thread(target=target, daemon=True).start()


if __name__ == "__main__":
    root = tk.Tk()
    app = BervizsgalatDashboard(root)
    root.mainloop()