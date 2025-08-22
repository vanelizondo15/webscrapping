#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GUI sencilla (y bonita) para ejecutar tu scraping con insumos en Excel.
- Corre en mac/Win/Linux con Python 3 (sin .exe por ahora).
- Permite elegir carpeta de insumos (6 Excels + Catalogo.xlsx), notebook .ipynb o script .py,
  y la carpeta de salida.
- Valida archivos requeridos, muestra bitácora y abre la carpeta de salida al terminar.

Requisitos mínimos (para probar en Mac):
    pip install ttkbootstrap papermill pandas openpyxl nbformat nbclient

Ejecuta:
    python3 web.py
"""
import os
import sys
import subprocess
import importlib


# ------------------ ensure requirements ------------------
REQUIRED = [
"selenium",
"webdriver_manager",
"pandas",
"openpyxl",
"ttkbootstrap",
"papermill",
"nbformat",
"nbclient",
]


def ensure_requirements():
    missing = []
    for pkg in REQUIRED:
        try:
            importlib.import_module(pkg)
        except ImportError:
            missing.append(pkg)
        if missing:
            print("Faltan dependencias:", missing)
            ans = input("¿Quieres instalarlas automáticamente? (s/n): ")
        if ans.lower().startswith("s"):
            subprocess.check_call([sys.executable, "-m", "pip", "install", *missing])
        else:
            sys.exit("Instala dependencias manualmente y vuelve a correr.")


# ------------------ resto del código GUI ------------------
import os
import sys
import json
import threading
import queue
import subprocess
import datetime as dt


try:
    import ttkbootstrap as tb
    from ttkbootstrap.constants import *
    from tkinter import filedialog, messagebox
except Exception as e:
    print("Error importando ttkbootstrap/tkinter:", e)
    raise

# papermill es opcional si eliges ejecutar script .py
try:
    import papermill as pm  # type: ignore
except Exception:
    pm = None

APP_TITLE = "Scraper Home Depot — Interfaz"
CONFIG_NAME = "config.json"
DEFAULT_REQUIRED = [
    # ⇩ NOMBRES EXACTOS QUE COMPARTISTE
    "Base filtrada HomeDepot 080825.xlsx",
    "Base filtrada HomeDepot 110825.xlsx",
    "Base filtrada HomeDepot 120825.xlsx",
    "Base filtrada HomeDepot 130825.xlsx",
    "Base filtrada HomeDepot 140825.xlsx",
    "Base filtrada HomeDepot 150825.xlsx",
    "catalogos 1.xlsx",   # catálogo
]

# ------------------ utilidades de config ------------------

def app_base_dir() -> str:
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def config_path() -> str:
    return os.path.join(app_base_dir(), CONFIG_NAME)


def load_config():
    cfg = {
        "project_folder": "",
        "output_folder": "",
        "notebook_path": "",
        "script_path": "",
        "required_files": DEFAULT_REQUIRED,
        "open_when_done": True,
        "mode": "ipynb",  # "ipynb" o "script"
    }
    try:
        with open(config_path(), 'r', encoding='utf-8') as f:
            saved = json.load(f)
            cfg.update(saved)
    except Exception:
        pass
    return cfg


def save_config(cfg):
    try:
        with open(config_path(), 'w', encoding='utf-8') as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("No se pudo guardar config:", e)

# ------------------ logger a la UI ------------------

class Logger:
    def __init__(self, text_widget):
        self.text = text_widget
        self.queue = queue.Queue()

    def write(self, msg: str):
        self.queue.put(msg)

    def flush(self):
        pass

    def pump(self):
        try:
            while True:
                msg = self.queue.get_nowait()
                self.text.configure(state='normal')
                self.text.insert('end', msg)
                self.text.see('end')
                self.text.configure(state='disabled')
        except queue.Empty:
            pass

# --- 🔌 BACKEND HOOK -------------------------------------------------
# Punto único para llamar al backend del notebook. Si más adelante cambias
# a otro mecanismo (API/cola/lib interna), solo ajusta esta función.

def call_backend_ipynb(nb_path: str, params: dict, out_nb_path: str):
    if pm is None:
        raise RuntimeError('papermill no está disponible. Instala con: pip install papermill')
    pm.execute_notebook(
        nb_path,
        out_nb_path,
        parameters=params,
        progress_bar=False,
        report_mode=False,
    )

# ------------------ GUI principal ------------------

class ScraperGUI(tb.Window):
    def __init__(self):
        super().__init__(themename='cosmo')
        self.title(APP_TITLE)
        self.geometry('960x680')
        self.resizable(True, True)
        # ...existing code...
        navy = "#14213d"  # azul marino
        style = tb.Style()
        style.configure(
            "Navy.TButton",
            background=navy,
            foreground="white",
            font=("Poppins", 12, "bold"),
            borderwidth=1,
            focusthickness=3,
            focuscolor="none"
        )
# ...existing code...
        self.cfg = load_config()
        self._build_ui()

        self.logger = Logger(self.log_text)
        self.after(120, self._poll_logger)

        self.worker_thread = None
        self.stop_flag = False

    # ---- construcción de UI
    def _build_ui(self):
        header = tb.Label(self, text=APP_TITLE, font=('Poppins', 18, 'bold'))
        header.pack(pady=(12, 6))

        desc = tb.Label(
            self,
            text=(
                "Selecciona la carpeta con los Excel de contexto y el Catalogo. "
                "Elige si ejecutarás Notebook (.ipynb) o Script (.py), valida y corre."
            ),
            wraplength=900,
            justify='center',
            font=('Poppins', 12),
        )
        desc.pack(pady=(0, 8))

        main = tb.Frame(self)
        main.pack(fill='both', expand=True, padx=14, pady=8)

        # panel izquierdo (rutas y opciones)
        left = tb.Labelframe(main, text='Rutas y opciones', bootstyle='primary')
        left.pack(side='left', fill='y', padx=(0, 8))

        # carpeta de proyecto (excels)
        self.project_var = tb.StringVar(value=self.cfg.get('project_folder', ''))
        tb.Label(left, text='Carpeta con Excels (contexto + Catalogo):').pack(anchor='w', padx=8, pady=(8, 2))
        proj_row = tb.Frame(left); proj_row.pack(fill='x', padx=8)
        tb.Entry(proj_row, textvariable=self.project_var, width=42).pack(side='left', fill='x', expand=True)
        tb.Button(proj_row, text='Elegir…', command=self._choose_project).pack(side='left', padx=6)

        # modo ejecucion
        self.mode_var = tb.StringVar(value=self.cfg.get('mode', 'ipynb'))
        tb.Label(left, text='Modo de ejecución:').pack(anchor='w', padx=8, pady=(12, 2))
        mode_row = tb.Frame(left); mode_row.pack(anchor='w', padx=8)
        tb.Radiobutton(mode_row, text='Notebook (.ipynb)', variable=self.mode_var, value='ipynb', command=self._toggle_mode).pack(anchor='w')
        tb.Radiobutton(mode_row, text='Script (.py)', variable=self.mode_var, value='script', command=self._toggle_mode).pack(anchor='w')

        # notebook path
        self.nb_var = tb.StringVar(value=self.cfg.get('notebook_path', ''))
        self.nb_row = tb.Frame(left); self.nb_row.pack(fill='x', padx=8, pady=(6, 0))
        tb.Label(self.nb_row, text='Notebook (.ipynb):').pack(anchor='w')
        nb_sub = tb.Frame(self.nb_row); nb_sub.pack(fill='x')
        tb.Entry(nb_sub, textvariable=self.nb_var, width=42).pack(side='left', fill='x', expand=True)
        tb.Button(nb_sub, text='Buscar…', command=self._choose_notebook).pack(side='left', padx=6)

        # script path
        self.script_var = tb.StringVar(value=self.cfg.get('script_path', ''))
        self.sc_row = tb.Frame(left); self.sc_row.pack(fill='x', padx=8, pady=(6, 0))
        tb.Label(self.sc_row, text='Script (.py):').pack(anchor='w')
        sc_sub = tb.Frame(self.sc_row); sc_sub.pack(fill='x')
        tb.Entry(sc_sub, textvariable=self.script_var, width=42).pack(side='left', fill='x', expand=True)
        tb.Button(sc_sub, text='Buscar…', command=self._choose_script).pack(side='left', padx=6)

        # carpeta salida
        self.output_var = tb.StringVar(value=self.cfg.get('output_folder', ''))
        tb.Label(left, text='Carpeta de salida:').pack(anchor='w', padx=8, pady=(12, 2))
        out_row = tb.Frame(left); out_row.pack(fill='x', padx=8)
        tb.Entry(out_row, textvariable=self.output_var, width=42).pack(side='left', fill='x', expand=True)
        tb.Button(out_row, text='Elegir…', command=self._choose_output).pack(side='left', padx=6)

        # abrir al terminar
        self.open_done = tb.BooleanVar(value=bool(self.cfg.get('open_when_done', True)))
        tb.Checkbutton(left, text='Abrir carpeta de salida al terminar', variable=self.open_done).pack(anchor='w', padx=8, pady=(8, 8))

        # botones
        btn_row = tb.Frame(left); btn_row.pack(fill='x', padx=8, pady=(8, 8))
        self.run_btn = tb.Button(btn_row, text='▶ Ejecutar', style="PrettyBlue.TButton", command=self._on_run)
        self.run_btn.pack(side='left', fill='x', expand=True)
        self.stop_btn = tb.Button(btn_row, text='■ Cancelar', style="Navy.TButton", command=self._on_cancel, state='disabled')
        self.stop_btn.pack(side='left', fill='x', expand=True, padx=(8, 0))

        # panel derecho (requeridos + log)
        right = tb.Labelframe(main, text='Archivos requeridos y bitácora')
        right.pack(side='left', fill='both', expand=True)

        tb.Label(right, text='Archivos requeridos (un nombre por línea):').pack(anchor='w', padx=8, pady=(8, 2))
        self.req_text = tb.Text(right, height=8)
        self.req_text.pack(fill='x', padx=8)
        self.req_text.insert('1.0', '\n'.join(self.cfg.get('required_files', DEFAULT_REQUIRED)))
        tb.Button(right, text='Guardar lista de requeridos', command=self._save_required).pack(anchor='e', padx=8, pady=(4, 10))

        tb.Label(right, text='Bitácora:').pack(anchor='w', padx=8)
        self.log_text = tb.Text(right, height=16, state='disabled')
        self.log_text.pack(fill='both', expand=True, padx=8, pady=(0, 8))

        # barra estado
        status = tb.Frame(self)
        status.pack(fill='x', side='bottom')
        self.progress = tb.Progressbar(status, mode='indeterminate')
        self.progress.pack(fill='x', padx=10, pady=6)

        self._toggle_mode()

    # ---- timers / eventos
    def _poll_logger(self):
        # Drena la cola del logger y refresca el Text
        if hasattr(self, 'logger'):
            self.logger.pump()
        self.after(120, self._poll_logger)

    # ---- callbacks de UI
    def _choose_project(self):
        path = filedialog.askdirectory(title='Selecciona la carpeta con los Excels')
        if path:
            self.project_var.set(path)

    def _choose_notebook(self):
        path = filedialog.askopenfilename(title='Selecciona el Notebook', filetypes=[('Jupyter Notebook', '*.ipynb')])
        if path:
            self.nb_var.set(path)

    def _choose_script(self):
        path = filedialog.askopenfilename(title='Selecciona el Script', filetypes=[('Python', '*.py')])
        if path:
            self.script_var.set(path)

    def _choose_output(self):
        path = filedialog.askdirectory(title='Selecciona la carpeta de salida')
        if path:
            self.output_var.set(path)

    def _toggle_mode(self):
        mode = self.mode_var.get()
        if mode == 'ipynb':
            self.nb_row.pack_configure()
            self.sc_row.pack_forget()
        else:
            self.sc_row.pack_configure()
            self.nb_row.pack_forget()

    def _save_required(self):
        reqs = [line.strip() for line in self.req_text.get('1.0', 'end').splitlines() if line.strip()]
        if not reqs:
            messagebox.showwarning('Atención', 'La lista de requeridos no puede quedar vacía.')
            return
        self.cfg['required_files'] = reqs
        save_config(self.cfg)
        messagebox.showinfo('OK', 'Lista actualizada y guardada.')

    # ---- validación y ejecución
    def _validate_inputs(self):
        proj = self.project_var.get().strip()
        out = self.output_var.get().strip()
        mode = self.mode_var.get()
        nb = self.nb_var.get().strip()
        sc = self.script_var.get().strip()

        if not proj or not os.path.isdir(proj):
            return False, 'Selecciona una carpeta válida con los Excels requeridos.'
        if not out or not os.path.isdir(out):
            return False, 'Selecciona una carpeta de salida válida.'
        if mode == 'ipynb':
            if not nb or not os.path.isfile(nb) or not nb.lower().endswith('.ipynb'):
                return False, 'Selecciona un Notebook .ipynb válido.'
            if pm is None:
                return False, 'papermill no está instalado. Instala con: pip install papermill'
        else:
            if not sc or not os.path.isfile(sc) or not sc.lower().endswith('.py'):
                return False, 'Selecciona un Script .py válido.'

        # validar requeridos
        missing = []
        reqs = [line.strip() for line in self.req_text.get('1.0', 'end').splitlines() if line.strip()]
        for name in reqs:
            if not os.path.isfile(os.path.join(proj, name)):
                missing.append(name)
        if missing:
            return False, 'Faltan archivos requeridos en la carpeta seleccionada:\n- ' + '\n- '.join(missing)

        return True, ''

    def _on_run(self):
        ok, msg = self._validate_inputs()
        if not ok:
            messagebox.showerror('Error', msg)
            return

        # guardar config
        self.cfg.update({
            'project_folder': self.project_var.get().strip(),
            'output_folder': self.output_var.get().strip(),
            'notebook_path': self.nb_var.get().strip(),
            'script_path': self.script_var.get().strip(),
            'open_when_done': bool(self.open_done.get()),
            'mode': self.mode_var.get(),
            'required_files': [line.strip() for line in self.req_text.get('1.0', 'end').splitlines() if line.strip()],
        })
        save_config(self.cfg)

        self.run_btn.config(state='disabled')
        self.stop_btn.config(state='normal')
        self.progress.start(12)
        self.log_text.configure(state='normal'); self.log_text.delete('1.0', 'end'); self.log_text.configure(state='disabled')
        self.stop_flag = False

        self.worker_thread = threading.Thread(target=self._run_worker, daemon=True)
        self.worker_thread.start()

    def _on_cancel(self):
        self.stop_flag = True
        self.logger.write("\n[!] Cancelación solicitada. Esperando a que termine la ejecución actual...\n")

    def _run_worker(self):
        start = dt.datetime.now()
        mode = self.mode_var.get()
        proj = self.project_var.get().strip()
        out = self.output_var.get().strip()
        try:
            self.logger.write(f"[Inicia] {start:%Y-%m-%d %H:%M:%S}\n")
            self.logger.write(f"Proyecto: {proj}\nSalida: {out}\nModo: {mode}\n\n")
            if mode == 'ipynb':
                nb_path = self.nb_var.get().strip()
                self._run_notebook(nb_path, proj, out)
            else:
                sc_path = self.script_var.get().strip()
                self._run_script(sc_path, proj, out)
            self.logger.write("\n[OK] Proceso finalizado.\n")
            if self.open_done.get():
                try:
                    if sys.platform.startswith('win'):
                        os.startfile(out)  # type: ignore
                    elif sys.platform == 'darwin':
                        subprocess.Popen(['open', out])
                    else:
                        subprocess.Popen(['xdg-open', out])
                except Exception as e:
                    self.logger.write(f"No se pudo abrir la carpeta: {e}\n")
        except Exception as e:
            self.logger.write(f"\n[ERROR] {e}\n")
            messagebox.showerror('Error en ejecución', str(e))
        finally:
            self.progress.stop()
            self.run_btn.config(state='normal')
            self.stop_btn.config(state='disabled')

    # ------------------ ejecutores ------------------
    def _run_notebook(self, nb_path: str, project_folder: str, output_folder: str):
        if pm is None:
            raise RuntimeError('papermill no está disponible.')
        nb_name = os.path.splitext(os.path.basename(nb_path))[0]
        out_nb = os.path.join(output_folder, f"{nb_name}_executed.ipynb")
        params = {
            'input_folder': project_folder,
            'output_folder': output_folder,
        }
        self.logger.write(f"Ejecutando backend IPYNB con parámetros: {params}\n")
        call_backend_ipynb(nb_path, params, out_nb)
        self.logger.write(f"Notebook ejecutado y guardado en: {out_nb}\n")

    def _run_script(self, script_path: str, project_folder: str, output_folder: str):
        cmd = [sys.executable, script_path, '--input', project_folder, '--output', output_folder]
        self.logger.write("Comando: " + " ".join(cmd) + "\n\n")
        with subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            bufsize=1,
            universal_newlines=True,
        ) as proc:
            for line in proc.stdout:  # type: ignore
                self.logger.write(line)
                if getattr(self, 'stop_flag', False):
                    try:
                        proc.terminate()
                    except Exception:
                        pass
                    self.logger.write("\n[!] Proceso terminado por el usuario.\n")
                    break
        rc = proc.wait() if proc and proc.poll() is None else 0
        if rc != 0:
            raise RuntimeError(f'El script devolvió código {rc}. Revisa la bitácora.')


if __name__ == '__main__':
    app = ScraperGUI()
    app.mainloop()
