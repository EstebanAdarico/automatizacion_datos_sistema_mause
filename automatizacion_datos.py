"""
AUTOMATIZACIÓN ANTAPACCAY
Excel simple -> Ventor

Flujo:
1. Selecciona el Excel (N° Reporte, Cliente, Item, Código, Canje, Cantidad)
2. Carga y previsualiza los datos en la tabla
3. Filtra por N° Reporte si se indica (opcional)
4. Por cada reporte detecta el tipo de cliente:
- COMPAÑÍA MINERA: código + cantidad (sin CANJE)
- KOMATSU-MITSUI : código + anticlick + canje + cantidad (EN CONSTRUCCIÓN)

Empaquetar: pyinstaller --onefile --noconsole automatizacion_datos.py
"""

import tkinter as tk
from tkinter import filedialog, ttk
from typing import Literal
import threading
import queue
import time
import pandas as pd
import pyautogui as ag
import pyperclip
import keyboard
from datetime import datetime, timedelta

# ================= CONFIGURACIÓN =================

ACTION_DELAY  = 0.3
TYPE_INTERVAL = 0.05
ag.FAILSAFE   = True

# ================= COORDENADAS VENTOR =================

COORD_NUEVO          = (61, 1017)
COORD_FECHA          = (1104, 270)
COORD_CLIENTE        = (581, 261)
COORD_ABC_CREAR      = (538, 926)

# Compañía Minera
COORD_INGRESAR_ID    = (754, 351)
COORD_ID_DOBLECLICK  = (761, 391)
COORD_CANTIDAD       = (915, 532)
COORD_GRABAR_CANT    = (943, 633)

# Komatsu-Mitsui (pendiente de mapear)
COORD_KOM_ANTICLICK  = (0, 0)    # TODO: capturar con F6
COORD_KOM_CANJE      = (0, 0)    # TODO: capturar con F6
COORD_KOM_CANTIDAD   = (0, 0)    # TODO: capturar con F6
COORD_KOM_GRABAR     = (0, 0)    # TODO: capturar con F6

COORD_GUARDAR_CERRAR = (1366, 860)
COORD_POST_GUARDAR   = (1118, 631)

# ================= ESTADO COMPARTIDO (hilo <-> GUI) =================

_log_queue   = queue.Queue()
_pause_event = threading.Event()
_abort_event = threading.Event()

# ================= COLUMNAS DEL EXCEL =================

COLS_EXCEL = ["N° REPORTE", "CLIENTE", "ITEM", "CÓDIGO", "CANJE", "CANTIDAD"]

# ================= UTILIDADES =================

def log(msg: str) -> None:
    ts   = time.strftime("[%H:%M:%S]")
    full = f"{ts} {msg}"
    print(full, flush=True)
    _log_queue.put(full)


def safe_str(x) -> str:
    if x is None:
        return ""
    s = str(x).strip()
    return "" if s.lower() == "nan" else s


def wait_controls() -> None:
    if _abort_event.is_set():
        raise KeyboardInterrupt("Abortado.")
    if _pause_event.is_set():
        log("Pausado. Presiona F8 o el boton para reanudar.")
        while _pause_event.is_set():
            if _abort_event.is_set():
                raise KeyboardInterrupt("Abortado.")
            time.sleep(0.2)
        log("Reanudado.")


def click_xy(x: int, y: int, doble: bool = False) -> None:
    ag.moveTo(x, y, duration=0.25)
    if doble:
        ag.doubleClick()
    else:
        ag.click()
    time.sleep(ACTION_DELAY)


def paste_text(text) -> None:
    pyperclip.copy("" if text is None else str(text))
    time.sleep(0.05)
    ag.hotkey("ctrl", "a")
    time.sleep(0.05)
    ag.hotkey("ctrl", "v")
    time.sleep(0.05)

# ================= FLUJO COMÚN =================

def _escribir_cliente(cliente: str) -> None:
    """Escribe el nombre del cliente en el campo de Ventor y lo selecciona del dropdown."""
    click_xy(*COORD_CLIENTE)
    keyboard.write(cliente, delay=TYPE_INTERVAL)  # keyboard.write maneja Ñ, tildes, etc.
    time.sleep(0.5)

    if es_komatsu(cliente):
        # Komatsu: la primera opción del dropdown ya es correcta → solo ENTER
        log(f"Cliente KOMATSU: seleccionando primera opcion")
        ag.press("enter")
    else:
        # Compañía Minera: bajar una posición en el dropdown → ENTER
        log(f"Cliente COMPANIA: bajando una posicion en dropdown")
        ag.press("down")
        ag.press("enter")

    time.sleep(0.3)


def iniciar_nueva_guia(cliente: str) -> None:
    log(f"=== NUEVA GUIA | {cliente} ===")
    click_xy(*COORD_NUEVO)

    fecha = (datetime.now() - timedelta(days=1)).strftime("%d/%m/%Y")
    click_xy(*COORD_FECHA, doble=True)
    paste_text(fecha)

    _escribir_cliente(cliente)

    click_xy(*COORD_ABC_CREAR)
    time.sleep(1)


def guardar_y_cerrar() -> None:
    log("Guardando y cerrando")
    click_xy(*COORD_GUARDAR_CERRAR)
    time.sleep(1)
    click_xy(*COORD_POST_GUARDAR)
    time.sleep(1)

# ================= FLUJO COMPAÑÍA MINERA =================

def ingresar_item_compania(codigo: str, cantidad: str) -> None:
    log(f"-> [COMPANIA] {codigo} | CANT: {cantidad}")
    click_xy(*COORD_INGRESAR_ID)
    paste_text(codigo)
    ag.press("enter")
    ag.press("enter")
    time.sleep(0.2)
    click_xy(*COORD_ID_DOBLECLICK, doble=True)
    click_xy(*COORD_CANTIDAD)
    paste_text(cantidad)
    click_xy(*COORD_GRABAR_CANT)

# ================= FLUJO KOMATSU-MITSUI (EN CONSTRUCCIÓN) =================

def ingresar_item_komatsu(codigo: str, canje: str, cantidad: str) -> None:
    log(f"-> [KOMATSU] {codigo} | CANJE: {canje} | CANT: {cantidad}")
    # Paso 1: ingresar código
    # Paso 2: anticlick en coordenada determinada
    # Paso 3: ingresar canje
    # Paso 4: ingresar cantidad y grabar
    pass  # TODO: implementar cuando se mapeen las coordenadas

# ================= DETECCIÓN DE TIPO DE CLIENTE =================

def es_komatsu(cliente: str) -> bool:
    return "KOMATSU" in cliente.upper()

# ================= LEER EXCEL =================

def leer_excel(ruta: str, filtro_reporte: str) -> list:
    log(f"Leyendo: {ruta}")
    df = pd.read_excel(ruta, header=0)
    df.columns = [str(c).strip().upper() for c in df.columns]

    log(f"Columnas detectadas: {list(df.columns)}")

    col_reporte  = next((c for c in df.columns if "REPORTE" in c), None)
    col_cliente  = next((c for c in df.columns if "CLIENTE" in c), None)
    col_codigo   = next((c for c in df.columns if "CODIGO"  in c or "CÓD" in c), None)
    col_canje    = next((c for c in df.columns if "CANJE"   in c), None)
    col_cantidad = next((c for c in df.columns if "CANTIDAD" in c or "CANT" in c), None)

    log(f"Reporte:{col_reporte} | Cliente:{col_cliente} | Codigo:{col_codigo} | Canje:{col_canje} | Cantidad:{col_cantidad}")

    if not all([col_reporte, col_cliente, col_codigo, col_cantidad]):
        log("ERROR: faltan columnas obligatorias (Reporte, Cliente, Codigo, Cantidad).")
        log("Verifica que la primera fila del Excel sea el encabezado.")
        return []

    assert col_reporte and col_cliente and col_codigo and col_cantidad

    if filtro_reporte:
        df[col_reporte] = df[col_reporte].astype(str).str.strip()
        df = df[df[col_reporte] == filtro_reporte.strip()]
        log(f"Filtro reporte '{filtro_reporte}': {len(df)} filas.")

    items = []
    for _, fila in df.iterrows():
        reporte  = safe_str(fila[col_reporte])
        cliente  = safe_str(fila[col_cliente])
        codigo   = safe_str(fila[col_codigo])
        canje    = safe_str(fila[col_canje]) if col_canje else ""
        cantidad = safe_str(fila[col_cantidad])

        if not cliente or not codigo or not cantidad:
            continue
        items.append((reporte, cliente, codigo, canje, cantidad))

    log(f"Items validos: {len(items)}")
    return items

# ================= AUTOMATIZACIÓN (HILO) =================

def run_automatizacion(ruta_excel: str, filtro_reporte: str) -> None:
    try:
        log("Pon Ventor al frente. Empezando en 5 segundos...")
        for i in range(5, 0, -1):
            wait_controls()
            log(f"{i}...")
            time.sleep(1)

        items = leer_excel(ruta_excel, filtro_reporte)
        if not items:
            log("No hay items para procesar.")
            return

        guias: dict = {}
        for reporte, cliente, codigo, canje, cantidad in items:
            key = (reporte, cliente)
            guias.setdefault(key, []).append((codigo, canje, cantidad))

        log(f"Guias a procesar: {len(guias)}")

        for (reporte, cliente), lineas in guias.items():
            log(f"=== REPORTE: {reporte} | CLIENTE: {cliente} ({len(lineas)} items) ===")
            iniciar_nueva_guia(cliente)

            for codigo, canje, cantidad in lineas:
                wait_controls()
                if es_komatsu(cliente):
                    ingresar_item_komatsu(codigo, canje, cantidad)
                else:
                    ingresar_item_compania(codigo, cantidad)

            guardar_y_cerrar()
            log(f"Guia completada: {reporte} - {cliente}")
            time.sleep(1)

        log("=== PROCESO COMPLETADO ===")

    except KeyboardInterrupt as e:
        log(f"Proceso detenido: {e}")
    except Exception as e:
        log(f"ERROR: {e}")
        import traceback
        log(traceback.format_exc())

# ================= COLORES =================

BG     = "#1e1e2e"
BG2    = "#2a2a3e"
BG3    = "#313244"
FG     = "#cdd6f4"
GREEN  = "#a6e3a1"
YELLOW = "#f9e2af"
RED    = "#f38ba8"
BLUE   = "#89b4fa"
GRAY   = "#6c7086"

# ================= GUI =================

class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("AUTOMATIZACIÓN ANTAPACCAY")
        self.geometry("800x620")
        self.minsize(700, 520)
        self.configure(bg=BG)
        self._running        = False
        self._capture_active = False
        self._excel_path     = ""
        self._build_ui()
        self._setup_hotkeys()
        self._poll_log()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # -------- UI --------

    def _build_ui(self) -> None:
        tk.Label(
            self, text="AUTOMATIZACIÓN ANTAPACCAY",
            bg=BG, fg=GREEN, font=("Consolas", 13, "bold")
        ).pack(pady=(12, 6))

        # ---- Selector de archivo ----
        file_frame = tk.Frame(self, bg=BG2, padx=14, pady=10)
        file_frame.pack(fill="x", padx=16, pady=(0, 4))
        file_frame.columnconfigure(1, weight=1)

        tk.Label(file_frame, text="Archivo Excel:", bg=BG2, fg=FG,
                 font=("Consolas", 10)).grid(row=0, column=0, sticky="w")

        self.lbl_archivo = tk.Label(
            file_frame, text="(ninguno seleccionado)",
            bg=BG2, fg=GRAY, font=("Consolas", 9), anchor="w"
        )
        self.lbl_archivo.grid(row=0, column=1, sticky="ew", padx=(8, 8))

        self._make_btn(file_frame, "Buscar...", BLUE, self._seleccionar_archivo).grid(
            row=0, column=2, padx=(0, 6)
        )
        self._make_btn(file_frame, "Cargar datos", GREEN, self._cargar_datos).grid(
            row=0, column=3
        )

        # ---- Config (reporte) ----
        cfg = tk.Frame(self, bg=BG2, padx=14, pady=8)
        cfg.pack(fill="x", padx=16, pady=(0, 4))

        tk.Label(cfg, text="N° Reporte (filtro):", bg=BG2, fg=FG,
                 font=("Consolas", 10)).grid(row=0, column=0, sticky="w")
        self.entry_reporte = tk.Entry(
            cfg, font=("Consolas", 10), width=14, bg=BG, fg=FG,
            insertbackground=FG, relief="flat"
        )
        self.entry_reporte.grid(row=0, column=1, padx=(8, 0))
        tk.Label(cfg, text="(vacío = todos)", bg=BG2, fg=GRAY,
                 font=("Consolas", 8)).grid(row=0, column=2, padx=(10, 0), sticky="w")

        # ---- Botones ----
        btns = tk.Frame(self, bg=BG)
        btns.pack(fill="x", padx=16, pady=6)

        self.btn_start  = self._make_btn(btns, "▶  INICIAR",         GREEN,  self._start)
        self.btn_pause  = self._make_btn(btns, "⏸  PAUSAR",          YELLOW, self._toggle_pause, state="disabled")
        self.btn_abort  = self._make_btn(btns, "⛔  ABORTAR",         RED,    self._abort,        state="disabled")
        self.btn_coords = self._make_btn(btns, "📍  CAPTURAR COORDS", BLUE,   self._toggle_capture)

        self.btn_start.pack(side="left", padx=4)
        self.btn_pause.pack(side="left", padx=4)
        self.btn_abort.pack(side="left", padx=4)
        self.btn_coords.pack(side="right", padx=4)

        # ---- Status ----
        self.lbl_status = tk.Label(
            self, text="Listo.", bg=BG, fg=GRAY,
            font=("Consolas", 9, "italic"), anchor="w"
        )
        self.lbl_status.pack(fill="x", padx=18)

        # ---- Notebook (Datos / Log) ----
        style = ttk.Style(self)
        style.theme_use("default")
        style.configure("Dark.TNotebook",        background=BG,  borderwidth=0)
        style.configure("Dark.TNotebook.Tab",    background=BG2, foreground=GRAY,
                        padding=[12, 5], font=("Consolas", 9, "bold"))
        style.map("Dark.TNotebook.Tab",
                  background=[("selected", BG3)],
                  foreground=[("selected", FG)])

        notebook = ttk.Notebook(self, style="Dark.TNotebook")
        notebook.pack(fill="both", expand=True, padx=16, pady=(6, 4))

        # Tab 1 — Datos
        tab_datos = tk.Frame(notebook, bg=BG)
        notebook.add(tab_datos, text="  Datos Excel  ")
        self._build_tabla(tab_datos)

        # Tab 2 — Log
        tab_log = tk.Frame(notebook, bg=BG)
        notebook.add(tab_log, text="  Log  ")
        self._build_log(tab_log)

        tk.Label(
            self, text="F8 = Pausar/Reanudar    ESC = Abortar    F6 = Capturar coord",
            bg=BG, fg=GRAY, font=("Consolas", 8)
        ).pack(pady=(2, 8))

    def _build_tabla(self, parent: tk.Frame) -> None:
        style = ttk.Style()
        style.configure("Dark.Treeview",
                        background="#11111b", foreground=FG,
                        fieldbackground="#11111b", rowheight=22,
                        font=("Consolas", 9))
        style.configure("Dark.Treeview.Heading",
                        background=BG3, foreground=BLUE,
                        font=("Consolas", 9, "bold"), relief="flat")
        style.map("Dark.Treeview",
                  background=[("selected", BG3)],
                  foreground=[("selected", FG)])

        cols = COLS_EXCEL
        self.tabla = ttk.Treeview(
            parent, columns=cols, show="headings",
            style="Dark.Treeview", selectmode="browse"
        )

        anchos = [90, 200, 50, 110, 100, 80]
        for col, ancho in zip(cols, anchos):
            self.tabla.heading(col, text=col)
            self.tabla.column(col, width=ancho, minwidth=40, anchor="center")

        # Scrollbars
        vsb = ttk.Scrollbar(parent, orient="vertical",   command=self.tabla.yview)
        hsb = ttk.Scrollbar(parent, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tabla.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)

        # Etiqueta de contador
        self.lbl_filas = tk.Label(
            parent, text="", bg=BG, fg=GRAY, font=("Consolas", 8), anchor="w"
        )
        self.lbl_filas.grid(row=2, column=0, columnspan=2, sticky="w", padx=4, pady=2)

    def _build_log(self, parent: tk.Frame) -> None:
        self.log_text = tk.Text(
            parent, bg="#11111b", fg=FG, font=("Consolas", 9),
            wrap="word", state="disabled", relief="flat",
            padx=8, pady=6, selectbackground=BG2
        )
        sb = tk.Scrollbar(parent, orient="vertical", command=self.log_text.yview, bg=BG2)
        self.log_text.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.log_text.pack(fill="both", expand=True)

    def _make_btn(self, parent, text, color, cmd, state: Literal["normal", "disabled"] = "normal") -> tk.Button:
        return tk.Button(
            parent, text=text, command=cmd,
            bg=BG2, fg=color, activebackground=BG, activeforeground=color,
            font=("Consolas", 9, "bold"), relief="flat",
            padx=10, pady=6, cursor="hand2", state=state
        )

    # -------- HOTKEYS --------

    def _setup_hotkeys(self) -> None:
        keyboard.add_hotkey("f8",  self._toggle_pause)
        keyboard.add_hotkey("esc", lambda: self._abort() if self._running else None)
        keyboard.add_hotkey("f6",  self._f6_capture)

    # -------- ACCIONES --------

    def _seleccionar_archivo(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Selecciona el Excel de reportes",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")]
        )
        if ruta:
            self._excel_path = ruta
            nombre = ruta.replace("\\", "/").split("/")[-1]
            self.lbl_archivo.configure(text=nombre, fg=FG)
            log(f"Archivo: {ruta}")
            self._cargar_datos()   # carga automáticamente al seleccionar

    def _cargar_datos(self) -> None:
        if not self._excel_path:
            self._append_log("[!] Selecciona un archivo Excel primero.")
            return

        # Limpiar tabla
        for row in self.tabla.get_children():
            self.tabla.delete(row)

        try:
            df = pd.read_excel(self._excel_path, header=0)
            df.columns = [str(c).strip().upper() for c in df.columns]

            col_reporte  = next((c for c in df.columns if "REPORTE"  in c), None)
            col_cliente  = next((c for c in df.columns if "CLIENTE"  in c), None)
            col_item     = next((c for c in df.columns if "ITEM"     in c), None)
            col_codigo   = next((c for c in df.columns if "CODIGO"   in c or "CÓD" in c), None)
            col_canje    = next((c for c in df.columns if "CANJE"    in c), None)
            col_cantidad = next((c for c in df.columns if "CANTIDAD" in c or "CANT" in c), None)

            total = 0
            for _, fila in df.iterrows():
                reporte  = safe_str(fila[col_reporte])  if col_reporte  else ""
                cliente  = safe_str(fila[col_cliente])  if col_cliente  else ""
                item     = safe_str(fila[col_item])     if col_item     else ""
                codigo   = safe_str(fila[col_codigo])   if col_codigo   else ""
                canje    = safe_str(fila[col_canje])    if col_canje    else ""
                cantidad = safe_str(fila[col_cantidad]) if col_cantidad else ""

                if not cliente and not codigo:
                    continue

                # Alternar color de fila
                tag = "par" if total % 2 == 0 else "impar"
                self.tabla.insert("", "end", values=(reporte, cliente, item, codigo, canje, cantidad), tags=(tag,))
                total += 1

            self.tabla.tag_configure("par",   background="#11111b")
            self.tabla.tag_configure("impar", background="#181825")
            self.lbl_filas.configure(text=f"{total} filas cargadas")
            log(f"Tabla cargada: {total} filas.")

        except Exception as e:
            self._append_log(f"[!] Error al leer el Excel: {e}")

    def _start(self) -> None:
        if not self._excel_path:
            self._append_log("[!] Selecciona un archivo Excel primero.")
            return

        filtro = self.entry_reporte.get().strip()

        _abort_event.clear()
        _pause_event.clear()
        self._running = True
        self._set_status("Corriendo...", GREEN)
        self._set_buttons_running()

        threading.Thread(
            target=self._run_wrapper,
            args=(self._excel_path, filtro),
            daemon=True
        ).start()

    def _run_wrapper(self, ruta: str, filtro: str) -> None:
        run_automatizacion(ruta, filtro)
        self.after(0, self._on_done)

    def _on_done(self) -> None:
        self._running = False
        self._set_status("Completado.", GRAY)
        self._set_buttons_idle()

    def _toggle_pause(self) -> None:
        if not self._running:
            return
        if _pause_event.is_set():
            _pause_event.clear()
            self._set_status("Corriendo...", GREEN)
            self.btn_pause.configure(text="⏸  PAUSAR")
        else:
            _pause_event.set()
            self._set_status("Pausado. F8 o boton para reanudar.", YELLOW)
            self.btn_pause.configure(text="▶  REANUDAR")

    def _abort(self) -> None:
        if not self._running:
            return
        _abort_event.set()
        _pause_event.clear()
        self._set_status("Abortado.", RED)

    def _toggle_capture(self) -> None:
        if self._capture_active:
            self._capture_active = False
            self.btn_coords.configure(text="📍  CAPTURAR COORDS", fg=BLUE)
            self._set_status("Listo.", GRAY)
        else:
            self._capture_active = True
            self.btn_coords.configure(text="⏹  DETENER CAPTURA", fg=YELLOW)
            self._set_status("Modo captura: mueve el mouse y presiona F6.", BLUE)
            log("Modo captura activo. F6 = mostrar coords actuales.")

    def _f6_capture(self) -> None:
        if self._capture_active:
            x, y = ag.position()
            log(f"Coordenadas -> X: {x}, Y: {y}")

    # -------- HELPERS --------

    def _set_status(self, msg: str, color: str) -> None:
        self.lbl_status.configure(text=msg, fg=color)

    def _set_buttons_running(self) -> None:
        self.btn_start.configure(state="disabled")
        self.btn_pause.configure(state="normal", text="⏸  PAUSAR")
        self.btn_abort.configure(state="normal")

    def _set_buttons_idle(self) -> None:
        self.btn_start.configure(state="normal")
        self.btn_pause.configure(state="disabled", text="⏸  PAUSAR")
        self.btn_abort.configure(state="disabled")

    def _append_log(self, msg: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state="disabled")

    def _poll_log(self) -> None:
        try:
            while True:
                msg = _log_queue.get_nowait()
                self._append_log(msg)
        except queue.Empty:
            pass
        self.after(100, self._poll_log)

    def _on_close(self) -> None:
        if self._running:
            _abort_event.set()
            _pause_event.clear()
        keyboard.unhook_all()
        self.destroy()

# ================= EJECUCIÓN =================

if __name__ == "__main__":
    App().mainloop()