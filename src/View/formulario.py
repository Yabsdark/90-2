import os
import sys
import re
import inspect
import importlib.util
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox

try:
    import ttkbootstrap as ttk
    _USING_TTKBOOTSTRAP = True
except Exception:
    from tkinter import ttk  # type: ignore
    _USING_TTKBOOTSTRAP = False


def _ruta_src_desde_este_archivo() -> str:
    ruta_actual = os.path.dirname(os.path.abspath(__file__))
    return os.path.dirname(ruta_actual)


def _workspace_root_desde_src(ruta_src: str) -> str:
    return os.path.dirname(ruta_src)


def _ruta_estados(ruta_src: str) -> str:
    return os.path.join(ruta_src, "ESTADOS")


def _listar_estados_disponibles(ruta_src: str):
    ruta = _ruta_estados(ruta_src)
    items = []  # (display, fullpath)
    for p in Path(ruta).glob("*.py"):
        if p.name.startswith("__"):
            continue
        estado = p.stem
        if "(" in estado:
            estado = estado.split("(", 1)[0]
        estado = estado.replace("_", " ").strip().upper()
        items.append((estado, str(p)))
    items.sort(key=lambda x: x[0])
    return items


def _cargar_procesador_estado(py_path: str):
    spec = importlib.util.spec_from_file_location(Path(py_path).stem, py_path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)

    funciones = []
    for attr_name in dir(module):
        if attr_name.startswith("__"):
            continue
        if attr_name.lower().startswith("procesar"):
            attr = getattr(module, attr_name)
            if callable(attr):
                funciones.append(attr_name)

    if not funciones:
        raise RuntimeError(f"No se encontró función 'Procesar*' en: {py_path}")

    funciones.sort(key=lambda n: (0 if n.startswith("Procesar") else 1, len(n)))
    return module, getattr(module, funciones[0])


def _ejecutar_estado(py_path: str, carpeta_pdfs: str, estado_nombre: str):
    _module, fn = _cargar_procesador_estado(py_path)
    sig = inspect.signature(fn)
    required_positional = [
        p
        for p in sig.parameters.values()
        if p.kind in (inspect.Parameter.POSITIONAL_ONLY, inspect.Parameter.POSITIONAL_OR_KEYWORD)
        and p.default is inspect._empty
    ]

    if len(required_positional) == 0:
        res = fn()
    elif len(required_positional) == 1:
        res = fn(Path(carpeta_pdfs))
    else:
        raise TypeError(f"{fn.__name__} requiere {len(required_positional)} argumentos; no soportado")

    if res is None:
        return []
    if isinstance(res, dict):
        res = [res]
    if not isinstance(res, list):
        raise TypeError(f"El procesador devolvió un tipo no soportado: {type(res)}")

    carpeta_name = Path(carpeta_pdfs).name
    for item in res:
        if not isinstance(item, dict):
            continue
        if not str(item.get("ESTADO", "")).strip():
            item["ESTADO"] = estado_nombre
        arch = str(item.get("archivo", ""))
        if arch and "90-2_" not in arch and carpeta_name:
            item["archivo"] = f"{carpeta_name}_{arch}"
    return res


def _parse_tasa_percent(txt: str, tasa_default: float) -> float:
    if txt is None:
        return tasa_default
    s = str(txt).strip().replace("%", "")
    if not s:
        return tasa_default
    try:
        return float(s) / 100.0
    except ValueError:
        return tasa_default


def _abrir_archivo_en_sistema(ruta: str):
    if not ruta:
        return
    try:
        if sys.platform.startswith("win"):
            os.startfile(ruta)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            import subprocess

            subprocess.run(["open", ruta], check=False)
        else:
            import subprocess

            subprocess.run(["xdg-open", ruta], check=False)
    except Exception:
        # No bloqueamos el flujo si el sistema no puede abrirlo.
        pass


class _Fila:
    def __init__(self, master, row_index: int, estados_display, *, cfg, tasa_default: float):
        self.row_index = row_index
        self.cfg = cfg
        self.var_ruta = tk.StringVar()
        self.var_estado = tk.StringVar(value=estados_display[0] if estados_display else "")
        self.var_tasa = tk.StringVar(value=f"{tasa_default * 100:.1f}")
        self.selected_files = []

        self.entry_ruta = ttk.Entry(master, textvariable=self.var_ruta, width=cfg.ENTRY_RUTA_WIDTH)
        self.btn_browse = ttk.Button(master, text="...", width=cfg.BTN_BROWSE_WIDTH, command=self._browse)
        self.cbo_estado = ttk.Combobox(
            master,
            textvariable=self.var_estado,
            values=estados_display,
            state="readonly",
            width=cfg.CBO_ESTADO_WIDTH,
        )
        self.entry_tasa = ttk.Entry(master, textvariable=self.var_tasa, width=cfg.ENTRY_TASA_WIDTH)

        self.entry_ruta.grid(row=row_index, column=0, padx=6, pady=4, sticky="we")
        self.btn_browse.grid(row=row_index, column=1, padx=2, pady=4)
        self.cbo_estado.grid(row=row_index, column=2, padx=6, pady=4)
        self.entry_tasa.grid(row=row_index, column=3, padx=6, pady=4)

    def destroy(self):
        """Elimina los widgets de esta fila del formulario."""
        for w in (self.entry_ruta, self.btn_browse, self.cbo_estado, self.entry_tasa):
            try:
                w.destroy()
            except Exception:
                pass

    def _browse(self):
        archivos = filedialog.askopenfilenames(
            title="Selecciona uno o varios PDFs",
            filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")],
        )
        if archivos:
            self.selected_files = list(archivos)
            # Mostrar resumen en el campo (para no pegar una ruta kilométrica)
            parent = str(Path(self.selected_files[0]).parent)
            self.var_ruta.set(f"{parent}  ({len(self.selected_files)} archivo(s))")

    def get(self):
        return {
            "ruta": self.var_ruta.get().strip(),
            "estado": self.var_estado.get().strip(),
            "tasa": self.var_tasa.get().strip(),
            "files": list(self.selected_files),
        }


def run_formulario():
    """Abre el formulario para seleccionar ruta+estado+tasa y generar el Excel."""

    ruta_src = _ruta_src_desde_este_archivo()
    if ruta_src not in sys.path:
        sys.path.append(ruta_src)

    from Config import Formulario as cfg

    # Importa desde la vista principal la generación de Excel y la tasa default
    from View.vista import TASA_IMPUESTO, crear_plantilla_90_2_en_una_hoja

    estados = _listar_estados_disponibles(ruta_src)
    if not estados:
        raise RuntimeError("No hay módulos en src/ESTADOS")

    estados_display = [e for (e, _p) in estados]
    estado_to_path = {e: p for (e, p) in estados}

    if _USING_TTKBOOTSTRAP and hasattr(ttk, "Window"):
        theme = getattr(cfg, "THEME", "flatly")
        root = ttk.Window(themename=theme)
        root.title(cfg.WINDOW_TITLE)
    else:
        root = tk.Tk()
        root.title(cfg.WINDOW_TITLE)

        # Colores (limitado en ttk clásico)
        try:
            root.configure(background=cfg.BG_COLOR)
        except Exception:
            pass

        style = ttk.Style()
        try:
            style.configure("TFrame", background=cfg.BG_COLOR)
            style.configure("TLabel", background=cfg.BG_COLOR, foreground=cfg.FG_COLOR)
        except Exception:
            pass

    frm = ttk.Frame(root, padding=cfg.PADDING)
    frm.grid(row=0, column=0, sticky="nsew")
    root.columnconfigure(0, weight=1)
    root.rowconfigure(0, weight=1)
    frm.columnconfigure(0, weight=1)

    ttk.Label(frm, text="PDFs").grid(row=0, column=0, padx=6, pady=4, sticky="w")
    ttk.Label(frm, text="Estado").grid(row=0, column=2, padx=6, pady=4, sticky="w")
    ttk.Label(frm, text="Tasa %").grid(row=0, column=3, padx=6, pady=4, sticky="w")

    filas = []

    def _agregar_fila():
        idx = len(filas) + 1
        fila = _Fila(frm, idx, estados_display, cfg=cfg, tasa_default=TASA_IMPUESTO)
        filas.append(fila)

    def _quitar_fila():
        # Quita la última fila agregada (deja al menos 1 fila)
        if len(filas) <= 1:
            return
        fila = filas.pop()
        fila.destroy()

    def _ejecutar():
        seleccion = [f.get() for f in filas]
        seleccion = [s for s in seleccion if s.get("ruta") or s.get("estado")]
        if not seleccion:
            messagebox.showerror("Error", "Agrega al menos una fila con ruta y estado.")
            return

        datos_total = []
        tasa_por_tabla = {}

        for s in seleccion:
            archivos = s.get("files") or []
            estado = s["estado"].upper()
            tasa = _parse_tasa_percent(s["tasa"], TASA_IMPUESTO)

            if not archivos:
                messagebox.showerror("Error", "Selecciona uno o varios PDFs en cada fila.")
                return

            # Los procesadores actuales reciben una carpeta. Validamos que todos los PDFs
            # de la fila estén en la misma carpeta para poder llamar al Procesar_*.
            parents = {str(Path(f).parent) for f in archivos}
            if len(parents) != 1:
                messagebox.showerror(
                    "Error",
                    "En una misma fila selecciona PDFs de una sola carpeta.",
                )
                return
            carpeta = next(iter(parents))
            if not os.path.isdir(carpeta):
                messagebox.showerror("Error", f"Carpeta inválida: {carpeta}")
                return

            if estado not in estado_to_path:
                messagebox.showerror("Error", f"Estado inválido: {estado}")
                return

            m = re.search(r"90-2_(\d+)", Path(carpeta).name)
            tabla_key = m.group(1) if m else estado
            tasa_por_tabla[str(tabla_key)] = tasa

            try:
                datos_estado = _ejecutar_estado(estado_to_path[estado], carpeta, estado)
            except Exception as ex:
                messagebox.showerror("Error", f"No se pudo procesar {estado} en {carpeta}:\n{ex}")
                return

            # Filtrar: solo dejar los PDFs seleccionados en esa fila
            seleccion_nombres = {Path(f).name for f in archivos}
            datos_filtrados = [
                d for d in datos_estado
                if isinstance(d, dict) and str(d.get("archivo", "")) in seleccion_nombres
            ]
            datos_total.extend(datos_filtrados)

        salida = os.path.join(_workspace_root_desde_src(ruta_src), "plantilla_90_2.xlsx")
        salida_real = salida
        try:
            from View.formato_excel import crear_plantilla_90_2_visual

            salida_real = crear_plantilla_90_2_visual(datos_total, salida, tasa_por_tabla=tasa_por_tabla) or salida
        except Exception:
            salida_real = crear_plantilla_90_2_en_una_hoja(datos_total, salida, tasa=TASA_IMPUESTO) or salida

        messagebox.showinfo("Listo", f"Archivo generado:\n{salida_real}")
        _abrir_archivo_en_sistema(salida_real)

    _agregar_fila()

    btns = ttk.Frame(frm)
    btns.grid(row=999, column=0, columnspan=4, sticky="e", pady=(10, 0))

    ttk.Button(btns, text="+", width=cfg.BTN_PLUS_WIDTH, command=_agregar_fila).grid(row=0, column=0, padx=6)
    ttk.Button(btns, text="-", width=cfg.BTN_PLUS_WIDTH, command=_quitar_fila).grid(row=0, column=1, padx=6)
    ttk.Button(btns, text="Ejecutar", command=_ejecutar).grid(row=0, column=2)

    root.mainloop()


if __name__ == "__main__":
    run_formulario()
