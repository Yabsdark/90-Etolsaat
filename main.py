"""Ventana para vaciar el detalle de eTool SAT al papel 90-1."""

from __future__ import annotations

import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.detalle import leer_detalle
from src.escribir import generar, nombre_salida


def procesar(ruta: Path, hoja: str) -> tuple[Path, int]:
    lectura = leer_detalle(ruta, hoja)
    if not lectura.declaraciones:
        raise ValueError("No encontré declaraciones en esa hoja.")
    salida = generar(lectura, nombre_salida(ruta))
    return salida, len(lectura.declaraciones)


def _ventana() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    class Aplicacion(tk.Tk):
        def __init__(self) -> None:
            super().__init__()
            self.title("90-1 · Papel de trabajo eTool SAT")
            self.geometry("780x230")
            self.minsize(640, 210)
            self.ruta = tk.StringVar()
            self.hoja = tk.StringVar(value="Detalle Declaraciones")
            self.estado = tk.StringVar(value="Elige el Excel de eTool SAT.")
            self._armar()

        def _armar(self) -> None:
            marco = ttk.Frame(self, padding=16)
            marco.pack(fill="both", expand=True)
            ttk.Label(marco, text="Excel de eTool SAT").grid(row=0, column=0, sticky="w")
            ttk.Entry(marco, textvariable=self.ruta).grid(row=1, column=0, sticky="ew", padx=(0, 8))
            ttk.Button(marco, text="Buscar…", command=self._buscar).grid(row=1, column=1, sticky="e")
            ttk.Label(marco, text="Hoja").grid(row=2, column=0, sticky="w", pady=(12, 0))
            ttk.Entry(marco, textvariable=self.hoja, width=40).grid(row=3, column=0, sticky="w")
            ttk.Button(marco, text="Ejecutar", command=self._ejecutar).grid(
                row=4, column=1, sticky="e", pady=(16, 0)
            )
            ttk.Label(marco, textvariable=self.estado, wraplength=720).grid(
                row=5, column=0, columnspan=2, sticky="w", pady=(16, 0)
            )
            marco.columnconfigure(0, weight=1)

        def _buscar(self) -> None:
            archivo = filedialog.askopenfilename(
                title="Selecciona el Excel de eTool SAT",
                filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")],
            )
            if archivo:
                self.ruta.set(archivo)

        def _ejecutar(self) -> None:
            ruta = Path(self.ruta.get().strip().strip('"'))
            if not ruta.exists():
                messagebox.showerror("Falta el archivo", "Selecciona un Excel que exista.")
                return
            self.estado.set("Leyendo declaraciones…")
            self.update_idletasks()
            try:
                salida, cuantas = procesar(ruta, self.hoja.get().strip() or "Detalle Declaraciones")
            except Exception as error:
                messagebox.showerror("No se pudo generar", str(error))
                self.estado.set("Ocurrió un error.")
                return
            self.estado.set(f"Listo. {cuantas} declaraciones en:\n{salida}")
            try:
                os.startfile(salida)
            except OSError:
                pass
            messagebox.showinfo("Listo", f"Se vaciaron {cuantas} declaraciones.\n\n{salida}")

    Aplicacion().mainloop()


def main() -> None:
    if len(sys.argv) > 1 and not sys.argv[1].startswith("-"):
        ruta = Path(sys.argv[1])
        hoja = sys.argv[2] if len(sys.argv) > 2 else "Detalle Declaraciones"
        salida, cuantas = procesar(ruta, hoja)
        print(f"{cuantas} declaraciones")
        print(salida)
        return
    _ventana()


if __name__ == "__main__":
    main()
