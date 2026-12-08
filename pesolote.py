"""PesoLote · informe de pesajes a partir de un libro de Excel."""
import argparse
import math
import os
import tempfile
from collections import Counter
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

CAMPOS = ("Producto", "Máquina", "Lote", "Ronda", "Unidad", "Mínimo (g)",
          "Máximo (g)", "Peso inicial (g)", "Verificación (g)")
ESTADOS = ("Conforme", "Pendiente", "Corregido", "Sigue fuera")


def positivo(valor, campo, fila):
    if type(valor) not in (int, float) or not math.isfinite(valor) or valor <= 0:
        raise ValueError(f"Fila {fila}: {campo} requiere un número mayor que cero.")
    return valor


def evaluar(entrada):
    libro = load_workbook(entrada, read_only=True)
    try:
        if "Pesajes" not in libro.sheetnames:
            raise ValueError("Falta la hoja Pesajes. Usá la plantilla incluida.")
        filas = libro["Pesajes"].values
        if tuple(next(filas, ()))[:len(CAMPOS)] != CAMPOS:
            raise ValueError("Los encabezados deben coincidir con la plantilla.")
        registros = []
        claves = set()
        for numero, original in enumerate(filas, 2):
            fila = original[:len(CAMPOS)]
            if all(c is None for c in fila):
                continue
            if any(v is None or not str(v).strip() or str(v).startswith("=") for v in fila[:5]):
                raise ValueError(f"Fila {numero}: completá los cinco identificadores con valores fijos.")
            clave = tuple(str(v).strip() for v in fila[:5])
            if clave in claves:
                raise ValueError(f"Fila {numero}: unidad repetida en la misma ronda y lote.")
            claves.add(clave)
            minimo, maximo, peso = (positivo(fila[i], CAMPOS[i], numero) for i in (5, 6, 7))
            if minimo >= maximo:
                raise ValueError(f"Fila {numero}: el mínimo debe ser menor que el máximo.")
            verificacion = fila[8]
            if verificacion is not None:
                positivo(verificacion, CAMPOS[8], numero)
            inicial_ok = minimo <= peso <= maximo
            if inicial_ok and verificacion is not None:
                raise ValueError(f"Fila {numero}: reservá la verificación para un ajuste tras un peso fuera de rango.")
            if inicial_ok:
                estado = "Conforme"
            elif verificacion is None:
                estado = "Pendiente"
            elif minimo <= verificacion <= maximo:
                estado = "Corregido"
            else:
                estado = "Sigue fuera"
            registros.append((*clave, minimo, maximo, peso, verificacion, estado))
        if not registros:
            raise ValueError("Agregá al menos un pesaje en la hoja Pesajes.")
        return registros
    finally:
        libro.close()


def formato(hoja):
    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = hoja.dimensions
    for col in hoja.columns:
        for celda in col[:1]:
            celda.fill = PatternFill("solid", fgColor="174C50")
            celda.font = Font(color="FFFFFF", bold=True)
        ancho = max(len(str(c.value or "")) for c in col)
        hoja.column_dimensions[get_column_letter(col[0].column)].width = min(60, ancho + 4)


def generar(entrada, salida):
    if Path(entrada).resolve() == Path(salida).resolve():
        raise ValueError("Elegí un archivo de salida distinto de la planilla original.")
    datos = evaluar(entrada)
    libro = Workbook()
    resumen = libro.active
    resumen.title = "Resumen"
    resumen.append(["Producto", "Máquina", "Lote", "Unidades", "Fuera al inicio", "% fuera al inicio", *ESTADOS])
    detalle = libro.create_sheet("Detalle")
    casos = libro.create_sheet("Fuera al inicio")
    for hoja in (detalle, casos):
        hoja.append([*CAMPOS, "Estado"])
    grupos = {}
    for fila in datos:
        detalle.append(fila)
        if fila[-1] != "Conforme":
            casos.append(fila)
        grupos.setdefault(fila[:3], Counter())[fila[-1]] += 1
    for grupo, conteo in grupos.items():
        total = sum(conteo.values())
        fuera = total - conteo["Conforme"]
        resumen.append([*grupo, total, fuera, fuera / total, *(conteo[e] for e in ESTADOS)])
        resumen.cell(resumen.max_row, 6).number_format = "0.0%"
    for hoja in libro:
        formato(hoja)
    with tempfile.NamedTemporaryFile(dir=Path(salida).parent, suffix=".xlsx", delete=False) as f:
        temporal = Path(f.name)
    try:
        libro.save(temporal)
        os.replace(temporal, salida)
    finally:
        temporal.unlink(missing_ok=True)


def ventana():
    from tkinter import Tk, filedialog, messagebox
    root = Tk()
    root.withdraw()
    try:
        entrada = filedialog.askopenfilename(title="Seleccioná la planilla de pesajes", filetypes=[("Excel", "*.xlsx")])
        if not entrada:
            return
        salida = filedialog.asksaveasfilename(title="Guardar reporte", initialfile="Reporte_pesajes.xlsx",
                                               defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if salida:
            generar(entrada, salida)
            messagebox.showinfo("PesoLote", f"Reporte generado en\n{salida}")
    except Exception as error:
        messagebox.showerror("No se pudo generar el reporte", str(error))
    finally:
        root.destroy()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archivos", nargs="*", metavar="XLSX")
    args = parser.parse_args()
    if not args.archivos:
        ventana()
    elif len(args.archivos) == 2:
        try:
            generar(*args.archivos)
        except (ValueError, OSError) as error:
            parser.exit(1, f"{error}\n")
    else:
        parser.error("Indicá la entrada y la salida, o ejecutá sin argumentos para abrir el selector.")
