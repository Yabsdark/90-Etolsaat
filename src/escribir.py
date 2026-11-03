"""Llena las hojas 90-1, 90-1_2 y 90-1_3 a partir de las declaraciones."""

from __future__ import annotations

import re
import sys
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment

from src.detalle import Lectura, norm


def directorio_programa() -> Path:
    """Carpeta del programa: junto al .exe cuando está empaquetado."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def directorio_recursos() -> Path:
    """Carpeta de la plantilla empaquetada, o la del código en desarrollo."""
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS"))
    return Path(__file__).resolve().parents[1]


ORIGEN_MACHETE = Path(r"C:\Users\crowe\Downloads\90-1_v2_2025 (2).xlsx")

HOJAS = ("90-1", "90-1_2 ISR DyP", "90-1_3 IVA DyP")


def ruta_plantilla() -> Path:
    return directorio_recursos() / "plantilla" / "plantilla_90.xlsx"


def asegurar_plantilla() -> Path:
    plantilla = ruta_plantilla()
    if plantilla.exists():
        return plantilla
    if not ORIGEN_MACHETE.exists():
        raise FileNotFoundError(
            "No está la plantilla ni el archivo de ejemplo "
            f"{ORIGEN_MACHETE}."
        )
    plantilla.parent.mkdir(parents=True, exist_ok=True)
    libro = load_workbook(ORIGEN_MACHETE)
    for nombre in list(libro.sheetnames):
        if nombre not in HOJAS:
            del libro[nombre]
    faltantes = [nombre for nombre in HOJAS if nombre not in libro.sheetnames]
    if faltantes:
        raise ValueError(f"Al machote le falta: {', '.join(faltantes)}.")
    libro._sheets = [libro[nombre] for nombre in HOJAS]
    libro.save(plantilla)
    libro.close()
    return plantilla


def generar(lectura: Lectura, destino: Path) -> Path:
    plantilla = asegurar_plantilla()
    libro = load_workbook(plantilla)
    declaraciones = lectura.declaraciones
    _poner_encabezado(libro, lectura)

    hoja_901 = _hoja(libro, "90-1")
    hoja_902 = _hoja(libro, "90-1_2")
    hoja_903 = _hoja(libro, "90-1_3")

    de_isr = _normal_de_cada_mes(declaraciones, _tiene_isr)
    de_iva = [d for d in declaraciones if _tiene_iva(d)]

    filas_901 = _llenar(hoja_901, 4, declaraciones, _valores_901, paso=2)
    filas_902 = _llenar(hoja_902, 3, de_isr, _valores_902, paso=2)
    filas_903 = _llenar(hoja_903, 2, de_iva, _valores_903, paso=2)

    fila_901 = {id(declaracion): fila for declaracion, fila in zip(declaraciones, filas_901)}
    for indice, fila in enumerate(filas_902):
        if indice:
            hoja_902.cell(fila, 4).value = f"=+F{filas_902[indice - 1]}"
        origen = fila_901[id(de_isr[indice])]
        hoja_902.cell(fila, 20).value = f"='90-1'!E{origen}"
    for declaracion, fila in zip(de_iva, filas_903):
        origen = fila_901[id(declaracion)]
        hoja_903.cell(fila, 33).value = (
            f"=IF(N('90-1'!X{origen})<>0,'90-1'!X{origen},'90-1'!F{origen})"
        )
        _formulas_iva(hoja_903, fila, declaracion)

    for fila in filas_901:
        _formulas_901(hoja_901, fila)
    for fila in filas_902:
        _formulas_902(hoja_902, fila)
    _notas_complementarias(hoja_901, declaraciones, filas_901)
    libro.calculation.calcMode = "auto"
    libro.calculation.fullCalcOnLoad = True

    destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        libro.save(destino)
    except PermissionError:
        marca = datetime.now().strftime("%Y%m%d_%H%M%S")
        destino = destino.with_name(f"{destino.stem}_{marca}{destino.suffix}")
        libro.save(destino)
    libro.close()
    return destino


def _hoja(libro, prefijo: str):
    if prefijo == "90-1" and "90-1" in libro.sheetnames:
        return libro["90-1"]
    for nombre in libro.sheetnames:
        if nombre.startswith(prefijo):
            return libro[nombre]
    raise ValueError(f"La plantilla no tiene la hoja {prefijo}.")


def _poner_encabezado(libro, lectura: Lectura) -> None:
    for ws in libro.worksheets:
        for fila in ws.iter_rows(min_row=1, max_row=12, max_col=20):
            for celda in fila:
                if not isinstance(celda.value, str):
                    continue
                texto = celda.value
                if "XXXX" in texto and lectura.ejercicio:
                    celda.value = texto.replace("XXXX", lectura.ejercicio)
                if "EJEMPLO" in norm(texto) and lectura.rfc:
                    celda.value = lectura.rfc


def _bloque(ws, columna_mes: int):
    primera = None
    total = None
    for fila in range(1, ws.max_row + 1):
        valor = ws.cell(fila, columna_mes).value
        texto = norm(valor) if valor is not None else ""
        if texto == "TOTAL":
            total = fila
            break
        if primera is None and texto in {
            "ENERO",
            "FEBRERO",
            "MARZO",
            "ABRIL",
            "MAYO",
            "JUNIO",
            "JULIO",
            "AGOSTO",
            "SEPTIEMBRE",
            "OCTUBRE",
            "NOVIEMBRE",
            "DICIEMBRE",
        }:
            primera = fila
    if primera is None or total is None:
        raise ValueError(f"No ubiqué el bloque de datos en {ws.title}.")
    paso = 2 if ws.cell(primera + 1, columna_mes).value in (None, "") else 1
    return primera, total, paso


def _llenar(ws, columna_mes, declaraciones, valores_fn, paso: int):
    primera, total, paso_hoja = _bloque(ws, columna_mes)
    paso = paso_hoja
    prototipo = {
        columna: ws.cell(primera, columna).value
        for columna in range(1, ws.max_column + 1)
    }
    estilos = [_estilo(ws.cell(primera, columna)) for columna in range(1, ws.max_column + 1)]
    estilo_espacio = [_estilo(ws.cell(primera + 1, columna)) for columna in range(1, ws.max_column + 1)] if paso == 2 else None

    cupo = len(list(range(primera, total, paso)))
    if len(declaraciones) > cupo:
        extra = len(declaraciones) - cupo
        ws.insert_rows(total, extra * paso)
        total += extra * paso

    filas = list(range(primera, total, paso))
    _soltar_combinadas(ws, primera, filas[-1] if filas else primera)
    alto = ws.row_dimensions[primera].height or 15
    for indice, fila in enumerate(filas):
        _aplicar_estilo(ws, fila, estilos)
        ws.row_dimensions[fila].height = alto
        if paso == 2 and fila + 1 < total:
            _aplicar_estilo(ws, fila + 1, estilo_espacio)
            ws.row_dimensions[fila + 1].height = alto
        if indice >= len(declaraciones):
            _vaciar(ws, fila)
            continue
        for columna, valor in prototipo.items():
            if isinstance(valor, str) and valor.startswith("="):
                ws.cell(fila, columna).value = _mover_formula(valor, primera, fila)
            else:
                ws.cell(fila, columna).value = None
        for columna, valor in valores_fn(declaraciones[indice]).items():
            ws.cell(fila, columna).value = _excel(valor)

    ultima = filas[len(declaraciones) - 1] if declaraciones else primera
    _ajustar_total(ws, total, primera, ultima if declaraciones else primera)
    return filas[: len(declaraciones)]


def _valores_901(declaracion):
    datos = declaracion.valores
    iva = datos.get("pago_iva_pm")
    if iva is None and (
        datos.get("a_favor_iva") is not None
        or datos.get("saldo_favor_iva") is not None
        or datos.get("impuesto_a_favor_iva") is not None
    ):
        iva = 0
    return {
        3: declaracion.etiqueta,
        4: declaracion.mes,
        5: datos.get("pago_isr_pm"),
        6: iva,
        7: datos.get("pago_isan"),
        8: datos.get("pago_iva_ret"),
        9: datos.get("pago_isr_salarios"),
        10: datos.get("pago_isr_asimilados"),
        12: datos.get("pago_r14"),
        13: datos.get("pago_r15"),
        14: datos.get("pago_intereses"),
        15: datos.get("pago_r18"),
        16: datos.get("recargos"),
        17: datos.get("actualizacion"),
        19: datos.get("subsidio"),
        23: datos.get("isr_a_favor"),
        24: datos.get("saldo_favor_iva"),
        26: declaracion.fecha,
        27: declaracion.operacion,
    }


def _valores_902(declaracion):
    datos = declaracion.valores
    return {
        2: declaracion.etiqueta,
        3: declaracion.mes,
        4: datos.get("ingresos_anteriores"),
        5: datos.get("ingresos_mes"),
        7: datos.get("coeficiente"),
        9: datos.get("ptu"),
        10: datos.get("inventario"),
        11: datos.get("perdidas"),
        14: datos.get("estimulos"),
        15: datos.get("reducciones"),
        17: datos.get("pagos_provisionales"),
        18: datos.get("isr_retenido"),
    }


def _tiene_isr(declaracion) -> bool:
    datos = declaracion.valores
    return datos.get("ingresos_mes") is not None or datos.get("coeficiente") is not None


def _tiene_iva(declaracion) -> bool:
    datos = declaracion.valores
    claves = (
        "actos_8",
        "actos_0",
        "actos_exentos",
        "actos_importacion",
        "actos_16",
        "valor_16",
        "valor_8",
        "valor_0_exportacion",
        "valor_0_otros",
        "valor_exentos",
        "iva_a_cargo_total",
        "otras_cargo",
        "otras_favor",
        "acreditamiento",
        "cantidad_a_cargo_iva",
        "a_favor_iva",
        "saldo_favor_iva",
        "impuesto_a_favor_iva",
        "pago_iva_pm",
        "a_cargo_iva",
        "impuesto_a_cargo_iva",
    )
    return any(datos.get(clave) is not None for clave in claves)


def _normal_de_cada_mes(declaraciones, criterio):
    """La N del mes, no la complementaria. Si la N1 no trae el impuesto, la N2."""
    elegida = {}
    for declaracion in declaraciones:
        if declaracion.complementaria or not criterio(declaracion):
            continue
        clave = (declaracion.ejercicio, declaracion.mes_orden)
        elegida.setdefault(clave, declaracion)
    salida = []
    vistas = set()
    for declaracion in declaraciones:
        clave = (declaracion.ejercicio, declaracion.mes_orden)
        if clave in elegida and clave not in vistas:
            salida.append(elegida[clave])
            vistas.add(clave)
    return salida


def _soltar_combinadas(ws, primera: int, ultima: int) -> None:
    """El machote trae celdas combinadas que, al insertar filas, tapan los meses."""
    for rango in list(ws.merged_cells.ranges):
        if rango.min_row >= primera and rango.min_row <= ultima:
            try:
                ws.unmerge_cells(str(rango))
            except KeyError:
                ws.merged_cells.ranges.discard(rango)


def _es_favor(declaracion) -> bool:
    datos = declaracion.valores
    hay_favor = any(
        datos.get(clave) not in (None, 0)
        for clave in ("a_favor_iva", "saldo_favor_iva", "impuesto_a_favor_iva")
    )
    hay_cargo = any(
        datos.get(clave) not in (None, 0)
        for clave in ("cantidad_a_cargo_iva", "impuesto_a_cargo_iva", "a_cargo_iva")
    )
    return hay_favor and not hay_cargo


def _formulas_901(ws, fila: int) -> None:
    """Suma horizontal: total de impuestos y total a pagar."""
    ws.cell(fila, 18).value = f"=SUM(E{fila}:Q{fila})"
    ws.cell(fila, 22).value = f"=+R{fila}-SUM(S{fila}:U{fila})"
    ws.cell(fila, 25).value = f"=C{fila}"


def _formulas_902(ws, fila: int) -> None:
    """Arrastra el cálculo del pago provisional en cada mes."""
    ws.cell(fila, 6).value = f"=+D{fila}+E{fila}"
    ws.cell(fila, 8).value = f"=+F{fila}*G{fila}"
    ws.cell(fila, 12).value = f"=+H{fila}+J{fila}-I{fila}-K{fila}"
    ws.cell(fila, 13).value = f"=+L{fila}*$M$8"
    ws.cell(fila, 16).value = f"=+M{fila}-O{fila}"
    ws.cell(fila, 19).value = f"=+P{fila}-Q{fila}-R{fila}"
    ws.cell(fila, 21).value = f"=+S{fila}-T{fila}"


_NOTA_CAMPOS = (
    ("ingresos_mes", "ingresos del mes"),
    ("coeficiente", "coeficiente"),
    ("perdidas", "pérdidas aplicadas"),
    ("pagos_provisionales", "pagos provisionales"),
    ("isr_retenido", "ISR retenido"),
    ("pago_isr_pm", "ISR personas morales"),
    ("pago_iva_pm", "IVA"),
    ("saldo_favor_iva", "saldo a favor de IVA"),
    ("cantidad_a_cargo_iva", "cantidad a cargo de IVA"),
    ("acreditamiento", "acreditamiento de IVA"),
    ("pago_iva_ret", "IVA retenido"),
    ("pago_isr_salarios", "ISR de salarios"),
    ("pago_r14", "servicios profesionales"),
    ("pago_r18", "pagos al extranjero"),
)


def _texto_importe(valor) -> str:
    if valor is None:
        return "vacío"
    if isinstance(valor, float) and abs(valor) < 1:
        return f"{valor:.4f}"
    if isinstance(valor, float) and abs(valor - round(valor)) < 1e-6:
        valor = int(round(valor))
    if isinstance(valor, int):
        return f"{valor:,}"
    return str(valor)


def _nota_complementaria(actual, base) -> str:
    if base is None:
        return "Complementaria sin una declaración previa del mismo mes para comparar."
    cambios = []
    for clave, nombre in _NOTA_CAMPOS:
        nuevo = actual.valores.get(clave)
        viejo = base.valores.get(clave)
        if nuevo is None or nuevo == viejo:
            continue
        if nuevo == 0 and viejo in (None, 0):
            continue
        cambios.append(f"{nombre}: {_texto_importe(viejo)} → {_texto_importe(nuevo)}")
    if not cambios:
        return (
            f"Sustituye a {base.etiqueta} sin cambiar importes ni generar pago adicional."
        )
    pagos = [texto for texto in cambios if texto.split(":")[0] in {
        "ISR personas morales",
        "IVA",
        "saldo a favor de IVA",
        "cantidad a cargo de IVA",
        "IVA retenido",
        "ISR de salarios",
        "servicios profesionales",
        "pagos al extranjero",
    }]
    texto = f"Respecto a {base.etiqueta}: " + "; ".join(cambios[:6])
    if len(cambios) > 6:
        texto += f"; y {len(cambios) - 6} cambios más"
    if not pagos:
        texto += ". Sin pago adicional: solo ajusta la determinación."
    return texto


def _notas_complementarias(ws, declaraciones, filas) -> None:
    if ws.cell(16, 32).value in (None, ""):
        ws.cell(16, 32).value = "NOTA"
    ws.column_dimensions["AF"].width = 62
    previas: dict[tuple, list] = {}
    for declaracion, fila in zip(declaraciones, filas):
        clave = (declaracion.ejercicio, declaracion.mes_orden)
        historia = previas.setdefault(clave, [])
        if declaracion.complementaria:
            base = None
            if _tiene_isr(declaracion):
                base = next((item for item in reversed(historia) if _tiene_isr(item)), None)
            if base is None and _tiene_iva(declaracion):
                base = next((item for item in reversed(historia) if _tiene_iva(item)), None)
            if base is None and historia:
                base = historia[-1]
            nota = _nota_complementaria(declaracion, base)
            celda = ws.cell(fila, 32)
            celda.value = nota
            celda.alignment = Alignment(wrap_text=False, vertical="center")
        historia.append(declaracion)


def _formulas_iva(ws, fila: int, declaracion) -> None:
    """El cargo y el impuesto causado se calculan, como en el papel terminado."""
    ws.cell(fila, 15).value = f"=ROUND(I{fila}*16%,0)+ROUND(J{fila}*8%,0)"
    if _es_favor(declaracion):
        ws.cell(fila, 22).value = None
        ws.cell(fila, 29).value = None
        ws.cell(fila, 31).value = None
        ws.cell(fila, 32).value = f"=+Y{fila}"
        return
    ws.cell(fila, 23).value = None
    ws.cell(fila, 25).value = None
    ws.cell(fila, 22).value = f"=+O{fila}+P{fila}-Q{fila}-R{fila}+T{fila}-U{fila}"
    ws.cell(fila, 29).value = f"=+V{fila}-Z{fila}"
    ws.cell(fila, 31).value = f"=+AC{fila}"
    ws.cell(fila, 32).value = None


def _valores_903(declaracion):
    datos = declaracion.valores
    return {
        1: "C" if declaracion.complementaria else "N",
        2: declaracion.mes,
        3: datos.get("actos_8"),
        4: datos.get("actos_0"),
        5: datos.get("actos_exentos"),
        6: datos.get("actos_importacion"),
        7: datos.get("actos_16"),
        9: datos.get("valor_16"),
        10: datos.get("valor_8"),
        11: datos.get("valor_0_exportacion"),
        12: datos.get("valor_0_otros"),
        14: datos.get("valor_exentos"),
        16: datos.get("ajuste_reintegro"),
        17: datos.get("iva_retenido_contribuyente"),
        20: datos.get("otras_cargo"),
        21: datos.get("otras_favor"),
        24: datos.get("deduccion_inmediata"),
        26: datos.get("acreditamiento"),
        27: datos.get("diferencia_cargo"),
        28: datos.get("ieps"),
        30: datos.get("remanente"),
        36: datos.get("pago_iva_ret"),
    }


def _excel(valor):
    if isinstance(valor, float) and abs(valor - round(valor)) < 1e-9:
        return int(round(valor))
    return valor


def _mover_formula(formula: str, origen: int, destino: int) -> str:
    def reemplazo(coincidencia):
        columna = coincidencia.group(1)
        absoluta = coincidencia.group(2)
        fila = int(coincidencia.group(3))
        if absoluta or fila != origen:
            return coincidencia.group(0)
        return f"{columna}{destino}"

    return re.sub(r"(\$?[A-Z]{1,3})(\$?)(\d+)", reemplazo, formula)


def _ajustar_total(ws, fila_total: int, primera: int, ultima: int) -> None:
    fin = max(ultima, primera)
    for columna in range(1, ws.max_column + 1):
        valor = ws.cell(fila_total, columna).value
        if not isinstance(valor, str) or not valor.startswith("="):
            continue
        ws.cell(fila_total, columna).value = re.sub(
            r"(:\$?[A-Z]{1,3}\$?)(\d+)",
            lambda coincidencia: f"{coincidencia.group(1)}{fin}",
            valor,
        )


def _vaciar(ws, fila: int) -> None:
    for columna in range(1, ws.max_column + 1):
        ws.cell(fila, columna).value = None


def _estilo(celda):
    return {
        "font": copy(celda.font),
        "border": copy(celda.border),
        "fill": copy(celda.fill),
        "number_format": celda.number_format,
        "alignment": copy(celda.alignment),
    }


def _aplicar_estilo(ws, fila: int, estilos) -> None:
    if not estilos:
        return
    for columna, estilo in enumerate(estilos, start=1):
        celda = ws.cell(fila, columna)
        celda.font = copy(estilo["font"])
        celda.border = copy(estilo["border"])
        celda.fill = copy(estilo["fill"])
        celda.number_format = estilo["number_format"]
        celda.alignment = copy(estilo["alignment"])


def nombre_salida(ruta_origen: Path) -> Path:
    limpio = re.sub(r"[^\w.\-]+", "_", ruta_origen.stem).strip("_")
    return directorio_programa() / "salidas" / f"90-1_{limpio}.xlsx"
