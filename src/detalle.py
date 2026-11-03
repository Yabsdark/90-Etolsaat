"""Lee la hoja Detalle Declaraciones y arma una fila por declaración."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from src.mapas import CAMPOS, SECCIONES

MESES = (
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
)

# Estos renglones se aceptan aunque el SAT les agregue más texto al final.
PREFIJO = {
    "acreditamiento",
    "remanente",
    "valor_16",
    "valor_8",
    "valor_0_exportacion",
    "actos_importacion",
    "ajuste_reintegro",
}


def norm(value) -> str:
    text = unicodedata.normalize("NFKD", "" if value is None else str(value))
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.upper().replace("Ñ", "N")
    text = re.sub(r"[^A-Z0-9 %()]+", " ", text)
    return " ".join(text.split())


def es_numero(value) -> bool:
    if isinstance(value, bool) or value is None:
        return False
    if isinstance(value, (int, float)):
        return True
    if isinstance(value, str):
        limpio = value.strip().replace(",", "").replace("$", "")
        if not limpio:
            return False
        try:
            float(limpio)
            return True
        except ValueError:
            return False
    return False


def a_numero(value):
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    limpio = str(value).strip().replace(",", "").replace("$", "")
    return float(limpio)


def a_fecha(value):
    if isinstance(value, datetime):
        return value
    if not isinstance(value, str) or not value.strip():
        return value
    texto = value.strip()
    for formato in (
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%d/%m/%Y",
        "%Y-%m-%d",
    ):
        muestra = texto[:10] if "%H" not in formato else texto[:19]
        try:
            return datetime.strptime(muestra, formato)
        except ValueError:
            continue
    return texto


def mes_de(periodo: str) -> tuple[int, str]:
    texto = norm(periodo)
    for indice, nombre in enumerate(MESES):
        if nombre in texto.split():
            return indice, nombre
    for indice, nombre in enumerate(MESES):
        if texto.startswith(nombre):
            return indice, nombre
    return 99, texto or ""


def _clave_seccion(etiqueta: str) -> str | None:
    if len(etiqueta) > 80:
        return None
    if etiqueta.startswith("DETALLE DEL PAGO") or etiqueta.startswith("DETERMINACION"):
        return None
    for clave, prefijos in SECCIONES:
        for prefijo in prefijos:
            if etiqueta == prefijo or etiqueta.startswith(prefijo + " ") or etiqueta.startswith(prefijo + "."):
                return clave
    return None


def _coincide(etiqueta: str, alias: str, prefijo: bool) -> bool:
    if etiqueta == alias:
        return True
    if not prefijo:
        return False
    return etiqueta.startswith(alias + " ") or etiqueta.startswith(alias + "(")


@dataclass
class Declaracion:
    columna: int
    tipo: str
    periodo: str
    mes: str
    mes_orden: int
    fecha: object
    operacion: object
    complementaria: bool
    ejercicio: str = ""
    etiqueta: str = ""
    valores: dict = field(default_factory=dict)


@dataclass
class Lectura:
    rfc: str
    ejercicio: str
    declaraciones: list[Declaracion]


def _buscar(filas, aliases, prefijo: bool, cual: str):
    encontrados = []
    for _fila, etiqueta, valor in filas:
        if not es_numero(valor):
            continue
        if any(_coincide(etiqueta, alias, prefijo) for alias in aliases):
            encontrados.append(a_numero(valor))
    if not encontrados:
        return None
    return encontrados[-1] if cual == "ultimo" else encontrados[0]


def _pago(filas):
    detalle = None
    for fila, etiqueta, _valor in filas:
        if etiqueta.startswith("DETALLE DEL PAGO"):
            detalle = fila
    candidatos = []
    for fila, etiqueta, valor in filas:
        if etiqueta != "CANTIDAD A PAGAR" or not es_numero(valor):
            continue
        if detalle is None or fila > detalle:
            candidatos.append((fila, a_numero(valor)))
    if not candidatos:
        return None
    if detalle is None:
        return candidatos[0][1]
    return candidatos[0][1]


def _despues_de_detalle(filas, etiqueta_buscada: str):
    detalle = None
    for fila, etiqueta, _valor in filas:
        if etiqueta.startswith("DETALLE DEL PAGO"):
            detalle = fila
    if detalle is None:
        return None
    for fila, etiqueta, valor in filas:
        if fila > detalle and etiqueta == etiqueta_buscada and es_numero(valor):
            return a_numero(valor)
    return None


def _antes_de_detalle(filas, etiqueta_buscada: str):
    """Último valor de la determinación, antes del bloque de pago."""
    detalle = None
    for fila, etiqueta, _valor in filas:
        if etiqueta.startswith("DETALLE DEL PAGO"):
            detalle = fila
            break
    ultimo = None
    for fila, etiqueta, valor in filas:
        if detalle is not None and fila >= detalle:
            break
        if etiqueta == etiqueta_buscada and es_numero(valor):
            ultimo = a_numero(valor)
    return ultimo


def _sumar_pago(filas, etiqueta_buscada: str):
    detalle = None
    total = None
    for fila, etiqueta, valor in filas:
        if etiqueta.startswith("DETALLE DEL PAGO"):
            detalle = fila
            continue
        if detalle is not None and etiqueta == etiqueta_buscada and es_numero(valor):
            numero = a_numero(valor)
            total = numero if total is None else total + numero
            detalle = None
    return total


def leer_detalle(ruta: str | Path, hoja: str = "Detalle Declaraciones") -> Lectura:
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        nombre = _encontrar_hoja(libro.sheetnames, hoja)
        ws = libro[nombre]
        filas = []
        rfc = ""
        for numero, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not row:
                continue
            etiqueta = row[0]
            if numero == 1 and etiqueta:
                rfc = str(etiqueta).strip()
            if etiqueta is None or str(etiqueta).strip() == "":
                filas.append((numero, "", row))
            else:
                filas.append((numero, norm(etiqueta), row))
    finally:
        libro.close()

    columnas = _columnas_con_periodo(filas)
    if not columnas:
        raise ValueError("No encontré columnas de declaraciones (falta la fila PERIODO).")

    ejercicio = _valor_general(filas, "EJERCICIO", columnas[0]) or ""
    secciones = _cortar_secciones(filas)
    declaraciones = []
    conteo: dict[tuple[str, str], dict[str, int]] = {}

    for columna in columnas:
        tipo = str(_valor_general(filas, "TIPO DE DECLARACION", columna) or "")
        periodo = str(_valor_general(filas, "PERIODO", columna) or "")
        orden, mes = mes_de(periodo)
        complementaria = "COMPLE" in norm(tipo)
        ejercicio_col = _valor_general(filas, "EJERCICIO", columna)
        declaracion = Declaracion(
            columna=columna,
            tipo=tipo,
            periodo=periodo,
            mes=mes,
            mes_orden=orden,
            fecha=a_fecha(_valor_general(filas, "FECHA Y HORA DE PRESENTACION", columna)),
            operacion=_valor_general(filas, "NUMERO DE OPERACION", columna),
            complementaria=complementaria,
            ejercicio="" if ejercicio_col is None else str(ejercicio_col).replace(".0", ""),
        )
        bloques = {clave: _filas_bloque(filas, secciones, clave, columna) for clave, _ini, _fin in secciones}
        valores = {}
        for campo, (bloque, aliases, cual) in CAMPOS.items():
            valores[campo] = _buscar(bloques.get(bloque, []), aliases, campo in PREFIJO, cual)

        for clave in (
            "isr_pm",
            "isr_salarios",
            "isr_asimilados",
            "iva_pm",
            "iva_ret",
            "r14",
            "r15",
            "r18",
            "intereses",
            "isan",
        ):
            valores[f"pago_{clave}"] = _pago(bloques.get(clave, []))

        valores["a_cargo_iva"] = _despues_de_detalle(bloques.get("iva_pm", []), "A CARGO")
        valores["a_favor_iva"] = _despues_de_detalle(bloques.get("iva_pm", []), "A FAVOR")
        valores["cantidad_a_cargo_iva"] = _antes_de_detalle(
            bloques.get("iva_pm", []), "CANTIDAD A CARGO"
        )
        valores["recargos"] = _sumar_en_bloques(bloques, "RECARGOS")
        valores["actualizacion"] = _sumar_en_bloques(bloques, "PARTE ACTUALIZADA")
        valores["subsidio"] = _buscar(
            bloques.get("isr_salarios", []),
            ("SUBSIDIO PARA EL EMPLEO", "SUBSIDIO AL EMPLEO"),
            False,
            "ultimo",
        )
        declaracion.valores = valores

        letra = "C" if complementaria else "N"
        cubeta = conteo.setdefault((declaracion.ejercicio, mes), {"N": 0, "C": 0})
        cubeta[letra] += 1
        declaracion.etiqueta = f"{letra}{cubeta[letra]}"
        declaraciones.append(declaracion)

    declaraciones.sort(key=_orden_papel)
    return Lectura(rfc=rfc, ejercicio=str(ejercicio).replace(".0", ""), declaraciones=declaraciones)


def _anio(ejercicio: str) -> int:
    try:
        return int(float(ejercicio))
    except (TypeError, ValueError):
        return 0


def _orden_papel(declaracion: Declaracion):
    """N del mes primero y, debajo, sus complementarias: N1, N2, C1, C2."""
    return (
        _anio(declaracion.ejercicio),
        declaracion.mes_orden,
        1 if declaracion.complementaria else 0,
        declaracion.columna,
    )


def _sumar_en_bloques(bloques: dict, etiqueta: str):
    total = None
    for filas in bloques.values():
        numero = _sumar_pago(filas, etiqueta)
        if numero is None:
            continue
        total = numero if total is None else total + numero
    return total


def _filas_bloque(filas, secciones, clave: str, columna: int):
    salida = []
    for seccion, inicio, fin in secciones:
        if seccion != clave:
            continue
        for numero, etiqueta, row in filas:
            if inicio <= numero < fin and etiqueta:
                valor = row[columna - 1] if columna - 1 < len(row) else None
                salida.append((numero, etiqueta, valor))
    return salida


def _cortar_secciones(filas):
    marcas = []
    for numero, etiqueta, _row in filas:
        if not etiqueta:
            continue
        clave = _clave_seccion(etiqueta)
        if clave:
            marcas.append((clave, numero))
    secciones = []
    for indice, (clave, inicio) in enumerate(marcas):
        fin = marcas[indice + 1][1] if indice + 1 < len(marcas) else 10**9
        secciones.append((clave, inicio, fin))
    return secciones


def _columnas_con_periodo(filas) -> list[int]:
    for _numero, etiqueta, row in filas:
        if etiqueta != "PERIODO":
            continue
        columnas = []
        for indice, valor in enumerate(row[1:], start=2):
            if valor is not None and str(valor).strip() != "":
                columnas.append(indice)
        return columnas
    return []


def _valor_general(filas, etiqueta_buscada: str, columna: int):
    for _numero, etiqueta, row in filas:
        if etiqueta != etiqueta_buscada:
            continue
        if columna - 1 < len(row):
            return row[columna - 1]
        return None
    return None


def _encontrar_hoja(nombres: list[str], buscada: str) -> str:
    objetivo = norm(buscada)
    for nombre in nombres:
        if norm(nombre) == objetivo:
            return nombre
    for nombre in nombres:
        if objetivo in norm(nombre):
            return nombre
    raise ValueError(
        f"No existe la hoja '{buscada}'. Hojas disponibles: {', '.join(nombres)}"
    )
