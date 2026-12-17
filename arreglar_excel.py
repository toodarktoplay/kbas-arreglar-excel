# -*- coding: utf-8 -*-
"""
Arreglar Excel del ERP — Kbas Office

Cuando un texto lleva comas (casi siempre la Composición: "100% ALGODON, RELLENO 100% POLIESTER"),
la exportación del ERP lo parte en varias celdas y el resto de la fila se corre a la derecha.
Esta lógica detecta esas filas, vuelve a unir el texto partido en su columna y corre el resto
a la izquierda. No se borra nada: el trozo sobrante vuelve a la composición.
"""

import io
import re
import unicodedata

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

VERSION = "2026-12-17 · primera versión"
NARANJA = PatternFill("solid", fgColor="FFD8A8")
MAX_TROZOS = 6   # un texto partido en más de 6 celdas no se intenta arreglar


def normalizar(texto):
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t).strip().lower()


def vacia(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def es_numero(v):
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return True
    return isinstance(v, str) and re.fullmatch(r"\s*-?\d+(?:[.,]\d+)?\s*", v) is not None


def es_casilla(v):
    return isinstance(v, str) and v.strip().lower().startswith("<input")


# (columna de texto que se puede partir, columna «ancla» justo detrás, cómo es el ancla)
# Si el ancla no tiene la forma esperada, es que el texto de delante se ha partido.
REGLAS = [
    ("descripcion", "coste", es_numero),
    ("proveedor", "listados", es_casilla),
    ("composicion", "precio venta", es_numero),
    ("colores", "stok", es_numero),
]


def unir(trozos):
    partes = [str(t).strip() for t in trozos if not vacia(t)]
    return ", ".join(partes) if partes else None


class Resultado:
    def __init__(self):
        self.arregladas = []    # (fila, ref, columna, texto unido, nº de trozos)
        self.sin_arreglar = []  # (fila, ref, motivo)
        self.filas = 0


def arreglar_fila(valores, cab):
    """valores: lista con toda la fila (puede ser más larga que la cabecera).
    cab: lista de nombres normalizados de la cabecera.
    Devuelve (fila_nueva, [(columna, texto_unido, trozos)]) o lanza ValueError si no se puede."""
    reglas = {}
    for texto, ancla, ok in REGLAS:
        if texto in cab and ancla in cab and cab.index(ancla) == cab.index(texto) + 1:
            reglas[cab.index(texto)] = ok
    nueva, cambios, i = [], [], 0
    for h in range(len(cab)):
        if h in reglas:
            ok = reglas[h]
            siguiente = valores[i + 1] if i + 1 < len(valores) else None
            d = 0
            if not vacia(siguiente) and not ok(siguiente):
                for prueba in range(1, MAX_TROZOS):
                    v = valores[i + 1 + prueba] if i + 1 + prueba < len(valores) else None
                    if not vacia(v) and ok(v):
                        d = prueba
                        break
                else:
                    raise ValueError(f"no encuentro dónde acaba «{cab_original(cab, h)}»")
            if d:
                texto = unir(valores[i:i + d + 1])
                nueva.append(texto)
                cambios.append((h, texto, d + 1))
            else:
                nueva.append(valores[i] if i < len(valores) else None)
            i += d + 1
        else:
            nueva.append(valores[i] if i < len(valores) else None)
            i += 1
    sobrante = [v for v in valores[i:] if not vacia(v)]
    if sobrante:
        raise ValueError(f"después de arreglarla sobran celdas al final ({len(sobrante)})")
    return nueva, cambios


def cab_original(cab, h):
    return cab[h]


def arreglar(contenido_bytes):
    """Devuelve (bytes_excel_arreglado, Resultado)."""
    wb = load_workbook(io.BytesIO(contenido_bytes))
    ws = wb.worksheets[0]
    cab_celdas = [c.value for c in ws[1]]
    while cab_celdas and vacia(cab_celdas[-1]):
        cab_celdas.pop()
    nombres = [str(c).strip() if c is not None else "" for c in cab_celdas]
    cab = [normalizar(c) for c in cab_celdas]
    ncab = len(cab)
    col_ref = next((i for i, n in enumerate(cab) if n in ("ref.", "ref", "referencia")), 1)
    res = Resultado()
    ancho = ws.max_column
    for r in range(2, ws.max_row + 1):
        valores = [ws.cell(r, c).value for c in range(1, ancho + 1)]
        if all(vacia(v) for v in valores):
            continue
        res.filas += 1
        ref = str(valores[col_ref] or "").strip()
        try:
            nueva, cambios = arreglar_fila(valores, cab)
        except ValueError as e:
            res.sin_arreglar.append((r, ref, str(e)))
            continue
        if not cambios:
            continue
        for c in range(1, ancho + 1):
            celda = ws.cell(r, c)
            celda.value = nueva[c - 1] if c <= ncab else None
            celda.fill = NARANJA if c <= ncab else PatternFill()
        for h, texto, trozos in cambios:
            res.arregladas.append((r, ref, nombres[h], texto, trozos))
    # si la cabecera tenía columnas vacías al final que solo usaban las filas corridas, se quitan
    if ancho > ncab and all(vacia(ws.cell(r, c).value) for r in range(1, ws.max_row + 1)
                            for c in range(ncab + 1, ancho + 1)):
        ws.delete_cols(ncab + 1, ancho - ncab)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), res
