"""Lector streaming de bajo consumo de memoria para archivos TD_NIÑO*.xlsx.

Extrae registros directamente desde xl/pivotCache/pivotCacheRecords1.xml
usando xml.etree.ElementTree.iterparse, filtrando por establecimiento y
códigos DX definidos en config_reglas.json.
"""

from __future__ import annotations

import glob
import os
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from typing import Callable, Iterator

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def find_latest_td(directory: str = ".") -> str | None:
    """Busca el archivo TD_NIÑO*.xlsx más reciente en el directorio."""
    pattern = os.path.join(directory, "TD_NIÑO*.xlsx")
    matches = glob.glob(pattern)
    if not matches:
        return None
    return max(matches, key=os.path.getmtime)


def _load_pivot_definition(z: zipfile.ZipFile) -> tuple[list[str], list[list[str]]]:
    """Lee nombres de campos y tabla sharedItems desde pivotCacheDefinition1.xml."""
    with z.open("xl/pivotCache/pivotCacheDefinition1.xml") as f:
        root = ET.parse(f).getroot()
        fields = root.findall(f".//{NS}cacheField")
        field_names: list[str] = []
        shared_items: list[list[str]] = []
        for cf in fields:
            field_names.append(cf.attrib.get("name", ""))
            sh = cf.find(f"{NS}sharedItems")
            items: list[str] = []
            if sh is not None:
                for ch in sh:
                    items.append(ch.attrib.get("v", ""))
            shared_items.append(items)
        return field_names, shared_items


def _decode_cell(col_idx: int, elem: ET.Element, shared_items: list[list[str]]) -> str:
    tag = elem.tag.rsplit("}", 1)[-1]
    if tag == "m":
        return ""
    v = elem.attrib.get("v", "")
    if tag == "x":
        return shared_items[col_idx][int(v)]
    return v


def normalize_dni(raw: str) -> str:
    """Normaliza un DNI numérico o flotante a cadena de 8 dígitos (o vacío si inválido)."""
    s = str(raw or "").strip()
    if not s:
        return ""
    try:
        if "e" in s.lower() or "." in s:
            s = str(int(float(s)))
    except ValueError:
        pass
    digits = "".join(ch for ch in s if ch.isdigit())
    if not digits:
        return ""
    return digits.zfill(8) if len(digits) <= 8 else digits


def parse_iso_date(raw: str) -> datetime | None:
    """Convierte fechas ISO (YYYY-MM-DD o YYYY-MM-DDTHH:MM:SS) a datetime."""
    s = str(raw or "").strip()
    if not s:
        return None
    s = s[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def stream_td_records(
    xlsx_path: str,
    establecimiento: str,
    target_dx_codes: set[str],
    extra_fields: list[str] | None = None,
    progress_cb: Callable[[int], None] | None = None,
) -> Iterator[dict[str, str]]:
    """Itera registros filtrados del pivotCache sin cargar el archivo en RAM."""
    extra_fields = extra_fields or []

    with zipfile.ZipFile(xlsx_path, "r") as z:
        field_names, shared_items = _load_pivot_definition(z)
        idx = {name: i for i, name in enumerate(field_names)}

        required = ["DESC_ESTAB", "DX", "LDX", "DNI", "FECHA_NAC", "ANO", "MES", "DIA", "FICHAFAM", "SEXO", "DscEdad"]
        for col in required:
            if col not in idx:
                raise KeyError(f"Columna '{col}' no encontrada en pivotCacheDefinition1.xml")

        i_estab = idx["DESC_ESTAB"]
        i_dx = idx["DX"]

        if establecimiento not in shared_items[i_estab]:
            return
        estab_shared_idx = shared_items[i_estab].index(establecimiento)

        dx_shared_indices = {
            shared_items[i_dx].index(code)
            for code in target_dx_codes
            if code in shared_items[i_dx]
        }
        if not dx_shared_indices:
            return

        cols_to_extract = [
            "DNI", "FECHA_NAC", "ANO", "MES", "DIA",
            "DX", "TDX", "LDX", "FICHAFAM", "SEXO", "DscEdad", "GrupoCred",
        ]
        for ef in extra_fields:
            if ef in idx and ef not in cols_to_extract:
                cols_to_extract.append(ef)
        extract_indices = [(col, idx[col]) for col in cols_to_extract if col in idx]

        scanned = 0
        with z.open("xl/pivotCache/pivotCacheRecords1.xml") as f:
            for _, elem in ET.iterparse(f, events=("end",)):
                if elem.tag == f"{NS}r":
                    scanned += 1
                    if progress_cb and scanned % 250000 == 0:
                        progress_cb(scanned)

                    children = list(elem)
                    c_estab = children[i_estab]
                    if c_estab.tag.endswith("}x") and int(c_estab.attrib["v"]) == estab_shared_idx:
                        c_dx = children[i_dx]
                        if c_dx.tag.endswith("}x") and int(c_dx.attrib["v"]) in dx_shared_indices:
                            rec = {
                                col: _decode_cell(c_idx, children[c_idx], shared_items)
                                for col, c_idx in extract_indices
                            }
                            rec["ESTAB"] = establecimiento
                            yield rec
                    elem.clear()
