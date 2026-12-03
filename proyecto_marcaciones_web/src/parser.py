"""Módulo de extracción de datos desde reportes PDF de marcaciones biométricas."""

from __future__ import annotations

import io
import re
from datetime import date, time
from typing import Any, BinaryIO

import pandas as pd
from pdfminer.high_level import extract_pages
from pdfminer.layout import LTTextContainer, LTTextLine

MESES_ES = {
    "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
    "jul": 7, "ago": 8, "sep": 9, "oct": 10, "nov": 11, "dic": 12,
}

MAPA_EVENTOS = {
    "INGRESO": "Ingreso",
    "BREAK-OUT": "Salida almuerzo",
    "BREAK-IN": "Entrada almuerzo",
    "SALIDA": "Salida jornada",
    "PERMISO": "Permiso",
}

DATE_TIME_RE = re.compile(r"^(\d{2})-([a-z]{3})-(\d{4})\s+(\d{1,2}):(\d{2})$", re.IGNORECASE)
IP_RE = re.compile(r"^\d{1,3}(?:\.\d{1,3}){3}$")
PAGE_NUM_RE = re.compile(r"^\d{1,4}$")


def _clasificar_resultado(res: str) -> str:
    txt = (res or "").strip()
    upper = txt.upper()
    if upper == "OK":
        return "OK"
    if "FALLIDO" in upper:
        return "Fallido"
    if "DED" in upper:
        return "No puso Ded"
    return txt or "Desconocido"


def _motivo_ignorado(texto: str, y_coord: float) -> str:
    t = texto.strip()
    upper = t.upper()
    if PAGE_NUM_RE.match(t) and y_coord < 40:
        return "Número de página"
    if any(
        k in upper
        for k in [
            "MINISTERIO", "OBRAS PUBLICAS", "REPORTE GENERAL",
            "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
            "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
        ]
    ):
        return "Encabezado del reporte"
    if any(k in upper for k in ["FECHA MARCACION", "ZONA - EQUIPO", "TIPO REGISTRO", "RESULTADO"]):
        return "Encabezado de tabla"
    if any(k in upper for k in ["EMPRESA", "LOCALIDAD", "AGENCIA", "DIRECCION DISTRITAL", "OC AREA", "OC DPTO"]):
        return "Metadatos institucionales"
    return "Línea de encabezado / texto auxiliar"


def parse_pdf_marcaciones(pdf_input: str | bytes | BinaryIO) -> dict[str, Any]:
    """Extrae metadatos, registros de marcaciones y líneas ignoradas de un PDF."""
    if isinstance(pdf_input, (bytes, bytearray)):
        stream: str | BinaryIO = io.BytesIO(pdf_input)
    elif hasattr(pdf_input, "read"):
        raw_bytes = pdf_input.read()
        if hasattr(pdf_input, "seek"):
            pdf_input.seek(0)
        stream = io.BytesIO(raw_bytes)
    else:
        stream = pdf_input

    metadata: dict[str, Any] = {
        "institucion": "No especificada",
        "empresa": "",
        "localidad": "",
        "agencia": "",
        "codigo_empleado": "",
        "nombre_empleado": "",
        "empleado": "No identificado",
        "fecha_reporte": "",
        "total_paginas": 0,
    }

    registros: list[dict[str, Any]] = []
    ignoradas: list[dict[str, Any]] = []
    id_registro = 0

    for p_num, page_layout in enumerate(extract_pages(stream), start=1):
        metadata["total_paginas"] = p_num
        lines: list[tuple[float, float, str]] = []
        for element in page_layout:
            if isinstance(element, LTTextContainer):
                for text_line in element:
                    if isinstance(text_line, LTTextLine):
                        txt = text_line.get_text().strip()
                        if txt:
                            lines.append((text_line.bbox[1], text_line.bbox[0], txt))

        lines.sort(key=lambda item: (-item[0], item[1]))
        clusters: list[dict[str, Any]] = []
        for y, x, txt in lines:
            if not clusters or abs(clusters[-1]["y"] - y) > 3.0:
                clusters.append({"y": y, "items": [(y, x, txt)]})
            else:
                clusters[-1]["items"].append((y, x, txt))

        if p_num == 1:
            inst_parts = []
            for c in clusters:
                items = sorted(c["items"], key=lambda it: it[1])
                joined = " ".join(it[2] for it in items)
                if c["y"] > 720:
                    inst_parts.append(joined)
                elif 660 <= c["y"] <= 690 and not metadata["fecha_reporte"]:
                    metadata["fecha_reporte"] = joined
                elif "EMPRESA" in joined.upper():
                    vals = [it[2] for it in items if "EMPRESA" not in it[2].upper()]
                    if vals:
                        metadata["empresa"] = " ".join(vals)
                elif "LOCALIDAD" in joined.upper():
                    vals = [it[2] for it in items if "LOCALIDAD" not in it[2].upper()]
                    if vals:
                        metadata["localidad"] = " ".join(vals)
                elif "AGENCIA" in joined.upper():
                    vals = [it[2] for it in items if "AGENCIA" not in it[2].upper()]
                    if vals:
                        metadata["agencia"] = " ".join(vals)
                elif 560 <= c["y"] <= 582:
                    for _, _, t_val in items:
                        if t_val.isdigit() and not metadata["codigo_empleado"]:
                            metadata["codigo_empleado"] = t_val
                        elif len(t_val) > 4 and not t_val.isdigit():
                            metadata["nombre_empleado"] = t_val

            if inst_parts:
                metadata["institucion"] = " ".join(inst_parts)
            emp_full = f"{metadata['codigo_empleado']} {metadata['nombre_empleado']}".strip()
            if emp_full:
                metadata["empleado"] = emp_full

        for linea_idx, c in enumerate(clusters, start=1):
            items = sorted(c["items"], key=lambda it: it[1])
            first_txt = items[0][2]
            m = DATE_TIME_RE.match(first_txt)
            if m:
                day_i, mon_s, year_i, hour_i, min_i = (
                    int(m.group(1)),
                    m.group(2).lower(),
                    int(m.group(3)),
                    int(m.group(4)),
                    int(m.group(5)),
                )
                fecha_obj = date(year_i, MESES_ES[mon_s], day_i)
                hora_obj = time(hour_i, min_i)

                equipo = ""
                tipo_original = ""
                resultado = ""
                for _, x, txt in items[1:]:
                    if 135 <= x < 220 or IP_RE.match(txt):
                        equipo = txt
                    elif 220 <= x < 305:
                        tipo_original = txt.upper().replace(" ", "")
                    elif x >= 305:
                        resultado = txt

                if tipo_original in ("BREAKIN", "BREAK-IN"):
                    tipo_original = "BREAK-IN"
                elif tipo_original in ("BREAKOUT", "BREAK-OUT"):
                    tipo_original = "BREAK-OUT"

                id_registro += 1
                res_cat = _clasificar_resultado(resultado)
                registros.append({
                    "id_registro": id_registro,
                    "empleado": metadata["empleado"],
                    "pagina": p_num,
                    "linea": linea_idx,
                    "fecha": fecha_obj,
                    "hora": hora_obj,
                    "hora_str": hora_obj.strftime("%H:%M"),
                    "minutos": hour_i * 60 + min_i,
                    "equipo": equipo,
                    "tipo_original": tipo_original,
                    "evento": MAPA_EVENTOS.get(tipo_original, tipo_original or "Desconocido"),
                    "resultado": resultado,
                    "resultado_cat": res_cat,
                    "texto_original": " | ".join(it[2] for it in items),
                })
            else:
                texto_linea = " ".join(it[2] for it in items)
                ignoradas.append({
                    "pagina": p_num,
                    "linea": linea_idx,
                    "texto": texto_linea,
                    "motivo": _motivo_ignorado(texto_linea, c["y"]),
                })

    return {
        "metadata": metadata,
        "registros": pd.DataFrame(registros),
        "ignoradas": pd.DataFrame(ignoradas),
    }
