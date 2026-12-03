"""Exportador a libro Excel (.xlsx) estilizado con la paleta azul institucional (#005187 - #fcffff)."""

from __future__ import annotations

import io
from datetime import time
from typing import Any

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Paleta personalizada exacta del usuario
C_PRIMARY = "005187"      # Azul oscuro principal
C_SECONDARY = "4D82BC"    # Azul acero medio
C_ACCENT = "84B6F4"       # Azul cielo medio
C_SOFT = "C4DAFA"         # Azul claro suave
C_BG = "FCFFFF"           # Blanco azulado
C_ZEBRA = "EEF6FE"        # Fila alterna muy suave
C_GREEN_BG = "DCFCE7"
C_GREEN_TXT = "166534"
C_AMBER_BG = "FEF3C7"
C_AMBER_TXT = "92400E"
C_RED_BG = "FEE2E2"
C_RED_TXT = "991B1B"
C_GRAY_BG = "F1F5F9"
C_GRAY_TXT = "475569"


def _styles() -> dict[str, Any]:
    thin = Side(border_style="thin", color=C_ACCENT)
    med = Side(border_style="medium", color=C_PRIMARY)
    return {
        "border": Border(left=thin, right=thin, top=thin, bottom=thin),
        "border_tot": Border(left=thin, right=thin, top=med, bottom=med),
        "f_title": Font(name="Calibri", size=14, bold=True, color="FFFFFF"),
        "f_sub": Font(name="Calibri", size=10, italic=True, color="FFFFFF"),
        "f_hdr": Font(name="Calibri", size=10, bold=True, color="FFFFFF"),
        "f_data": Font(name="Calibri", size=10, color="0B2545"),
        "f_bold": Font(name="Calibri", size=10, bold=True, color=C_PRIMARY),
        "fill_primary": PatternFill("solid", fgColor=C_PRIMARY),
        "fill_secondary": PatternFill("solid", fgColor=C_SECONDARY),
        "fill_soft": PatternFill("solid", fgColor=C_SOFT),
        "fill_bg": PatternFill("solid", fgColor=C_BG),
        "fill_zebra": PatternFill("solid", fgColor=C_ZEBRA),
        "fill_green": PatternFill("solid", fgColor=C_GREEN_BG),
        "fill_amber": PatternFill("solid", fgColor=C_AMBER_BG),
        "fill_red": PatternFill("solid", fgColor=C_RED_BG),
        "fill_gray": PatternFill("solid", fgColor=C_GRAY_BG),
    }


def generar_excel_bytes(
    metadata: dict[str, Any],
    resultado: dict[str, Any],
    hora_entrada_oficial: time,
    hora_salida_oficial: time,
    reglas_duplicados: dict[str, str],
) -> bytes:
    """Construye el archivo Excel con 6 hojas y retorna los bytes listos para descarga."""
    wb = openpyxl.Workbook()
    st = _styles()

    df_grid = resultado["grid"]
    df_reg = resultado["registros_clasificados"]
    df_dup = resultado["duplicados"]
    df_fal = resultado["fallidas"]
    df_t = resultado["tiempo_adicional"]
    df_mes = resultado["resumen_mensual"]
    df_nov = resultado["novedades"]

    # ==========================================================
    # HOJA 1: GRID GENERAL
    # ==========================================================
    ws_grid = wb.active
    ws_grid.title = "GRID GENERAL"
    ws_grid.views.sheetView[0].showGridLines = True

    ws_grid.merge_cells("A1:P1")
    ws_grid["A1"] = f"REPORTE DE MARCACIONES Y HORAS SUPLEMENTARIAS — {metadata.get('empleado', '')}"
    ws_grid["A1"].font = st["f_title"]
    ws_grid["A1"].fill = st["fill_primary"]
    ws_grid["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_grid.row_dimensions[1].height = 28

    ws_grid.merge_cells("A2:J2")
    ws_grid["A2"] = f"{metadata.get('institucion', '')} | {metadata.get('empresa', '')}"
    ws_grid["A2"].font = st["f_sub"]
    ws_grid["A2"].fill = st["fill_secondary"]
    ws_grid["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_grid.row_dimensions[2].height = 20

    # Parámetros editables en K2:P2
    ws_grid["K2"] = "Entrada oficial:"
    ws_grid["K2"].font = st["f_hdr"]
    ws_grid["K2"].fill = st["fill_secondary"]
    ws_grid["K2"].alignment = Alignment(horizontal="right", vertical="center")
    ws_grid["L2"] = hora_entrada_oficial
    ws_grid["L2"].number_format = "hh:mm"
    ws_grid["L2"].font = st["f_bold"]
    ws_grid["L2"].fill = st["fill_soft"]
    ws_grid["L2"].alignment = Alignment(horizontal="center", vertical="center")

    ws_grid["M2"] = "Salida oficial:"
    ws_grid["M2"].font = st["f_hdr"]
    ws_grid["M2"].fill = st["fill_secondary"]
    ws_grid["M2"].alignment = Alignment(horizontal="right", vertical="center")
    ws_grid["N2"] = hora_salida_oficial
    ws_grid["N2"].number_format = "hh:mm"
    ws_grid["N2"].font = st["f_bold"]
    ws_grid["N2"].fill = st["fill_soft"]
    ws_grid["N2"].alignment = Alignment(horizontal="center", vertical="center")

    ws_grid.merge_cells("O2:P2")
    ws_grid["O2"] = "Celdas editables (L2, N2)"
    ws_grid["O2"].font = st["f_sub"]
    ws_grid["O2"].fill = st["fill_secondary"]
    ws_grid["O2"].alignment = Alignment(horizontal="center", vertical="center")

    headers_grid = [
        "Fecha", "Día", "Ingreso", "Salida almuerzo", "Entrada almuerzo", "Salida jornada",
        "Tiempo almuerzo", "Atraso (>Ent.)", "Suplementarias (hh:mm)", "Suplementarias (Dec.)",
        "Estado de la jornada", "Observaciones",
        "ID Ingreso", "ID Sal. Almuerzo", "ID Ent. Almuerzo", "ID Sal. Jornada",
    ]
    ws_grid.row_dimensions[4].height = 26
    for ci, h in enumerate(headers_grid, start=1):
        cell = ws_grid.cell(row=4, column=ci, value=h)
        cell.font = st["f_hdr"]
        cell.fill = st["fill_primary"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = st["border"]

    start_r = 5
    for idx, row in df_grid.iterrows():
        r = start_r + idx
        est = row["estado_jornada"]
        if est == "Completa":
            row_fill = st["fill_green"]
        elif est == "Incompleta":
            row_fill = st["fill_amber"]
        else:
            row_fill = st["fill_gray"]

        vals = [
            row["fecha"],
            row["dia"],
            row["ingreso"],
            row["salida_almuerzo"],
            row["entrada_almuerzo"],
            row["salida_jornada"],
            f'=IF(AND(D{r}<>"",E{r}<>""),MAX(0,E{r}-D{r}),"")',
            f'=IF(C{r}<>"",MAX(0,C{r}-$L$2),0)',
            f'=IF(F{r}<>"",MAX(0,F{r}-$N$2),0)',
            f'=I{r}*24',
            est,
            row["observaciones"],
            row["id_ingreso"],
            row["id_salida_almuerzo"],
            row["id_entrada_almuerzo"],
            row["id_salida_jornada"],
        ]
        fmts = [
            "dd/mm/yyyy", "@", "hh:mm", "hh:mm", "hh:mm", "hh:mm",
            "hh:mm", "hh:mm", "hh:mm", "0.00", "@", "@", "0", "0", "0", "0",
        ]
        for ci, (v, nf) in enumerate(zip(vals, fmts), start=1):
            c = ws_grid.cell(row=r, column=ci, value=v)
            c.font = st["f_data"]
            c.fill = row_fill
            c.number_format = nf
            c.alignment = Alignment(horizontal="left" if ci == 12 else "center", vertical="center")
            c.border = st["border"]

    last_r = start_r + len(df_grid) - 1
    tot_r = last_r + 1
    ws_grid.row_dimensions[tot_r].height = 24
    tot_vals = [
        "TOTALES", f'=COUNTA(A{start_r}:A{last_r})&" fechas"', "", "", "", "", "",
        f"=SUM(H{start_r}:H{last_r})",
        f"=SUM(I{start_r}:I{last_r})",
        f"=SUM(J{start_r}:J{last_r})",
        f'=COUNTIF(K{start_r}:K{last_r},"Completa")&" completas"',
        "", "", "", "", "",
    ]
    tot_fmts = ["@", "@", "@", "@", "@", "@", "@", "[h]:mm", "[h]:mm", "#,##0.00", "@", "@", "@", "@", "@", "@"]
    for ci, (v, nf) in enumerate(zip(tot_vals, tot_fmts), start=1):
        c = ws_grid.cell(row=tot_r, column=ci, value=v)
        c.font = st["f_bold"]
        c.fill = st["fill_soft"]
        c.number_format = nf
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = st["border_tot"]

    # Notas pie de tabla
    nota_r = tot_r + 2
    regla_str = (
        f"Ingreso: {reglas_duplicados.get('INGRESO','primera')}; "
        f"Salida almuerzo: {reglas_duplicados.get('BREAK-OUT','primera')}; "
        f"Entrada almuerzo: {reglas_duplicados.get('BREAK-IN','ultima')}; "
        f"Salida jornada: {reglas_duplicados.get('SALIDA','ultima')}."
    )
    ws_grid[f"A{nota_r}"] = "Nota 1: Celda vacía indica que no existe marcación válida para ese evento; no se inventan horarios."
    ws_grid[f"A{nota_r+1}"] = f"Nota 2: Regla de duplicados aplicada — {regla_str}"
    ws_grid[f"A{nota_r}"].font = Font(name="Calibri", size=9, italic=True, color=C_PRIMARY)
    ws_grid[f"A{nota_r+1}"].font = Font(name="Calibri", size=9, italic=True, color=C_PRIMARY)

    ws_grid.freeze_panes = "A5"
    ws_grid.auto_filter.ref = f"A4:P{last_r}"
    widths_grid = {1: 13, 2: 12, 3: 11, 4: 15, 5: 16, 6: 14, 7: 15, 8: 14, 9: 20, 10: 19, 11: 18, 12: 46, 13: 11, 14: 14, 15: 14, 16: 13}
    for ci, w in widths_grid.items():
        ws_grid.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================
    # HOJA 2: MARCACIONES ORIGINALES
    # ==========================================================
    ws_orig = wb.create_sheet("MARCACIONES ORIGINALES")
    hdr_orig = ["ID", "Fecha", "Hora", "Equipo", "Tipo PDF", "Tipo Aplicado", "Resultado", "Estado", "Situación", "ID Original", "Página", "Línea"]
    ws_orig.row_dimensions[1].height = 24
    for ci, h in enumerate(hdr_orig, start=1):
        c = ws_orig.cell(row=1, column=ci, value=h)
        c.font = st["f_hdr"]
        c.fill = st["fill_primary"]
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = st["border"]

    for idx, row in df_reg.iterrows():
        r = idx + 2
        f_r = st["fill_soft"] if row["reclasificado"] else (st["fill_zebra"] if idx % 2 == 1 else st["fill_bg"])
        vals = [
            int(row["id_registro"]), row["fecha"], row["hora"], row["equipo"],
            row["tipo_original"], row["tipo_aplicado"], row["resultado_cat"],
            row["estado"], row["situacion"],
            int(row["id_original"]) if row["id_original"] is not None else "",
            int(row["pagina"]), int(row["linea"]),
        ]
        fmts = ["0", "dd/mm/yyyy", "hh:mm", "@", "@", "@", "@", "@", "@", "0", "0", "0"]
        for ci, (v, nf) in enumerate(zip(vals, fmts), start=1):
            c = ws_orig.cell(row=r, column=ci, value=v)
            c.font = st["f_bold"] if row["reclasificado"] else st["f_data"]
            c.fill = f_r
            c.number_format = nf
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = st["border"]

    ws_orig.freeze_panes = "A2"
    ws_orig.auto_filter.ref = f"A1:L{len(df_reg)+1}"
    for ci, w in enumerate([8, 13, 9, 15, 13, 14, 14, 12, 24, 12, 9, 8], start=1):
        ws_orig.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================
    # HOJA 3: DUPLICADOS
    # ==========================================================
    ws_dup = wb.create_sheet("DUPLICADOS")
    hdr_dup = ["ID", "Fecha", "Hora", "Equipo", "Evento", "Situación", "ID Conservado", "Página", "Línea"]
    ws_dup.row_dimensions[1].height = 24
    for ci, h in enumerate(hdr_dup, start=1):
        c = ws_dup.cell(row=1, column=ci, value=h)
        c.font = st["f_hdr"]
        c.fill = st["fill_primary"]
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = st["border"]

    for idx, (_, row) in enumerate(df_dup.iterrows()):
        r = idx + 2
        f_r = st["fill_amber"] if row["situacion"] == "Duplicado exacto" else (st["fill_zebra"] if idx % 2 == 1 else st["fill_bg"])
        vals = [
            int(row["id_registro"]), row["fecha"], row["hora"], row["equipo"],
            row["evento_aplicado"], row["situacion"],
            int(row["id_original"]) if row["id_original"] is not None else "",
            int(row["pagina"]), int(row["linea"]),
        ]
        fmts = ["0", "dd/mm/yyyy", "hh:mm", "@", "@", "@", "0", "0", "0"]
        for ci, (v, nf) in enumerate(zip(vals, fmts), start=1):
            c = ws_dup.cell(row=r, column=ci, value=v)
            c.font = st["f_data"]
            c.fill = f_r
            c.number_format = nf
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = st["border"]

    ws_dup.freeze_panes = "A2"
    ws_dup.auto_filter.ref = f"A1:I{max(2, len(df_dup)+1)}"
    for ci, w in enumerate([8, 13, 9, 15, 18, 22, 15, 9, 8], start=1):
        ws_dup.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================
    # HOJA 4: MARCACIONES FALLIDAS
    # ==========================================================
    ws_fal = wb.create_sheet("MARCACIONES FALLIDAS")
    hdr_fal = ["ID", "Fecha", "Hora", "Equipo", "Tipo de registro", "Resultado", "Situación", "Página", "Línea"]
    ws_fal.row_dimensions[1].height = 24
    for ci, h in enumerate(hdr_fal, start=1):
        c = ws_fal.cell(row=1, column=ci, value=h)
        c.font = st["f_hdr"]
        c.fill = st["fill_primary"]
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = st["border"]

    for idx, (_, row) in enumerate(df_fal.iterrows()):
        r = idx + 2
        vals = [
            int(row["id_registro"]), row["fecha"], row["hora"], row["equipo"],
            row["tipo_original"], row["resultado_cat"], row["situacion"],
            int(row["pagina"]), int(row["linea"]),
        ]
        fmts = ["0", "dd/mm/yyyy", "hh:mm", "@", "@", "@", "@", "0", "0"]
        for ci, (v, nf) in enumerate(zip(vals, fmts), start=1):
            c = ws_fal.cell(row=r, column=ci, value=v)
            c.font = Font(name="Calibri", size=10, color=C_RED_TXT)
            c.fill = st["fill_red"]
            c.number_format = nf
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = st["border"]

    ws_fal.freeze_panes = "A2"
    ws_fal.auto_filter.ref = f"A1:I{max(2, len(df_fal)+1)}"
    for ci, w in enumerate([8, 13, 9, 15, 16, 15, 24, 9, 8], start=1):
        ws_fal.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================
    # HOJA 5: HORAS SUPLEMENTARIAS (Detalle + Resumen Mensual + Gráfico)
    # ==========================================================
    ws_sup = wb.create_sheet("HORAS SUPLEMENTARIAS")
    hdr_sup = [
        "Fecha", "Día", "Ingreso", "Salida jornada", "Estado cálculo",
        "Tiempo definitivo", "Tiempo referencial", "Horas Dec.", "Acum. Definitivo", "Motivo",
    ]
    ws_sup.row_dimensions[1].height = 24
    for ci, h in enumerate(hdr_sup, start=1):
        c = ws_sup.cell(row=1, column=ci, value=h)
        c.font = st["f_hdr"]
        c.fill = st["fill_primary"]
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = st["border"]

    for idx, row in df_t.iterrows():
        r = idx + 2
        ec = row["estado_calculo"]
        f_r = st["fill_green"] if ec == "Definitivo" else (st["fill_amber"] if ec == "No definitivo" else st["fill_gray"])
        vals = [
            row["fecha"], row["dia"], row["ingreso"], row["salida_jornada"], ec,
            row["tiempo_posterior"], row["tiempo_referencial"], row["suplementario_dec"],
            row["acumulado_definitivo"], row["motivo"],
        ]
        fmts = ["dd/mm/yyyy", "@", "@", "@", "@", "@", "@", "0.00", "@", "@"]
        for ci, (v, nf) in enumerate(zip(vals, fmts), start=1):
            c = ws_sup.cell(row=r, column=ci, value=v)
            c.font = st["f_data"]
            c.fill = f_r
            c.number_format = nf
            c.alignment = Alignment(horizontal="left" if ci == 10 else "center", vertical="center")
            c.border = st["border"]

    # Tabla resumen mensual a la derecha (Cols L:P)
    ws_sup["L1"] = "Mes"
    ws_sup["M1"] = "Días c/ Reg."
    ws_sup["N1"] = "Días Supl."
    ws_sup["O1"] = "Total (hh:mm)"
    ws_sup["P1"] = "Total (Horas)"
    for ci in range(12, 17):
        c = ws_sup.cell(row=1, column=ci)
        c.font = st["f_hdr"]
        c.fill = st["fill_secondary"]
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = st["border"]

    for idx, row in df_mes.iterrows():
        r = idx + 2
        vals_m = [row["anio_mes"], int(row["dias_con_registros"]), int(row["dias_con_suplementarias"]), row["total_hhmm"], float(row["total_horas_dec"])]
        fmts_m = ["@", "0", "0", "@", "0.00"]
        for offset, (v, nf) in enumerate(zip(vals_m, fmts_m)):
            c = ws_sup.cell(row=r, column=12 + offset, value=v)
            c.font = st["f_data"]
            c.fill = st["fill_zebra"] if idx % 2 == 1 else st["fill_bg"]
            c.number_format = nf
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = st["border"]

    if len(df_mes) > 0:
        chart = BarChart()
        chart.type = "col"
        chart.title = "Horas Suplementarias por Mes"
        chart.y_axis.title = "Horas"
        chart.x_axis.title = "Mes"
        chart.legend = None
        data_ref = Reference(ws_sup, min_col=16, min_row=1, max_row=len(df_mes) + 1)
        cats_ref = Reference(ws_sup, min_col=12, min_row=2, max_row=len(df_mes) + 1)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.series[0].graphicalProperties.solidFill = C_SECONDARY
        chart.series[0].graphicalProperties.line.solidFill = C_PRIMARY
        chart.width = 16
        chart.height = 9
        ws_sup.add_chart(chart, f"L{len(df_mes) + 4}")

    ws_sup.freeze_panes = "A2"
    for ci, w in enumerate([13, 11, 10, 14, 15, 17, 17, 12, 16, 36, 3, 11, 12, 11, 14, 14], start=1):
        ws_sup.column_dimensions[get_column_letter(ci)].width = w

    # ==========================================================
    # HOJA 6: OBSERVACIONES
    # ==========================================================
    ws_obs = wb.create_sheet("OBSERVACIONES")
    hdr_obs = ["Fecha", "Día", "Tipo de novedad", "Severidad", "Detalle", "ID Registro"]
    ws_obs.row_dimensions[1].height = 24
    for ci, h in enumerate(hdr_obs, start=1):
        c = ws_obs.cell(row=1, column=ci, value=h)
        c.font = st["f_hdr"]
        c.fill = st["fill_primary"]
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = st["border"]

    for idx, row in df_nov.iterrows():
        r = idx + 2
        sev = row["severidad"]
        if sev == "rojo":
            f_r = st["fill_red"]
        elif sev == "amarillo":
            f_r = st["fill_amber"]
        elif sev == "azul":
            f_r = st["fill_soft"]
        else:
            f_r = st["fill_gray"]
        vals = [row["fecha"], row["dia"], row["tipo"], sev.capitalize(), row["detalle"], row["id_registro"]]
        fmts = ["dd/mm/yyyy", "@", "@", "@", "@", "@"]
        for ci, (v, nf) in enumerate(zip(vals, fmts), start=1):
            c = ws_obs.cell(row=r, column=ci, value=v)
            c.font = st["f_data"]
            c.fill = f_r
            c.number_format = nf
            c.alignment = Alignment(horizontal="left" if ci == 5 else "center", vertical="center")
            c.border = st["border"]

    ws_obs.freeze_panes = "A2"
    ws_obs.auto_filter.ref = f"A1:F{max(2, len(df_nov)+1)}"
    for ci, w in enumerate([13, 12, 26, 12, 60, 16], start=1):
        ws_obs.column_dimensions[get_column_letter(ci)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
