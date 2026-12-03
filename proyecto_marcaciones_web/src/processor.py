"""Motor de validación, depuración, reclasificación inteligente y cálculo de horas suplementarias."""

from __future__ import annotations

from datetime import date, time, timedelta
from typing import Any

import pandas as pd

DIAS_SEMANA_ES = {
    0: "Lunes",
    1: "Martes",
    2: "Miércoles",
    3: "Jueves",
    4: "Viernes",
    5: "Sábado",
    6: "Domingo",
}

EVENTOS_ORDEN = ["INGRESO", "BREAK-OUT", "BREAK-IN", "SALIDA"]
EVENTO_ETIQUETA = {
    "INGRESO": "Ingreso",
    "BREAK-OUT": "Salida almuerzo",
    "BREAK-IN": "Entrada almuerzo",
    "SALIDA": "Salida jornada",
}


def mins_to_hhmm(minutos: int | None) -> str:
    if minutos is None:
        return "—"
    neg = minutos < 0
    m_abs = abs(int(minutos))
    h, m = divmod(m_abs, 60)
    return f"{'-' if neg else ''}{h:02d}:{m:02d}"


def _time_to_mins(t: time) -> int:
    return t.hour * 60 + t.minute


def procesar_marcaciones(
    df_raw: pd.DataFrame,
    hora_entrada_oficial: time = time(8, 0),
    hora_salida_oficial: time = time(16, 30),
    reglas_duplicados: dict[str, str] | None = None,
    corregir_mal_etiquetadas: bool = True,
    incluir_dias_sin_registros: bool = True,
    usar_fallidos_respaldo: bool = False,
) -> dict[str, Any]:
    """Procesa los registros crudos y construye el grid diario, novedades y cálculo suplementario."""
    if reglas_duplicados is None:
        reglas_duplicados = {
            "INGRESO": "primera",
            "BREAK-OUT": "primera",
            "BREAK-IN": "ultima",
            "SALIDA": "ultima",
        }

    if df_raw.empty:
        empty = pd.DataFrame()
        return {
            "grid": empty,
            "registros_clasificados": empty,
            "novedades": empty,
            "duplicados": empty,
            "fallidas": empty,
            "tiempo_adicional": empty,
            "resumen_mensual": empty,
            "kpis": {},
        }

    df = df_raw.copy().sort_values(["fecha", "minutos", "id_registro"]).reset_index(drop=True)
    df["tipo_aplicado"] = df["tipo_original"]
    df["evento_aplicado"] = df["evento"]
    df["reclasificado"] = False
    df["nota_reclasificacion"] = ""

    df["es_ok"] = df["resultado_cat"] == "OK"
    df["estado"] = df["es_ok"].map(lambda ok: "Válido" if ok else "No válida")
    df["situacion"] = ""
    df["id_original"] = None

    # 1. Duplicados exactos (misma fecha, mismo minuto, mismo tipo, OK)
    seen_exact: dict[tuple, int] = {}
    for idx, row in df.iterrows():
        if row["es_ok"] and row["tipo_original"] in EVENTOS_ORDEN:
            key = (row["fecha"], row["minutos"], row["tipo_original"])
            if key in seen_exact:
                df.at[idx, "situacion"] = "Duplicado exacto"
                df.at[idx, "id_original"] = seen_exact[key]
            else:
                seen_exact[key] = int(row["id_registro"])

    # 2. Corrección automática de marcas mal etiquetadas por rango horario
    if corregir_mal_etiquetadas:
        for _, grp_idx in df.groupby("fecha").groups.items():
            sub_ok = df.loc[grp_idx]
            sub_ok = sub_ok[(sub_ok["es_ok"]) & (sub_ok["situacion"] != "Duplicado exacto")]
            if sub_ok.empty:
                continue

            # Regla A: Marca matutina (<10:00) etiquetada como BREAK-OUT/BREAK-IN/SALIDA cuando falta INGRESO
            if not (sub_ok["tipo_aplicado"] == "INGRESO").any():
                early = sub_ok[
                    (sub_ok["minutos"] < 600)
                    & (sub_ok["tipo_aplicado"].isin(["BREAK-OUT", "BREAK-IN", "SALIDA"]))
                ]
                if not early.empty:
                    target_i = early.index[0]
                    old_t = df.at[target_i, "tipo_aplicado"]
                    df.at[target_i, "tipo_aplicado"] = "INGRESO"
                    df.at[target_i, "evento_aplicado"] = EVENTO_ETIQUETA["INGRESO"]
                    df.at[target_i, "reclasificado"] = True
                    df.at[target_i, "nota_reclasificacion"] = f"{df.at[target_i, 'hora_str']} ({old_t} → INGRESO)"

            sub_ok = df.loc[grp_idx]
            sub_ok = sub_ok[(sub_ok["es_ok"]) & (sub_ok["situacion"] != "Duplicado exacto")]

            # Regla B: SALIDA en horario de almuerzo (5-90 min después de BREAK-OUT) existiendo otra SALIDA tarde
            break_outs_lunch = sub_ok[
                (sub_ok["tipo_aplicado"] == "BREAK-OUT")
                & (sub_ok["minutos"] >= 660)
                & (sub_ok["minutos"] <= 870)
            ]
            if not (sub_ok["tipo_aplicado"] == "BREAK-IN").any() and not break_outs_lunch.empty:
                bo_min = int(break_outs_lunch.iloc[0]["minutos"])
                salidas = sub_ok[sub_ok["tipo_aplicado"] == "SALIDA"]
                if len(salidas) >= 2:
                    lunch_sal = salidas[
                        (salidas["minutos"] >= bo_min + 5)
                        & (salidas["minutos"] <= bo_min + 90)
                    ]
                    late_sal = salidas[salidas["minutos"] >= 870]
                    if not lunch_sal.empty and not late_sal.empty:
                        target_i = lunch_sal.index[0]
                        df.at[target_i, "tipo_aplicado"] = "BREAK-IN"
                        df.at[target_i, "evento_aplicado"] = EVENTO_ETIQUETA["BREAK-IN"]
                        df.at[target_i, "reclasificado"] = True
                        df.at[target_i, "nota_reclasificacion"] = f"{df.at[target_i, 'hora_str']} (SALIDA → BREAK-IN)"

            sub_ok = df.loc[grp_idx]
            sub_ok = sub_ok[(sub_ok["es_ok"]) & (sub_ok["situacion"] != "Duplicado exacto")]

            # Regla C: Dos BREAK-OUT en horario de almuerzo (>=5 min) sin BREAK-IN -> el segundo es BREAK-IN
            if not (sub_ok["tipo_aplicado"] == "BREAK-IN").any():
                bos = sub_ok[
                    (sub_ok["tipo_aplicado"] == "BREAK-OUT")
                    & (sub_ok["minutos"] >= 660)
                    & (sub_ok["minutos"] <= 870)
                ]
                if len(bos) >= 2 and (int(bos.iloc[-1]["minutos"]) - int(bos.iloc[0]["minutos"])) >= 5:
                    target_i = bos.index[-1]
                    df.at[target_i, "tipo_aplicado"] = "BREAK-IN"
                    df.at[target_i, "evento_aplicado"] = EVENTO_ETIQUETA["BREAK-IN"]
                    df.at[target_i, "reclasificado"] = True
                    df.at[target_i, "nota_reclasificacion"] = f"{df.at[target_i, 'hora_str']} (BREAK-OUT → BREAK-IN)"

            sub_ok = df.loc[grp_idx]
            sub_ok = sub_ok[(sub_ok["es_ok"]) & (sub_ok["situacion"] != "Duplicado exacto")]

            # Regla D: Dos BREAK-IN en horario de almuerzo (>=5 min) sin BREAK-OUT -> el primero es BREAK-OUT
            if not (sub_ok["tipo_aplicado"] == "BREAK-OUT").any():
                bis = sub_ok[
                    (sub_ok["tipo_aplicado"] == "BREAK-IN")
                    & (sub_ok["minutos"] >= 660)
                    & (sub_ok["minutos"] <= 870)
                ]
                if len(bis) >= 2 and (int(bis.iloc[-1]["minutos"]) - int(bis.iloc[0]["minutos"])) >= 5:
                    target_i = bis.index[0]
                    df.at[target_i, "tipo_aplicado"] = "BREAK-OUT"
                    df.at[target_i, "evento_aplicado"] = EVENTO_ETIQUETA["BREAK-OUT"]
                    df.at[target_i, "reclasificado"] = True
                    df.at[target_i, "nota_reclasificacion"] = f"{df.at[target_i, 'hora_str']} (BREAK-IN → BREAK-OUT)"

    # 3. Fechas laborables del periodo
    fechas_con_datos = sorted(df["fecha"].unique())
    if incluir_dias_sin_registros and fechas_con_datos:
        cur = fechas_con_datos[0]
        fin = fechas_con_datos[-1]
        fechas_set = set(fechas_con_datos)
        while cur <= fin:
            if cur.weekday() < 5:
                fechas_set.add(cur)
            cur += timedelta(days=1)
        todas_fechas = sorted(fechas_set)
    else:
        todas_fechas = fechas_con_datos

    entrada_of_min = _time_to_mins(hora_entrada_oficial)
    salida_of_min = _time_to_mins(hora_salida_oficial)

    grid_rows: list[dict[str, Any]] = []
    novedades_rows: list[dict[str, Any]] = []
    tiempo_rows: list[dict[str, Any]] = []

    acum_definitivo_min = 0
    acum_total_min = 0
    dias_mas_de_una_valida = 0
    dias_horario_inconsistente = 0

    for f in todas_fechas:
        dia_nombre = DIAS_SEMANA_ES[f.weekday()]
        grp = df[df["fecha"] == f]

        if grp.empty:
            grid_rows.append({
                "fecha": f,
                "dia": dia_nombre,
                "ingreso": None,
                "salida_almuerzo": None,
                "entrada_almuerzo": None,
                "salida_jornada": None,
                "ingreso_str": "",
                "salida_almuerzo_str": "",
                "entrada_almuerzo_str": "",
                "salida_jornada_str": "",
                "marcaciones_pdf": 0,
                "estado_jornada": "Sin registros",
                "tiempo_almuerzo_min": None,
                "tiempo_almuerzo_str": "—",
                "atraso_min": 0,
                "atraso_str": "00:00",
                "suplementario_min": 0,
                "suplementario_str": "—",
                "suplementario_dec": 0.0,
                "estado_calculo": "Sin registros",
                "observaciones": "Fecha sin registros: Día laborable sin marcaciones (feriado, permiso o vacaciones)",
                "id_ingreso": None,
                "id_salida_almuerzo": None,
                "id_entrada_almuerzo": None,
                "id_salida_jornada": None,
            })
            novedades_rows.append({
                "fecha": f,
                "dia": dia_nombre,
                "tipo": "Fecha sin registros",
                "severidad": "gris",
                "detalle": "Día laborable sin marcaciones (puede ser feriado, permiso o vacaciones)",
                "id_registro": "",
            })
            continue

        obs_dia: list[str] = []
        chosen_by_ev: dict[str, pd.Series | None] = {}
        tuvo_multiple_valida = False

        otros = grp[~grp["tipo_aplicado"].isin(EVENTOS_ORDEN)]
        for idx_o, r_o in otros.iterrows():
            if r_o["es_ok"]:
                df.at[idx_o, "situacion"] = f"Evento auxiliar ({r_o['tipo_original']})"
            else:
                df.at[idx_o, "situacion"] = f"No válida ({r_o['resultado_cat']})"
            obs_dia.append(f"{r_o['tipo_original']} {r_o['hora_str']} ({r_o['resultado_cat']})")
            novedades_rows.append({
                "fecha": f,
                "dia": dia_nombre,
                "tipo": f"Evento {r_o['tipo_original']}",
                "severidad": "amarillo",
                "detalle": f"{r_o['tipo_original']} {r_o['hora_str']} ({r_o['resultado_cat']}, equipo {r_o['equipo']})",
                "id_registro": str(int(r_o["id_registro"])),
            })

        for _, rr in grp[grp["reclasificado"]].iterrows():
            obs_dia.append(f"Reclasificado: {rr['nota_reclasificacion']}")
            novedades_rows.append({
                "fecha": f,
                "dia": dia_nombre,
                "tipo": "Reclasificación automática",
                "severidad": "azul",
                "detalle": f"Marca mal etiquetada corregida: {rr['nota_reclasificacion']}",
                "id_registro": str(int(rr["id_registro"])),
            })

        for ev in EVENTOS_ORDEN:
            sub = grp[grp["tipo_aplicado"] == ev]
            if sub.empty:
                chosen_by_ev[ev] = None
                continue

            fail_sub = sub[~sub["es_ok"]]
            for idx_f, rf in fail_sub.iterrows():
                df.at[idx_f, "situacion"] = f"No válida ({rf['resultado_cat']})"
                obs_dia.append(f"Marcación fallida: {rf['tipo_original']} {rf['hora_str']} ({rf['resultado_cat']})")
                novedades_rows.append({
                    "fecha": f,
                    "dia": dia_nombre,
                    "tipo": "Marcación fallida",
                    "severidad": "rojo",
                    "detalle": f"{rf['tipo_original']} {rf['hora_str']} ({rf['resultado_cat']}, equipo {rf['equipo']})",
                    "id_registro": str(int(rf["id_registro"])),
                })

            ok_sub = sub[(sub["es_ok"]) & (sub["situacion"] != "Duplicado exacto")]
            for _, rd in sub[(sub["es_ok"]) & (sub["situacion"] == "Duplicado exacto")].iterrows():
                novedades_rows.append({
                    "fecha": f,
                    "dia": dia_nombre,
                    "tipo": "Duplicado exacto",
                    "severidad": "amarillo",
                    "detalle": f"{EVENTO_ETIQUETA[ev]}: duplicado exacto {rd['hora_str']} (mismo minuto que #{rd['id_original']})",
                    "id_registro": str(int(rd["id_registro"])),
                })

            if not ok_sub.empty:
                regla = reglas_duplicados.get(ev, "primera")
                chosen_idx = ok_sub.index[0] if regla == "primera" else ok_sub.index[-1]
                chosen_by_ev[ev] = df.loc[chosen_idx]
                df.at[chosen_idx, "situacion"] = "En el Grid"

                if len(ok_sub) > 1:
                    tuvo_multiple_valida = True
                    horas_lista = ", ".join(ok_sub["hora_str"].tolist())
                    ids_lista = ", ".join(str(int(x)) for x in ok_sub["id_registro"].tolist())
                    regla_txt = "la primera" if regla == "primera" else "la última"
                    for idx_other in ok_sub.index:
                        if idx_other != chosen_idx:
                            df.at[idx_other, "situacion"] = "Válida no elegida"
                            df.at[idx_other, "id_original"] = int(df.at[chosen_idx, "id_registro"])
                    msg_dup = f"{EVENTO_ETIQUETA[ev]}: {len(ok_sub)} marcaciones válidas ({horas_lista}). Se conserva {regla_txt}."
                    obs_dia.append(msg_dup)
                    novedades_rows.append({
                        "fecha": f,
                        "dia": dia_nombre,
                        "tipo": "Más de una marcación válida",
                        "severidad": "amarillo",
                        "detalle": msg_dup,
                        "id_registro": ids_lista,
                    })
            elif usar_fallidos_respaldo and not fail_sub.empty:
                regla = reglas_duplicados.get(ev, "primera")
                chosen_idx = fail_sub.index[0] if regla == "primera" else fail_sub.index[-1]
                chosen_by_ev[ev] = df.loc[chosen_idx]
                df.at[chosen_idx, "situacion"] = "En el Grid (respaldo Fallido)"
            else:
                chosen_by_ev[ev] = None

        if tuvo_multiple_valida:
            dias_mas_de_una_valida += 1

        faltantes = [EVENTO_ETIQUETA[ev] for ev in EVENTOS_ORDEN if chosen_by_ev[ev] is None]
        if not faltantes:
            estado_jornada = "Completa"
        else:
            estado_jornada = "Incompleta"
            msg_falt = f"Faltan: {', '.join(faltantes)}"
            obs_dia.append(f"Jornada incompleta: {msg_falt}")
            novedades_rows.append({
                "fecha": f,
                "dia": dia_nombre,
                "tipo": "Jornada incompleta",
                "severidad": "gris",
                "detalle": msg_falt,
                "id_registro": ", ".join(str(int(x)) for x in grp["id_registro"].tolist()),
            })

        t_ing = chosen_by_ev["INGRESO"]["hora"] if chosen_by_ev["INGRESO"] is not None else None
        t_bo = chosen_by_ev["BREAK-OUT"]["hora"] if chosen_by_ev["BREAK-OUT"] is not None else None
        t_bi = chosen_by_ev["BREAK-IN"]["hora"] if chosen_by_ev["BREAK-IN"] is not None else None
        t_sal = chosen_by_ev["SALIDA"]["hora"] if chosen_by_ev["SALIDA"] is not None else None

        seq_mins = [_time_to_mins(t) for t in [t_ing, t_bo, t_bi, t_sal] if t is not None]
        if seq_mins != sorted(seq_mins):
            dias_horario_inconsistente += 1
            obs_dia.append("Horario inconsistente: orden cronológico no ascendente")
            novedades_rows.append({
                "fecha": f,
                "dia": dia_nombre,
                "tipo": "Horario inconsistente",
                "severidad": "rojo",
                "detalle": "Las horas del Grid no siguen orden cronológico ascendente",
                "id_registro": ", ".join(str(int(x)) for x in grp["id_registro"].tolist()),
            })

        if t_bo is not None and t_bi is not None:
            alm_min = max(0, _time_to_mins(t_bi) - _time_to_mins(t_bo))
            alm_str = mins_to_hhmm(alm_min)
        else:
            alm_min = None
            alm_str = "—"

        atraso_min = max(0, _time_to_mins(t_ing) - entrada_of_min) if t_ing is not None else 0

        if t_sal is not None:
            sup_min = max(0, _time_to_mins(t_sal) - salida_of_min)
            if estado_jornada == "Completa":
                estado_calc = "Definitivo"
                tiempo_post_min = sup_min
                tiempo_ref_min = None
                acum_definitivo_min += sup_min
                acum_total_min += sup_min
                motivo_calc = ""
            else:
                estado_calc = "No definitivo"
                tiempo_post_min = None
                tiempo_ref_min = sup_min
                acum_total_min += sup_min
                motivo_calc = f"Faltan marcaciones ({', '.join(faltantes)})"
        else:
            sup_min = 0
            estado_calc = "Sin salida"
            tiempo_post_min = None
            tiempo_ref_min = None
            motivo_calc = "Sin marcación válida de salida jornada"

        grid_rows.append({
            "fecha": f,
            "dia": dia_nombre,
            "ingreso": t_ing,
            "salida_almuerzo": t_bo,
            "entrada_almuerzo": t_bi,
            "salida_jornada": t_sal,
            "ingreso_str": t_ing.strftime("%H:%M") if t_ing else "",
            "salida_almuerzo_str": t_bo.strftime("%H:%M") if t_bo else "",
            "entrada_almuerzo_str": t_bi.strftime("%H:%M") if t_bi else "",
            "salida_jornada_str": t_sal.strftime("%H:%M") if t_sal else "",
            "marcaciones_pdf": int(len(grp)),
            "estado_jornada": estado_jornada,
            "tiempo_almuerzo_min": alm_min,
            "tiempo_almuerzo_str": alm_str,
            "atraso_min": atraso_min,
            "atraso_str": mins_to_hhmm(atraso_min),
            "suplementario_min": sup_min,
            "suplementario_str": mins_to_hhmm(sup_min) if t_sal is not None else "—",
            "suplementario_dec": round(sup_min / 60.0, 2),
            "estado_calculo": estado_calc,
            "observaciones": "; ".join(obs_dia),
            "id_ingreso": int(chosen_by_ev["INGRESO"]["id_registro"]) if chosen_by_ev["INGRESO"] is not None else None,
            "id_salida_almuerzo": int(chosen_by_ev["BREAK-OUT"]["id_registro"]) if chosen_by_ev["BREAK-OUT"] is not None else None,
            "id_entrada_almuerzo": int(chosen_by_ev["BREAK-IN"]["id_registro"]) if chosen_by_ev["BREAK-IN"] is not None else None,
            "id_salida_jornada": int(chosen_by_ev["SALIDA"]["id_registro"]) if chosen_by_ev["SALIDA"] is not None else None,
        })

        tiempo_rows.append({
            "fecha": f,
            "dia": dia_nombre,
            "ingreso": t_ing.strftime("%H:%M") if t_ing else "—",
            "salida_jornada": t_sal.strftime("%H:%M") if t_sal else "—",
            "estado_calculo": estado_calc,
            "tiempo_posterior_min": tiempo_post_min if tiempo_post_min is not None else 0,
            "tiempo_posterior": mins_to_hhmm(tiempo_post_min) if tiempo_post_min is not None else "—",
            "tiempo_referencial_min": tiempo_ref_min if tiempo_ref_min is not None else 0,
            "tiempo_referencial": mins_to_hhmm(tiempo_ref_min) if tiempo_ref_min is not None else "—",
            "suplementario_total_min": sup_min,
            "suplementario_dec": round(sup_min / 60.0, 2),
            "acumulado_definitivo": mins_to_hhmm(acum_definitivo_min),
            "acumulado_total": mins_to_hhmm(acum_total_min),
            "motivo": motivo_calc,
        })

    df_grid = pd.DataFrame(grid_rows)
    df_novedades = pd.DataFrame(novedades_rows)
    df_tiempo = pd.DataFrame(tiempo_rows)

    df_duplicados = df[df["situacion"].isin(["Duplicado exacto", "Válida no elegida"])].copy()
    df_fallidas = df[~df["es_ok"]].copy()

    df_t_mes = df_tiempo.copy()
    df_t_mes["anio_mes"] = df_t_mes["fecha"].map(lambda d: d.strftime("%Y-%m"))
    df_resumen_mensual = (
        df_t_mes.groupby("anio_mes", as_index=False)
        .agg(
            dias_con_registros=("fecha", "count"),
            dias_con_suplementarias=("suplementario_total_min", lambda s: int((s > 0).sum())),
            definitivo_min=("tiempo_posterior_min", "sum"),
            referencial_min=("tiempo_referencial_min", "sum"),
            total_min=("suplementario_total_min", "sum"),
        )
    )
    df_resumen_mensual["definitivo_hhmm"] = df_resumen_mensual["definitivo_min"].map(mins_to_hhmm)
    df_resumen_mensual["referencial_hhmm"] = df_resumen_mensual["referencial_min"].map(mins_to_hhmm)
    df_resumen_mensual["total_hhmm"] = df_resumen_mensual["total_min"].map(mins_to_hhmm)
    df_resumen_mensual["total_horas_dec"] = (df_resumen_mensual["total_min"] / 60.0).round(2)

    kpis = {
        "total_marcaciones_pdf": int(len(df)),
        "marcaciones_en_grid": int((df["situacion"].str.startswith("En el Grid")).sum()),
        "marcaciones_ok": int(df["es_ok"].sum()),
        "marcaciones_fallidas": int((df["resultado_cat"] == "Fallido").sum()),
        "marcaciones_no_puso_ded": int((df["resultado_cat"] == "No puso Ded").sum()),
        "marcaciones_no_validas_total": int((~df["es_ok"]).sum()),
        "duplicados_exactos": int((df["situacion"] == "Duplicado exacto").sum()),
        "validas_no_elegidas": int((df["situacion"] == "Válida no elegida").sum()),
        "duplicados_total": int(len(df_duplicados)),
        "reclasificadas": int(df["reclasificado"].sum()),
        "fechas_en_grid": int(len(df_grid)),
        "dias_con_registros": int((df_grid["estado_jornada"] != "Sin registros").sum()),
        "dias_sin_registros": int((df_grid["estado_jornada"] == "Sin registros").sum()),
        "jornadas_completas": int((df_grid["estado_jornada"] == "Completa").sum()),
        "jornadas_incompletas": int((df_grid["estado_jornada"] == "Incompleta").sum()),
        "dias_mas_de_una_valida": int(dias_mas_de_una_valida),
        "dias_horario_inconsistente": int(dias_horario_inconsistente),
        "dias_con_atraso": int((df_grid["atraso_min"] > 0).sum()),
        "total_atraso_min": int(df_grid["atraso_min"].sum()),
        "dias_con_suplementarias": int((df_grid["suplementario_min"] > 0).sum()),
        "suplementarias_definitivo_min": int(acum_definitivo_min),
        "suplementarias_definitivo_hhmm": mins_to_hhmm(acum_definitivo_min),
        "suplementarias_definitivo_dec": round(acum_definitivo_min / 60.0, 2),
        "suplementarias_total_min": int(acum_total_min),
        "suplementarias_total_hhmm": mins_to_hhmm(acum_total_min),
        "suplementarias_total_dec": round(acum_total_min / 60.0, 2),
        "total_novedades": int(len(df_novedades)),
    }

    return {
        "grid": df_grid,
        "registros_clasificados": df,
        "novedades": df_novedades,
        "duplicados": df_duplicados,
        "fallidas": df_fallidas,
        "tiempo_adicional": df_tiempo,
        "resumen_mensual": df_resumen_mensual,
        "kpis": kpis,
    }
