import pandas as pd
import json
import tkinter as tk
from tkinter import filedialog
from datetime import datetime, timedelta
import os
import numpy as np
import calendar

def seleccionar_archivo():
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(
        title="Seleccione el archivo Excel",
        filetypes=[("Archivos Excel", "*.xls *.xlsx")]
    )
    return path

def cargar_excel(path):
    return pd.read_excel(path, header=1)

def filtrar_registros(df):
    if "ID" in df.columns:
        df = df[df["ID"].notna()]
        df = df[df["ID"].astype(str).str.strip() != ""]
        df = df[df["ID"].astype(str) != "1111111112"]

    if "Nombre de Departamento" in df.columns:
        df = df[~df["Nombre de Departamento"].astype(str).str.upper().isin(
            ["VISITANTES", "ESTUDIANTES", ""]
        )]

    return df

def clasificar_evento(punto):
    if not isinstance(punto, str):
        punto = str(punto)
    p = punto.strip().upper()
    if "ENT" in p and "SAL" not in p:
        return "Entrada"
    if "SAL" in p:
        return "Salida"
    return "Otro"

def eliminar_eventos_cercanos(df, segundos=5):
    df_sorted = df.sort_values(["ID", "Tiempo_dt"])
    indices_a_eliminar = []
    for uid, grupo in df_sorted.groupby("ID", sort=False):
        tiempos = grupo["Tiempo_dt"].tolist()
        idxs = grupo.index.tolist()
        for i in range(1, len(tiempos)):
            delta = (tiempos[i] - tiempos[i-1]).total_seconds()
            if delta <= segundos:
                indices_a_eliminar.append(idxs[i])  # eliminamos el evento posterior
    return df_sorted.drop(indices_a_eliminar)

def segundos_a_hhmmss(segundos):
    if segundos is None:
        return ""
    td = timedelta(seconds=round(segundos))
    total_seconds = int(td.total_seconds())
    h = total_seconds // 3600
    m = (total_seconds % 3600) // 60
    s = total_seconds % 60
    return f"{h:02d}:{m:02d}:{s:02d}"

def hhmmss_a_segundos(hhmmss):
    if not hhmmss or not isinstance(hhmmss, str):
        return 0
    try:
        h, m, s = map(int, hhmmss.split(":"))
        return h * 3600 + m * 60 + s
    except:
        return 0

def procesar_calculos(df):
    df["Tiempo_dt"] = pd.to_datetime(df["Tiempo"], errors="coerce")
    df_valid = df[df["Tiempo_dt"].notna()].copy()
    df_valid["EventoTipo"] = df_valid["Punto del Evento"].apply(clasificar_evento)
    df_valid["Fecha"] = df_valid["Tiempo_dt"].dt.date

    # eliminar duplicados cercanos
    df_valid = eliminar_eventos_cercanos(df_valid, segundos=5)

    registros = []
    json_registros = []

    group_cols = ["ID", "Nombre", "Apellido", "Fecha"]
    for (uid, nombre, apellido, fecha), grupo in df_valid.groupby(group_cols, sort=False):
        grupo_sorted = grupo.sort_values("Tiempo_dt")
        entradas = grupo_sorted[grupo_sorted["EventoTipo"] == "Entrada"]["Tiempo_dt"]
        salidas = grupo_sorted[grupo_sorted["EventoTipo"] == "Salida"]["Tiempo_dt"]

        entrada_principal = entradas.iloc[0] if not entradas.empty else None
        salida_principal = salidas.iloc[-1] if not salidas.empty else None

        total_segundos = None
        if entrada_principal and salida_principal:
            total_segundos = (salida_principal - entrada_principal).total_seconds()

        # descanso = salida -> entrada
        out_sec = 0
        tipos = grupo_sorted["EventoTipo"].tolist()
        tiempos = grupo_sorted["Tiempo_dt"].tolist()
        for i in range(len(tiempos) - 1):
            if tipos[i] == "Salida" and tipos[i + 1] == "Entrada":
                delta = (tiempos[i + 1] - tiempos[i]).total_seconds()
                if delta > 0:
                    out_sec += delta

        worked_sec = (total_segundos - out_sec) if total_segundos else 0

        registros.append({
            "ID": int(uid),
            "Nombre": nombre,
            "Apellido": apellido,
            "Fecha": fecha,
            "Entrada": entrada_principal.strftime("%H:%M:%S") if entrada_principal else "",
            "Salida": salida_principal.strftime("%H:%M:%S") if salida_principal else "",
            "Horas Trabajadas": segundos_a_hhmmss(worked_sec),
            "Horas Descanso": segundos_a_hhmmss(out_sec)
        })

        json_registros.append({
            "user_id": int(uid),
            "apellido": apellido,
            "attendance_date": str(fecha),
            "arrival_time": entrada_principal.strftime("%H:%M:%S") if entrada_principal else None,
            "exit_time": salida_principal.strftime("%H:%M:%S") if salida_principal else None,
            "total_worked_hours": segundos_a_hhmmss(worked_sec),
            "out_of_institution_hours": segundos_a_hhmmss(out_sec)
        })

    df_resumen = pd.DataFrame(registros)

    # ordenar
    df_resumen = df_resumen.sort_values(by=["Apellido", "ID", "Fecha"])
    df_valid = df_valid.sort_values(by=["Apellido", "ID", "Fecha"])
    json_registros = sorted(json_registros, key=lambda x: (x["apellido"], x["user_id"], x["attendance_date"]))

    return df_valid, df_resumen, json_registros

def construir_excel_semanas(json_rows):
    salida_filas = []
    df = pd.DataFrame(json_rows)
    df["attendance_date"] = pd.to_datetime(df["attendance_date"])
    df = df.sort_values(by=["apellido", "user_id", "attendance_date"])

    for (uid, apellido), grupo in df.groupby(["user_id", "apellido"], sort=False):
        salida_filas.append([f"{apellido} (ID {uid})"])
        for fecha, semana in grupo.groupby(grupo["attendance_date"].dt.to_period("W")):
            fecha_inicio = fecha.start_time.date()
            fecha_fin = fecha.end_time.date()
            salida_filas.append([f"Semana {fecha_inicio} - {fecha_fin}"])

            semana = semana.sort_values("attendance_date")
            dias_presentes = set()
            worked_week = 0

            for _, row in semana.iterrows():
                fecha_dt = row["attendance_date"].date()
                nombre_dia = calendar.day_name[fecha_dt.weekday()].capitalize()
                dias_presentes.add(nombre_dia)
                worked_sec = hhmmss_a_segundos(row["total_worked_hours"])
                worked_week += worked_sec
                salida_filas.append([
                    nombre_dia,
                    f"Ingreso: {row['arrival_time'] or ''}",
                    f"Salida: {row['exit_time'] or ''}",
                    f"Horas trabajadas: {row['total_worked_hours']}",
                    f"Horas descanso: {row['out_of_institution_hours']}"
                ])

            # validaciones
            alerta = []
            if worked_week < 42 * 3600:
                alerta.append(f"Horas insuficientes ({segundos_a_hhmmss(worked_week)})")
            dias_laborales = {"Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"}
            faltantes = dias_laborales - dias_presentes
            if faltantes:
                alerta.append(f"Faltó día(s): {', '.join(sorted(faltantes))}")

            salida_filas.append([f"Total semana: {segundos_a_hhmmss(worked_week)}"])
            if alerta:
                salida_filas.append([f"⚠️ {', '.join(alerta)}"])
            salida_filas.append([])  # fila en blanco

        salida_filas.append([])  # separación entre personas

    return pd.DataFrame(salida_filas)

def guardar_resultados(df_raw, df_resumen, json_rows, input_path):
    base = os.path.splitext(os.path.basename(input_path))[0]
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_name = f"{base}_reporte_{ts}.xlsx"

    df_semanas = construir_excel_semanas(json_rows)

    with pd.ExcelWriter(excel_name, engine="openpyxl") as writer:
        df_raw.to_excel(writer, sheet_name="Registros", index=False)   # hoja 1: todos los registros
        df_resumen.to_excel(writer, sheet_name="Resumen", index=False) # hoja 2: resumen diario
        df_semanas.to_excel(writer, sheet_name="Semanas", index=False, header=False) # hoja 3: semanas consolidado

    print(f"Excel generado: {excel_name}")
    return excel_name

def main():
    path = seleccionar_archivo()
    if not path:
        print("No se seleccionó archivo.")
        return

    df = cargar_excel(path)
    print(f"Total de filas cargadas: {len(df)}")

    df_filtrado = filtrar_registros(df)
    print(f"Total de filas después del filtro básico: {len(df_filtrado)}")

    df_raw, df_resumen, json_rows = procesar_calculos(df_filtrado)
    print(f"Total de filas después de eliminar eventos cercanos (5s): {len(df_raw)}")

    guardar_resultados(df_raw, df_resumen, json_rows, path)

if __name__ == "__main__":
    main()
