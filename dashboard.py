import pandas as pd

def top5_llegadas(df):
    """ TOP 5 empleados con llegada promedio más temprana """
    df_ent = df[df["Evento"]=="Entrada"].copy()
    df_ent["HoraEntrada"] = df_ent["Tiempo_dt"].dt.time
    top = df_ent.groupby(["ID","Nombre","Apellido"], as_index=False).agg({
        "HoraEntrada":"mean",
        "HorasTrabajadas":"sum"
    }).sort_values("HoraEntrada").head(5)
    return top

def horas_net_semanales(df_resumen):
    """ Horas netas semanales agrupadas por Mes y Semana """
    df_resumen["Mes"] = df_resumen["Fecha"].dt.month_name(locale="es_ES")
    df_resumen["Semana"] = df_resumen["Fecha"].dt.isocalendar().week
    tabla = pd.pivot_table(
        df_resumen,
        index=["Mes","ID","Nombre","Apellido"],
        columns="Semana",
        values="HorasNetas",
        aggfunc="first",
        fill_value="00:00:00"
    ).reset_index()
    return tabla