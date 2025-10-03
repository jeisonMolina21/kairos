import pandas as pd

def clasificar_evento(punto):
    """Clasifica un evento como 'Entrada', 'Salida' u 'Otro'."""
    if pd.isna(punto):
        return "Otro"
    if not isinstance(punto, str):
        punto = str(punto)
    p = punto.strip().upper()
    # Considerar "ENTRADA" y "SALIDA" explícitamente, además de "ENT" y "SAL"
    if "ENTRADA" in p or ("ENT" in p and "SAL" not in p):
        return "Entrada"
    if "SALIDA" in p or "SAL" in p:
        return "Salida"
    return "Otro"

def eliminar_eventos_cercanos(df, segundos=5):
    """
    Elimina eventos duplicados o muy cercanos en el tiempo para el mismo ID.
    Se queda con el primer evento si la diferencia es menor o igual a 'segundos'.
    """
    if df.empty or "id" not in df.columns or "tiempo_dt" not in df.columns:
        return df
    
    df_sorted = df.sort_values(["id", "tiempo_dt"]).copy()
    indices_a_eliminar = []
    
    for uid, grupo in df_sorted.groupby("id", sort=False):
        tiempos = grupo["tiempo_dt"].tolist()
        idxs = grupo.index.tolist()
        for i in range(1, len(tiempos)):
            delta = (tiempos[i] - tiempos[i - 1]).total_seconds()
            if delta <= segundos:
                indices_a_eliminar.append(idxs[i])
    
    return df_sorted.drop(indices_a_eliminar)

def filtrar_registros(df, valid_ids=None):
    """
    Filtra el DataFrame para incluir solo los registros de IDs válidos.
    Busca automáticamente la columna de ID.
    """
    if valid_ids:
        # Buscar la columna que contiene IDs
        id_columns = ['id', 'cedula', 'documento', 'employee_id', 'user_id', 'number_id']
        id_col = None
        
        for col in id_columns:
            if col.lower() in [c.lower() for c in df.columns]: # Comparar de forma insensible a mayúsculas/minúsculas
                id_col = col
                break
        
        if id_col:
            # Convertir la columna de ID del DataFrame a string y eliminar .0 si existe
            df[id_col] = df[id_col].astype(str).str.replace(r'\.0$', '', regex=True)
            # Convertir valid_ids a string y eliminar .0 si existe
            valid_ids_str = [str(i).replace('.0', '') for i in valid_ids]
            # Filtrar
            df = df[df[id_col].isin(valid_ids_str)].copy()
            # Eliminar el ID 1111111112
            df = df[df[id_col] != '1111111112']
        else:
            print("⚠️ Advertencia: No se encontró una columna de ID reconocida para filtrar.")
    
    # RETORNAR EL DATAFRAME (CORRECCIÓN CRÍTICA)
    return df