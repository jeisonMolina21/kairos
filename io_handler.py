import os
import tkinter as tk
from tkinter import filedialog
import pandas as pd

def seleccionar_archivos():
    """Permite seleccionar múltiples archivos Excel"""
    root = tk.Tk()
    root.withdraw()
    paths = filedialog.askopenfilenames(
        title="Seleccione los archivos Excel",
        filetypes=[("Archivos Excel", "*.xls *.xlsx")]
    )
    return list(paths) if paths else []

def cargar_excel(path):
    """Carga un archivo Excel y normaliza sus columnas"""
    if not path:
        return pd.DataFrame()
    
    try:
        # Leer encabezado en fila 2 (índice 1)
        df = pd.read_excel(path, header=1)
        # Normalizar columnas
        df.columns = [str(col).strip().lower().replace(" ", "_").replace("-", "_").replace("+", "_") for col in df.columns]
        
        # Asegurarse de que la columna 'id' sea de tipo string
        if 'id' in df.columns:
            df['id'] = df['id'].astype(str).str.replace(r'\.0$', '', regex=True)

        return df
    except Exception as e:
        print(f"❌ Error al cargar el archivo Excel '{path}': {e}")
        return pd.DataFrame()

# ELIMINAR la función cargar_ids_txt ya que no se usará más

def filtrar_registros(df, valid_ids):
    """
    Filtra el DataFrame para incluir solo los registros de IDs válidos.
    """
    if valid_ids is None or len(valid_ids) == 0:
        print("⚠️ No se aplicó filtro por IDs porque la lista está vacía o no existe.")
        return df

    if df.empty:
        print("⚠️ DataFrame vacío, no se puede filtrar")
        return df

    # Buscar la columna que contiene IDs
    id_columns = ['id', 'cedula', 'documento', 'employee_id', 'user_id', 'number_id']
    id_col = None

    for col in id_columns:
        if col in df.columns:
            id_col = col
            break

    if not id_col:
        print("⚠️ Advertencia: No se encontró una columna de ID reconocida para filtrar.")
        return df

    # Aplicar filtro
    df_filtrado = df[df[id_col].astype(str).isin([str(i) for i in valid_ids])].copy()
    print(f"✅ Filtrado completado: {len(df_filtrado)} filas después del filtro")
    
    return df_filtrado