import pandas as pd
import tkinter as tk
from tkinter import filedialog
from transform import construir_registros, construir_resumen, construir_semanas

def seleccionar_archivo():
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(
        title="Seleccione el archivo Excel",
        filetypes=[("Archivos Excel", "*.xls *.xlsx")]
    )
    return path

def main():
    archivo = seleccionar_archivo()
    if not archivo:
        print("No se seleccionó archivo")
        return

    df_raw = pd.read_excel(archivo)
    print(f"Archivo cargado: {archivo}, total filas: {len(df_raw)}")

    df_registros = construir_registros(df_raw)
    df_resumen = construir_resumen(df_raw)
    df_semanas = construir_semanas(df_resumen)

    with pd.ExcelWriter("output.xlsx", engine="openpyxl") as writer:
        df_registros.to_excel(writer, sheet_name="Registros", index=False)
        df_resumen.to_excel(writer, sheet_name="Resumen", index=False)
        df_semanas.to_excel(writer, sheet_name="Semanas", index=False)

    print("✅ Reporte generado: output.xlsx")

if __name__ == "__main__":
    main()