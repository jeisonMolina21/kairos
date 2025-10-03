import pandas as pd
import tkinter as tk
from tkinter import filedialog

# Abrir cuadro de diálogo para seleccionar el archivo
root = tk.Tk()
root.withdraw()  # Ocultar ventana principal de Tkinter

archivo_entrada = filedialog.askopenfilename(
    title="Selecciona el archivo Excel",
    filetypes=[("Archivos Excel", "*.xls *.xlsx")]
)

if not archivo_entrada:
    print("No seleccionaste ningún archivo. Saliendo...")
    exit()

# Definir salida en la misma carpeta
archivo_salida = archivo_entrada.rsplit(".", 1)[0] + "_filtrado.xlsx"

# Leer Excel con encabezados en la fila 2
df = pd.read_excel(archivo_entrada, header=1)

# Lista de IDs a eliminar
ids_a_eliminar = [
    53128839, 52788780, 52991823, 52521811, 79799041, 52193149, 80882211, 1110445752,
    52441015, 52102507, 1018432702, 1010189814, 1049615574, 1105305442, 1014217333,
    19451263, 52074596, 1026565187, 53101581, 80174163, 1066752805, 26039953, 1001173690,
    1000620036, 1000727617, 1077483654, 1022411119, 53118412, 1000575657, 1015439453,
    1000384044, 1088340589, 1023923529, 53101581, 1001181734, 1071168990, 7643125,
    1000623453, 1033747950, 1021664909, 53103610, 1000773690, 1000790785, 1026583007,
    1110584288, 1057611093, 1233902496
]

# Normalizar columna de ID
df["ID"] = df["ID"].astype(str).str.strip()

# Convertir lista a string
ids_str = set(str(i) for i in ids_a_eliminar)

# Filtrar: dejar solo los que NO están en la lista
df_filtrado = df[~df["ID"].isin(ids_str)].copy()

# Guardar nuevo archivo
df_filtrado.to_excel(archivo_salida, index=False)

print(f"✅ Archivo filtrado guardado en: {archivo_salida}")
