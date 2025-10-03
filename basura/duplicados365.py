import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd

def main():
    root = tk.Tk()
    root.withdraw()

    file_path = filedialog.askopenfilename(
        title="Selecciona el archivo CSV",
        filetypes=[("CSV files", "*.csv")]
    )

    if not file_path:
        messagebox.showinfo("Información", "No se seleccionó ningún archivo.")
        return

    try:
        df = pd.read_csv(file_path)

        # Verificar que la columna 'Department' exista
        if "Department" not in df.columns:
            messagebox.showerror("Error", "La columna 'Department' no está en el archivo.")
            return

        # Encontrar valores duplicados en 'Department'
        duplicated_mask = df["Department"].duplicated(keep=False)  # Marca todos los duplicados

        df_duplicated = df[duplicated_mask]

        if df_duplicated.empty:
            messagebox.showinfo("Resultado", "No se encontraron números de documento duplicados en 'Department'.")
            return

        # Pedir ruta para guardar Excel
        output_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Guardar archivo Excel con duplicados"
        )

        if not output_path:
            messagebox.showinfo("Información", "No se seleccionó ruta para guardar el archivo.")
            return

        df_duplicated.to_excel(output_path, index=False)

        messagebox.showinfo("Éxito", f"Archivo guardado correctamente en:\n{output_path}")

    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un error:\n{e}")

if __name__ == "__main__":
    main()