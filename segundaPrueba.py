from io_handler import seleccionar_archivos, cargar_excel
from filters import filtrar_registros
from calculations import procesar_calculos
from excel_personalizado import generar_excel_personalizado
from json_handler import generar_json_personalizado
import os
import pandas as pd
import gc

def combinar_excels(paths_excel):
    """
    Combina múltiples archivos Excel en un solo DataFrame.
    Asume que todos tienen la misma estructura (mismas columnas).
    """
    if not paths_excel:
        return pd.DataFrame()

    dataframes = []
    total_registros = 0

    for i, path in enumerate(paths_excel, 1):
        print(f"📖 Leyendo archivo {i}/{len(paths_excel)}: {os.path.basename(path)}")
        
        try:
            df = cargar_excel(path)
            
            if not df.empty:
                dataframes.append(df)
                total_registros += len(df)
                print(f"✅ Archivo {os.path.basename(path)} cargado: {len(df)} filas")
            else:
                print(f"❌ Archivo {os.path.basename(path)} está vacío o no se pudo cargar")
                
        except Exception as e:
            print(f"❌ Error al cargar {os.path.basename(path)}: {e}")
            continue

    if not dataframes:
        print("❌ No se pudo cargar ningún archivo Excel válido.")
        return pd.DataFrame()

    # COMBINAR TODOS LOS DATAFRAMES
    print(f"\n🔗 Combinando {len(dataframes)} archivos Excel...")
    
    try:
        df_combinado = pd.concat(dataframes, ignore_index=True)
        print(f"🎯 Combinación exitosa: {len(df_combinado)} filas totales")
        
        # Limpiar memoria
        del dataframes
        gc.collect()
        
        return df_combinado
        
    except Exception as e:
        print(f"❌ Error al combinar archivos: {e}")
        return pd.DataFrame()

def main():
    """
    Función optimizada para procesamiento de datos de asistencia.
    Combina múltiples archivos Excel en uno solo antes de procesar.
    """
    try:
        print("🚀 Iniciando procesamiento de datos...")

        # 1. Seleccionar archivos Excel (MÚLTIPLES)
        paths_excel = seleccionar_archivos()
        if not paths_excel:
            print("❌ No se seleccionaron archivos Excel. Proceso terminado.")
            return
        
        print(f"📂 Archivos seleccionados: {len(paths_excel)}")
        for i, path in enumerate(paths_excel, 1):
            print(f"  {i}. {os.path.basename(path)}")
        
        # 2. COMBINAR todos los archivos Excel en uno solo
        print("\n🔗 Combinando archivos Excel...")
        df_combinado = combinar_excels(paths_excel)
        
        if df_combinado.empty:
            print("⚠️ No hay datos válidos después de combinar los archivos. Proceso terminado.")
            return
        
        print(f"📊 Total de filas después de combinar: {len(df_combinado)}")
        
        # 3. Procesar cálculos (obtiene valid_ids de la API automáticamente)
        print("🔄 Procesando cálculos de asistencia...")
        df_raw_processed, df_resumen, json_rows, valid_ids = procesar_calculos(df_combinado)
        
        if df_resumen.empty:
            print("No se pudieron calcular resultados de resumen diario. Proceso terminado.")
            return
        
        print(f"✅ IDs válidos obtenidos de la API: {len(valid_ids)}")
        print(f"📊 Registros brutos procesados: {len(df_raw_processed)} filas")
        print(f"📈 Registros de resumen: {len(df_resumen)} filas")
        
        # 4. Generar Excel personalizado
        print("📊 Generando Excel personalizado")
        # Usar el primer archivo como base para el nombre, pero indicar que es combinado
        primer_archivo = paths_excel[0]
        if len(paths_excel) > 1:
            # Modificar el nombre para indicar que es combinado
            base_name = os.path.splitext(os.path.basename(primer_archivo))[0]
            nuevo_nombre = f"{base_name}_COMBINADO_{len(paths_excel)}_archivos"
            # Crear una ruta temporal con el nuevo nombre
            primer_archivo = primer_archivo.replace(os.path.basename(primer_archivo), nuevo_nombre + ".xlsx")
        
        excel_name = generar_excel_personalizado(df_raw_processed, df_resumen, json_rows, primer_archivo, valid_ids)
        
        # 5. Enviar JSON a la API
        if json_rows:
            print("📤 Enviando datos JSON a la API...")
            api_result = generar_json_personalizado(json_rows, primer_archivo)
            
            if api_result:
                print(f"🌐 Estado del envío API: {api_result}")
            else:
                print("⚠️ El envío a la API tuvo problemas, pero el Excel se generó localmente")
        else:
            print("⚠️ No hay registros JSON para enviar a la API")
        
        if excel_name:
            print("🎉 Proceso completado exitosamente!")
            print(f"📁 Excel guardado en: {excel_name}")
            print(f"📊 Total de archivos combinados: {len(paths_excel)}")
            print(f"📈 Registros procesados: {len(json_rows)}")
        else:
            print("❌ Error al generar el archivo Excel")

    except Exception as e:
        print(f"❌ Ocurrió un error inesperado: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()