from json_handler import generar_json_personalizado

def guardar_resultados(df_raw, df_resumen, json_rows, input_path):
    """
    Función optimizada que envía los datos JSON a la API.
    """
    print("📤 Enviando datos a la API...")
    api_result = generar_json_personalizado(json_rows, input_path)
    
    # Retornar resultado consistente
    return api_result, "completado"