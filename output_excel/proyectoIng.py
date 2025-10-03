import pandas as pd
from datetime import datetime, timedelta
import calendar

def asignar_horarios():
    # Solicitar lista de trabajadores
    print("Ingrese los nombres de los trabajadores separados por comas:")
    trabajadores_input = input().strip()
    lista_trabajadores = [nombre.strip() for nombre in trabajadores_input.split(',')]
    
    # Solicitar mes y año
    print("\nIngrese el mes y año (formato: MM/YYYY):")
    mes_año = input().strip()
    mes, año = map(int, mes_año.split('/'))
    
    # Definir horarios por turno
    horarios = {
        'mañana': {'entrada': '08:00', 'salida': '16:00', 'almuerzo': '12:00-13:00'},
        'tarde': {'entrada': '14:00', 'salida': '22:00', 'almuerzo': '18:00-19:00'},
        'noche': {'entrada': '22:00', 'salida': '06:00', 'almuerzo': '02:00-03:00'}
    }
    
    # Dividir trabajadores en 3 grupos
    grupos = {}
    for i, trabajador in enumerate(lista_trabajadores):
        grupo_num = (i % 3) + 1
        if grupo_num not in grupos:
            grupos[grupo_num] = []
        grupos[grupo_num].append(trabajador)
    
    # Calcular semanas del mes
    primer_dia = datetime(año, mes, 1)
    ultimo_dia = datetime(año, mes, calendar.monthrange(año, mes)[1])
    
    semanas = []
    fecha_actual = primer_dia
    while fecha_actual <= ultimo_dia:
        if fecha_actual.weekday() == 0:  # Lunes
            semana_fin = fecha_actual + timedelta(days=5)  # Hasta sábado
            if semana_fin.month == mes:
                semanas.append((fecha_actual, semana_fin))
        fecha_actual += timedelta(days=1)
    
    # Crear estructura de datos para horarios
    datos = []
    
    for trabajador in lista_trabajadores:
        # Determinar grupo del trabajador
        grupo_trabajador = None
        for grupo_num, miembros in grupos.items():
            if trabajador in miembros:
                grupo_trabajador = grupo_num
                break
        
        fila_trabajador = {'Trabajador': trabajador, 'Grupo': f'Grupo {grupo_trabajador}'}
        
        for i, semana in enumerate(semanas, 1):
            # Determinar turno según semana y grupo (rotación cíclica)
            rotacion = (i + grupo_trabajador - 2) % 3
            if rotacion == 0:
                turno = 'mañana'
            elif rotacion == 1:
                turno = 'tarde'
            else:
                turno = 'noche'
            
            fecha_inicio = semana[0].strftime('%d/%m')
            fecha_fin = semana[1].strftime('%d/%m')
            
            horario_semana = {
                'turno': turno,
                'horario': f"{horarios[turno]['entrada']} - {horarios[turno]['salida']}",
                'almuerzo': horarios[turno]['almuerzo'],
                'horas_diarias': 8,
                'horas_semanales': 48,
                'dias': 'Lunes a Sábado'
            }
            
            fila_trabajador[f'Semana {i} ({fecha_inicio} - {fecha_fin})'] = \
                f"Turno: {turno.upper()}\n{horario_semana['horario']}\nAlmuerzo: {horario_semana['almuerzo']}"
        
        datos.append(fila_trabajador)
    
    # Crear DataFrame
    columnas = ['Trabajador', 'Grupo']
    for i in range(1, len(semanas) + 1):
        fecha_inicio = semanas[i-1][0].strftime('%d/%m')
        fecha_fin = semanas[i-1][1].strftime('%d/%m')
        columnas.append(f'Semana {i} ({fecha_inicio} - {fecha_fin})')
    
    df = pd.DataFrame(datos, columns=columnas)
    
    # Exportar a Excel
    nombre_archivo = f'horarios_trabajadores_{mes:02d}_{año}.xlsx'
    df.to_excel(nombre_archivo, index=False, engine='openpyxl')
    
    print(f"\n¡Horarios asignados exitosamente!")
    print(f"Archivo guardado como: {nombre_archivo}")
    print(f"\nResumen:")
    print(f"- Total trabajadores: {len(lista_trabajadores)}")
    print(f"- Mes: {mes:02d}/{año}")
    print(f"- Semanas en el mes: {len(semanas)}")
    print(f"- Horas semanales por trabajador: 48 horas")
    print(f"- Turnos: Mañana (08:00-16:00), Tarde (14:00-22:00), Noche (22:00-06:00)")
    
    # Mostrar distribución de grupos
    print(f"\nDistribución por grupos:")
    for grupo_num, miembros in grupos.items():
        print(f"Grupo {grupo_num}: {', '.join(miembros)}")

def main():
    print("=== SISTEMA DE ASIGNACIÓN AUTOMÁTICA DE HORARIOS ===")
    print("Este programa asignará horarios rotativos a los trabajadores")
    print("con turnos de mañana, tarde y noche.\n")
    
    try:
        asignar_horarios()
    except Exception as e:
        print(f"Error: {e}")
        print("Por favor, verifique el formato de los datos ingresados.")

if __name__ == "__main__":
    main()