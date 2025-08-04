import pandas as pd
import os

# Ruta del archivo Excel (debe estar en la misma carpeta que el script o actualizar ruta)
archivo_excel = "sabanadelaempresachatgpt.xlsx"

# Leer todas las hojas del Excel
data = pd.read_excel(archivo_excel, sheet_name=None)

# Diccionario para guardar los resúmenes por persona
resumen_final = []

for nombre_hoja, df in data.items():
    # Convertir columnas de tiempo a datetime
    df['Start'] = pd.to_datetime(df['Complete Start Time'], errors='coerce')
    df['Stop'] = pd.to_datetime(df['Complete Stop Time'], errors='coerce')
    df['Fecha'] = df['Start'].dt.date
    df['Hora'] = df['Start'].dt.hour

    # Ordenar por fecha y hora de inicio
    df = df.sort_values(by=['Fecha', 'Start']).reset_index(drop=True)

    # Calcular intervalo entre fin del llamado anterior e inicio del actual
    df['Intervalo'] = df['Start'] - df['Stop'].shift(1)
    df['Intervalo_seg'] = df['Intervalo'].dt.total_seconds()
    df['Intervalo_<=10s'] = df['Intervalo_seg'] <= 10

    # Quitar primera fila que tiene NaN
    df = df.dropna(subset=['Intervalo_seg'])

    # Calcular resumen por día
    resumen_dia = df.groupby('Fecha').agg(
        total_llamados=('Start', 'count'),
        total_intervalos=('Intervalo_seg', 'count'),
        intervalos_10seg=('Intervalo_<=10s', 'sum')
    ).reset_index()

    resumen_dia['%_intervalos_<=10s'] = (
        (resumen_dia['intervalos_10seg'] / resumen_dia['total_intervalos']) * 100
    ).round(2)

    resumen_dia['Persona'] = nombre_hoja
    resumen_final.append(resumen_dia)

    # Análisis horario (frecuencia de intervalos <=10s por hora)
    freq_hora = df[df['Intervalo_<=10s']].groupby(
        'Hora').size().reset_index(name='Frecuencia')
    freq_hora['Persona'] = nombre_hoja

    # Guardar resultados parciales si se desea
    df.to_excel(f"detalle_{nombre_hoja}.xlsx", index=False)
    freq_hora.to_excel(f"horario_{nombre_hoja}.xlsx", index=False)

# Unir todo en un solo DataFrame y exportar resumen
df_resumen_total = pd.concat(resumen_final, ignore_index=True)
df_resumen_total.to_excel("resumen_intervalos.xlsx", index=False)

print("✅ Análisis completo. Resultados exportados a 'resumen_intervalos.xlsx'")
