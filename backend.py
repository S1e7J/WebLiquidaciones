from typing import Dict, List, Any
import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, NamedStyle
from io import BytesIO, StringIO
import zipfile
from datetime import datetime

def obtener_resoluciones_en_periodo(df_resoluciones, fecha_desde, fecha_hasta):
    fecha_desde = pd.to_datetime(fecha_desde)
    fecha_hasta = pd.to_datetime(fecha_hasta)
    
    condicion_vigencia = (
        (df_resoluciones['vigencia_desde'] <= fecha_hasta) & 
        (df_resoluciones['vigencia_hasta'] >= fecha_desde)
    )
    
    condicion_periodo_dentro = (
        (df_resoluciones['vigencia_desde'] <= fecha_desde) & 
        (df_resoluciones['vigencia_hasta'] >= fecha_hasta)
    )
    
    condicion_total = condicion_vigencia | condicion_periodo_dentro
    
    resoluciones_filtradas = df_resoluciones[condicion_total].copy()
    
    resoluciones_filtradas['periodo_consultado_desde'] = fecha_desde
    resoluciones_filtradas['periodo_consultado_hasta'] = fecha_hasta
    
    resoluciones_filtradas = resoluciones_filtradas.sort_values('vigencia_desde')
    
    return resoluciones_filtradas.reset_index(drop=True)

def obtener_meses_con_tasa_mora(df_resoluciones, fecha_desde, fecha_hasta, 
                                tasa_mora='interes_moratorio'):
    # Diccionario de meses en español
    meses_espanol = {
        1: 'ENERO', 2: 'FEBRERO', 3: 'MARZO', 4: 'ABRIL', 5: 'MAYO', 6: 'JUNIO',
        7: 'JULIO', 8: 'AGOSTO', 9: 'SEPTIEMBRE', 10: 'OCTUBRE', 11: 'NOVIEMBRE', 12: 'DICIEMBRE'
    }
    
    # Convertir fechas a datetime
    fecha_desde = pd.to_datetime(fecha_desde)
    fecha_hasta = pd.to_datetime(fecha_hasta)
    
    # Asegurar que las columnas de fecha en resoluciones estén en datetime
    df_resoluciones = df_resoluciones.copy()
    df_resoluciones['vigencia_desde'] = pd.to_datetime(df_resoluciones['vigencia_desde'])
    df_resoluciones['vigencia_hasta'] = pd.to_datetime(df_resoluciones['vigencia_hasta'])
    
    # Crear lista para resultados
    resultados = []
    
    # Crear rango de meses
    current_date = fecha_desde.replace(day=1)  # Primer día del mes
    
    while current_date <= fecha_hasta:
        mes_nombre = meses_espanol[current_date.month]
        year = str(current_date.year)
        
        # Obtener las resoluciones vigentes para este mes
        # Una resolución está vigente en un mes si:
        # 1. La vigencia_desde es <= último día del mes
        # 2. La vigencia_hasta es >= primer día del mes
        
        # Calcular primer y último día del mes
        primer_dia_mes = current_date
        if current_date.month == 12:
            ultimo_dia_mes = current_date.replace(year=current_date.year + 1, month=1, day=1) - pd.Timedelta(days=1)
        else:
            ultimo_dia_mes = current_date.replace(month=current_date.month + 1, day=1) - pd.Timedelta(days=1)
        
        # Filtrar resoluciones vigentes en este mes
        resoluciones_mes = df_resoluciones[
            (df_resoluciones['vigencia_desde'] <= ultimo_dia_mes) & 
            (df_resoluciones['vigencia_hasta'] >= primer_dia_mes)
        ]
        
        # Obtener la tasa de mora más alta para este mes
        if not resoluciones_mes.empty:
            tasa_maxima = resoluciones_mes[tasa_mora].max()
        else:
            tasa_maxima = None  # O podrías usar 0 o np.nan según prefieras
        
        # Agregar a resultados
        resultados.append({
            'mes': mes_nombre,
            'anio': year,
            'tasa_mora': tasa_maxima,
            'num_resoluciones': len(resoluciones_mes)
        })
        
        # Avanzar al siguiente mes
        if current_date.month == 12:
            current_date = current_date.replace(year=current_date.year + 1, month=1)
        else:
            current_date = current_date.replace(month=current_date.month + 1)
    
    return resultados

def _format_doc(ws, wb):
    arial_bold_style = NamedStyle(name="arial_bold_default")
    arial_bold_style.font = Font(name='Arial', bold=True, size=12)
    wb.add_named_style(arial_bold_style)

    # Aplicar estilo por defecto a toda la hoja
    for row in ws.iter_rows(min_row=1, max_row=1000, min_col=1, max_col=8):
        for cell in row:
            cell.style = arial_bold_style
            cell.alignment = Alignment(horizontal='center', vertical='center')
    
    for col in range(1, 9):  # Columnas A-H
        ws.column_dimensions[chr(64 + col)].width = 17

def _crear_titulo(ws, titulo='LIQUIDACIÓN #RELLENAR', celda_inicio='A16', celda_final='H16'):
    # Fusionar celdas
    ws.merge_cells(f'{celda_inicio}:{celda_final}')

    # Configurar celda A16
    cell = ws[celda_inicio]
    cell.value = titulo
    cell.alignment = Alignment(horizontal='center', vertical='center')

def _crear_enunciados(ws, indices=['% CTE ANUAL', 'MES', 'AÑO', 'DIAS', 'TASA', 'CAPITAL', 'ABONOS', 'VALOR'], columnas=['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'] , fila=18):
    if len(indices) != len(columnas):
        raise Exception("No puede haber diferencias entre los indices y las columnas en las que se pondran")
    for i, indice in enumerate(indices):
        cell = ws[f'{columnas[i]}{fila}']
        cell.value = indice
        cell.alignment = Alignment(horizontal='center', vertical='center')

def _insert_intros(ws, intros, desde, hasta, indexes=['A', 'B', 'C', 'D', 'E'], begin=19):
    for i, intro in enumerate(intros):
        ws[f'{indexes[0]}{begin + i}'].value = intro['tasa_mora']
        ws[f'{indexes[0]}{begin + i}'].number_format = '0.00%'
        ws[f'{indexes[1]}{begin + i}'].value = intro['mes']
        ws[f'{indexes[2]}{begin + i}'].value = intro['anio']
        ws[f'{indexes[3]}{begin + i}'].value = 30 if i != 0 else min((31 - desde.day), 30)
        ws[f'{indexes[4]}{begin + i}'] = f"=POWER(1+A{begin + i},30/360)-1"
        ws[f'{indexes[4]}{begin + i}'].number_format = '0.00%'
    ws[f'{indexes[3]}{begin + len(intros) - 1}'].value = min(hasta.day, 30)

def _insert_value(ws, value, intros, index='F', begin=19):
    for i in range(intros):
        ws[f'{index}{begin + i}'] = value

def _insert_formula(ws, intros, index='H', begin=19):
    for i in range(intros):
        cell = begin + i
        ws[f'{index}{cell}'] = f'=(F{cell}*E{cell}/30)*D{cell}-G{cell}{f'+ H{cell - 1}' if i !=0 else ''}'

def crear_liquidacion(zipf, tasas, radicado, capital, desde, hasta):
    wb = Workbook()
    ws = wb.active
        
    _crear_titulo(ws)
    _crear_titulo(ws, titulo=f'CAPITAL $ {capital}', celda_inicio='A17', celda_final='H17')
    _crear_enunciados(ws)

    resoluciones = tasas[tasas['modalidad'] == 'CONSUMO Y ORDINARIO']

    intros = obtener_meses_con_tasa_mora(resoluciones, desde, hasta)

    _insert_intros(ws, intros, desde, hasta)

    _format_doc(ws, wb)

    _insert_value(ws, capital, len(intros))
    _insert_value(ws, 0.00, len(intros), index='G')

    _insert_formula(ws, len(intros))

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    archivos_existentes = zipf.namelist()
    nombre_archivo = f"liquidacion_{radicado}.xlsx"
    contador = 1
    while nombre_archivo in archivos_existentes:
        nombre_archivo = f"liquidacion_{radicado}_capital_{contador}.xlsx"
        contador += 1
    
    # Agregar al ZIP
    zipf.writestr(nombre_archivo, buffer.getvalue())
    buffer.close()
    
    return nombre_archivo

def get_tasas():
    tasas = pd.read_csv("https://www.datos.gov.co/resource/pare-7x5i.csv")
    tasas['interes_bancario_corriente'] = tasas['interes_bancario_corriente'].str.replace('%', '').astype(float) / 100
    tasas['interes_moratorio'] = (tasas['interes_bancario_corriente'] * 1.5).round(4)
    tasas['fecha_resolucion'] = pd.to_datetime(tasas['fecha_resolucion'])
    tasas['vigencia_desde'] = pd.to_datetime(tasas['vigencia_desde'])
    tasas['vigencia_hasta'] = pd.to_datetime(tasas['vigencia_hasta'])
    return tasas

def read_datos(data: Dict[str, List[Any]]):
    datos = pd.DataFrame.from_dict(data)
    datos['desde'] = pd.to_datetime(datos['desde'])
    datos['hasta'] = pd.to_datetime(datos['hasta'])
    return datos

def write_tasas(zipf, tasas):
    current_date = datetime.now().strftime("%Y%m%d")
    csv_buffer = StringIO()
    tasas.to_csv(csv_buffer, index=False)
    csv_string = csv_buffer.getvalue()
    csv_buffer.close()
    csv_filename = f'datos_adquiridos_fuente_publica_{current_date}.csv'
    zipf.writestr(csv_filename, csv_string)

def process(data: Dict[str, List[Any]]) -> BytesIO:
    datos = read_datos(data)
    tasas = get_tasas()

    zip_buffer = BytesIO()

    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for i in range(len(datos)):
            crear_liquidacion(zipf, tasas, *datos.iloc[i])
        write_tasas(zipf, tasas)

    zip_buffer.seek(0)  # 🔑 volver al inicio
    return zip_buffer
