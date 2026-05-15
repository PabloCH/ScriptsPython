import os
import xml.etree.ElementTree as ET
import pandas as pd
from datetime import datetime

# Definir los tipos de percepciones que queremos incluir
PERCEPCIONES_COLUMNAS = {
    '001': 'Sueldo',
    '003': 'Séptimo día',
    '014': 'Premios eficiencia',
    '015': 'Bono puntualidad',
    '019': 'Vacaciones a tiempo',
    '020': 'Prima Vacaciones',
    '031': 'Fondo ahorro',
    '032': 'Vales de Despensa',
    '132': 'Bono asistencia'
}

def procesar_directorio(directorio):
    resultados = []
    
    for archivo in os.listdir(directorio):
        if archivo.lower().endswith('.xml'):
            path = os.path.join(directorio, archivo)
            datos = procesar_xml(path)
            if datos:
                resultados.append(datos)
                print(f"Procesado: {archivo}")
            else:
                print(f"Error en: {archivo}")
    
    return resultados

def procesar_xml(xml_path):
    try:
        tree = ET.parse(xml_path)
        root = tree.getroot()
        
        ns = {
            'cfdi': 'http://www.sat.gob.mx/cfd/4',
            'nomina12': 'http://www.sat.gob.mx/nomina12',
            'tfd': 'http://www.sat.gob.mx/TimbreFiscalDigital'
        }
        
        # Extracción de datos básicos
        tfd = root.find('.//tfd:TimbreFiscalDigital', ns)
        nomina = root.find('.//nomina12:Nomina', ns)
        
        # Detectar conceptos especiales
        tipo_concepto = "Pago de nómina"
        percepciones = root.findall('.//nomina12:Percepcion', ns)
        
        # Variables para vacaciones
        tiene_vacaciones = False
        
        # Inicializar diccionario para almacenar sumas por tipo de percepción
        sumas_percepciones = {desc: 0.0 for _, desc in PERCEPCIONES_COLUMNAS.items()}
        
        for percepcion in percepciones:
            tipo = percepcion.get('TipoPercepcion')
            clave = percepcion.get('Clave')
            
            # Detección de tipo de concepto
            if tipo == '002':
                tipo_concepto = "Aguinaldo"
            elif tipo == '003':
                tipo_concepto = "Reparto de utilidades"
            
            # Detección de vacaciones
            if clave in ['019', '020']:
                tiene_vacaciones = True

            # Sumar importes por tipo de percepción
            if clave in PERCEPCIONES_COLUMNAS:
                gravado = float(percepcion.get('ImporteGravado', 0))
                exento = float(percepcion.get('ImporteExento', 0))
                total_percepcion = gravado + exento
                sumas_percepciones[PERCEPCIONES_COLUMNAS[clave]] += total_percepcion
        
        # Procesar deducciones específicas
        deducciones_especificas = {
            '052_IMSS': 0.0,
            '067_FondoAhorro': 0.0,
            '016_Infonavit': 0.0,
            '099_AjusteNeto': 0.0
        }

        deducciones_node = root.find('.//nomina12:Deducciones', ns)
        if deducciones_node is not None:
            for deduccion in deducciones_node.findall('nomina12:Deduccion', ns):
                clave = deduccion.get('Clave')
                if clave == '052':  # IMSS
                    deducciones_especificas['052_IMSS'] += float(deduccion.get('Importe', 0))
                elif clave == '067':  # Fondo de ahorro
                    deducciones_especificas['067_FondoAhorro'] += float(deduccion.get('Importe', 0))
                elif clave == '016':  # Infonavit
                    deducciones_especificas['016_Infonavit'] += float(deduccion.get('Importe', 0))
                elif clave == '099':  # Ajuste al neto
                    deducciones_especificas['099_AjusteNeto'] += float(deduccion.get('Importe', 0))

        # Convertir valores numéricos
        datos = {
            'Folio': root.get('Folio', 'N/A'),
            'UUID': tfd.get('UUID', 'N/A') if tfd is not None else 'N/A',
            'Fecha Timbrado': tfd.get('FechaTimbrado', 'N/A'),
            'Concepto': tipo_concepto,
            'Total Percepciones': float(nomina.get('TotalPercepciones', '0.00')),
            'Aguinaldo': 'Sí' if tipo_concepto == 'Aguinaldo' else 'No',
            'Reparto Utilidades': 'Sí' if tipo_concepto == 'Reparto de utilidades' else 'No',
            'Vacaciones': 'Sí' if tiene_vacaciones else 'No',
            'Total Gravado': float(root.find('.//nomina12:Percepciones', ns).get('TotalGravado', '0.00')),
            'Total Exento': float(root.find('.//nomina12:Percepciones', ns).get('TotalExento', '0.00')),
            'ISR Retenido': float(deducciones_node.get('TotalImpuestosRetenidos', '0.00')) if deducciones_node else 0.00,
            'IMSS': deducciones_especificas['052_IMSS'],
            'Fondo Ahorro': deducciones_especificas['067_FondoAhorro'],
            'Infonavit': deducciones_especificas['016_Infonavit'],
            'Ajuste Neto': deducciones_especificas['099_AjusteNeto']
        }
        
        # Agregar las sumas de percepciones
        datos.update(sumas_percepciones)
        
        return datos
    
    except Exception as e:
        print(f"Error en {xml_path}: {str(e)}")
        return None

def exportar_a_excel(resultados, directorio_salida):
    df = pd.DataFrame(resultados)
    
    # Ordenar columnas
    column_order = [
        'Folio', 'UUID', 'Fecha Timbrado', 'Concepto',
        'Aguinaldo', 'Reparto Utilidades', 'Vacaciones',
        'Total Percepciones', 'Total Gravado', 'Total Exento',
        'ISR Retenido', 'IMSS', 'Fondo Ahorro', 'Infonavit', 'Ajuste Neto'
    ] + list(PERCEPCIONES_COLUMNAS.values())
    
    df = df[column_order]
    
    # Generar nombre de archivo
    fecha_hora = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_path = os.path.join(directorio_salida, f'Reporte_Nominas_{fecha_hora}.xlsx')
    
    # Crear Excel con formato
    with pd.ExcelWriter(excel_path, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Nominas')
        
        workbook = writer.book
        worksheet = writer.sheets['Nominas']
        
        # Formatos
        header_format = workbook.add_format({
            'bold': True,
            'text_wrap': True,
            'valign': 'top',
            'fg_color': '#D7E4BC',
            'border': 1
        })
        
        money_format = workbook.add_format({'num_format': '$#,##0.00'})
        date_format = workbook.add_format({'num_format': 'yyyy-mm-dd hh:mm:ss'})
        
        # Aplicar formatos
        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, header_format)
        
        # Aplicar formatos específicos a las columnas
        col_types = {
            'Fecha Timbrado': date_format,
            'Total Percepciones': money_format,
            'Total Gravado': money_format,
            'Total Exento': money_format,
            'ISR Retenido': money_format,
            'IMSS': money_format,
            'Fondo Ahorro': money_format,
            'Infonavit': money_format,
            'Ajuste Neto': money_format
        }
        
        # Agregar formato monetario a las columnas de percepciones
        for percepcion in PERCEPCIONES_COLUMNAS.values():
            col_types[percepcion] = money_format
        
        for col_num, col_name in enumerate(df.columns):
            if col_name in col_types:
                worksheet.set_column(col_num, col_num, 15, col_types[col_name])
            else:
                worksheet.set_column(col_num, col_num, 15)
        
        # Ajustes especiales para columnas anchas
        worksheet.set_column('A:A', 15)  # Folio
        worksheet.set_column('B:B', 40)  # UUID
        worksheet.set_column('C:C', 20)  # Fecha Timbrado
        worksheet.set_column('D:D', 25)  # Concepto
        
        # Congelar encabezados
        worksheet.freeze_panes(1, 0)
        
        # Autoajustar filtros
        worksheet.autofilter(0, 0, 0, len(column_order)-1)
    
    return excel_path

# Configuración
directorio_xml = ''
directorio_salida =''

# Procesar archivos
resultados = procesar_directorio(directorio_xml)

if resultados:
    archivo_excel = exportar_a_excel(resultados, directorio_salida)
    print(f"\nReporte generado exitosamente: {archivo_excel}")
    print(f"Total documentos procesados: {len(resultados)}")
    
    # Calcular estadísticas de percepciones
    for percepcion in PERCEPCIONES_COLUMNAS.values():
        count = sum(1 for r in resultados if r.get(percepcion, 0) > 0)
        print(f"Con {percepcion}: {count}")
    
    # Calcular estadísticas de deducciones
    print(f"Con IMSS: {len([r for r in resultados if r['IMSS'] > 0])}")
    print(f"Con Fondo Ahorro: {len([r for r in resultados if r['Fondo Ahorro'] > 0])}")
    print(f"Con Infonavit: {len([r for r in resultados if r['Infonavit'] > 0])}")
    print(f"Con Ajuste Neto: {len([r for r in resultados if r['Ajuste Neto'] > 0])}")
    
    print(f"Con aguinaldo: {len([r for r in resultados if r['Aguinaldo'] == 'Sí'])}")
    print(f"Con reparto utilidades: {len([r for r in resultados if r['Reparto Utilidades'] == 'Sí'])}")
else:
    print("No se encontraron archivos XML válidos para procesar")