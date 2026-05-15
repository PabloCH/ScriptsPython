\# 📊 Script de Procesamiento de Nóminas CFDI (`ingresos.py`)



Este proyecto contiene un script en \*\*Python\*\* que procesa archivos XML de nómina (CFDI con complemento de nómina versión 1.2) y genera un reporte en Excel con estadísticas de percepciones y deducciones.



\---



\## 🚀 Funcionalidades principales

\- \*\*Lectura de XML\*\*: Recorre un directorio con CFDI de nómina y extrae información relevante.

\- \*\*Percepciones\*\*: Identifica y suma importes de percepciones específicas (sueldo, séptimo día, bonos, vacaciones, vales, etc.).

\- \*\*Conceptos especiales\*\*: Detecta si el CFDI corresponde a aguinaldo, reparto de utilidades o vacaciones.

\- \*\*Deducciones\*\*: Calcula deducciones específicas como IMSS, Fondo de ahorro, Infonavit y ajustes al neto.

\- \*\*Datos básicos\*\*: Extrae folio, UUID, fecha de timbrado, totales gravados y exentos, ISR retenido.

\- \*\*Exportación a Excel\*\*: Genera un archivo `.xlsx` con formato profesional (encabezados, filtros, congelación de filas, formatos monetarios y de fecha).

\- \*\*Estadísticas\*\*: Muestra en consola cuántos documentos incluyen cada tipo de percepción y deducción.



\---



\## 🛠 Librerías utilizadas

\- `os` y `xml.etree.ElementTree` → manejo de archivos y parsing XML.  

\- `pandas` → estructuración de datos y exportación a Excel.  

\- `xlsxwriter` (a través de `pandas.ExcelWriter`) → formato avanzado en Excel.  

\- `datetime` → timestamp para nombrar el archivo de salida.



\---



\## 📂 Flujo de ejecución

1\. Define el directorio de entrada (`directorio\_xml`) y salida (`directorio\_salida`).  

2\. Procesa todos los XML en el directorio.  

3\. Extrae percepciones y deducciones, acumulando resultados en un diccionario.  

4\. Convierte los resultados en un DataFrame y exporta a Excel.  

5\. Imprime estadísticas en consola.  



\---



\## 📊 Salida

\- Archivo Excel con nombre dinámico:  



