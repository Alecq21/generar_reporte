
# -*- coding: utf-8 -*-
import os
import re
from pathlib import Path
import pandas as pd
from datetime import datetime

try:
    import fitz  # PyMuPDF
except ImportError:
    print("ERROR: Se requiere PyMuPDF (fitz). Instalalo con 'pip install pymupdf'")
    exit(1)

# ==== CONFIGURACIÓN DE RUTAS ====
BASE_DIR = Path(r"C:\Users\alejandra.quiroga.SG\Documents\Ale Quiroga\Clasificador de Notas")
CARPETAS_A_REVISAR = {
    "Ingresos": BASE_DIR / "Ingresos",
    "PSP": BASE_DIR / "PSP"
}
EXCEL_SALIDA = BASE_DIR / "reporte_notas.xlsx"

# ==== LISTA OFICIAL DE ORGANISMOS JURISDICCIONALES ====
ORGANISMOS_VALIDOS = [
    "DIRECCIÓN GENERAL DE CULTURA Y EDUCACIÓN", "ORGANISMO PROVINCIAL DE LA NIÑEZ Y ADOLESCENCIA",
    "INSTITUTO CULTURAL", "MINISTERIO DE GOBIERNO", "AGENCIA DE RECAUDACIÓN DE LA PROVINCIA DE BUENOS AIRES",
    "COMISION DE INVESTIGACIONES CIENTÍFICAS", "MINISTERIO DE TRANSPORTE", "MINISTERIO DE SALUD",
    "SECRETARÍA GENERAL", "MINISTERIO DE TRABAJO", "INSTITUTO DE OBRA MÉDICO ASISTENCIAL",
    "JUNTA ELECTORAL", "AUTORIDAD DEL AGUA", "JEFATURA DE ASESORES DEL GOBERNADOR",
    "PATRONATO DE LIBERADOS BONAERENSES", "MINISTERIO DE SEGURIDAD", "FISCALIA DE ESTADO",
    "MINISTERIO DE PRODUCCIÓN, CIENCIA E INNOVACIÓN TECNOLÓGICA", "MINISTERIO DE INFRAESTRUCTURA Y SERVICIOS PÚBLICOS",
    "INSTITUTO DE PREVISIÓN SOCIAL", "MINISTERIO DE ECONOMÍA", "ASESORÍA GENERAL DE GOBIERNO",
    "UNIVERSIDAD PROVINCIAL DE EZEIZA (UPE)", "INSTITUTO PROVINCIAL DE LOTERÍA Y CASINOS",
    "MINISTERIO DE DESARROLLO DE LA COMUNIDAD", "MINISTERIO DE MUJERES Y DIVERSIDAD",
    "CONTADURIA GENERAL DE LA PROVINCIA", "MINISTERIO DE AMBIENTE", "MINISTERIO DE HABITAT Y DESARROLLO URBANO",
    "MINISTERIO DE JUSTICIA Y DERECHOS HUMANOS", "COORDINACIÓN GENERAL UNIDAD GOBERNADOR",
    "INSTITUTO PROVINCIAL DE ASOCIATIVISMO Y COOPERATIVISMO", "CORPORACIÓN DE FOMENTO DEL VALLE BONAERENSE DEL RÍO COLORADO (CORFO)",
    "MINISTERIO DE COMUNICACIÓN PÚBLICA", "UNIVERSIDAD PROVINCIAL DEL SUDOESTE (UPSO)",
    "INSTITUTO DE LA VIVIENDA", "TESORERÍA GENERAL DE LA PROVINCIA DE BUENOS AIRES", "HONORABLE TRIBUNAL DE CUENTAS"
]

def extraer_texto_pdf(ruta_pdf):
    """Extrae el texto y lo devuelve en MAYÚSCULAS limpiando renglones vacíos."""
    try:
        with fitz.open(ruta_pdf) as doc:
            texto = ""
            for page in doc:
                texto += page.get_text()
            return texto.upper()
    except Exception as e:
        print(f"❌ Error leyendo {ruta_pdf}: {e}")
        return ""

def extraer_nota_o1(texto):
    """Busca el patrón del número de nota GDEBA."""
    coincidencias = re.findall(r'NO-\d{4}-\d{8}-GDEBA-[A-Z0-9]+', texto)
    return coincidencias[0] if coincidencias else "No detectado"

def detectar_fecha(texto):
    """Lógica exacta de tu script adaptada a MAYÚSCULAS en formato continuo."""
    texto_continuo = " ".join(texto.split())
    match = re.search(r"(LUNES|MARTES|MIÉRCOLES|JUEVES|VIERNES|SÁBADO|DOMINGO)\s+(\d{1,2})\s+DE\s+(ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)\s+DE\s+(\d{4})", texto_continuo)
    if match:
        _, num, mes, anio = match.groups()
        try:
            meses = {
                "ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5,
                "JUNIO": 6, "JULIO": 7, "AGOSTO": 8, "SEPTIEMBRE": 9,
                "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12
            }
            fecha = datetime(int(anio), meses[mes], int(num))
            return fecha.strftime("%d/%m/%Y")
        except:
            return "No encontrada"
    return "No encontrada"

def detectar_jurisdiccion(texto):
    """Limpia las firmas digitales del sistema y extrae el organismo real escrito abajo del funcionario."""
    lineas_limpias = []
    
    # Filtramos por renglón para descartar el bloque técnico del certificado digital
    for linea in texto.splitlines():
        linea_strip = linea.strip()
        if not linea_strip:
            continue
        # Si la línea contiene metadatos de la firma del sistema, la salteamos por completo
        if "DIGITALLY SIGNED" in linea_strip or "DN:" in linea_strip or "OU-SUBSECRETARIA" in linea_strip or "OU SUBSECRETARIA" in linea_strip:
            continue
        lineas_limpias.append(linea_strip)
        
    texto_filtrado = " ".join(lineas_limpias)
    
    organismo_encontrado = "No detectado"
    ultima_posicion = -1
    
    # Ahora buscamos sobre el texto que solo posee los datos reales del documento
    for org in ORGANISMOS_VALIDOS:
        pos = texto_filtrado.rfind(org)
        if pos > ultima_posicion:
            ultima_posicion = pos
            organismo_encontrado = org
            
    return organismo_encontrado.title() if organismo_encontrado != "No detectado" else "No detectado"

def main():
    registros = []

    print("Iniciando la extracción de datos de las carpetas clasificadas...")
    
    for tipo_carpeta, ruta_carpeta in CARPETAS_A_REVISAR.items():
        if not ruta_carpeta.exists():
            print(f"Aviso: La carpeta {tipo_carpeta} no existe todavía. Saltando...")
            continue
            
        print(f"Procesando carpeta: {tipo_carpeta}...")
        
        for archivo in ruta_carpeta.glob("*.pdf"):
            texto = extraer_texto_pdf(archivo)
            if not texto:
                continue
                
            numero_nota = extraer_nota_o1(texto)
            fecha_o1 = detectar_fecha(texto)
            jurisdiccion = detectar_jurisdiccion(texto)
            
            registros.append({
                "Clasificación": tipo_carpeta,
                "Número de Nota": numero_nota,
                "Fecha": fecha_o1,
                "Jurisdicción": jurisdiccion
            })

    if not registros:
        print("No se encontraron archivos PDF para procesar en 'Ingresos' o 'PSP'.")
        return

    # ==== CREACIÓN DEL EXCEL ====
    df = pd.DataFrame(registros)
    
    columnas_ordenadas = ["Clasificación", "Número de Nota", "Fecha", "Jurisdicción"]
    df = df[columnas_ordenadas]
    
    df.to_excel(EXCEL_SALIDA, index=False)
    print(f"\n✅ ¡Listo! El reporte se guardó correctamente sin ruido de firmas en:")
    print(EXCEL_SALIDA)

if __name__ == "__main__":
    main()

