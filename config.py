"""
============================================================================
CONFIGURACIÓN CENTRALIZADA DEL PROYECTO
============================================================================
MODIFICAR AQUÍ todos los parámetros del sistema
Fecha: Enero 2026
"""

import os
import re
from pathlib import Path

# ============================================================================
# RUTAS DEL PROYECTO
# ============================================================================

# Carpeta raíz del proyecto
BASE_DIR = Path(__file__).parent

# Carpeta para descargas temporales
TEMP_DOWNLOAD_PATH = BASE_DIR / "temp_downloads"
TEMP_DOWNLOAD_PATH.mkdir(exist_ok=True)

# Carpeta de logs
LOG_DIR = BASE_DIR / "logs"
LOG_DIR.mkdir(exist_ok=True)

# ============================================================================
# CONFIGURACIÓN DE GOOGLE DRIVE
# ============================================================================

GOOGLE_DRIVE_ENABLED = True  # ✅ HABILITADO

# ID del archivo en Google Drive
# Puedes usar el ID directamente O la URL completa (se extrae automáticamente)
DRIVE_FILE_ID = "https://docs.google.com/spreadsheets/d/1EyID_XrrLoy6IIqjgP-Fof1wkeTGTsvX/edit?usp=drive_link&ouid=100756971960799359367&rtpof=true&sd=true"

# También puedes usar URL completa (el código extrae el ID automáticamente):
# DRIVE_FILE_ID = "https://docs.google.com/spreadsheets/d/1dO0G0HRHQMX9hDfdj8xLK1FPPogcHS-m/"

# Archivos de autenticación de Google
CREDENTIALS_FILE = BASE_DIR / "credentials.json"
TOKEN_FILE = BASE_DIR / "token.json"

# Eliminar archivo temporal después de procesarlo
DELETE_TEMP_FILE_AFTER_UPLOAD = True  # True = limpia automáticamente, False = conserva para debug

# ============================================================================
# CONFIGURACIÓN DE SQL SERVER
# ============================================================================

# Servidor SQL (puede ser IP, nombre o localhost)
SQL_SERVER = "DESKTOP-B6B0PD8\\SQL2022"

# Base de datos
SQL_DATABASE = "TestDB"

# Tabla destino
SQL_TABLE = "DatosExcel"

# ===== AUTENTICACIÓN =====
# Tipo de autenticación: True = Windows Auth, False = SQL Server Auth
SQL_USE_WINDOWS_AUTH = True

# Credenciales SQL Server (solo si SQL_USE_WINDOWS_AUTH = False)
SQL_USER = os.getenv("SQL_USER", "sa")
SQL_PASSWORD = os.getenv("SQL_PASSWORD", "")

# Driver ODBC a usar (detecta automáticamente el disponible)
SQL_DRIVER = None  # None = auto-detectar

# ============================================================================
# OPCIONES DE CARGA DE DATOS
# ============================================================================

# Modo de carga: "replace" (reemplazar), "append" (agregar), "fail" (error si existe)
LOAD_MODE = "replace"

# Crear tabla automáticamente si no existe
CREATE_TABLE_IF_NOT_EXISTS = True

# Tamaño de lote para inserción (filas por transacción)
BATCH_SIZE = 10000

# Detectar tipos de datos automáticamente desde el Excel
AUTO_INFER_DATA_TYPES = True

# ============================================================================
# CONFIGURACIÓN DE LOGS
# ============================================================================

# Nivel de logging: DEBUG, INFO, WARNING, ERROR, CRITICAL
LOG_LEVEL = "INFO"

# Archivo de log
LOG_FILE = LOG_DIR / "app.log"

# Formato de logs
LOG_FORMAT = "[%(asctime)s] %(levelname)-8s - %(message)s"
LOG_DATE_FORMAT = "%Y-%m-%d %H:%M:%S"

# ============================================================================
# ARCHIVO EXCEL LOCAL (Para pruebas sin Google Drive)
# ============================================================================

# Ruta del archivo Excel local para testing (solo si GOOGLE_DRIVE_ENABLED = False)
LOCAL_EXCEL_FILE = None

# ============================================================================
# FUNCIONES AUXILIARES
# ============================================================================

def extract_drive_file_id(url_or_id):
    """
    Extrae el File ID desde una URL de Google Drive o retorna el ID si ya es un ID
    
    Args:
        url_or_id: URL completa de Drive o File ID directo
        
    Returns:
        str: File ID extraído
        
    Ejemplos:
        "1ABC123" → "1ABC123"
        "https://drive.google.com/file/d/1ABC123/view" → "1ABC123"
        "https://docs.google.com/spreadsheets/d/1ABC123/edit" → "1ABC123"
    """
    if not url_or_id:
        return None
    
    # Si ya parece un ID (sin http), retornarlo directamente
    if not url_or_id.startswith("http"):
        return url_or_id
    
    # Patrones de URL de Google Drive
    patterns = [
        r'/d/([a-zA-Z0-9-_]+)',  # /d/FILE_ID
        r'id=([a-zA-Z0-9-_]+)',  # id=FILE_ID
        r'/file/d/([a-zA-Z0-9-_]+)',  # /file/d/FILE_ID
    ]
    
    for pattern in patterns:
        match = re.search(pattern, url_or_id)
        if match:
            return match.group(1)
    
    # Si no se encuentra patrón, asumir que es el ID
    return url_or_id


def get_drive_file_id():
    """Obtiene el File ID procesado (extrae desde URL si es necesario)"""
    return extract_drive_file_id(DRIVE_FILE_ID)


def get_sql_driver():
    """Detecta automáticamente el driver ODBC disponible"""
    import pyodbc
    
    if SQL_DRIVER:
        return SQL_DRIVER
    
    # Orden de preferencia de drivers
    preferred_drivers = [
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "ODBC Driver 13 for SQL Server",
        "SQL Server Native Client 11.0",
        "SQL Server"
    ]
    
    available_drivers = pyodbc.drivers()
    
    for driver in preferred_drivers:
        if driver in available_drivers:
            return driver
    
    raise Exception(
        f"No se encontró ningún driver ODBC compatible.\n"
        f"Drivers disponibles: {available_drivers}"
    )


def get_connection_string():
    """Genera el string de conexión a SQL Server"""
    driver = get_sql_driver()
    
    if SQL_USE_WINDOWS_AUTH:
        # Autenticación de Windows
        conn_str = (
            f"DRIVER={{{driver}}};"
            f"SERVER={SQL_SERVER};"
            f"DATABASE={SQL_DATABASE};"
            f"Trusted_Connection=yes;"
        )
    else:
        # Autenticación SQL Server
        conn_str = (
            f"DRIVER={{{driver}}};"
            f"SERVER={SQL_SERVER};"
            f"DATABASE={SQL_DATABASE};"
            f"UID={SQL_USER};"
            f"PWD={SQL_PASSWORD};"
        )
    
    # Configuraciones adicionales para compatibilidad
    if "18" in driver:
        conn_str += "TrustServerCertificate=yes;Encrypt=Optional;"
    
    return conn_str


def validate_config():
    """Valida que la configuración esté completa"""
    errors = []
    warnings = []
    
    # Validar SQL Server
    if SQL_SERVER == "localhost":
        warnings.append("⚠️  SQL_SERVER está en 'localhost' - Asegúrate que SQL Server esté instalado localmente")
    
    if SQL_DATABASE == "TestDB":
        warnings.append("⚠️  SQL_DATABASE es 'TestDB' - Considera usar tu base de datos real")
    
    # Validar autenticación SQL
    if not SQL_USE_WINDOWS_AUTH and not SQL_PASSWORD:
        errors.append("❌ SQL_USE_WINDOWS_AUTH es False pero no hay contraseña configurada")
    
    # Validar Google Drive
    if GOOGLE_DRIVE_ENABLED:
        if not CREDENTIALS_FILE.exists():
            errors.append(f"❌ credentials.json no encontrado en: {CREDENTIALS_FILE}")
        
        file_id = get_drive_file_id()
        if not file_id or file_id == "PENDIENTE_CONFIGURAR":
            errors.append("❌ DRIVE_FILE_ID no está configurado correctamente")
    
    # Validar archivo local si Drive está deshabilitado
    if not GOOGLE_DRIVE_ENABLED:
        if not LOCAL_EXCEL_FILE:
            errors.append("❌ Google Drive deshabilitado y no hay LOCAL_EXCEL_FILE configurado")
        elif not Path(LOCAL_EXCEL_FILE).exists():
            errors.append(f"❌ Archivo Excel no encontrado: {LOCAL_EXCEL_FILE}")
    
    return errors, warnings


def print_config():
    """Muestra la configuración actual"""
    from colorama import Fore, Style, init
    init()
    
    print("\n" + "="*70)
    print(f"{Fore.CYAN}CONFIGURACIÓN ACTUAL{Style.RESET_ALL}")
    print("="*70)
    
    print(f"\n{Fore.YELLOW}📁 RUTAS:{Style.RESET_ALL}")
    print(f"   Proyecto: {BASE_DIR}")
    print(f"   Descargas: {TEMP_DOWNLOAD_PATH}")
    print(f"   Logs: {LOG_FILE}")
    
    print(f"\n{Fore.YELLOW}🗄️  SQL SERVER:{Style.RESET_ALL}")
    print(f"   Servidor: {SQL_SERVER}")
    print(f"   Base de datos: {SQL_DATABASE}")
    print(f"   Tabla: {SQL_TABLE}")
    print(f"   Autenticación: {'Windows' if SQL_USE_WINDOWS_AUTH else 'SQL Server'}")
    try:
        driver = get_sql_driver()
        print(f"   Driver: {driver}")
    except Exception as e:
        print(f"   Driver: ❌ {str(e)}")
    
    print(f"\n{Fore.YELLOW}📊 OPCIONES DE CARGA:{Style.RESET_ALL}")
    print(f"   Modo: {LOAD_MODE}")
    print(f"   Crear tabla: {CREATE_TABLE_IF_NOT_EXISTS}")
    print(f"   Inferir tipos: {AUTO_INFER_DATA_TYPES}")
    print(f"   Tamaño de lote: {BATCH_SIZE:,} filas")
    print(f"   Eliminar temporal: {DELETE_TEMP_FILE_AFTER_UPLOAD}")
    
    print(f"\n{Fore.YELLOW}📥 ORIGEN DE DATOS:{Style.RESET_ALL}")
    if GOOGLE_DRIVE_ENABLED:
        print(f"   Google Drive: ✅ HABILITADO")
        file_id = get_drive_file_id()
        print(f"   File ID: {file_id}")
        print(f"   credentials.json: {'✅ Encontrado' if CREDENTIALS_FILE.exists() else '❌ No encontrado'}")
        print(f"   token.json: {'✅ Encontrado' if TOKEN_FILE.exists() else '⚠️  Se creará en primera ejecución'}")
    else:
        print(f"   Google Drive: ❌ DESHABILITADO")
        print(f"   Archivo local: {LOCAL_EXCEL_FILE or 'NO CONFIGURADO'}")
    
    # Validar configuración
    errors, warnings = validate_config()
    
    if warnings:
        print(f"\n{Fore.YELLOW}⚠️  ADVERTENCIAS:{Style.RESET_ALL}")
        for warning in warnings:
            print(f"   {warning}")
    
    if errors:
        print(f"\n{Fore.RED}❌ ERRORES DE CONFIGURACIÓN:{Style.RESET_ALL}")
        for error in errors:
            print(f"   {error}")
    else:
        print(f"\n{Fore.GREEN}✅ Configuración válida{Style.RESET_ALL}")
    
    print("\n" + "="*70 + "\n")


# ============================================================================
# EJECUCIÓN DIRECTA (para testing)
# ============================================================================

if __name__ == "__main__":
    print_config()