"""
============================================================================
SCRIPT PRINCIPAL: EXCEL TO SQL AUTOMATION
============================================================================
Flujo completo: Google Drive → Excel → SQL Server
Fecha: Enero 2026
"""

import sys
import logging
from pathlib import Path
from datetime import datetime
import pandas as pd

import config
from drive_handler import DriveHandler
from sql_handler import SQLHandler

# ----------------------------------------------------------------------------
# LOGGING
# ----------------------------------------------------------------------------
logging.basicConfig(
    level=getattr(logging, config.LOG_LEVEL),
    format=config.LOG_FORMAT,
    handlers=[
        logging.FileHandler(config.LOG_FILE),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)


# ----------------------------------------------------------------------------
# DESCARGA DE EXCEL
# ----------------------------------------------------------------------------
def get_excel_file():
    logger.info("📥 OBTENIENDO ARCHIVO EXCEL")

    if config.GOOGLE_DRIVE_ENABLED:
        handler = DriveHandler(
            credentials_file=config.CREDENTIALS_FILE,
            token_file=config.TOKEN_FILE
        )

        if not handler.authenticate():
            return None

        file_id = config.get_drive_file_id()
        destination = (
            config.TEMP_DOWNLOAD_PATH
            / f"excel_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )

        return handler.download_file(file_id, destination)

    else:
        logger.info("📂 Usando archivo local")
        return config.LOCAL_EXCEL_FILE


# ----------------------------------------------------------------------------
# MAIN
# ----------------------------------------------------------------------------
def main():
    print("\n" + "=" * 70)
    print("🚀 AUTOMATIZACIÓN: EXCEL → SQL SERVER")
    print("=" * 70)
    print(f"⏰ Inicio: {datetime.now()}")
    print("=" * 70 + "\n")

    # Validar configuración
    errors, warnings = config.validate_config()
    if errors:
        for e in errors:
            logger.error(e)
        return False

    for w in warnings:
        logger.warning(w)

    # 1️⃣ Obtener Excel
    excel_path = get_excel_file()
    if not excel_path or not Path(excel_path).exists():
        logger.error("❌ No se pudo obtener el archivo Excel")
        return False

    # 2️⃣ Leer Excel
    logger.info(f"📊 Leyendo Excel: {excel_path}")
    df = pd.read_excel(excel_path, engine="openpyxl")

    if df.empty:
        logger.error("❌ El archivo Excel está vacío")
        return False

    logger.info(f"✅ Filas: {len(df):,}")
    logger.info(f"✅ Columnas: {list(df.columns)}")

    # 3️⃣ Conectar a SQL
    sql = SQLHandler(
        server=config.SQL_SERVER,
        database=config.SQL_DATABASE,
        table=config.SQL_TABLE,
        use_windows_auth=config.SQL_USE_WINDOWS_AUTH,
        user=config.SQL_USER,
        password=config.SQL_PASSWORD
    )

    if not sql.connect():
        return False

    if not sql.test_connection():
        return False

    # 4️⃣ Crear tabla si no existe
    if not sql.table_exists():
        if config.CREATE_TABLE_IF_NOT_EXISTS:
            if not sql.create_table_from_dataframe(df):
                return False
        else:
            logger.error("❌ La tabla no existe y CREATE_TABLE_IF_NOT_EXISTS=False")
            return False

    # 5️⃣ Cargar datos
    if not sql.load_dataframe(
        df,
        mode=config.LOAD_MODE,
        batch_size=config.BATCH_SIZE
    ):
        return False

    # 6️⃣ Verificación
    sql.get_row_count()
    sql.close()

    # 7️⃣ Limpieza
    if config.DELETE_TEMP_FILE_AFTER_UPLOAD and config.GOOGLE_DRIVE_ENABLED:
        try:
            Path(excel_path).unlink()
            logger.info("🧹 Archivo temporal eliminado")
        except Exception:
            logger.warning("⚠️ No se pudo eliminar el archivo temporal")

    print("\n" + "=" * 70)
    print("✅ PROCESO COMPLETADO EXITOSAMENTE")
    print("=" * 70)
    print(f"🗄️  {config.SQL_DATABASE}.dbo.{config.SQL_TABLE}")
    print(f"📊 Filas cargadas: {len(df):,}")
    print("=" * 70)

    return True


if __name__ == "__main__":
    sys.exit(0 if main() else 1)
