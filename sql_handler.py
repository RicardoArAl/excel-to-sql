"""
============================================================================
MÓDULO: SQL SERVER HANDLER
============================================================================
Maneja la conexión y carga de datos a SQL Server
Fecha: Enero 2026
Autor: Sistema automatizado Excel → SQL Server
"""

import logging
import pandas as pd
import pyodbc
from sqlalchemy import create_engine, text
from urllib.parse import quote_plus
from pathlib import Path

# Configuración de logging
logger = logging.getLogger(__name__)


class SQLHandler:
    """Maneja operaciones con SQL Server"""
    
    def __init__(self, server, database, table, use_windows_auth=True, 
                 user=None, password=None, driver=None):
        """
        Inicializa el handler de SQL Server
        
        Args:
            server: Nombre o IP del servidor SQL
            database: Nombre de la base de datos
            table: Nombre de la tabla destino
            use_windows_auth: True para Windows Auth, False para SQL Auth
            user: Usuario SQL (solo si use_windows_auth=False)
            password: Contraseña SQL (solo si use_windows_auth=False)
            driver: Driver ODBC específico (None = auto-detectar)
        """
        self.server = server
        self.database = database
        self.table = table
        self.use_windows_auth = use_windows_auth
        self.user = user
        self.password = password
        self.driver = driver or self._detect_driver()
        self.connection = None
        self.engine = None
        
    def _detect_driver(self):
        """Detecta automáticamente el driver ODBC disponible"""
        preferred_drivers = [
            "ODBC Driver 18 for SQL Server",
            "ODBC Driver 17 for SQL Server",
            "ODBC Driver 13 for SQL Server",
            "SQL Server Native Client 11.0",
            "SQL Server"
        ]
        
        available_drivers = pyodbc.drivers()
        logger.info(f"🔍 Drivers ODBC disponibles: {available_drivers}")
        
        for driver in preferred_drivers:
            if driver in available_drivers:
                logger.info(f"✅ Driver seleccionado: {driver}")
                return driver
        
        raise Exception(
            f"❌ No se encontró ningún driver ODBC compatible.\n"
            f"   Drivers disponibles: {available_drivers}\n"
            f"   Instala ODBC Driver 17 o 18 desde Microsoft"
        )
    
    def _get_connection_string(self):
        """Genera el string de conexión"""
        if self.use_windows_auth:
            conn_str = (
                f"DRIVER={{{self.driver}}};"
                f"SERVER={self.server};"
                f"DATABASE={self.database};"
                f"Trusted_Connection=yes;"
            )
        else:
            conn_str = (
                f"DRIVER={{{self.driver}}};"
                f"SERVER={self.server};"
                f"DATABASE={self.database};"
                f"UID={self.user};"
                f"PWD={self.password};"
            )
        
        # Configuraciones adicionales para ODBC 18
        if "18" in self.driver:
            conn_str += "TrustServerCertificate=yes;Encrypt=Optional;"
        
        return conn_str
    
    def connect(self):
        """
        Establece conexión con SQL Server
        
        Returns:
            bool: True si la conexión fue exitosa
        """
        try:
            logger.info("🔌 Conectando a SQL Server...")
            logger.info(f"   Servidor: {self.server}")
            logger.info(f"   Base de datos: {self.database}")
            logger.info(f"   Autenticación: {'Windows' if self.use_windows_auth else 'SQL Server'}")
            
            conn_str = self._get_connection_string()
            
            # Conexión pyodbc para operaciones directas
            self.connection = pyodbc.connect(conn_str)
            
            # Engine SQLAlchemy para pandas.to_sql()
            params = quote_plus(conn_str)
            self.engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}")
            
            logger.info("✅ Conexión establecida exitosamente")
            return True
            
        except pyodbc.Error as e:
            logger.error(f"❌ Error de conexión SQL: {e}")
            logger.error("   Verifica:")
            logger.error("   - Servidor y base de datos correctos")
            logger.error("   - Credenciales válidas")
            logger.error("   - SQL Server está ejecutándose")
            logger.error("   - Firewall permite la conexión")
            return False
        except Exception as e:
            logger.error(f"❌ Error inesperado al conectar: {e}")
            return False
    
    def test_connection(self):
        """
        Prueba la conexión ejecutando una query simple
        
        Returns:
            bool: True si la conexión funciona
        """
        if not self.connection:
            logger.error("❌ No hay conexión establecida")
            return False
        
        try:
            cursor = self.connection.cursor()
            cursor.execute("SELECT @@VERSION")
            version = cursor.fetchone()[0]
            
            logger.info("✅ Conexión verificada exitosamente")
            logger.info(f"   SQL Server: {version.split('Microsoft SQL Server')[1].split('-')[0].strip()}")
            
            cursor.close()
            return True
            
        except Exception as e:
            logger.error(f"❌ Error al verificar conexión: {e}")
            return False
    
    def table_exists(self):
        """
        Verifica si la tabla existe en la base de datos
        
        Returns:
            bool: True si la tabla existe
        """
        if not self.connection:
            logger.error("❌ No hay conexión establecida")
            return False
        
        try:
            cursor = self.connection.cursor()
            cursor.execute(f"""
                SELECT COUNT(*)
                FROM INFORMATION_SCHEMA.TABLES
                WHERE TABLE_NAME = '{self.table}'
            """)
            
            exists = cursor.fetchone()[0] > 0
            cursor.close()
            
            if exists:
                logger.info(f"✅ Tabla '{self.table}' existe")
            else:
                logger.info(f"⚠️  Tabla '{self.table}' no existe")
            
            return exists
            
        except Exception as e:
            logger.error(f"❌ Error al verificar tabla: {e}")
            return False
    
    def _infer_sql_type(self, dtype, max_length=None):
        """
        Mapea tipos de pandas a tipos de SQL Server
        
        Args:
            dtype: Tipo de dato de pandas
            max_length: Longitud máxima para campos de texto
            
        Returns:
            str: Tipo de dato SQL Server
        """
        dtype_str = str(dtype).lower()
        
        # Mapeo de tipos
        if 'int64' in dtype_str:
            return 'BIGINT'
        elif 'int32' in dtype_str or 'int' in dtype_str:
            return 'INT'
        elif 'float64' in dtype_str or 'float' in dtype_str:
            return 'FLOAT'
        elif 'bool' in dtype_str:
            return 'BIT'
        elif 'datetime' in dtype_str:
            return 'DATETIME2'
        elif 'object' in dtype_str:
            if max_length and max_length <= 4000:
                return f'NVARCHAR({max_length})'
            else:
                return 'NVARCHAR(MAX)'
        else:
            return 'NVARCHAR(MAX)'
    
    def create_table_from_dataframe(self, df):
        """
        Crea tabla SQL Server basada en estructura de DataFrame
        
        Args:
            df: DataFrame con los datos
            
        Returns:
            bool: True si la tabla se creó exitosamente
        """
        if not self.connection:
            logger.error("❌ No hay conexión establecida")
            return False
        
        try:
            logger.info(f"🔨 Creando tabla '{self.table}'...")
            
            # Inferir tipos de cada columna
            column_definitions = []
            
            for column_name, dtype in df.dtypes.items():
                # Calcular longitud máxima para campos de texto
                max_length = None
                if dtype == 'object':
                    max_length = df[column_name].astype(str).str.len().max()
                    max_length = min(int(max_length * 1.5), 4000)  # +50% margen
                
                sql_type = self._infer_sql_type(dtype, max_length)
                
                # Escapar nombre de columna (por si tiene espacios o caracteres especiales)
                safe_column_name = f"[{column_name}]"
                column_definitions.append(f"{safe_column_name} {sql_type}")
                
                logger.info(f"   📊 {column_name}: {dtype} → {sql_type}")
            
            # Generar SQL de creación
            create_sql = f"""
            CREATE TABLE [{self.table}] (
                {','.join(column_definitions)}
            )
            """
            
            cursor = self.connection.cursor()
            cursor.execute(create_sql)
            self.connection.commit()
            cursor.close()
            
            logger.info(f"✅ Tabla '{self.table}' creada exitosamente")
            logger.info(f"   📋 Columnas: {len(column_definitions)}")
            
            return True
            
        except Exception as e:
            logger.error(f"❌ Error al crear tabla: {e}")
            return False
    
    def load_dataframe(self, df, mode='replace', batch_size=10000):
        """
        Carga DataFrame a SQL Server
        
        Args:
            df: DataFrame con los datos
            mode: 'replace' (reemplazar), 'append' (agregar), 'fail' (error si existe)
            batch_size: Número de filas por lote
            
        Returns:
            bool: True si la carga fue exitosa
        """
        if not self.engine:
            logger.error("❌ No hay engine de SQLAlchemy disponible")
            return False
        
        try:
            total_rows = len(df)
            logger.info(f"📤 Cargando datos a SQL Server...")
            logger.info(f"   📊 Total de filas: {total_rows:,}")
            logger.info(f"   📋 Columnas: {len(df.columns)}")
            logger.info(f"   🔄 Modo: {mode}")
            logger.info(f"   📦 Tamaño de lote: {batch_size:,}")
            
            # Cargar datos
            from tqdm import tqdm
            
            # Dividir en lotes para mostrar progreso
            num_batches = (total_rows // batch_size) + 1
            
            with tqdm(total=total_rows, desc="Insertando filas", unit="filas") as pbar:
                for i in range(0, total_rows, batch_size):
                    batch = df.iloc[i:i + batch_size]
                    
                    batch.to_sql(
                        self.table,
                        self.engine,
                        if_exists='append' if i > 0 else mode,
                        index=False,
                        method='multi',
                        chunksize=1000
                    )
                    
                    pbar.update(len(batch))
            
            logger.info(f"✅ Datos cargados exitosamente")
            logger.info(f"   📊 {total_rows:,} filas insertadas")
            
            return True
            
        except Exception as e:
            logger.error(f"❌ Error al cargar datos: {e}")
            import traceback
            logger.debug(traceback.format_exc())
            return False
    
    def get_row_count(self):
        """
        Obtiene el número de filas en la tabla
        
        Returns:
            int: Número de filas o None si hay error
        """
        if not self.connection:
            logger.error("❌ No hay conexión establecida")
            return None
        
        try:
            cursor = self.connection.cursor()
            cursor.execute(f"SELECT COUNT(*) FROM [{self.table}]")
            count = cursor.fetchone()[0]
            cursor.close()
            
            logger.info(f"📊 Tabla '{self.table}' contiene {count:,} filas")
            return count
            
        except Exception as e:
            logger.error(f"❌ Error al contar filas: {e}")
            return None
    
    def close(self):
        """Cierra las conexiones"""
        try:
            if self.connection:
                self.connection.close()
                logger.info("🔌 Conexión cerrada")
            
            if self.engine:
                self.engine.dispose()
                
        except Exception as e:
            logger.warning(f"⚠️  Error al cerrar conexión: {e}")


# ============================================================================
# FUNCIÓN DE CONVENIENCIA
# ============================================================================

def load_excel_to_sql(excel_path, server, database, table, 
                     use_windows_auth=True, user=None, password=None,
                     mode='replace', create_if_not_exists=True,
                     batch_size=10000):
    """
    Función simplificada para cargar Excel a SQL Server
    
    Args:
        excel_path: Ruta al archivo Excel
        server: Servidor SQL
        database: Base de datos
        table: Tabla destino
        use_windows_auth: True = Windows Auth
        user: Usuario SQL (si use_windows_auth=False)
        password: Contraseña SQL (si use_windows_auth=False)
        mode: 'replace', 'append', 'fail'
        create_if_not_exists: Crear tabla si no existe
        batch_size: Filas por lote
        
    Returns:
        bool: True si todo fue exitoso
    """
    try:
        # Leer Excel
        logger.info(f"📖 Leyendo archivo Excel: {excel_path}")
        df = pd.read_excel(excel_path, engine='openpyxl')
        
        logger.info(f"✅ Excel leído exitosamente")
        logger.info(f"   📊 Filas: {len(df):,}")
        logger.info(f"   📋 Columnas: {list(df.columns)}")
        
        # Conectar a SQL Server
        sql = SQLHandler(
            server=server,
            database=database,
            table=table,
            use_windows_auth=use_windows_auth,
            user=user,
            password=password
        )
        
        if not sql.connect():
            return False
        
        if not sql.test_connection():
            return False
        
        # Crear tabla si no existe
        if not sql.table_exists():
            if create_if_not_exists:
                if not sql.create_table_from_dataframe(df):
                    return False
            else:
                logger.error(f"❌ Tabla '{table}' no existe y create_if_not_exists=False")
                return False
        
        # Cargar datos
        if not sql.load_dataframe(df, mode=mode, batch_size=batch_size):
            return False
        
        # Verificar carga
        sql.get_row_count()
        
        # Cerrar conexión
        sql.close()
        
        logger.info("🎉 Proceso completado exitosamente!")
        return True
        
    except Exception as e:
        logger.error(f"❌ Error en el proceso: {e}")
        import traceback
        logger.debug(traceback.format_exc())
        return False


# ============================================================================
# TESTING
# ============================================================================

if __name__ == "__main__":
    # Configurar logging para testing
    logging.basicConfig(
        level=logging.INFO,
        format='[%(levelname)s] %(message)s'
    )
    
    print("\n" + "="*70)
    print("PRUEBA DE SQL SERVER HANDLER")
    print("="*70 + "\n")
    
    # Cargar configuración
    try:
        import config
        
        print("📋 Configuración actual:")
        print(f"   Servidor: {config.SQL_SERVER}")
        print(f"   Base de datos: {config.SQL_DATABASE}")
        print(f"   Tabla: {config.SQL_TABLE}")
        print(f"   Windows Auth: {config.SQL_USE_WINDOWS_AUTH}")
        print()
        
        # Crear handler
        sql = SQLHandler(
            server=config.SQL_SERVER,
            database=config.SQL_DATABASE,
            table=config.SQL_TABLE,
            use_windows_auth=config.SQL_USE_WINDOWS_AUTH,
            user=config.SQL_USER if not config.SQL_USE_WINDOWS_AUTH else None,
            password=config.SQL_PASSWORD if not config.SQL_USE_WINDOWS_AUTH else None
        )
        
        # Probar conexión
        if sql.connect():
            print("\n✅ Conexión exitosa!\n")
            
            # Probar query
            if sql.test_connection():
                print("\n✅ Query de prueba exitosa!")
            
            # Verificar si tabla existe
            sql.table_exists()
            
            # Cerrar
            sql.close()
            
            print("\n🎉 El módulo sql_handler.py está funcionando correctamente!")
        else:
            print("\n❌ Error al conectar con SQL Server")
            print("   Revisa los mensajes de error arriba")
    
    except ImportError:
        print("⚠️  No se encontró config.py")
        print("   Para testing completo, asegúrate de tener config.py configurado")
    
    except Exception as e:
        print(f"\n❌ Error inesperado: {e}")
        import traceback
        traceback.print_exc()