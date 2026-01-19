"""
============================================================================
MÓDULO: GOOGLE DRIVE HANDLER
============================================================================
Maneja la autenticación y descarga de archivos desde Google Drive
Fecha: Enero 2026
Autor: Sistema automatizado Excel → SQL Server
"""

import os
import io
import logging
from pathlib import Path
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from googleapiclient.errors import HttpError

# Configuración de logging
logger = logging.getLogger(__name__)

# Scopes necesarios para descargar archivos
SCOPES = ['https://www.googleapis.com/auth/drive']


class DriveHandler:
    """Maneja operaciones con Google Drive"""
    
    def __init__(self, credentials_file='credentials.json', token_file='token.json'):
        """
        Inicializa el handler de Google Drive
        
        Args:
            credentials_file: Ruta al archivo de credenciales OAuth
            token_file: Ruta donde se guardará el token de acceso
        """
        self.credentials_file = Path(credentials_file)
        self.token_file = Path(token_file)
        self.service = None
        self.creds = None
        
    def authenticate(self):
        """
        Autentica con Google Drive usando OAuth 2.0
        
        Returns:
            bool: True si la autenticación fue exitosa
        """
        logger.info("🔐 Iniciando autenticación con Google Drive...")
        
        # Verificar que existe credentials.json
        if not self.credentials_file.exists():
            logger.error(f"❌ No se encontró {self.credentials_file}")
            logger.error("   Descarga credentials.json desde Google Cloud Console")
            logger.error("   https://console.cloud.google.com/apis/credentials")
            return False
        
        # Cargar token si existe
        if self.token_file.exists():
            logger.info("✅ Token encontrado, cargando credenciales guardadas...")
            try:
                self.creds = Credentials.from_authorized_user_file(
                    str(self.token_file), SCOPES
                )
            except Exception as e:
                logger.warning(f"⚠️  Error al cargar token: {e}")
                logger.info("   Se creará un nuevo token...")
                self.creds = None
        
        # Si no hay credenciales válidas, autenticar
        if not self.creds or not self.creds.valid:
            if self.creds and self.creds.expired and self.creds.refresh_token:
                logger.info("🔄 Token expirado, refrescando...")
                try:
                    self.creds.refresh(Request())
                    logger.info("✅ Token refrescado correctamente")
                except Exception as e:
                    logger.warning(f"⚠️  No se pudo refrescar token: {e}")
                    logger.info("   Iniciando nueva autenticación...")
                    self.creds = None
            
            if not self.creds:
                logger.info("🌐 Abriendo navegador para autenticación...")
                logger.info("   ➡️  Inicia sesión con tu cuenta de Google")
                logger.info("   ➡️  Acepta los permisos solicitados")
                logger.info("   ➡️  Puedes cerrar el navegador después")
                
                try:
                    flow = InstalledAppFlow.from_client_secrets_file(
                        str(self.credentials_file), SCOPES
                    )
                    self.creds = flow.run_local_server(port=0)
                except Exception as e:
                    logger.error(f"❌ Error en autenticación OAuth: {e}")
                    return False
            
            # Guardar credenciales para próxima vez
            logger.info("💾 Guardando token para futuras sesiones...")
            try:
                with open(self.token_file, 'w') as token:
                    token.write(self.creds.to_json())
                logger.info(f"✅ Token guardado en: {self.token_file}")
            except Exception as e:
                logger.warning(f"⚠️  No se pudo guardar token: {e}")
        
        # Crear servicio de Drive
        try:
            self.service = build('drive', 'v3', credentials=self.creds)
            logger.info("✅ Autenticación exitosa con Google Drive")
            return True
        except Exception as e:
            logger.error(f"❌ Error al crear servicio de Drive: {e}")
            return False
    
    def get_file_metadata(self, file_id):
        """
        Obtiene metadatos de un archivo en Drive
        
        Args:
            file_id: ID del archivo en Google Drive
            
        Returns:
            dict: Metadatos del archivo o None si hay error
        """
        if not self.service:
            logger.error("❌ No hay servicio de Drive disponible")
            logger.error("   Ejecuta authenticate() primero")
            return None
        
        try:
            logger.debug(f"🔍 Obteniendo metadatos del archivo {file_id}...")
            file = self.service.files().get(
                fileId=file_id,
                fields='id, name, mimeType, size, modifiedTime, owners'
            ).execute()
            
            # Información del archivo
            file_name = file.get('name', 'Sin nombre')
            mime_type = file.get('mimeType', 'Desconocido')
            size = int(file.get('size', 0)) / 1024 if 'size' in file else 0
            modified = file.get('modifiedTime', 'Desconocido')
            
            logger.info(f"📄 Archivo encontrado: {file_name}")
            logger.info(f"   📌 Tipo: {mime_type}")
            if size > 0:
                logger.info(f"   📊 Tamaño: {size:.2f} KB")
            logger.info(f"   🕐 Modificado: {modified}")
            
            return file
        
        except HttpError as error:
            if error.resp.status == 404:
                logger.error(f"❌ Archivo {file_id} no encontrado en Google Drive")
                logger.error("   Verifica que el File ID sea correcto")
                logger.error("   Verifica que tengas acceso al archivo")
            elif error.resp.status == 403:
                logger.error(f"❌ No tienes permisos para acceder al archivo {file_id}")
                logger.error("   Solicita acceso al propietario del archivo")
            else:
                logger.error(f"❌ Error HTTP {error.resp.status}: {error}")
            return None
        except Exception as e:
            logger.error(f"❌ Error inesperado al obtener metadatos: {e}")
            return None
    
    def download_file(self, file_id, destination_path, export_format=None):
        """
        Descarga un archivo de Google Drive
        
        Args:
            file_id: ID del archivo en Google Drive
            destination_path: Ruta donde guardar el archivo
            export_format: Formato de exportación para Google Docs/Sheets (opcional)
        
        Returns:
            str: Ruta del archivo descargado o None si hay error
        """
        if not self.service:
            logger.error("❌ No hay servicio de Drive disponible")
            logger.error("   Ejecuta authenticate() primero")
            return None
        
        try:
            # Obtener metadatos primero
            file_metadata = self.get_file_metadata(file_id)
            if not file_metadata:
                return None
            
            mime_type = file_metadata.get('mimeType')
            file_name = file_metadata.get('name')
            
            # Crear directorio destino si no existe
            dest_path = Path(destination_path)
            dest_path.parent.mkdir(parents=True, exist_ok=True)
            
            logger.info(f"📥 Descargando: {file_name}")
            
            # Determinar método de descarga según tipo MIME
            if mime_type == 'application/vnd.google-apps.spreadsheet':
                # Google Sheets → Exportar como Excel
                logger.info("   🔄 Detectado Google Sheets, exportando como Excel (.xlsx)...")
                request = self.service.files().export_media(
                    fileId=file_id,
                    mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                )
                # Asegurar extensión .xlsx
                if not str(dest_path).endswith('.xlsx'):
                    dest_path = dest_path.with_suffix('.xlsx')
            
            elif mime_type == 'application/vnd.google-apps.document':
                # Google Docs → Exportar como Word
                logger.info("   🔄 Detectado Google Docs, exportando como Word (.docx)...")
                request = self.service.files().export_media(
                    fileId=file_id,
                    mimeType='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                )
                if not str(dest_path).endswith('.docx'):
                    dest_path = dest_path.with_suffix('.docx')
            
            elif mime_type.startswith('application/vnd.google-apps'):
                # Otro tipo de Google Apps (no soportado directamente)
                logger.error(f"❌ Tipo de archivo Google Apps no soportado: {mime_type}")
                logger.error("   Solo se soportan Google Sheets y Google Docs")
                return None
            
            else:
                # Archivo normal → Descargar directamente
                logger.info(f"   📦 Descargando archivo binario...")
                request = self.service.files().get_media(fileId=file_id)
            
            # Descargar el archivo
            fh = io.BytesIO()
            downloader = MediaIoBaseDownload(fh, request)
            
            done = False
            last_progress = 0
            
            while not done:
                status, done = downloader.next_chunk()
                if status:
                    progress = int(status.progress() * 100)
                    # Solo mostrar progreso si cambió significativamente
                    if progress - last_progress >= 10 or done:
                        logger.info(f"   ⏳ Progreso: {progress}%")
                        last_progress = progress
            
            # Guardar archivo en disco
            logger.info(f"   💾 Guardando archivo en: {dest_path}")
            with open(dest_path, 'wb') as f:
                f.write(fh.getvalue())
            
            # Verificar que el archivo se guardó correctamente
            if dest_path.exists():
                file_size = dest_path.stat().st_size / 1024
                logger.info(f"✅ Archivo descargado exitosamente")
                logger.info(f"   📂 Ubicación: {dest_path}")
                logger.info(f"   📊 Tamaño: {file_size:.2f} KB")
                return str(dest_path)
            else:
                logger.error(f"❌ El archivo no se guardó correctamente")
                return None
        
        except HttpError as error:
            logger.error(f"❌ Error HTTP al descargar: {error}")
            if error.resp.status == 403:
                logger.error("   No tienes permisos para descargar este archivo")
            return None
        except Exception as e:
            logger.error(f"❌ Error inesperado al descargar archivo: {e}")
            import traceback
            logger.debug(traceback.format_exc())
            return None
    
    def list_files(self, max_results=10, query=None):
        """
        Lista archivos en Google Drive (útil para debugging)
        
        Args:
            max_results: Número máximo de archivos a listar
            query: Filtro de búsqueda (ej: "name contains 'Cola'")
            
        Returns:
            list: Lista de archivos o lista vacía si hay error
        """
        if not self.service:
            logger.error("❌ No hay servicio de Drive disponible")
            return []
        
        try:
            params = {
                'pageSize': max_results,
                'fields': 'files(id, name, mimeType, modifiedTime)'
            }
            
            if query:
                params['q'] = query
            
            results = self.service.files().list(**params).execute()
            files = results.get('files', [])
            
            if not files:
                logger.info("📂 No se encontraron archivos")
            else:
                logger.info(f"📂 Archivos encontrados ({len(files)}):")
                for idx, file in enumerate(files, 1):
                    logger.info(f"   {idx}. {file['name']}")
                    logger.info(f"      ID: {file['id']}")
                    logger.info(f"      Tipo: {file.get('mimeType', 'N/A')}")
            
            return files
        
        except Exception as e:
            logger.error(f"❌ Error al listar archivos: {e}")
            return []


# ============================================================================
# FUNCIONES DE CONVENIENCIA PARA USAR DESDE OTROS MÓDULOS
# ============================================================================

def download_from_drive(file_id, destination_path, credentials_file='credentials.json', 
                       token_file='token.json'):
    """
    Función simplificada para descargar archivo de Drive
    
    Args:
        file_id: ID del archivo en Google Drive (o URL completa)
        destination_path: Ruta donde guardar el archivo
        credentials_file: Ruta a credentials.json
        token_file: Ruta a token.json
    
    Returns:
        str: Ruta del archivo descargado o None si falla
    """
    # Extraer File ID si es una URL
    from config import extract_drive_file_id
    file_id = extract_drive_file_id(file_id)
    
    handler = DriveHandler(credentials_file, token_file)
    
    if not handler.authenticate():
        return None
    
    return handler.download_file(file_id, destination_path)


def download_from_config():
    """
    Descarga archivo usando configuración de config.py
    
    Returns:
        str: Ruta del archivo descargado o None si falla
    """
    import config
    
    if not config.GOOGLE_DRIVE_ENABLED:
        logger.error("❌ Google Drive está deshabilitado en config.py")
        return None
    
    file_id = config.get_drive_file_id()
    
    if not file_id:
        logger.error("❌ No se configuró DRIVE_FILE_ID en config.py")
        return None
    
    # Generar nombre de archivo basado en el ID
    destination = config.TEMP_DOWNLOAD_PATH / f"drive_file_{file_id}.xlsx"
    
    return download_from_drive(
        file_id=file_id,
        destination_path=destination,
        credentials_file=config.CREDENTIALS_FILE,
        token_file=config.TOKEN_FILE
    )


# ============================================================================
# TESTING - Ejecutar directamente este archivo para probar
# ============================================================================

if __name__ == "__main__":
    # Configurar logging para testing
    logging.basicConfig(
        level=logging.INFO,
        format='[%(levelname)s] %(message)s'
    )
    
    print("\n" + "="*70)
    print("PRUEBA DE GOOGLE DRIVE HANDLER")
    print("="*70 + "\n")
    
    # Probar con configuración de config.py
    try:
        import config
        
        print("📋 Configuración actual:")
        print(f"   Google Drive: {'✅ Habilitado' if config.GOOGLE_DRIVE_ENABLED else '❌ Deshabilitado'}")
        print(f"   File ID: {config.get_drive_file_id()}")
        print(f"   credentials.json: {'✅ Encontrado' if config.CREDENTIALS_FILE.exists() else '❌ No encontrado'}")
        print(f"   token.json: {'✅ Encontrado' if config.TOKEN_FILE.exists() else '⚠️  Se creará'}")
        print()
        
        if not config.GOOGLE_DRIVE_ENABLED:
            print("⚠️  Google Drive está deshabilitado en config.py")
            print("   Cambia GOOGLE_DRIVE_ENABLED = True para continuar")
            exit(0)
        
        # Crear handler con configuración
        handler = DriveHandler(
            credentials_file=config.CREDENTIALS_FILE,
            token_file=config.TOKEN_FILE
        )
        
        # Autenticar
        if handler.authenticate():
            print("\n✅ Autenticación exitosa!\n")
            
            # Listar primeros 5 archivos
            print("📂 Listando tus primeros 5 archivos en Drive:")
            print("-" * 70)
            handler.list_files(max_results=5)
            
            # Probar descarga del archivo configurado
            print("\n" + "="*70)
            print("🧪 PRUEBA DE DESCARGA")
            print("="*70 + "\n")
            
            file_id = config.get_drive_file_id()
            destination = config.TEMP_DOWNLOAD_PATH / "test_download.xlsx"
            
            print(f"📥 Descargando archivo: {file_id}")
            print(f"📂 Destino: {destination}\n")
            
            downloaded_file = handler.download_file(file_id, destination)
            
            if downloaded_file:
                print(f"\n✅ ÉXITO: Archivo descargado en {downloaded_file}")
                print("\n🎉 El módulo drive_handler.py está funcionando correctamente!")
            else:
                print("\n❌ ERROR: No se pudo descargar el archivo")
                print("   Revisa los mensajes de error arriba")
        else:
            print("\n❌ Error en autenticación")
            print("   Verifica que credentials.json esté en la carpeta correcta")
    
    except ImportError:
        print("⚠️  No se encontró config.py")
        print("   Creando handler con valores por defecto...\n")
        
        handler = DriveHandler()
        
        if handler.authenticate():
            print("\n✅ Autenticación exitosa!\n")
            handler.list_files(max_results=5)
        else:
            print("\n❌ Error en autenticación\n")
    
    except Exception as e:
        print(f"\n❌ Error inesperado: {e}")
        import traceback
        traceback.print_exc()