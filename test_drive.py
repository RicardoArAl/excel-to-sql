from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build

# Cargar el token que acabas de crear
creds = Credentials.from_authorized_user_file('token.json')
service = build('drive', 'v3', credentials=creds)

# Intentar listar TODOS los archivos (sin límite)
print("🔍 Buscando archivos en Drive...\n")

try:
    # Sin query, debería mostrar TODOS los archivos
    results = service.files().list(
        pageSize=100,
        fields="files(id, name, mimeType, owners, permissions)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True
    ).execute()
    
    files = results.get('files', [])
    
    print(f"📊 Total de archivos encontrados: {len(files)}\n")
    
    if files:
        for i, file in enumerate(files[:10], 1):
            print(f"{i}. {file['name']}")
            print(f"   ID: {file['id']}")
            print(f"   Tipo: {file.get('mimeType', 'N/A')}")
            owners = file.get('owners', [{}])
            if owners:
                print(f"   Dueño: {owners[0].get('emailAddress', 'N/A')}")
            print()
    else:
        print("❌ No se encontró NINGÚN archivo")
        print("\n🔍 Posibles causas:")
        print("1. Estás autenticado con una cuenta diferente a la que tiene los archivos")
        print("2. Los archivos están en un Drive compartido (Shared Drive)")
        print("3. El proyecto de Google Cloud no tiene los permisos correctos")
        
        # Verificar info del usuario
        print("\n📧 Verificando cuenta autenticada:")
        about = service.about().get(fields="user").execute()
        user = about.get('user', {})
        print(f"   Email: {user.get('emailAddress', 'Desconocido')}")
        print(f"   Nombre: {user.get('displayName', 'Desconocido')}")

except Exception as e:
    print(f"❌ Error: {e}")
    import traceback
    traceback.print_exc()