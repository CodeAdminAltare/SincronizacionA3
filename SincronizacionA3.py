import requests
import os
from urllib.parse import quote
from datetime import datetime
import configparser
import shutil
import paramiko
import logging
from datetime import datetime
from configparser  import ConfigParser
from pathlib import Path
config = ConfigParser()
config.read("config.ini")

# Configuración
TENANT_ID = config.get('AZURE','TENANT_ID')
CLIENT_ID = config.get('AZURE','CLIENT_ID')
CLIENT_SECRET = config.get('AZURE','CLIENT_SECRET')
SITE_NAME = config.get('SHAREPOINT','SITE_NAME')
FOLDER_SINCRO = config.get('LOCAL','FOLDER_SINCRO')
LOG_FILE = config.get('LOCAL','LOG_FILE')
ORIGEN =Path( config.get('LOCAL', 'FOLDER_SINCRO'))
DESTINOS_COMPARTIDOS= config.get('RUTAS','DESTINOS_COMPARTIDOS')
CONFIGS_SFTP= config.get('SFTP','CONFIGS_SFTP')

# Configuración de logging para extracción de archivos de Sharepoint
def setup_logging():
    """Configura el sistema de logging"""
    if not os.path.exists(LOG_FILE):
        with open(LOG_FILE, 'w') as f:
            f.write("Fecha,Hora,NombreArchivo,Estado\n")

# Configuración de logging para transferencia de archivos
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M',
    filename='file_transfer.log'
)

def log_action(file_name, status):
    """Registra una acción en el log"""
    now = datetime.now()
    timestamp = now.strftime("%Y-%m-%d,%H:%M")
    with open(LOG_FILE, 'a') as f:
        f.write(f"{timestamp},{file_name},{status}\n")

def get_access_token():
    """Obtiene el token de acceso de Azure AD"""
    token_url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
    
    headers = {
        "Content-Type": "application/x-www-form-urlencoded"
    }
    
    data = {
        "grant_type": "client_credentials",
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope": "https://graph.microsoft.com/.default"
    }
    
    try:
        response = requests.post(token_url, headers=headers, data=data)
        response.raise_for_status()
        return response.json()["access_token"]
    except requests.exceptions.RequestException as e:
        print(f"Error al obtener token: {str(e)}")
        log_action("Sistema", f"Error de autenticación: {str(e)}")
        return None

def get_drive_id(access_token, site_name):
    """Obtiene el ID del drive principal del sitio de SharePoint"""
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }
    
    try:
        search_url = f"https://graph.microsoft.com/v1.0/sites?search={quote(site_name)}"
        response = requests.get(search_url, headers=headers)
        response.raise_for_status()
        
        sites = response.json().get('value', [])
        if not sites:
            print(f"No se encontró el sitio con nombre: {site_name}")
            return None
        
        site_id = sites[0]['id']
        drives_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
        response = requests.get(drives_url, headers=headers)
        response.raise_for_status()
        
        drives = response.json().get('value', [])
        if not drives:
            print("No se encontraron drives en el sitio")
            return None
        
        return drives[0]['id']
    
    except requests.exceptions.RequestException as e:
        print(f"Error al obtener drive ID: {str(e)}")
        log_action("Sistema", f"Error al obtener drive ID: {str(e)}")
        return None

def delete_file(access_token, drive_id, file_path, file_name):
    """Elimina un archivo en SharePoint"""
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }
    
    encoded_path = quote(file_path)
    delete_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{encoded_path}"
    
    try:
        response = requests.delete(delete_url, headers=headers)
        response.raise_for_status()
        print(f"✓ Archivo {file_name} eliminado de SharePoint")
        log_action(file_name, "Eliminado exitosamente")
        return True
    except requests.exceptions.RequestException as e:
        error_msg = f"✗ Error al eliminar {file_name}: {str(e)}"
        print(error_msg)
        log_action(file_name, f"Error al eliminar: {str(e)}")
        return False

def delete_files():
    """Descarga archivos y los elimina de SharePoint tras descarga exitosa"""
    setup_logging()
    os.makedirs(FOLDER_SINCRO, exist_ok=True)
    
    print("Obteniendo token de acceso...")
    access_token = get_access_token()
    if not access_token:
        return
    
    print(f"Buscando ID del drive para el sitio: {SITE_NAME}...")
    drive_id = get_drive_id(access_token, SITE_NAME)
    if not drive_id:
        return
    
    sharepoint_api_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{SITE_NAME}:/children"
    print(f"URL construida: {sharepoint_api_url}")
    
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }
    
    try:
        print("Obteniendo lista de archivos desde SharePoint...")
        response = requests.get(sharepoint_api_url, headers=headers)
        response.raise_for_status()
        
        files = [item for item in response.json()["value"] if "file" in item]
        
        if not files:
            log_action('',f"No se encontraron archivos en la {sharepoint_api_url}.")
            success = False
        
        print(f"Encontrados {len(files)} archivos para procesar...")
        success = True
        for file in files:
            file_name = file["name"]
            file_path = os.path.join(FOLDER_SINCRO, file_name)
            sharepoint_path = f"{SITE_NAME}/{file_name}"
            
            print(f"\nProcesando: {file_name}")
            
            # Descargar archivo
            download_url = file["@microsoft.graph.downloadUrl"]
            try:                
                # Eliminar de SharePoint
                print("Eliminando de SharePoint...", end=" ")
                delete_file(access_token, drive_id, sharepoint_path, file_name)
                
            except Exception as e:
                error_msg = f"✗ Error procesando {file_name}: {str(e)}"
                print(error_msg)
                log_action(file_name, f"Error en proceso: {str(e)}")        
                success = False
        print(f"Registro de operaciones en: {LOG_FILE}")
        return success
    except requests.exceptions.RequestException as e:
        error_msg = f"Error al comunicarse con SharePoint: {str(e)}"
        print(error_msg)
        log_action("Sistema", error_msg)


def download_files():
    """Descarga archivos y los elimina de SharePoint tras descarga exitosa"""
    setup_logging()
    os.makedirs(FOLDER_SINCRO, exist_ok=True)
    
    print("Obteniendo token de acceso...")
    access_token = get_access_token()
    if not access_token:
        return
    
    print(f"Buscando ID del drive para el sitio: {SITE_NAME}...")
    drive_id = get_drive_id(access_token, SITE_NAME)
    if not drive_id:
        return
    
    sharepoint_api_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{SITE_NAME}:/children"
    print(f"URL construida: {sharepoint_api_url}")
    
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }
    
    try:
        print("Obteniendo lista de archivos desde SharePoint...")
        response = requests.get(sharepoint_api_url, headers=headers)
        response.raise_for_status()
        
        files = [item for item in response.json()["value"] if "file" in item]
        
        if not files:
            log_action('',f"No se encontraron archivos en {sharepoint_api_url}.")
            logging.info(f"No se encontraron archivos en {sharepoint_api_url}.")
            return
        
        print(f"Encontrados {len(files)} archivos para procesar...")
        success = True
        for file in files:
            file_name = file["name"]
            file_path = os.path.join(FOLDER_SINCRO, file_name)
            sharepoint_path = f"{SITE_NAME}/{file_name}"
            
            print(f"\nProcesando: {file_name}")
            
            # Descargar archivo
            download_url = file["@microsoft.graph.downloadUrl"]
            try:
                # Descargar
                print("Descargando...", end=" ")
                file_response = requests.get(download_url, stream=True)
                file_response.raise_for_status()
                
                with open(file_path, "wb") as f:
                    for chunk in file_response.iter_content(chunk_size=8192):
                        if chunk:
                            f.write(chunk)
                
                print("✓ Descarga exitosa")
                log_action(file_name, "Descargado exitosamente")
             
                # # Eliminar de SharePoint
                # print("Eliminando de SharePoint...", end=" ")
                # delete_file(access_token, drive_id, sharepoint_path, file_name)
                
            except Exception as e:
                error_msg = f"✗ Error procesando {file_name}: {str(e)}"
                print(error_msg)
                log_action(file_name, f"Error en proceso: {str(e)}")
                logging.error(f"Se produjo un error al descargar el fichero {file_name}.")
                success = False
        
        print(f"\nProceso completado. Archivos guardados en: {FOLDER_SINCRO}")
        print(f"Registro de operaciones en: {LOG_FILE}")
        return success
    except requests.exceptions.RequestException as e:
        error_msg = f"Error al comunicarse con SharePoint: {str(e)}"
        print(error_msg)
        log_action("Sistema", error_msg)
        logging.error(f"Error: {e.strerror}")
def copiar_a_carpeta_compartida():
    """Copia archivos a la carpeta compartida"""

    bloques = DESTINOS_COMPARTIDOS.split('];[')
    lista_bloques= []
    for bloque in bloques:
        bloque_limpio= bloque.replace('[','').replace(']','')
        lista_bloques.append(bloque_limpio)
    
    resultado_general= True

    for objeto in lista_bloques:
        ruta_part, patron_part = objeto.split('|')
        DESTINO_COMPARTIDO=Path(ruta_part.replace('RUTA=',''))
        patron_valido= patron_part.replace('PATRON=','')
        try:
            if not DESTINO_COMPARTIDO.exists():
                DESTINO_COMPARTIDO.mkdir(parents=True)
                logging.info(f"Carpeta {DESTINO_COMPARTIDO} creada")
            
            
            archivos_copiados = 0

            for archivo in ORIGEN.glob(patron_valido):
                if archivo.is_file():
                    destino = DESTINO_COMPARTIDO / archivo.name
                    shutil.copy2(archivo, destino)
                    logging.info(f"Copiado {archivo.name} a {destino}")
                    archivos_copiados += 1

            if archivos_copiados == 0:
                logging.warning(f"No se encontraron archivos con el patrón {patron_valido}")
                
        except Exception as e:
            logging.error(f"Error al copiar en {destino}: {str(e)}")
            resultado_general = False
    return resultado_general
    
def subir_a_sftp():
    """
    Sube archivos al servidor SFTP (reemplazo seguro de FTP)
    """
    bloques = CONFIGS_SFTP.split('];[')
    lista_bloques= []
    for bloque in bloques:
        bloque_limpio= bloque.replace('[','').replace(']','')
        lista_bloques.append(bloque_limpio)
    
    resultado_general= True

    for objeto in lista_bloques:
        host_part, port_part,user_part,password_part,carpeta_remota_part,patron_ftp_part = objeto.split('|')
        HOST=host_part.replace('HOST=','')
        PORT=int(port_part.replace('PORT=',''))
        USER=user_part.replace('USER=','')
        PASSWORD=password_part.replace('PASSWORD=','')
        CARPETA_REMOTA=carpeta_remota_part.replace('CARPETA_REMOTA=','')


        patron_valido= patron_ftp_part.replace('PATRON_FTP=','')
        try:
            # Configurar el cliente SSH/SFTP
            transport = paramiko.Transport((HOST, PORT))
            transport.connect(username=USER, password=PASSWORD)
            sftp = paramiko.SFTPClient.from_transport(transport)

            # Cambiar al directorio remoto si existe
            try:
                sftp.chdir(str(CARPETA_REMOTA))
            except IOError:
                logging.error(f"Carpeta remota {CARPETA_REMOTA} no existe en el servidor")
                return False
            
            
            archivos_copiados = 0

            # Subir archivos
            for archivo in ORIGEN.glob(patron_valido):
                if archivo.is_file():
                    remote_path = f"{CARPETA_REMOTA}/{archivo.name}"
                    sftp.put(str(archivo), remote_path)
                    logging.info(f"Subido {archivo.name} a {USER}@{remote_path}")
                    archivos_copiados += 1
            if archivos_copiados == 0:
                logging.warning(f"No se encontraron archivos con el patrón {patron_valido}")  
                
            # Cerrar conexión
            sftp.close()
            transport.close()
            
        except Exception as e:
            logging.error(f"Error en SFTP: {str(e)}")
            if 'sftp' in locals():
                sftp.close()
            if 'transport' in locals():
                transport.close()
            resultado_general= False
    return resultado_general

def borrar_temp():
    carpeta = Path(FOLDER_SINCRO)
    success= True
    if not carpeta.is_dir():
        logging.error(f"{carpeta} no es un directorio válido")
        success = False
    
    for archivo in carpeta.glob('*'):
        if archivo.is_file():
            try:
                archivo.unlink()
            except Exception as e:
                print(f"Error al eliminar {archivo.name}: {str(e)}")
                success = False
    return success

def main():      
    logging.info("Iniciando proceso de transferencia de archivos")
    
    # Paso 1: Descargar archivos de SharePoint
    if not download_files():
        log_action('',"No se realizó la descarga de archivos. Abortando proceso.")
        return
    
    logging.info("Descarga de archivos completada exitosamente")
    
    # Paso 2: Copiar a carpeta compartida
    if not copiar_a_carpeta_compartida():
        logging.error("Falló la copia a carpeta compartida. Abortando proceso.")
        return
    
    logging.info("Copia a carpeta compartida completada exitosamente")
    
    # Paso 3: Subir a SFTP
    if not subir_a_sftp():
        logging.error("Falló la subida a SFTP")
        return
    
    logging.info("Subida a SFTP completada exitosamente")
    logging.info("Proceso de transferencia finalizado completamente")

    #Paso 4
    if not delete_files():
        log_action('',"Falló la eliminación de archivos de SharePoint. Continuando con el proceso.")
        return
    log_action('','Eliminación completada con éxito')
        # Continuamos aunque falle la eliminación
    if not borrar_temp():
        logging.error(f'Fallo al vaciar carpeta temporal {FOLDER_SINCRO}')
        return
    logging.info('Carpeta temporal vaciada con éxito')
    logging.info('Proceso finalizado')
if __name__ == "__main__":
    main()