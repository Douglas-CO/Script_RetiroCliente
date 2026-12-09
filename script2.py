
import requests
import os
from datetime import datetime
from dotenv import load_dotenv

# Cargar variables de entorno
load_dotenv()

# Configuración
URL = "https://s360-backend.synergialabs.site/api/v1/cliente-retiro/recuperar-nap-puerto-retiros/"

TOKEN = os.getenv("API_TOKEN_2", "123")

headers = {
    "Authorization": "Token dcc3072b1e837edcedecc9944771428a4014ca1f",
    "Accept": "*/*",
}


def recuperar_nap_puertos():

    print("Iniciando recuperación de NAP y puertos...")

    try:
        response = requests.post(
            URL,
            headers=headers,
            timeout=120
        )
        response.raise_for_status()

        with open("recuperacion_nap_puertos.xlsx", "wb") as archivo:
            archivo.write(response.content)

        # Verificar que la petición fue exitosa
        response.raise_for_status()

        # Verificar que recibimos un Excel
        content_type = response.headers.get("Content-Type", "")

        if "spreadsheetml" not in content_type:
            print("La respuesta no parece ser un archivo Excel.")
            print(response.text[:1000])
            return

        # Nombre del archivo
        nombre_archivo = "recuperacion_nap_puertos.xlsx"

        # Guardar Excel
        with open(nombre_archivo, "wb") as archivo:
            archivo.write(response.content)

        # Leer estadísticas enviadas por el backend
        total = response.headers.get("X-Total-Procesados", "0")
        recuperados = response.headers.get("X-Recuperados", "0")
        no_recuperados = response.headers.get("X-No-Recuperados", "0")

        print("\nProceso finalizado correctamente.")
        print("-----------------------------------")
        print(f"Total procesados: {total}")
        print(f"Recuperados: {recuperados}")
        print(f"No recuperados: {no_recuperados}")
        print("-----------------------------------")
        print(f"Archivo generado: {os.path.abspath(nombre_archivo)}")

    except requests.exceptions.Timeout:
        print("Error: El servidor tardó demasiado en responder.")

    except requests.exceptions.HTTPError as e:
        print(f"Error HTTP: {e}")
        if response is not None:
            print(response.text[:1000])

    except requests.exceptions.RequestException as e:
        print(f"Error de conexión: {e}")

    except Exception as e:
        print(f"Error inesperado: {e}")


if __name__ == "__main__":
    recuperar_nap_puertos()
