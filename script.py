from datetime import datetime
import pandas as pd
import json, re, os
import requests
import openpyxl

from datetime import datetime
from openpyxl import Workbook
from dotenv import load_dotenv


# ==================================================
# CONFIGURACION
# ==================================================

load_dotenv()

URL = os.getenv("API_URL")
SAVE_URL = os.getenv("API_SAVE_URL")
TOKEN = os.getenv("API_TOKEN")
TOKEN_UAT = os.getenv("API_TOKEN_UAT")
PAGE_SIZE = int(os.getenv("PAGE_SIZE", 1))

ARCHIVO_JSON = "retiros.json"
ARCHIVO_EXCEL = "retiros.xlsx"

if not URL or not SAVE_URL or not TOKEN:
    raise ValueError(
        "Faltan API_URL, API_SAVE_URL o API_TOKEN en .env"
    )

# Endpoint de anulacion
ANULAR_URL = URL.rstrip("/") + "/anular/{id}/"

HEADERS = {
    "Authorization": TOKEN
}
HEADERS_UAT = {
    "Authorization": TOKEN_UAT
}
PARAMS = {
    "page": 1,
    "page_size": PAGE_SIZE,
    "estado_retiro_in": "CREADO,BODEGA",
    "filterByState": "false"
}

# Body para todas las anulaciones
BODY_ANULACION = {
    "motivo_reactivacion": 9
}

ARCHIVO_EXCEL_DEFINITIVO = "retiros_definitivos.xlsx"
ARCHIVO_REPORTE_CREACION = "reporte_creacion_retiros.xlsx"
ARCHIVO_JSON_DEFINITIVO = "retiros_definitivos.json"
ARCHIVO_FALLIDOS = "retiros_fallidos_anulacion.xlsx"

# ==================================================
# CAMPOS
# ==================================================

CAMPOS = [
    "id",
    "estado_retiro",
    "url_retiro",
    "entrega_equipos",
    "entrega_fuente",
    "observaciones",
    "descuento",
    "tipo_descuento",
    "subtotal",
    "total",
    "total_descuento",
    "fecha_creacion_retiro",
    "fecha_bodega",
    "linea_servicio",
    "motivo_retiro",
    "agencia",
    "user_create"
]

CAMPOS_FECHA = [
    "fecha_creacion_retiro",
    "fecha_bodega"
]


# ==================================================
# FUNCIONES AUXILIARES
# ==================================================

def cargar_retiros():

    if not os.path.exists(ARCHIVO_JSON):
        raise FileNotFoundError(
            "No existe retiros.json. Ejecuta primero la opcion 1."
        )

    with open(ARCHIVO_JSON, "r", encoding="utf-8") as archivo:
        retiros = json.load(archivo)

    if not isinstance(retiros, list):
        raise ValueError("El archivo JSON no contiene una lista.")

    return retiros

# ==================================================
# PASO 1: CONSULTAR RETIROS (GET)
# ==================================================

def paso_1_obtener_retiros():

    print("\nConsultando retiros...\n")

    PARAMS["page"] = 1

    response = requests.get(
        URL,
        headers=HEADERS,
        params=PARAMS,
        timeout=60
    )

    print("URL consultada:", response.url)

    response.raise_for_status()

    respuesta = response.json()

    if respuesta.get("status") != 200:
        raise Exception(
            f"Error en API: {respuesta.get('message')}"
        )

    data = respuesta["data"]

    items = data["items"]

    todos_los_retiros = []

    for item in items:

        retiro = {
            "id": item.get("id"),
            **{
                campo: item.get(campo)
                for campo in CAMPOS
            }
        }

        todos_los_retiros.append(retiro)

    if not todos_los_retiros:
        print("\nNo se encontraron retiros.")
        return

    with open(
        ARCHIVO_JSON,
        "w",
        encoding="utf-8"
    ) as archivo:

        json.dump(
            todos_los_retiros,
            archivo,
            ensure_ascii=False,
            indent=4
        )

    print("\nConsulta completada correctamente.")
    print("Página consultada: 1")
    print(f"Page size configurado: {PAGE_SIZE}")
    print(f"Total de retiros obtenidos: {len(todos_los_retiros)}")
    print(f"Archivo generado: {ARCHIVO_JSON}")

# ==================================================
# GENERAR EXCEL DE RETIROS FALLIDOS
# ==================================================


def generar_reporte_anulaciones(retiros_correctos, retiros_fallidos):
    archivo = "reporte_anulaciones.xlsx"

    # Columnas adicionales para la trazabilidad
    columnas_extra = [
        "resultado",
        "codigo_http",
        "motivo_utilizado",
        "motivo_error",
        "detalle_reintento",
        "fecha_intento"
    ]

    def preparar_dataframe(registros):
        df = pd.DataFrame(registros)

        for columna in columnas_extra:
            if columna not in df.columns:
                df[columna] = None

        return df

    df_correctos = preparar_dataframe(retiros_correctos)
    df_fallidos = preparar_dataframe(retiros_fallidos)

    with pd.ExcelWriter(archivo, engine="openpyxl") as writer:
        df_correctos.to_excel(
            writer,
            sheet_name="Anulaciones correctas",
            index=False
        )

        df_fallidos.to_excel(
            writer,
            sheet_name="Anulaciones fallidas",
            index=False
        )

    print(f"\nReporte generado correctamente: {archivo}")


# ==================================================
# PASO 2: ANULAR RETIROS (PATCH)
# ==================================================

def obtener_id_reconexion(mensaje):

    coincidencia = re.search(
        r"RECONEXION con (\d+)\s*días transcurridos",
        mensaje,
        re.IGNORECASE
    )

    if not coincidencia:
        return None

    dias = int(coincidencia.group(1))

    if 31 <= dias <= 60:
        return 11

    elif 61 <= dias <= 90:
        return 12

    elif dias >= 91:
        return 13

    return None


# ==================================================
# EJECUTAR ANULACION
# ==================================================


def ejecutar_anulacion(retiro_id, motivo_id):

    body = {
        "motivo_reactivacion": motivo_id
    }

    endpoint = ANULAR_URL.format(id=retiro_id)

    print("\n----------------------------------------")
    print(f"ENVIANDO PATCH - RETIRO {retiro_id}")
    print(f"MOTIVO ENVIADO: {motivo_id}")
    print(f"BODY ENVIADO: {body}")
    print("----------------------------------------")

    response = requests.patch(
        endpoint,
        headers=HEADERS,
        json=body,
        timeout=60
    )

    print(f"RESPUESTA HTTP: {response.status_code}")
    print(f"RESPUESTA API: {response.text}")

    try:
        respuesta = response.json()
    except ValueError:
        respuesta = {}

    if not response.ok:
        return (
            False,
            respuesta.get("status", response.status_code),
            respuesta.get("message", response.text)
        )

    if respuesta.get("status") not in (None, 200):
        return (
            False,
            respuesta.get("status"),
            respuesta.get("message", response.text)
        )

    return True, response.status_code, "Anulación exitosa"


# ==================================================
# PASO 2: ANULAR RETIROS
# ==================================================

def paso_2_anular_retiros():

    print("\n========================================")
    print("           ANULAR RETIROS")
    print("========================================")

    retiros = cargar_retiros()

    if not retiros:
        print("No existen retiros para anular.")
        return

    print(f"\nRetiros encontrados: {len(retiros)}")
    print(f"Motivo de reactivacion: {BODY_ANULACION['motivo_reactivacion']}")

    confirmar = input(
        "\nEscribe ANULAR para confirmar la operacion: "
    ).strip()

    if confirmar != "ANULAR":
        print("\nOperacion cancelada.")
        return

    exitosos = 0
    fallidos = 0
    retiros_correctos = []
    retiros_fallidos = []
    detalle_reintento = None

    print("\nIniciando anulaciones...\n")

    for indice, retiro in enumerate(retiros, start=1):

        retiro_id = retiro.get("id")

        motivo_utilizado = BODY_ANULACION["motivo_reactivacion"]

        # Validar ID
        if not retiro_id:

            mensaje_error = "El registro no tiene ID."

            print(
                f"[{indice}/{len(retiros)}] ERROR: {mensaje_error}"
            )

            registro_fallido = retiro.copy()

            registro_fallido.update({
                "codigo_http": None,
                "motivo_error": mensaje_error,
                "motivo_utilizado": None,
                "fecha_intento": datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                )
            })

            retiros_fallidos.append(registro_fallido)
            fallidos += 1

            continue

        try:

            # PRIMER INTENTO: ID ORIGINAL
            exito, codigo, mensaje = ejecutar_anulacion(
                retiro_id,
                motivo_utilizado
            )

            # SI FALLA, BUSCAR SI CORRESPONDE A RECONEXION
            if not exito:

                nuevo_id = obtener_id_reconexion(mensaje)

                if nuevo_id is not None:
                    detalle_reintento = mensaje

                    print(
                        f"[{indice}/{len(retiros)}] Retiro {retiro_id}: "
                        f"Reintentando con motivo ID {nuevo_id}..."
                    )

                    motivo_utilizado = nuevo_id
                    exito, codigo, mensaje = ejecutar_anulacion(
                        retiro_id,
                        motivo_utilizado
                    )

            # RESULTADO FINAL
            if exito:
                exitosos += 1
                registro_correcto = retiro.copy()
                registro_correcto.update({
                    "resultado": "ANULADO CORRECTAMENTE",
                    "codigo_http": codigo,
                    "motivo_utilizado": motivo_utilizado,
                    "motivo_error": None,
                    "detalle_reintento": detalle_reintento,
                    "fecha_intento": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                })
                retiros_correctos.append(registro_correcto)
                print(
                    f"[{indice}/{len(retiros)}] Retiro {retiro_id}: "
                    f"ANULADO (Motivo ID: {motivo_utilizado})"
                )

            else:

                fallidos += 1

                print(
                    f"[{indice}/{len(retiros)}] "
                    f"Retiro {retiro_id}: ERROR - {mensaje}"
                )

                registro_fallido = retiro.copy()

                registro_fallido.update({
                    "resultado": "ANULACIÓN FALLIDA",
                    "codigo_http": codigo,
                    "motivo_error": mensaje,
                    "motivo_utilizado": motivo_utilizado,
                    "detalle_reintento": detalle_reintento,
                    "fecha_intento": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                })

                retiros_fallidos.append(registro_fallido)

        except requests.exceptions.RequestException as e:

            fallidos += 1

            mensaje_error = str(e)

            codigo_http = (
                e.response.status_code
                if e.response is not None
                else None
            )

            print(
                f"[{indice}/{len(retiros)}] "
                f"Retiro {retiro_id}: ERROR - {mensaje_error}"
            )

            registro_fallido = retiro.copy()

            registro_fallido.update({
                "codigo_http": codigo_http,
                "motivo_error": mensaje_error,
                "motivo_utilizado": motivo_utilizado,
                "fecha_intento": datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                )
            })

            retiros_fallidos.append(registro_fallido)

    # GENERAR EXCEL DE FALLIDOS
    generar_reporte_anulaciones(retiros_correctos, retiros_fallidos)
    
    # RESUMEN
    print("\n========================================")
    print("         RESUMEN DE ANULACIONES")
    print("========================================")
    print(f"Total procesados: {len(retiros)}")
    print(f"Exitosos: {exitosos}")
    print(f"Fallidos: {fallidos}")
    print("========================================")




# ==================================================
# ENVIAR EXCEL AL BACKEND Y RECIBIR REPORTE
# ==================================================

def enviar_excel(archivo):

    print("\nEnviando Excel al servidor...")

    with open(archivo, "rb") as file:

        files = {
            "file": (
                os.path.basename(archivo),
                file,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        }

        response = requests.post(
            SAVE_URL,
            headers=HEADERS_UAT,
            files=files,
            timeout=180
        )

    print(f"Status HTTP: {response.status_code}")
    print("Respuesta del servidor:", response.text[:2000])
    response.raise_for_status()

    # Verificar que el backend devolvió un Excel
    content_type = response.headers.get("Content-Type", "")

    if "spreadsheetml" not in content_type:
        raise ValueError(
            "El backend no devolvió un archivo Excel. "
            f"Content-Type recibido: {content_type}. "
            f"Respuesta: {response.text[:500]}"
        )

    # Guardar reporte recibido
    with open(ARCHIVO_REPORTE_CREACION, "wb") as reporte:
        reporte.write(response.content)

    print("\nReporte de creacion recibido correctamente.")
    print(f"Archivo generado: {ARCHIVO_REPORTE_CREACION}")


# ==================================================
# GENERAR EXCEL
# ==================================================

def generar_excel(retiros, nombre_archivo=ARCHIVO_EXCEL):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Retiros"

    sheet.append(CAMPOS)

    for retiro in retiros:
        fila = []

        for campo in CAMPOS:
            valor = retiro.get(campo)

            if campo in CAMPOS_FECHA and valor:
                valor = datetime.fromisoformat(valor).replace(tzinfo=None)

            fila.append(valor)

        sheet.append(fila)

    workbook.save(nombre_archivo)
    workbook.close()
    print(f"\nExcel generado: {nombre_archivo}")
    return nombre_archivo

def obtener_retiros_definitivos():
    print("\nConsultando nuevamente los retiros anulados...\n")

    # 1. Cargar los retiros originales
    retiros_originales = cargar_retiros()

    originales_por_id = {
        str(retiro.get("id")): retiro
        for retiro in retiros_originales
    }

    ids_originales = set(originales_por_id.keys())
    ids_encontrados = set()
    retiros_definitivos = []

    # 2. Consultar las páginas necesarias
    pagina = 1

    while ids_encontrados != ids_originales:

        params_definitivos = PARAMS.copy()
        params_definitivos["page"] = pagina
        params_definitivos["estado_retiro_in"] = "ANULADO"

        response = requests.get(
            URL,
            headers=HEADERS,
            params=params_definitivos,
            timeout=60
        )

        print("URL consultada:", response.url)
        response.raise_for_status()

        respuesta = response.json()

        if respuesta.get("status") != 200:
            raise Exception(
                f"Error al consultar retiros anulados: "
                f"{respuesta.get('message')}"
            )

        data = respuesta["data"]
        items = data["items"]

        # Si la página viene vacía, no hay más resultados
        if not items:
            break

        for item in items:
            retiro_id = str(item.get("id"))

            # Ignorar retiros que no pertenecen a esta ejecución
            if retiro_id not in ids_originales:
                continue

            # Evitar duplicados
            if retiro_id in ids_encontrados:
                continue

            # 3. Recuperar el estado original
            retiro_original = originales_por_id[retiro_id]

            estado_original = str(
                retiro_original.get("estado_retiro", "")
            ).strip().upper()

            if estado_original not in ["CREADO", "BODEGA"]:
                raise ValueError(
                    f"El retiro {retiro_id} tiene un estado original "
                    f"inválido: {estado_original}"
                )

            # 4. Validar que el retiro consultado esté ANULADO
            estado_actual = str(
                item.get("estado_retiro", "")
            ).strip().upper()

            if estado_actual != "ANULADO":
                continue

            # 5. Construir registro definitivo
            retiro = {
                "id": item.get("id"),
                "estado_retiro": estado_actual,
                "estado_retiro_original": estado_original,
                **{
                    campo: item.get(campo)
                    for campo in CAMPOS
                    if campo not in ["id", "estado_retiro"]
                }
            }

            retiros_definitivos.append(retiro)
            ids_encontrados.add(retiro_id)

        print(
            f"Página {pagina}: "
            f"{len(ids_encontrados)} de {len(ids_originales)} "
            "retiros originales encontrados."
        )

        pagina += 1

    # 6. Verificar que todos hayan sido encontrados
    ids_faltantes = ids_originales - ids_encontrados

    if ids_faltantes:
        raise ValueError(
            "No se encontraron como ANULADOS estos retiros originales: "
            + ", ".join(sorted(ids_faltantes))
            + ". Verifica su estado en el backend."
        )

    # 7. Guardar JSON definitivo
    with open(
        ARCHIVO_JSON_DEFINITIVO,
        "w",
        encoding="utf-8"
    ) as archivo:
        json.dump(
            retiros_definitivos,
            archivo,
            ensure_ascii=False,
            indent=4
        )

    print(
        f"\nSe encontraron {len(retiros_definitivos)} "
        "retiros anulados correspondientes a esta ejecución."
    )
    print(f"Archivo generado: {ARCHIVO_JSON_DEFINITIVO}")

    return retiros_definitivos

def generar_excel_definitivo(retiros):
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Retiros"

    CAMPOS_EXCEL_DEFINITIVO = [
        "id",
        "estado_retiro",
        "estado_retiro_original",
        "url_retiro",
        "entrega_equipos",
        "entrega_fuente",
        "observaciones",
        "descuento",
        "tipo_descuento",
        "subtotal",
        "total",
        "total_descuento",
        "fecha_creacion_retiro",
        "fecha_bodega",
        "linea_servicio",
        "motivo_retiro",
        "agencia",
        "user_create"
    ]

    sheet.append(CAMPOS_EXCEL_DEFINITIVO)

    for retiro in retiros:
        sheet.append([
            retiro.get(campo)
            for campo in CAMPOS_EXCEL_DEFINITIVO
        ])

    wb.save(ARCHIVO_EXCEL_DEFINITIVO)

    print(f"Excel definitivo generado: {ARCHIVO_EXCEL_DEFINITIVO}")

# ==================================================
# PASO 3: CREAR RETIROS (EXCEL + POST)
# ==================================================

def paso_3_crear_retiros():

    print("\n========================================")
    print("       CREAR NUEVOS RETIROS")
    print("========================================")

    # 1. Consultar nuevamente los retiros
    retiros = obtener_retiros_definitivos()

    if not retiros:
        print("\nNo hay retiros anulados para procesar.")
        return

    print(f"\nRegistros encontrados: {len(retiros)}")

    # 2. Confirmar envío
    confirmar = input(
        "\nDeseas enviar estos registros al servidor? (s/n): "
    ).strip().lower()

    if confirmar != "s":
        print("\nOperacion cancelada.")
        return

    # 3. Generar Excel definitivo
    archivo_excel = generar_excel(
        retiros,
        ARCHIVO_EXCEL_DEFINITIVO
    )

    # 4. Enviar Excel y recibir reporte
    enviar_excel(archivo_excel)



# ==================================================
# MENU PRINCIPAL
# ==================================================

def menu():

    while True:

        print("\n")
        print("=" * 50)
        print("          S360 - GESTION DE RETIROS")
        print("=" * 50)

        print("  1. Consultar retiros (GET)")
        print("  2. Anular retiros (PATCH)")
        print("  3. Crear retiros (EXCEL + POST)")
        print("  0. Salir")

        print("=" * 50)

        opcion = input(
            "\nSelecciona una opcion: "
        ).strip()

        try:

            if opcion == "1":

                paso_1_obtener_retiros()

            elif opcion == "2":

                paso_2_anular_retiros()

            elif opcion == "3":
                print("\n========================================")
                print("       CREAR NUEVOS RETIROS")
                print("========================================")
                retiros_definitivos = obtener_retiros_definitivos()
                generar_excel_definitivo(retiros_definitivos)

                enviar_excel(ARCHIVO_EXCEL_DEFINITIVO)

            elif opcion == "0":

                print("\nSaliendo del sistema...")
                break

            else:

                print("\nOpcion no valida.")

        except requests.exceptions.RequestException as e:

            print(f"\nError de comunicacion con el servidor: {e}")

        except Exception as e:

            print(f"\nError: {e}")


# ==================================================
# EJECUCION
# ==================================================

if __name__ == "__main__":

    menu()
