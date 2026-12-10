
import os
import time
import requests
import pandas as pd

# ==========================================
# CONFIGURACION
# ==========================================

ARCHIVO = "recuperacion_nap_puertos.xlsx"
ARCHIVO_SALIDA = "recuperacion_nap_puertos__complete.xlsx"

URL_API = "https://s360-backend.yiga5.com/api/v1/cliente-retiro/"

# Autenticacion
TOKEN = "294cf1298ad27dc65f0801fbdd05779177df4355"

HEADERS = {
    "Authorization": f"Token {TOKEN}"
}

# Produccion
TAMANO_LOTE = 10
ESPERA_ENTRE_GETS = 5
TIMEOUT = 30
GUARDAR_CADA_LOTES = 5
MAX_REINTENTOS = 3
PAGE_SIZE = 10

COLUMNAS = [
    "NOMBRE DE CLIENTE",
    "IDENTIFICACION DEL CLIENTE",
    "LINEA_SERVICIO"
]

COLUMNA_ESTADO = "ESTADO CONSULTA API"

# Control de frecuencia global
ultima_peticion = 0


# ==========================================
# UTILIDADES
# ==========================================

def normalizar_id(valor):

    if pd.isna(valor):
        return None

    try:
        numero = float(valor)

        if numero.is_integer():
            return str(int(numero))

    except (ValueError, TypeError):
        pass

    return str(valor).strip()


def esperar_entre_peticiones():

    global ultima_peticion

    if ultima_peticion:
        transcurrido = time.monotonic() - ultima_peticion
        restante = ESPERA_ENTRE_GETS - transcurrido

        if restante > 0:
            time.sleep(restante)

    ultima_peticion = time.monotonic()


# ==========================================
# GET CON REINTENTOS
# ==========================================

def hacer_get(session, params):

    for intento in range(1, MAX_REINTENTOS + 1):

        try:

            esperar_entre_peticiones()

            response = session.get(
                URL_API,
                params=params,
                timeout=TIMEOUT
            )

            if response.status_code == 429:

                espera = 60 * intento

                print(
                    f"429 - Demasiadas solicitudes. "
                    f"Esperando {espera}s"
                )

                time.sleep(espera)
                continue

            if response.status_code in [500, 502, 503, 504]:

                espera = 30 * intento

                print(
                    f"Error {response.status_code}. "
                    f"Esperando {espera}s"
                )

                time.sleep(espera)
                continue

            response.raise_for_status()

            return response.json(), True

        except requests.exceptions.HTTPError as e:

            print(f"Error HTTP: {e}")

            # Los errores 4xx distintos de 429 no se reintentan.
            if response.status_code < 500:
                return None, False

            if intento < MAX_REINTENTOS:
                time.sleep(30 * intento)

        except (requests.exceptions.RequestException, ValueError) as e:

            print(
                f"Error en GET "
                f"(intento {intento}/{MAX_REINTENTOS}): {e}"
            )

            if intento < MAX_REINTENTOS:
                time.sleep(30 * intento)

    return None, False


# ==========================================
# CONSULTAR LOTE DE RETIROS
# ==========================================

def obtener_datos_lote(session, ids_lote):

    resultados = {}

    ids_parametro = ",".join(ids_lote)

    pagina = 1

    while True:

        params = {
            "page": pagina,
            "page_size": PAGE_SIZE,
            "id_in": ids_parametro
        }

        print(
            f"Consultando lote de {len(ids_lote)} IDs "
            f"| Página {pagina}"
        )

        resultado, exitoso = hacer_get(session, params)

        if not exitoso:
            print("No se pudo completar el lote.")
            return None, False

        items = resultado.get("data", {}).get("items", [])

        for retiro in items:

            id_retiro = normalizar_id(retiro.get("id"))

            if id_retiro is None:
                continue

            linea_data = retiro.get("linea_servicio_data") or {}
            cliente_data = linea_data.get("cliente_data") or {}

            resultados[id_retiro] = {
                "nombre": cliente_data.get("razon_social"),
                "identificacion": cliente_data.get("identificacion"),
                "linea_servicio": retiro.get("linea_servicio")
            }

        # Revisar paginacion.
        meta = resultado.get("data", {}).get("meta", {})

        siguiente = meta.get("next")

        if siguiente is None:
            break

        pagina = int(siguiente)

    return resultados, True


# ==========================================
# PROCESO PRINCIPAL
# ==========================================

def main():

    print("\n========================================")
    print("RECUPERACION DE DATOS DE CLIENTE")
    print("========================================\n")

    # Si existe una salida anterior, continuar desde ella.
    # De lo contrario, leer el archivo original.

    if os.path.exists(ARCHIVO_SALIDA):

        print(f"Continuando desde: {ARCHIVO_SALIDA}")

        df = pd.read_excel(ARCHIVO_SALIDA)

    else:

        print(f"Leyendo archivo original: {ARCHIVO}")

        df = pd.read_excel(ARCHIVO)

    if "ID RETIRO" not in df.columns:
        raise ValueError("No existe la columna ID RETIRO")

    # Crear columnas si no existen.
    for columna in COLUMNAS:

        if columna not in df.columns:
            df[columna] = None

    # Columna de control para poder reanudar.
    if COLUMNA_ESTADO not in df.columns:

        df[COLUMNA_ESTADO] = "PENDIENTE"

        # Reconocer filas que ya estaban completas.
        completas = df[COLUMNAS].notna().all(axis=1)

        df.loc[completas, COLUMNA_ESTADO] = "COMPLETADO"

    # Normalizar IDs.
    df["_ID_KEY"] = df["ID RETIRO"].apply(normalizar_id)

    # Crear índice de filas por ID.
    grupos = df.groupby("_ID_KEY", sort=False).groups

    # Identificar IDs pendientes.
    estados_pendientes = ~df[COLUMNA_ESTADO].isin(
        ["COMPLETADO", "NO ENCONTRADO"]
    )

    ids_pendientes = (
        df.loc[estados_pendientes, "_ID_KEY"]
        .dropna()
        .drop_duplicates()
        .tolist()
    )

    total_ids = len(ids_pendientes)

    total_lotes = (
        total_ids + TAMANO_LOTE - 1
    ) // TAMANO_LOTE

    print("\nRESUMEN:")
    print(f"Total de filas: {len(df)}")
    print(f"IDs únicos pendientes: {total_ids}")
    print(f"Tamaño de lote: {TAMANO_LOTE}")
    print(f"GET estimados: {total_lotes}")
    print(f"Espera entre GET: {ESPERA_ENTRE_GETS}s")
    print(f"Archivo de salida: {ARCHIVO_SALIDA}")

    if total_ids == 0:

        print("\nNo existen registros pendientes.")
        return

    procesados = 0
    no_encontrados = 0
    errores = 0

    session = requests.Session()
    session.headers.update(HEADERS)

    try:

        for inicio in range(0, total_ids, TAMANO_LOTE):

            ids_lote = ids_pendientes[
                inicio:inicio + TAMANO_LOTE
            ]

            numero_lote = (
                inicio // TAMANO_LOTE
            ) + 1

            print("\n----------------------------------------")
            print(f"LOTE {numero_lote}/{total_lotes}")
            print(f"IDs: {', '.join(ids_lote)}")
            print("----------------------------------------")

            resultados, exitoso = obtener_datos_lote(
                session,
                ids_lote
            )

            if exitoso:

                for id_retiro in ids_lote:

                    indices = grupos.get(id_retiro)

                    if indices is None:
                        continue

                    datos = resultados.get(id_retiro)

                    if datos is None:

                        df.loc[indices, COLUMNA_ESTADO] = (
                            "NO ENCONTRADO"
                        )

                        no_encontrados += 1

                        print(
                            f"Retiro {id_retiro}: "
                            "No encontrado"
                        )

                        continue

                    df.loc[indices, "NOMBRE DE CLIENTE"] = (
                        datos["nombre"]
                    )

                    df.loc[
                        indices,
                        "IDENTIFICACION DEL CLIENTE"
                    ] = datos["identificacion"]

                    df.loc[indices, "LINEA_SERVICIO"] = (
                        datos["linea_servicio"]
                    )

                    df.loc[indices, COLUMNA_ESTADO] = (
                        "COMPLETADO"
                    )

                    procesados += 1

                print(
                    f"Lote {numero_lote} procesado correctamente."
                )

            else:

                errores += len(ids_lote)

                print(
                    f"ERROR: Lote {numero_lote} "
                    "queda pendiente para reintentar."
                )

            # Guardado progresivo.
            if numero_lote % GUARDAR_CADA_LOTES == 0:

                df.to_excel(
                    ARCHIVO_SALIDA,
                    index=False
                )

                print("\nAvance guardado correctamente.")

        print("\nTodos los lotes fueron procesados.")

    except KeyboardInterrupt:

        print("\nProceso interrumpido manualmente.")

    finally:

        # Guardar siempre el avance.
        df.drop(
            columns=["_ID_KEY"],
            inplace=True,
            errors="ignore"
        )

        df.to_excel(
            ARCHIVO_SALIDA,
            index=False
        )

        session.close()

        print("\n========================================")
        print("RESUMEN FINAL")
        print("========================================")
        print(f"Retiros completados: {procesados}")
        print(f"Retiros no encontrados: {no_encontrados}")
        print(f"Retiros pendientes por error: {errores}")
        print(f"Archivo generado: {ARCHIVO_SALIDA}")
        print("========================================")


if __name__ == "__main__":
    main()
