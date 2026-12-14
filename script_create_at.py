
import os
import requests
import pandas as pd

from dotenv import load_dotenv

load_dotenv()
API_TOKEN = "7e979885e1d9907c23bdee325459917918cfdcc7"
API_URL = "https://s360-backend.yiga5.com/api/v1/cliente-retiro/"
EXCEL_FILE = "RECUPERACION DE PUERTOS Y NAPS_ACTUALIZADO_v2.xlsx"

SHEET_NAME = "NO_RECUPERRADO"


def consultar_retiros(ids):
    """
    Consulta los retiros mediante el parámetro id_in.
    Maneja la paginación del endpoint.
    """

    resultados = {}

    headers = {
        "Authorization": f"Token {API_TOKEN}",
        "Content-Type": "application/json"
    }

    # Evitar IDs vacíos y duplicados
    ids = list(dict.fromkeys(ids))

    # Dividir IDs en grupos para evitar URLs demasiado largas
    batch_size = 100

    with requests.Session() as session:
        session.headers.update(headers)

        for i in range(0, len(ids), batch_size):
            batch = ids[i:i + batch_size]

            params = {
                "page": 1,
                "page_size": 100,
                "id_in": ",".join(map(str, batch))
            }

            while True:
                response = session.get(
                    API_URL,
                    params=params,
                    timeout=30
                )

                response.raise_for_status()

                payload = response.json()

                items = payload.get("data", {}).get("items", [])

                for item in items:
                    retiro_id = item.get("id")
                    created_at = item.get("created_at")

                    if retiro_id is not None and created_at:
                        resultados[str(retiro_id)] = created_at

                meta = payload.get("data", {}).get("meta", {})

                if not meta.get("next"):
                    break

                params = {"page": params["page"] + 1,
                          "page_size": 100,
                          "id_in": ",".join(map(str, batch))}

    return resultados


def main():

    print("Leyendo archivo Excel...")

    df = pd.read_excel(
        EXCEL_FILE,
        sheet_name=SHEET_NAME,
        dtype={"ID RETIRO": str}
    )

    if "ID RETIRO" not in df.columns:
        raise ValueError("No existe la columna ID RETIRO")

    if "DETALLE" not in df.columns:
        raise ValueError("No existe la columna DETALLE")

    ids = (
        df["ID RETIRO"]
        .dropna()
        .astype(str)
        .str.strip()
        .unique()
        .tolist()
    )

    print(f"Total de IDs encontrados: {len(ids)}")

    print("Consultando API...")

    resultados = consultar_retiros(ids)

    print(f"Retiros encontrados en API: {len(resultados)}")

    # Convertir fecha ISO a fecha legible
    fechas = df["ID RETIRO"].map(
        lambda x: resultados.get(str(x).strip())
        if pd.notna(x) else None
    )

    fechas = pd.to_datetime(fechas, errors="coerce", utc=True)

    # Convertir a hora Ecuador (UTC-5)
    fechas = fechas.dt.tz_convert("America/Guayaquil").dt.tz_localize(None)

    # Insertar columna después de DETALLE
    posicion = df.columns.get_loc("DETALLE") + 1

    if "created_at" in df.columns:
        df.drop(columns=["created_at"], inplace=True)
        posicion = df.columns.get_loc("DETALLE") + 1

    df.insert(posicion, "created_at", fechas)

    # Guardar en un archivo nuevo, conservando las demás pestañas
    output_file = os.path.splitext(EXCEL_FILE)[0] + "_ACTUALIZADO.xlsx"

    with pd.ExcelWriter(
        output_file,
        engine="openpyxl",
        mode="a" if os.path.exists(output_file) else "w",
        if_sheet_exists="replace" if os.path.exists(output_file) else None
    ) as writer:

        if os.path.exists(EXCEL_FILE):
            with pd.ExcelFile(EXCEL_FILE) as xls:
                for sheet in xls.sheet_names:
                    if sheet == SHEET_NAME:
                        df.to_excel(writer, sheet_name=sheet, index=False)
                        ws = writer.sheets[SHEET_NAME]
                        col = df.columns.get_loc("created_at") + 1
                        for row in range(2, ws.max_row + 1):
                            ws.cell(row=row, column=col).number_format = "DD/MM/YY HH:MM:SS"
                    else:
                        pd.read_excel(xls, sheet_name=sheet).to_excel(
                            writer, sheet_name=sheet, index=False
                        )

    print(f"\nProceso terminado: {output_file}")


if __name__ == "__main__":
    main()
