from pathlib import Path
from urllib.parse import quote_plus
from sqlalchemy import create_engine, text
from openpyxl import load_workbook
import json
import re

CONN_STR = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    "SERVER=10.208.161.28\\Dashboard;"
    "DATABASE=Replica_buk;"
    "UID=SA;"
    "PWD=1nf0rm4c10n=P4n3l;"
    "TrustServerCertificate=yes;"
)

SQLALCHEMY_DATABASE_URL = f"mssql+pyodbc:///?odbc_connect={quote_plus(CONN_STR)}"

engine_dotacion = create_engine(
    SQLALCHEMY_DATABASE_URL,
    echo=False,
    pool_pre_ping=True,
    future=True,
)

BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / "plantilla.xlsx"
SHEET_NAME = "PLANTILLAS"


def normalize_text(value):
    if value is None:
        return None
    value = str(value).strip()
    return value if value else None


def parse_list_cell(value):
    if value is None:
        return []

    raw = str(value).strip()
    if not raw:
        return []

    return [part.strip() for part in raw.split(",") if part.strip()]


def build_codigo_from_cargo(cargo):
    cleaned = re.sub(r"[^A-Z0-9]+", "_", cargo.upper()).strip("_")
    return f"PL_{cleaned}"


def main():
    workbook = load_workbook(EXCEL_PATH, data_only=True)
    sheet = workbook[SHEET_NAME]
    rows = list(sheet.iter_rows(values_only=True))
    data_rows = rows[2:]

    inserted_plantillas = 0
    inserted_items = 0

    with engine_dotacion.begin() as connection:
        for index, row in enumerate(data_rows, start=1):
            cargo = normalize_text(row[0])
            item = normalize_text(row[1])
            descripcion = normalize_text(row[2])
            talla_raw = normalize_text(row[3])
            color_raw = normalize_text(row[4])
            observacion = normalize_text(row[5])

            if not cargo or not item or not descripcion:
                continue

            plantilla_id = connection.execute(
                text("""
                    SELECT TOP 1 id
                    FROM dotacion_plantillas
                    WHERE cargo = :cargo
                """),
                {"cargo": cargo}
            ).scalar_one_or_none()

            if plantilla_id is None:
                plantilla_id = connection.execute(
                    text("""
                        INSERT INTO dotacion_plantillas (
                            codigo,
                            nombre,
                            cargo,
                            area,
                            activo,
                            creado_en,
                            actualizado_en
                        )
                        OUTPUT INSERTED.id
                        VALUES (
                            :codigo,
                            :nombre,
                            :cargo,
                            NULL,
                            1,
                            SYSDATETIME(),
                            SYSDATETIME()
                        )
                    """),
                    {
                        "codigo": build_codigo_from_cargo(cargo),
                        "nombre": cargo,
                        "cargo": cargo,
                    }
                ).scalar_one()
                inserted_plantillas += 1

            exists = connection.execute(
                text("""
                    SELECT TOP 1 id
                    FROM dotacion_plantilla_items
                    WHERE plantilla_id = :plantilla_id
                      AND item_codigo = :item_codigo
                      AND descripcion = :descripcion
                """),
                {
                    "plantilla_id": plantilla_id,
                    "item_codigo": item,
                    "descripcion": descripcion,
                }
            ).scalar_one_or_none()

            if exists:
                continue

            tallas = parse_list_cell(talla_raw)
            colores = parse_list_cell(color_raw)

            connection.execute(
                text("""
                    INSERT INTO dotacion_plantilla_items (
                        plantilla_id,
                        item_codigo,
                        descripcion,
                        cantidad,
                        requiere_talla,
                        tallas,
                        requiere_color,
                        colores,
                        tiene_restriccion,
                        observacion,
                        orden,
                        activo,
                        creado_en,
                        actualizado_en
                    )
                    VALUES (
                        :plantilla_id,
                        :item_codigo,
                        :descripcion,
                        1,
                        :requiere_talla,
                        :tallas,
                        :requiere_color,
                        :colores,
                        :tiene_restriccion,
                        :observacion,
                        :orden,
                        1,
                        SYSDATETIME(),
                        SYSDATETIME()
                    )
                """),
                {
                    "plantilla_id": plantilla_id,
                    "item_codigo": item,
                    "descripcion": descripcion,
                    "requiere_talla": 1 if tallas else 0,
                    "tallas": json.dumps(tallas, ensure_ascii=False),
                    "requiere_color": 1 if colores else 0,
                    "colores": json.dumps(colores, ensure_ascii=False),
                    "tiene_restriccion": 1 if observacion else 0,
                    "observacion": observacion,
                    "orden": index,
                }
            )

            inserted_items += 1

    print("Carga completada correctamente.")
    print("Plantillas insertadas:", inserted_plantillas)
    print("Items insertados:", inserted_items)


if __name__ == "__main__":
    main()