from decimal import Decimal, InvalidOperation
from pathlib import Path
import sqlite3

import openpyxl

from database import SCHEMA


ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "PROORC_MINEMONICOS.xlsm"
DATABASE = ROOT / "dados.sqlite"

CATEGORIES = {
    1: "CONDUTOR",
    2: "CONEXAO",
    3: "EQUIPAMENTO",
    4: "EQUIPAMENTO MANOBRA/PROTECAO",
    5: "MISCELANEA",
    6: "POSTE",
    7: "PRIMARIO",
    8: "RAMAL",
    9: "SECUNDARIO",
    10: "TRANSFORMADOR",
}


def normalize_code(value):
    if value is None:
        return None
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text


def parse_quantity(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(".", "").replace(",", ".")
    try:
        return float(Decimal(text))
    except (InvalidOperation, ValueError):
        return None


def migrate():
    if DATABASE.exists():
        DATABASE.unlink()

    workbook = openpyxl.load_workbook(WORKBOOK, data_only=True, read_only=False)
    connection = sqlite3.connect(DATABASE)
    connection.execute("PRAGMA foreign_keys = ON")
    connection.executescript(SCHEMA)

    category_ids = {}
    with connection:
        for category_id, name in CATEGORIES.items():
            connection.execute(
                "INSERT INTO categorias(id, nome) VALUES (?, ?)",
                (category_id, name),
            )
            category_ids[name] = category_id

        item_catalog = workbook.worksheets[12]
        for row in item_catalog.iter_rows(min_row=6, values_only=True):
            code = normalize_code(row[2])
            description = str(row[4]).strip() if row[4] is not None else ""
            unit = str(row[6]).strip() if row[6] is not None else None
            if code and description:
                connection.execute(
                    "INSERT OR IGNORE INTO itens(codigo, descricao, unidade) "
                    "VALUES (?, ?, ?)",
                    (code, description, unit),
                )

        mnemonic_ids = {}
        compositions = []
        for sheet_index, category_name in CATEGORIES.items():
            sheet = workbook.worksheets[sheet_index]
            current_mnemonic = None
            category_id = category_ids[category_name]

            for row in sheet.iter_rows(min_row=11, values_only=True):
                left_code = normalize_code(row[1])
                description = str(row[3]).strip() if row[3] is not None else ""
                unit = str(row[6]).strip() if row[6] is not None else None
                quantity = parse_quantity(row[7])

                if left_code and description and unit is None and quantity is None:
                    current_mnemonic = left_code
                    cursor = connection.execute(
                        "INSERT OR IGNORE INTO mnemonicos(codigo, descricao, categoria_id) "
                        "VALUES (?, ?, ?)",
                        (left_code, description, category_id),
                    )
                    mnemonic_id = connection.execute(
                        "SELECT id FROM mnemonicos WHERE codigo = ?",
                        (left_code,),
                    ).fetchone()[0]
                    mnemonic_ids[left_code] = mnemonic_id
                    continue

                if left_code and description and current_mnemonic:
                    item_code = left_code
                    item_id_row = connection.execute(
                        "SELECT id FROM itens WHERE codigo = ?",
                        (item_code,),
                    ).fetchone()
                    if item_id_row is None:
                        cursor = connection.execute(
                            "INSERT INTO itens(codigo, descricao, unidade) VALUES (?, ?, ?)",
                            (item_code, description, unit),
                        )
                        item_id = cursor.lastrowid
                    else:
                        item_id = item_id_row[0]

                    if quantity is not None:
                        compositions.append(
                            (mnemonic_ids[current_mnemonic], item_id, quantity)
                        )

        connection.executemany(
            "INSERT OR REPLACE INTO composicao(mnemonico_id, item_id, quantidade) "
            "VALUES (?, ?, ?)",
            compositions,
        )

    connection.close()
    workbook.close()

    print(
        "Banco criado:",
        DATABASE,
        "\nCategorias:",
        len(CATEGORIES),
    )


if __name__ == "__main__":
    migrate()
