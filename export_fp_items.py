import sqlite3
from pathlib import Path


ROOT = Path(__file__).resolve().parent
DATABASE = ROOT / "dados.sqlite"
OUTPUT = ROOT / "itens_inicio_FP.txt"


def main():
    connection = sqlite3.connect(DATABASE)
    rows = connection.execute(
        "SELECT codigo, descricao "
        "FROM itens "
        "WHERE trim(descricao) LIKE 'FP%' COLLATE NOCASE "
        "ORDER BY codigo"
    ).fetchall()
    connection.close()

    with OUTPUT.open("w", encoding="utf-8-sig", newline="") as file:
        file.write("CODIGO;DESCRICAO\n")
        for code, description in rows:
            file.write(f"{code};{description}\n")

    print(f"Arquivo: {OUTPUT}")
    print(f"Quantidade: {len(rows)}")


if __name__ == "__main__":
    main()
