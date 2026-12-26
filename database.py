import os
import shutil
import sqlite3
import sys


SCHEMA = """
CREATE TABLE IF NOT EXISTS categorias (
    id INTEGER PRIMARY KEY,
    nome TEXT NOT NULL UNIQUE
);

CREATE TABLE IF NOT EXISTS mnemonicos (
    id INTEGER PRIMARY KEY,
    codigo TEXT NOT NULL UNIQUE,
    descricao TEXT NOT NULL,
    categoria_id INTEGER NOT NULL,
    FOREIGN KEY (categoria_id) REFERENCES categorias(id)
);

CREATE TABLE IF NOT EXISTS itens (
    id INTEGER PRIMARY KEY,
    codigo TEXT NOT NULL UNIQUE,
    descricao TEXT NOT NULL,
    unidade TEXT
);

CREATE TABLE IF NOT EXISTS composicao (
    mnemonico_id INTEGER NOT NULL,
    item_id INTEGER NOT NULL,
    quantidade REAL NOT NULL,
    PRIMARY KEY (mnemonico_id, item_id),
    FOREIGN KEY (mnemonico_id) REFERENCES mnemonicos(id),
    FOREIGN KEY (item_id) REFERENCES itens(id)
);

CREATE INDEX IF NOT EXISTS idx_mnemonicos_codigo ON mnemonicos(codigo);
CREATE INDEX IF NOT EXISTS idx_mnemonicos_descricao ON mnemonicos(descricao);
CREATE INDEX IF NOT EXISTS idx_itens_codigo ON itens(codigo);
CREATE INDEX IF NOT EXISTS idx_itens_descricao ON itens(descricao);
"""


def bundled_database_path() -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "dados.sqlite")


def database_path() -> str:
    if getattr(sys, "frozen", False):
        local = os.getenv("LOCALAPPDATA") or os.path.expanduser("~/AppData/Local")
        data_dir = os.path.join(local, "ListaDeMateriais")
        os.makedirs(data_dir, exist_ok=True)
        target = os.path.join(data_dir, "dados.sqlite")
        if not os.path.exists(target):
            shutil.copy2(bundled_database_path(), target)
        return target
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "dados.sqlite")


def connect() -> sqlite3.Connection:
    path = database_path()
    connection = sqlite3.connect(path)
    connection.row_factory = sqlite3.Row
    connection.executescript(SCHEMA)
    connection.execute("PRAGMA foreign_keys = ON")
    return connection
