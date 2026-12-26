import csv
import re
import sqlite3
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from database import connect


def normalize_sap_code(code):
    text = str(code).strip()
    if text.isdigit():
        text = text.lstrip("0")
        return text or "0"
    return text


class Application(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Lista de Materiais")
        self.geometry("1100x650")
        self.minsize(900, 550)
        self.state("zoomed")

        self.connection = connect()
        self.temp_connection = sqlite3.connect(":memory:")
        self.temp_connection.row_factory = sqlite3.Row
        self.temp_connection.executescript(
            """
            CREATE TABLE lista_temporaria (
                poste TEXT NOT NULL,
                codigo TEXT NOT NULL,
                descricao TEXT NOT NULL,
                quantidade REAL NOT NULL,
                unidade TEXT,
                operacao TEXT NOT NULL,
                categoria TEXT NOT NULL,
                reaproveitar INTEGER NOT NULL DEFAULT 0,
                kit_codigo TEXT
            );
            """
        )
        self.mnemonico_mode = "Instalar"
        self.create_widgets()
        self.load_categories()
        self.search()

    def create_widgets(self):
        toolbar = ttk.Frame(self, padding=10)
        toolbar.pack(fill="x")

        ttk.Label(toolbar, text="Pesquisar:").pack(side="left")
        self.search_entry = ttk.Entry(toolbar, width=35)
        self.search_entry.pack(side="left", padx=(5, 15))
        self.search_entry.bind("<Return>", lambda _event: self.search())
        self.search_entry.bind("<KeyRelease>", lambda _event: self.search())

        ttk.Label(toolbar, text="Poste:").pack(side="left")
        self.poste_entry = ttk.Entry(toolbar, width=20)
        self.poste_entry.pack(side="left", padx=(5, 15))

        ttk.Label(toolbar, text="Categoria:").pack(side="left")
        self.category_var = tk.StringVar(value="Todas")
        self.category_combo = ttk.Combobox(
            toolbar,
            textvariable=self.category_var,
            state="readonly",
            width=30,
        )
        self.category_combo.pack(side="left", padx=5)
        self.category_combo.bind("<<ComboboxSelected>>", lambda _event: self.search())

        ttk.Button(toolbar, text="Exportar CSV", command=self.export_csv).pack(
            side="right"
        )
        ttk.Button(toolbar, text="Ajuda", command=self.show_help).pack(
            side="right", padx=(0, 5)
        )

        main_paned = ttk.Panedwindow(self, orient="vertical")
        main_paned.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.main_paned = main_paned

        top_frame = ttk.Frame(main_paned)
        temp_frame = ttk.Frame(main_paned)
        main_paned.add(top_frame, weight=58)
        main_paned.add(temp_frame, weight=42)

        paned = ttk.Panedwindow(top_frame, orient="horizontal")
        paned.pack(fill="both", expand=True)
        self.horizontal_paned = paned

        left = ttk.Notebook(paned)
        mnemonicos_tab = ttk.Frame(left)
        itens_tab = ttk.Frame(left)
        left.add(mnemonicos_tab, text="Kits")
        left.add(itens_tab, text="Catálogo de itens")
        right = ttk.Frame(paned)
        paned.add(left, weight=32)
        paned.add(right, weight=68)

        columns = ("descricao", "categoria")
        self.mnemonico_tree = ttk.Treeview(
            mnemonicos_tab, columns=columns, show="headings", selectmode="browse"
        )
        self.mnemonico_tree.heading("descricao", text="Descrição")
        self.mnemonico_tree.heading("categoria", text="Categoria")
        self.mnemonico_tree.column("descricao", width=420)
        self.mnemonico_tree.column("categoria", width=100)
        scrollbar = ttk.Scrollbar(
            mnemonicos_tab, orient="vertical", command=self.mnemonico_tree.yview
        )
        self.mnemonico_tree.configure(yscrollcommand=scrollbar.set)
        self.mnemonico_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.mnemonico_tree.bind("<<TreeviewSelect>>", self.load_composition)
        self.mnemonico_tree.bind("<Double-1>", self.choose_operation)

        composition_frame = ttk.Frame(right)
        composition_frame.pack(fill="both", expand=True)

        self.composition_tree = ttk.Treeview(
            composition_frame,
            columns=("codigo", "descricao", "quantidade", "unidade"),
            show="headings",
        )
        for column, label, width in (
            ("codigo", "Código", 100),
            ("descricao", "Descrição", 380),
            ("quantidade", "Quantidade", 100),
            ("unidade", "Unidade", 80),
        ):
            self.composition_tree.heading(column, text=label)
            self.composition_tree.column(column, width=width, stretch=column == "descricao")
        composition_scroll = ttk.Scrollbar(
            composition_frame, orient="vertical", command=self.composition_tree.yview
        )
        self.composition_tree.configure(yscrollcommand=composition_scroll.set)
        self.composition_tree.pack(side="left", fill="both", expand=True)
        composition_scroll.pack(side="right", fill="y")

        item_toolbar = ttk.Frame(itens_tab, padding=(0, 5, 0, 8))
        item_toolbar.pack(fill="x")
        ttk.Label(item_toolbar, text="Pesquisar item:").pack(side="left")
        self.item_search_entry = ttk.Entry(item_toolbar, width=45)
        self.item_search_entry.pack(side="left", padx=5)
        self.item_search_entry.bind("<Return>", lambda _event: self.search_items())
        self.item_search_entry.bind("<KeyRelease>", lambda _event: self.search_items())
        self.item_tree = ttk.Treeview(
            itens_tab,
            columns=("codigo", "descricao", "unidade"),
            show="headings",
        )
        for column, label, width in (
            ("codigo", "Código", 140),
            ("descricao", "Descrição", 650),
            ("unidade", "Unidade", 100),
        ):
            self.item_tree.heading(column, text=label)
            self.item_tree.column(
                column,
                width=width,
                stretch=column == "descricao",
            )
        item_scroll = ttk.Scrollbar(
            itens_tab,
            orient="vertical",
            command=self.item_tree.yview,
        )
        self.item_tree.configure(yscrollcommand=item_scroll.set)
        self.item_tree.pack(side="left", fill="both", expand=True)
        item_scroll.pack(side="right", fill="y")
        self.search_items()

        self.temp_tree = ttk.Treeview(
            temp_frame,
            columns=("poste", "codigo", "descricao", "quantidade", "unidade", "operacao", "reaproveitar"),
            show="headings",
        )
        for column, label, width in (
            ("poste", "PT", 75),
            ("codigo", "COD", 70),
            ("descricao", "Descrição", 430),
            ("quantidade", "QTD", 70),
            ("unidade", "UN", 45),
            ("operacao", "Operação", 85),
            ("reaproveitar", "Reaproveitar", 85),
        ):
            self.temp_tree.heading(column, text=label)
            self.temp_tree.column(
                column,
                width=width,
                stretch=column == "descricao",
            )
        temp_buttons = ttk.Frame(temp_frame)
        temp_buttons.pack(side="top", fill="x", pady=(0, 5))

        button_column = ttk.Frame(temp_buttons)
        button_column.pack(side="right", padx=5)
        ttk.Button(
            button_column,
            text="Remover selecionado",
            command=self.remove_temp_item,
        ).pack(fill="x", pady=(0, 3))
        ttk.Button(
            button_column,
            text="Limpar lista",
            command=self.clear_temp_items,
        ).pack(fill="x")

        self.temp_count_label = ttk.Label(temp_buttons, text="0 itens")
        self.temp_count_label.pack(side="right", padx=10)

        temp_scroll = ttk.Scrollbar(
            temp_frame,
            orient="vertical",
            command=self.temp_tree.yview,
        )
        self.temp_tree.configure(yscrollcommand=temp_scroll.set)
        self.temp_tree.pack(side="left", fill="both", expand=True)
        temp_scroll.pack(side="right", fill="y")

        self.item_tree.bind("<Double-1>", self.choose_item_operation)
        self.temp_tree.bind("<Double-1>", self.on_temp_double_click)

        footer = ttk.Frame(self)
        footer.pack(side="bottom", fill="x")
        ttk.Label(
            footer,
            text="Copyright - Eliezer Temperani - C058541 - CEBE - Cemig",
            anchor="e",
            padding=(5, 2),
        ).pack(side="right")

        self.after(100, self.align_layout)

    def show_help(self):
        help_dialog = tk.Toplevel(self)
        help_dialog.title("Ajuda - Como utilizar")
        help_dialog.transient(self)
        help_dialog.geometry("760x680")
        help_dialog.minsize(650, 550)

        text = tk.Text(
            help_dialog,
            wrap="word",
            padx=20,
            pady=15,
        )
        text.pack(fill="both", expand=True)

        help_text = """COMO UTILIZAR O LISTA DE MATERIAIS

1. IDENTIFIQUE O POSTE
Preencha o campo Poste com a identificação do local que receberá ou perderá materiais.

2. PESQUISE UM KIT OU MATERIAL
Digite no campo Pesquisar para filtrar kits automaticamente.
Use o campo Categoria para limitar os resultados.
Na aba Catálogo de itens, pesquise pelo código SAP ou pela descrição.

3. SELECIONE A OPERAÇÃO DE UM KIT
Dê dois cliques em um kit e escolha:
- Instalar/Retirar: adiciona quantidade positiva e negativa.
- Instalar: adiciona somente quantidades positivas.
- Retirar: adiciona somente quantidades negativas.

4. SELECIONE UM MATERIAL AVULSO
Dê dois cliques em um item do catálogo.
Informe o Poste, a quantidade e a operação: Instalar, Retirar ou Instalar/Retirar.

5. INFORME METROS PARA CONDUTORES E RAMAIS
Para cabos cadastrados em metros, o programa aceita metros.
Para cabos cadastrados em quilogramas, informe os metros e o valor kg/m.
O sistema calcula automaticamente: metros x kg/m.

6. ALTERE OU REMOVA ITENS
Dê dois cliques em um item da lista temporária para alterar a quantidade.
Use Remover selecionado para excluir um item da lista temporária.
Use Limpar lista para apagar todos os itens.

7. SUBSTITUA UM CÓDIGO SAP
Dê dois cliques na coluna COD do item da lista temporária.
O programa abrirá uma consulta por código SAP ou descrição.
Selecione o material desejado e confirme.
Se o item veio de um KIT, o programa perguntará se a substituição também
deverá ser permanente no banco de dados daquele KIT.
- Sim: altera o código no KIT permanentemente.
- Não: altera somente a linha da lista temporária.

8. REAPROVEITAMENTO
Ao retirar materiais, marque Reaproveitar no item retirado, quando aplicável.
Os itens reaproveitados não serão incluídos como novos materiais instalados.

9. EXPORTE A LISTA
Clique em Exportar CSV.
O programa mostra um resumo antes de gerar o arquivo.
Confirme a exportação e escolha o destino do arquivo CSV.

OBSERVAÇÕES
- Quantidades negativas representam retirada.
- Os itens temporários ficam separados por categoria.
"""
        text.insert("1.0", help_text)
        text.configure(state="disabled")

        button_frame = ttk.Frame(help_dialog, padding=10)
        button_frame.pack(fill="x")
        ttk.Button(
            button_frame,
            text="Fechar",
            command=help_dialog.destroy,
        ).pack(side="right")

    def align_layout(self):
        self.update_idletasks()
        horizontal_width = self.horizontal_paned.winfo_width()
        if horizontal_width > 0:
            self.horizontal_paned.sashpos(0, int(horizontal_width * 0.32))

        main_height = self.main_paned.winfo_height()
        if main_height > 0:
            self.main_paned.sashpos(0, int(main_height * 0.58))

    def load_categories(self):
        names = [
            row["nome"]
            for row in self.connection.execute(
                "SELECT nome FROM categorias ORDER BY nome"
            )
        ]
        self.category_combo["values"] = ["Todas", *names]

    def search(self):
        text = self.search_entry.get().strip()
        category = self.category_var.get()

        query = (
            "SELECT m.codigo, m.descricao, c.nome AS categoria "
            "FROM mnemonicos m "
            "JOIN categorias c ON c.id = m.categoria_id "
            "WHERE (m.codigo LIKE ? OR m.descricao LIKE ?) "
        )
        parameters = [f"%{text}%", f"%{text}%"]
        if category != "Todas":
            query += "AND c.nome = ? "
            parameters.append(category)
        query += "ORDER BY m.codigo LIMIT 1000"

        for item in self.mnemonico_tree.get_children():
            self.mnemonico_tree.delete(item)

        for row in self.connection.execute(query, parameters):
            self.mnemonico_tree.insert(
                "",
                "end",
                iid=row["codigo"],
                values=(f"KIT - {row['descricao']}", row["categoria"]),
            )

    def search_items(self):
        text = self.item_search_entry.get().strip()
        for item in self.item_tree.get_children():
            self.item_tree.delete(item)

        rows = self.connection.execute(
            "SELECT codigo, descricao, unidade "
            "FROM itens "
            "WHERE codigo LIKE ? OR descricao LIKE ? "
            "ORDER BY codigo "
            "LIMIT 5000",
            (f"%{text}%", f"%{text}%"),
        )
        for row in rows:
            self.item_tree.insert(
                "",
                "end",
                iid=row["codigo"],
                values=(
                    normalize_sap_code(row["codigo"]),
                    row["descricao"],
                    row["unidade"] or "",
                ),
            )

    def load_composition(self, _event=None):
        selection = self.mnemonico_tree.selection()
        for item in self.composition_tree.get_children():
            self.composition_tree.delete(item)
        if not selection:
            return

        mnemonic = selection[0]
        if getattr(self, "mnemonico_mode", "Instalar") == "Instalar/Retirar":
            return self.load_install_remove(mnemonic)
        return self.load_single_mode(mnemonic)

    def get_composition_rows(self, mnemonic):
        return self.connection.execute(
            "SELECT i.codigo, i.descricao, cp.quantidade, i.unidade, c.nome AS categoria "
            "FROM composicao cp "
            "JOIN mnemonicos m ON m.id = cp.mnemonico_id "
            "JOIN itens i ON i.id = cp.item_id "
            "JOIN categorias c ON c.id = m.categoria_id "
            "WHERE m.codigo = ? "
            "ORDER BY i.descricao",
            (mnemonic,),
        ).fetchall()

    def load_single_mode(self, mnemonic):
        rows = self.connection.execute(
            "SELECT i.codigo, i.descricao, cp.quantidade, i.unidade "
            "FROM composicao cp "
            "JOIN mnemonicos m ON m.id = cp.mnemonico_id "
            "JOIN itens i ON i.id = cp.item_id "
            "WHERE m.codigo = ? "
            "ORDER BY i.descricao",
            (mnemonic,),
        )
        for row in rows:
            quantity_value = row["quantidade"]
            if self.mnemonico_mode == "Retirar":
                quantity_value = -quantity_value
            quantity = f"{quantity_value:g}"
            self.composition_tree.insert(
                "",
                "end",
                values=(
                    normalize_sap_code(row["codigo"]),
                    row["descricao"],
                    quantity,
                    row["unidade"] or "",
                ),
            )

    def load_install_remove(self, mnemonic):
        for row in self.get_composition_rows(mnemonic):
            for quantity_value in (row["quantidade"], -row["quantidade"]):
                self.composition_tree.insert(
                    "",
                    "end",
                    values=(
                        normalize_sap_code(row["codigo"]),
                        row["descricao"],
                        f"{quantity_value:g}",
                        row["unidade"] or "",
                    ),
                )

    def choose_operation(self, _event=None):
        selection = self.mnemonico_tree.selection()
        if not selection:
            return

        dialog = tk.Toplevel(self)
        dialog.title("Operação")
        dialog.transient(self)
        dialog.resizable(False, False)
        dialog.grab_set()

        ttk.Label(
            dialog,
            text="Selecione a operação para o KIT:",
            padding=(15, 15, 15, 5),
        ).pack()

        mode = tk.StringVar(value=self.mnemonico_mode)
        options = tk.Frame(dialog, padx=25, pady=10)
        options.pack()
        for option in ("Instalar/Retirar", "Instalar", "Retirar"):
            ttk.Radiobutton(
                options,
                text=option,
                value=option,
                variable=mode,
            ).pack(anchor="w", pady=2)

        buttons = ttk.Frame(dialog, padding=(15, 10, 15, 15))
        buttons.pack()

        def confirm():
            self.mnemonico_mode = mode.get()
            self.add_kit_to_temp(selection[0])
            dialog.destroy()
            self.load_composition()

        ttk.Button(buttons, text="Cancelar", command=dialog.destroy).pack(
            side="left", padx=5
        )
        ttk.Button(buttons, text="Confirmar", command=confirm).pack(
            side="left", padx=5
        )

        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")
        dialog.wait_window()

    def require_poste(self):
        poste = self.poste_entry.get().strip()
        if not poste:
            messagebox.showwarning(
                "Poste",
                "Informe o número ou identificação do poste.",
            )
            return None
        return poste

    def add_kit_to_temp(self, mnemonic):
        poste = self.require_poste()
        if poste is None:
            return

        rows = self.get_composition_rows(mnemonic)
        if not rows:
            messagebox.showwarning(
                "KIT",
                "Este KIT não possui materiais cadastrados.",
            )
            return

        cable_rows = [
            row
            for row in rows
            if row["categoria"] in ("CONDUTOR", "RAMAL")
            and (row["unidade"] or "").upper() in ("M", "KG")
        ]

        if cable_rows:
            self.open_cable_meter_dialog(poste, rows, cable_rows, mnemonic)
        else:
            self.insert_kit_rows(poste, rows, {}, mnemonic)

    def open_cable_meter_dialog(self, poste, all_rows, cable_rows, mnemonic):
        dialog = tk.Toplevel(self)
        dialog.title("Informar metros")
        dialog.transient(self)
        dialog.geometry("780x520")
        dialog.grab_set()

        ttk.Label(
            dialog,
            text="Informe a quantidade em metros para os condutores/ramais:",
            padding=(10, 10),
        ).pack(anchor="w")

        container = ttk.Frame(dialog)
        container.pack(fill="both", expand=True, padx=10)
        canvas = tk.Canvas(container)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        frame = ttk.Frame(canvas)
        frame.bind(
            "<Configure>",
            lambda _event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        meters = {}
        kg_meters = {}
        unique_cables = {}
        for row in cable_rows:
            unique_cables.setdefault(normalize_sap_code(row["codigo"]), row)

        header = ttk.Frame(frame)
        header.pack(fill="x", pady=(0, 5))
        ttk.Label(header, text="Código", width=12).pack(side="left")
        ttk.Label(header, text="Descrição", width=55).pack(side="left")
        ttk.Label(header, text="Metros", width=10).pack(side="left")
        ttk.Label(header, text="kg/m", width=10).pack(side="left")

        for code, row in unique_cables.items():
            line = ttk.Frame(frame)
            line.pack(fill="x", pady=2)
            ttk.Label(line, text=code, width=12).pack(side="left")
            ttk.Label(line, text=row["descricao"], width=55).pack(side="left")

            meter_entry = ttk.Entry(line, width=10)
            meter_entry.insert(0, "0")
            meter_entry.pack(side="left", padx=5)
            meters[code] = meter_entry

            unit = (row["unidade"] or "").upper()
            if unit == "KG":
                kg_entry = ttk.Entry(line, width=10)
                kg_entry.insert(
                    0,
                    f"{self.estimate_kg_per_meter(row['descricao']):g}",
                )
                kg_entry.pack(side="left", padx=5)
                kg_meters[code] = kg_entry
            else:
                ttk.Label(line, text="-", width=10).pack(side="left", padx=5)

        buttons = ttk.Frame(dialog, padding=10)
        buttons.pack(fill="x")

        def confirm():
            quantities = {}
            try:
                for code, row in unique_cables.items():
                    meter_value = float(
                        meters[code].get().strip().replace(",", ".")
                    )
                    if meter_value < 0:
                        raise ValueError

                    unit = (row["unidade"] or "").upper()
                    if unit == "KG":
                        kg_per_meter = float(
                            kg_meters[code].get().strip().replace(",", ".")
                        )
                        if kg_per_meter < 0:
                            raise ValueError
                        quantities[code] = meter_value * kg_per_meter
                    else:
                        quantities[code] = meter_value
            except ValueError:
                messagebox.showwarning(
                    "Quantidade",
                    "Informe metros e kg/m válidos.",
                )
                return

            dialog.destroy()
            self.insert_kit_rows(poste, all_rows, quantities, mnemonic)

        ttk.Button(buttons, text="Cancelar", command=dialog.destroy).pack(
            side="right", padx=5
        )
        ttk.Button(buttons, text="Confirmar", command=confirm).pack(
            side="right", padx=5
        )

        dialog.wait_window()

    def insert_kit_rows(self, poste, rows, cable_quantities, kit_codigo):
        cable_codes = set(cable_quantities)
        for row in rows:
            code = normalize_sap_code(row["codigo"])
            is_cable = code in cable_codes

            if is_cable:
                quantity_values = [cable_quantities[code]]
                operations = ["Instalar"]
            else:
                quantity_values = [row["quantidade"]]
                operations = ["Instalar"]

            if self.mnemonico_mode == "Retirar":
                if is_cable:
                    quantity_values = [-cable_quantities[code]]
                else:
                    quantity_values = [-row["quantidade"]]
                operations = ["Retirar"]
            elif self.mnemonico_mode == "Instalar/Retirar":
                if is_cable:
                    quantity_values = [cable_quantities[code], -cable_quantities[code]]
                else:
                    quantity_values = [row["quantidade"], -row["quantidade"]]
                operations = ["Instalar", "Retirar"]

            for quantity_value, operation in zip(quantity_values, operations):
                self.temp_connection.execute(
                    "INSERT INTO lista_temporaria "
                    "(poste, codigo, descricao, quantidade, unidade, operacao, "
                    "categoria, reaproveitar, kit_codigo) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, 0, ?)",
                    (
                        poste,
                        row["codigo"],
                        row["descricao"],
                        quantity_value,
                        row["unidade"] or "",
                        operation,
                        row["categoria"],
                        kit_codigo,
                    ),
                )

        self.temp_connection.commit()
        self.refresh_temp_items()

    def choose_item_operation(self, _event=None):
        selection = self.item_tree.selection()
        if not selection:
            return

        code = selection[0]
        row = self.connection.execute(
            "SELECT codigo, descricao, unidade FROM itens WHERE codigo = ?",
            (code,),
        ).fetchone()
        if row is None:
            return

        dialog = tk.Toplevel(self)
        dialog.title("Adicionar material")
        dialog.transient(self)
        dialog.resizable(False, False)
        dialog.grab_set()

        ttk.Label(
            dialog,
            text=f"{row['codigo']} - {row['descricao']}",
            padding=(15, 15, 15, 5),
            wraplength=500,
        ).pack()

        is_cable = "CABO" in row["descricao"].upper()
        unit = (row["unidade"] or "").upper()
        meter_cable = is_cable and unit in ("M", "KG")

        quantity_frame = ttk.Frame(dialog, padding=(15, 5))
        quantity_frame.pack(fill="x")
        ttk.Label(
            quantity_frame,
            text="Metros:" if meter_cable else "Quantidade:",
        ).pack(side="left")
        quantity_entry = ttk.Entry(quantity_frame, width=12)
        quantity_entry.insert(0, "1")
        quantity_entry.pack(side="left", padx=5)

        kg_entry = None
        if meter_cable and unit == "KG":
            kg_frame = ttk.Frame(dialog, padding=(15, 5))
            kg_frame.pack(fill="x")
            ttk.Label(kg_frame, text="Conversão kg/m:").pack(side="left")
            kg_entry = ttk.Entry(kg_frame, width=12)
            kg_entry.insert(
                0,
                f"{self.estimate_kg_per_meter(row['descricao']):g}",
            )
            kg_entry.pack(side="left", padx=5)

        mode = tk.StringVar(value="Instalar")
        operation_frame = ttk.Frame(dialog, padding=(15, 5))
        operation_frame.pack(fill="x")
        for operation in ("Instalar", "Retirar", "Instalar/Retirar"):
            ttk.Radiobutton(
                operation_frame,
                text=operation,
                value=operation,
                variable=mode,
            ).pack(side="left", padx=8)

        buttons = ttk.Frame(dialog, padding=(15, 15))
        buttons.pack()

        def confirm():
            poste = self.require_poste()
            if poste is None:
                return
            try:
                value = float(quantity_entry.get().strip().replace(",", "."))
            except ValueError:
                messagebox.showwarning("Quantidade", "Informe uma quantidade válida.")
                return
            if value <= 0:
                messagebox.showwarning(
                    "Quantidade",
                    "A quantidade deve ser maior que zero.",
                )
                return

            quantity = value
            if meter_cable and unit == "KG":
                try:
                    kg_per_meter = float(
                        kg_entry.get().strip().replace(",", ".")
                    )
                except ValueError:
                    messagebox.showwarning("Conversão", "Informe kg/m válido.")
                    return
                if kg_per_meter < 0:
                    messagebox.showwarning("Conversão", "kg/m não pode ser negativo.")
                    return
                quantity = value * kg_per_meter

            operation = mode.get()
            operations = [(quantity, operation)]
            if operation == "Retirar":
                operations = [(-quantity, "Retirar")]
            elif operation == "Instalar/Retirar":
                operations = [
                    (quantity, "Instalar"),
                    (-quantity, "Retirar"),
                ]

            for item_quantity, item_operation in operations:
                self.temp_connection.execute(
                    "INSERT INTO lista_temporaria "
                    "(poste, codigo, descricao, quantidade, unidade, operacao, "
                    "categoria, reaproveitar, kit_codigo) "
                    "VALUES (?, ?, ?, ?, ?, ?, 'ITEM AVULSO', 0, NULL)",
                    (
                        poste,
                        row["codigo"],
                        row["descricao"],
                        item_quantity,
                        row["unidade"] or "",
                        item_operation,
                    ),
                )
            self.temp_connection.commit()
            self.refresh_temp_items()
            dialog.destroy()

        ttk.Button(buttons, text="Cancelar", command=dialog.destroy).pack(
            side="left", padx=5
        )
        ttk.Button(buttons, text="Adicionar", command=confirm).pack(
            side="left", padx=5
        )
        dialog.wait_window()

    def refresh_temp_items(self):
        for item in self.temp_tree.get_children():
            self.temp_tree.delete(item)
        self.temp_tree.tag_configure(
            "categoria",
            background="#5A5A5A",
            foreground="white",
            font=("TkDefaultFont", 9, "bold"),
        )
        rows = self.temp_connection.execute(
            "SELECT rowid, poste, codigo, descricao, quantidade, unidade, operacao, "
            "categoria, reaproveitar, kit_codigo "
            "FROM lista_temporaria "
            "ORDER BY categoria, poste, descricao, operacao"
        ).fetchall()
        categories = {}
        for row in rows:
            category = row["categoria"]
            if category not in categories:
                categories[category] = self.temp_tree.insert(
                    "",
                    "end",
                    iid=f"CATEGORY:{category}",
                    text=category,
                    open=True,
                    tags=("categoria",),
                    values=("", "", category, "", "", "", ""),
                )
            reaproveitar = "Sim" if row["reaproveitar"] == 1 else ""
            if row["operacao"] != "Retirar":
                reaproveitar = ""
            self.temp_tree.insert(
                categories[category],
                "end",
                iid=f"ROW:{row['rowid']}",
                values=(
                    row["poste"],
                    normalize_sap_code(row["codigo"]),
                    row["descricao"],
                    f"{row['quantidade']:g}",
                    row["unidade"] or "",
                    row["operacao"],
                    reaproveitar,
                ),
            )
        self.temp_count_label.config(text=f"{len(rows)} itens")

    def remove_temp_item(self):
        selection = self.temp_tree.selection()
        if not selection:
            return
        item_id = selection[0]
        if item_id.startswith("ROW:"):
            rowid = int(item_id.split(":", 1)[1])
            self.temp_connection.execute(
                "DELETE FROM lista_temporaria WHERE rowid = ?",
                (rowid,),
            )
            self.temp_connection.commit()
            self.refresh_temp_items()

    def on_temp_double_click(self, event=None):
        if event is None:
            return
        row_id = self.temp_tree.identify_row(event.y)
        if not row_id.startswith("ROW:"):
            return

        self.temp_tree.selection_set(row_id)
        self.temp_tree.focus(row_id)

        column_widths = [
            self.temp_tree.column(column, "width")
            for column in ("poste", "codigo", "descricao", "quantidade")
        ]
        poste_width = column_widths[0]
        codigo_width = column_widths[1]
        if poste_width <= event.x < poste_width + codigo_width:
            self.replace_temp_sap_code()
        else:
            self.edit_temp_quantity()

    def replace_temp_sap_code(self):
        selection = self.temp_tree.selection()
        if not selection:
            return
        item_id = selection[0]
        if not item_id.startswith("ROW:"):
            return

        rowid = int(item_id.split(":", 1)[1])
        current = self.temp_connection.execute(
            "SELECT rowid, codigo, descricao, unidade, categoria, kit_codigo "
            "FROM lista_temporaria WHERE rowid = ?",
            (rowid,),
        ).fetchone()
        if current is None:
            return

        dialog = tk.Toplevel(self)
        dialog.title("Alterar código SAP")
        dialog.transient(self)
        dialog.geometry("800x520")
        dialog.minsize(650, 400)
        dialog.grab_set()

        search_frame = ttk.Frame(dialog, padding=10)
        search_frame.pack(fill="x")
        ttk.Label(search_frame, text="Pesquisar:").pack(side="left")
        search_entry = ttk.Entry(search_frame, width=50)
        search_entry.pack(side="left", padx=5)

        result_tree = ttk.Treeview(
            dialog,
            columns=("codigo", "descricao", "unidade"),
            show="headings",
        )
        result_tree.heading("codigo", text="Código SAP")
        result_tree.heading("descricao", text="Descrição")
        result_tree.heading("unidade", text="UN")
        result_tree.column("codigo", width=120, stretch=False)
        result_tree.column("descricao", width=520, stretch=True)
        result_tree.column("unidade", width=70, stretch=False)
        result_tree.pack(fill="both", expand=True, padx=10)

        def search_items(_event=None):
            text = search_entry.get().strip()
            for item in result_tree.get_children():
                result_tree.delete(item)
            rows = self.connection.execute(
                "SELECT codigo, descricao, unidade FROM itens "
                "WHERE codigo LIKE ? OR descricao LIKE ? "
                "ORDER BY codigo LIMIT 500",
                (f"%{text}%", f"%{text}%"),
            ).fetchall()
            for row in rows:
                result_tree.insert(
                    "",
                    "end",
                    iid=row["codigo"],
                    values=(
                        normalize_sap_code(row["codigo"]),
                        row["descricao"],
                        row["unidade"] or "",
                    ),
                )

        search_entry.bind("<KeyRelease>", search_items)
        search_items()

        buttons = ttk.Frame(dialog, padding=10)
        buttons.pack(fill="x")
        selected = {"item": None}

        def confirm():
            selection = result_tree.selection()
            if not selection:
                messagebox.showwarning(
                    "Código SAP",
                    "Selecione o novo material.",
                )
                return
            selected["item"] = selection[0]

            new_item = self.connection.execute(
                "SELECT codigo, descricao, unidade "
                "FROM itens WHERE codigo = ?",
                (selected["item"],),
            ).fetchone()
            if new_item is None:
                return

            permanent = False
            if current["kit_codigo"]:
                permanent = messagebox.askyesno(
                    "Substituição permanente",
                    "Deseja substituir este código também no KIT "
                    f"{current['kit_codigo']} do banco de dados?",
                )

            if permanent:
                mnemonico = self.connection.execute(
                    "SELECT id FROM mnemonicos WHERE codigo = ?",
                    (current["kit_codigo"],),
                ).fetchone()
                old_item = self.connection.execute(
                    "SELECT id FROM itens WHERE codigo = ?",
                    (current["codigo"],),
                ).fetchone()
                if mnemonico is not None and old_item is not None:
                    new_item_id = self.connection.execute(
                        "SELECT id FROM itens WHERE codigo = ?",
                        (new_item["codigo"],),
                    ).fetchone()
                    if new_item_id is not None:
                        with self.connection:
                            self.connection.execute(
                                "DELETE FROM composicao "
                                "WHERE mnemonico_id = ? AND item_id = ?",
                                (mnemonico["id"], new_item_id["id"]),
                            )
                            self.connection.execute(
                                "UPDATE composicao SET item_id = ? "
                                "WHERE mnemonico_id = ? AND item_id = ?",
                                (
                                    new_item_id["id"],
                                    mnemonico["id"],
                                    old_item["id"],
                                ),
                            )

            self.temp_connection.execute(
                "UPDATE lista_temporaria "
                "SET codigo = ?, descricao = ?, unidade = ? "
                "WHERE rowid = ?",
                (
                    new_item["codigo"],
                    new_item["descricao"],
                    new_item["unidade"] or "",
                    rowid,
                ),
            )
            self.temp_connection.commit()
            self.refresh_temp_items()
            dialog.destroy()

        ttk.Button(buttons, text="Cancelar", command=dialog.destroy).pack(
            side="right", padx=5
        )
        ttk.Button(buttons, text="Confirmar", command=confirm).pack(
            side="right", padx=5
        )

    def estimate_kg_per_meter(self, description):
        description_upper = description.upper()

        mm_match = re.search(r"(\d+(?:[,.]\d+)?)\s*MM(?:2|²)", description_upper)
        if mm_match:
            area = float(mm_match.group(1).replace(",", "."))
        else:
            mcm_match = re.search(r"(\d+(?:[,.]\d+)?)\s*MCM", description_upper)
            if mcm_match:
                area = float(mcm_match.group(1).replace(",", ".")) * 0.5067
            else:
                awg_match = re.search(r"\b(4/0|3/0|2/0|1/0|[1-9][0-9]?)(?:\s*AWG|\b)", description_upper)
                awg_area = {
                    "4/0": 107.2,
                    "3/0": 85.0,
                    "2/0": 67.4,
                    "1/0": 53.5,
                    "2": 33.6,
                    "4": 21.2,
                    "6": 13.3,
                    "8": 8.4,
                    "10": 5.3,
                }
                area = awg_area.get(awg_match.group(1)) if awg_match else 0

        if area <= 0:
            return 0.0
        if "COBRE" in description_upper or "CU " in f" {description_upper} ":
            return area * 0.00896
        if "CAA" in description_upper:
            return area * 0.0027 * 1.15
        return area * 0.0027

    def edit_temp_quantity(self, _event=None):
        selection = self.temp_tree.selection()
        if not selection:
            return
        item_id = selection[0]
        if not item_id.startswith("ROW:"):
            return

        rowid = int(item_id.split(":", 1)[1])
        row = self.temp_connection.execute(
            "SELECT rowid, poste, codigo, descricao, quantidade, unidade, "
            "operacao, categoria, reaproveitar, kit_codigo "
            "FROM lista_temporaria WHERE rowid = ?",
            (rowid,),
        ).fetchone()
        if row is None:
            return

        convert_meters = (
            row["categoria"] in ("CONDUTOR", "RAMAL")
            and row["unidade"] == "KG"
        )
        dialog = tk.Toplevel(self)
        dialog.title("Alterar quantidade")
        dialog.transient(self)
        dialog.resizable(False, False)
        dialog.grab_set()

        ttk.Label(
            dialog,
            text=f"{row['codigo']} - {row['descricao']}",
            padding=(15, 15, 15, 5),
            wraplength=500,
        ).pack()

        quantity_label = "Metros:" if convert_meters else "Quantidade:"
        quantity_frame = ttk.Frame(dialog, padding=(15, 5))
        quantity_frame.pack(fill="x")
        ttk.Label(quantity_frame, text=quantity_label).pack(side="left")
        quantity_entry = ttk.Entry(quantity_frame, width=14)
        quantity_entry.insert(0, "0" if convert_meters else f"{abs(row['quantidade']):g}")
        quantity_entry.pack(side="left", padx=5)

        kg_entry = None
        if convert_meters:
            kg_frame = ttk.Frame(dialog, padding=(15, 5))
            kg_frame.pack(fill="x")
            ttk.Label(kg_frame, text="Conversão kg/m:").pack(side="left")
            kg_entry = ttk.Entry(kg_frame, width=14)
            kg_entry.insert(0, f"{self.estimate_kg_per_meter(row['descricao']):g}")
            kg_entry.pack(side="left", padx=5)

        reaproveitar_var = tk.BooleanVar(value=bool(row["reaproveitar"]))
        if row["operacao"] == "Retirar":
            ttk.Checkbutton(
                dialog,
                text="Reaproveitar",
                variable=reaproveitar_var,
            ).pack(anchor="w", padx=15, pady=5)

        def confirm():
            try:
                value = float(quantity_entry.get().strip().replace(",", "."))
                if value < 0:
                    raise ValueError
                quantity = value
                if convert_meters:
                    try:
                        kg_per_meter = float(kg_entry.get().strip().replace(",", "."))
                    except ValueError:
                        messagebox.showwarning("Conversão", "Informe kg/m válido.")
                        return
                    if kg_per_meter < 0:
                        messagebox.showwarning("Conversão", "kg/m não pode ser negativo.")
                        return
                    quantity = value * kg_per_meter
                if row["operacao"] == "Retirar":
                    quantity = -quantity
            except ValueError:
                messagebox.showwarning("Quantidade", "Informe uma quantidade válida.")
                return

            self.temp_connection.execute(
                "UPDATE lista_temporaria "
                "SET quantidade = ?, reaproveitar = ? "
                "WHERE rowid = ?",
                (
                    quantity,
                    1 if reaproveitar_var.get() else 2,
                    rowid,
                ),
            )
            self.temp_connection.commit()
            self.refresh_temp_items()
            dialog.destroy()

        buttons = ttk.Frame(dialog, padding=(15, 15))
        buttons.pack()
        ttk.Button(buttons, text="Cancelar", command=dialog.destroy).pack(
            side="left", padx=5
        )
        ttk.Button(buttons, text="Salvar", command=confirm).pack(
            side="left", padx=5
        )
        dialog.wait_window()

    def toggle_reaproveitar(self, _event=None):
        selection = self.temp_tree.selection()
        if not selection:
            return
        item_id = selection[0]
        if not item_id.startswith("ROW:"):
            return
        values = self.temp_tree.item(item_id, "values")
        if len(values) < 7 or values[5] != "Retirar":
            return
        rowid = int(item_id.split(":", 1)[1])
        marked = self.temp_connection.execute(
            "SELECT reaproveitar FROM lista_temporaria WHERE rowid = ?",
            (rowid,),
        ).fetchone()
        if marked is None:
            return
        self.temp_connection.execute(
            "UPDATE lista_temporaria SET reaproveitar = ? WHERE rowid = ?",
            (0 if marked["reaproveitar"] else 1, rowid),
        )
        self.temp_connection.commit()
        self.refresh_temp_items()

    def clear_temp_items(self):
        if not self.temp_connection.execute(
            "SELECT 1 FROM lista_temporaria LIMIT 1"
        ).fetchone():
            return
        if messagebox.askyesno("Limpar lista", "Remover todos os itens temporários?"):
            self.temp_connection.execute("DELETE FROM lista_temporaria")
            self.temp_connection.commit()
            self.refresh_temp_items()

    def export_csv(self):
        rows = self.temp_connection.execute(
            "SELECT poste, codigo, descricao, quantidade, unidade, operacao, "
            "categoria, reaproveitar "
            "FROM lista_temporaria "
            "ORDER BY poste, operacao DESC, descricao"
        ).fetchall()
        if not rows:
            messagebox.showwarning(
                "Exportar",
                "A lista temporária está vazia.",
            )
            return

        reaproveitar_keys = {
            (row["poste"], row["codigo"])
            for row in rows
            if row["operacao"] == "Retirar" and row["reaproveitar"]
        }
        export_rows = [
            row
            for row in rows
            if not (
                row["operacao"] == "Instalar"
                and (row["poste"], row["codigo"]) in reaproveitar_keys
            )
        ]

        summary = "Materiais da lista temporária:\n\n"
        for operation in ("Instalar", "Retirar"):
            operation_rows = [
                row for row in export_rows if row["operacao"] == operation
            ]
            if not operation_rows:
                continue
            summary += f"{operation.upper()}:\n"
            for row in operation_rows:
                summary += (
                    f"- [{row['categoria']}] Poste {row['poste']}: "
                    f"{normalize_sap_code(row['codigo'])} - "
                    f"{row['descricao']} | {row['quantidade']:g} "
                    f"{row['unidade'] or ''}\n"
                )
            summary += "\n"

        summary_dialog = tk.Toplevel(self)
        summary_dialog.title("Confirmar exportação")
        summary_dialog.transient(self)
        summary_dialog.geometry("700x500")

        text = tk.Text(summary_dialog, wrap="word", padx=10, pady=10)
        text.insert("1.0", summary)
        text.configure(state="disabled")
        text.pack(fill="both", expand=True)

        confirmed = {"value": False}
        buttons = ttk.Frame(summary_dialog, padding=10)
        buttons.pack(fill="x")

        def confirm_export():
            confirmed["value"] = True
            summary_dialog.destroy()

        ttk.Button(
            buttons,
            text="Cancelar",
            command=summary_dialog.destroy,
        ).pack(side="right", padx=5)
        ttk.Button(
            buttons,
            text="Exportar CSV",
            command=confirm_export,
        ).pack(side="right", padx=5)
        summary_dialog.wait_window()
        if not confirmed["value"]:
            return

        path = filedialog.asksaveasfilename(
            title="Exportar lista de materiais",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
        )
        if not path:
            return

        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file, delimiter=";")
            writer.writerow(
                ["Poste", "Codigo", "Descricao", "Quantidade", "Unidade",
                 "Operacao", "Classificacao"]
            )
            for row in rows:
                writer.writerow(
                    [
                        row["poste"],
                        normalize_sap_code(row["codigo"]),
                        row["descricao"],
                        f"{row['quantidade']:g}",
                        row["unidade"] or "",
                        row["operacao"],
                        row["categoria"],
                    ]
                )
        messagebox.showinfo("Exportar", "Lista temporária exportada com sucesso.")

    def destroy(self):
        if getattr(self, "connection", None):
            self.connection.close()
        if getattr(self, "temp_connection", None):
            self.temp_connection.close()
        super().destroy()


if __name__ == "__main__":
    Application().mainloop()
