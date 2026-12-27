import re
import sqlite3
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import Workbook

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
        self.point_operation_summary = {}
        self.create_widgets()
        self.load_categories()
        self.search()

    def create_widgets(self):
        tabs = ttk.Notebook(self)
        tabs.pack(fill="both", expand=True)
        self.tabs = tabs
        old_tab = ttk.Frame(tabs)
        new_tab = ttk.Frame(tabs)
        tabs.add(old_tab, text="Versão anterior")
        tabs.add(new_tab, text="Nova versão")
        self.old_tab = old_tab
        self.new_tab = new_tab

        toolbar = ttk.Frame(old_tab, padding=10)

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

        ttk.Button(toolbar, text="Exportar Excel", command=self.export_excel).pack(
            side="right"
        )
        ttk.Button(toolbar, text="Ajuda", command=self.show_help).pack(
            side="right", padx=(0, 5)
        )

        point_frame = ttk.LabelFrame(new_tab, text="Substituição no ponto de trabalho", padding=8)

        self.point_vars = {}
        self.point_widgets = {}

        point_container = ttk.Frame(point_frame)
        point_container.pack(fill="x", pady=(0, 8))
        ttk.Label(point_container, text="Ponto de Trabalho").pack(anchor="w")
        point_poste_var = tk.StringVar()
        self.point_vars["point_poste"] = point_poste_var
        point_poste_widget = ttk.Entry(point_container, textvariable=point_poste_var, width=24)
        point_poste_widget.pack(anchor="w")
        self.point_widgets["point_poste"] = point_poste_widget

        self.install_var = tk.BooleanVar(value=False)
        self.remove_var = tk.BooleanVar(value=False)

        def create_operation_fields(operation, prefix):
            section = ttk.Frame(point_frame)
            section.pack(fill="x", pady=(4, 8))
            header = ttk.Frame(section)
            header.pack(fill="x")
            variable = self.remove_var if operation == "Retirar" else self.install_var
            ttk.Checkbutton(
                header,
                text=f"{operation}:",
                variable=variable,
            ).pack(side="left")

            fields_frame = ttk.Frame(section)
            fields_frame.pack(fill="x", pady=(4, 0))
            for column, (label, suffix) in enumerate((
                ("Tipo do Poste", "pole_type"),
                ("Estrutura Primária", "primary"),
                ("Estrutura Secundária", "secondary"),
            )):
                name = f"{prefix}_{suffix}"
                container = ttk.Frame(fields_frame)
                container.grid(row=0, column=column, padx=(0, 8), sticky="ew")
                fields_frame.columnconfigure(column, weight=1)
                ttk.Label(container, text=label).pack(anchor="w")
                var = tk.StringVar()
                self.point_vars[name] = var
                widget = ttk.Combobox(container, textvariable=var, state="normal")
                widget.pack(fill="x")
                self.point_widgets[name] = widget

        fields_frame = ttk.Frame(point_frame)
        fields_frame.pack(fill="x", pady=(4, 0))
        for column, (label, suffix) in enumerate((
            ("Tipo do Poste", "pole_type"),
            ("Estrutura Primária", "primary"),
            ("Estrutura Secundária", "secondary"),
        )):
            container = ttk.Frame(fields_frame)
            container.grid(row=0, column=column, padx=(0, 8), sticky="ew")
            fields_frame.columnconfigure(column, weight=1)
            ttk.Label(container, text=label).pack(anchor="w")
            var = tk.StringVar()
            name = f"point_{suffix}"
            self.point_vars[name] = var
            widget = ttk.Combobox(container, textvariable=var, state="normal")
            widget.pack(fill="x")
            self.point_widgets[name] = widget

        actions = ttk.Frame(point_frame)
        actions.pack(fill="x", pady=(8, 0))
        ttk.Checkbutton(actions, text="Instalar", variable=self.install_var).pack(side="left")
        ttk.Checkbutton(actions, text="Retirar", variable=self.remove_var).pack(
            side="left", padx=(10, 0)
        )
        ttk.Button(
            actions,
            text="Carregar seleção",
            command=self.load_selected_point_operations,
        ).pack(side="right")

        for column in range(4):
            point_frame.columnconfigure(column, weight=1)

        new_temp_frame = ttk.Frame(new_tab)
        new_temp_buttons = ttk.Frame(new_temp_frame)
        new_temp_buttons.pack(side="top", fill="x", pady=(0, 5))
        ttk.Button(
            new_temp_buttons,
            text="Remover selecionado",
            command=self.remove_temp_item,
        ).pack(side="right", padx=(5, 0))
        ttk.Button(
            new_temp_buttons,
            text="Limpar lista",
            command=self.clear_temp_items,
        ).pack(side="right")
        ttk.Button(
            new_temp_buttons,
            text="Reaproveitar",
            command=self.calculate_reaproveitamento,
        ).pack(side="right", padx=(0, 5))
        ttk.Button(
            new_temp_buttons,
            text="Exportar Excel",
            command=self.export_excel,
        ).pack(side="right", padx=(0, 5))
        self.new_temp_count_label = ttk.Label(new_temp_buttons, text="0 itens")
        self.new_temp_count_label.pack(side="right", padx=10)

        self.new_temp_tree = ttk.Treeview(
            new_temp_frame,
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
            self.new_temp_tree.heading(column, text=label)
            self.new_temp_tree.column(
                column,
                width=width,
                stretch=column == "descricao",
            )
        new_temp_scroll = ttk.Scrollbar(
            new_temp_frame,
            orient="vertical",
            command=self.new_temp_tree.yview,
        )
        self.new_temp_tree.configure(yscrollcommand=new_temp_scroll.set)
        self.new_temp_tree.pack(side="left", fill="both", expand=True)
        new_temp_scroll.pack(side="right", fill="y")
        self.new_temp_tree.bind("<Double-1>", self.on_new_temp_double_click)

        main_paned = ttk.Panedwindow(old_tab, orient="vertical")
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
        ttk.Button(
            button_column,
            text="Reaproveitar",
            command=self.calculate_reaproveitamento,
        ).pack(fill="x", pady=(3, 0))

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

        self.point_vars["point_poste"].trace_add(
            "write",
            lambda *_args: self.sync_poste_from_point(),
        )
        self.poste_entry.bind("<KeyRelease>", lambda _event: self.sync_point_from_poste())
        self.load_point_structures()

        footer = ttk.Frame(old_tab)
        ttk.Label(
            footer,
            text="Copyright - Eliezer Temperani - C058541 - CEBE - Cemig",
            anchor="e",
            padding=(5, 2),
        ).pack(side="right")

        self.point_frame = point_frame
        self.new_temp_frame = new_temp_frame
        self.toolbar = toolbar
        self.footer = footer
        tabs.bind("<<NotebookTabChanged>>", lambda _event: self.show_selected_tab())
        self.show_selected_tab()
        self.after(100, self.align_layout)

    def on_new_temp_double_click(self, event=None):
        self.temp_tree = self.new_temp_tree
        self.on_temp_double_click(event)

    def show_selected_tab(self):
        if not hasattr(self, "tabs"):
            return
        is_new = self.tabs.index(self.tabs.select()) == 1
        target = self.new_tab if is_new else self.old_tab

        self.toolbar.pack_forget()
        self.main_paned.pack_forget()
        self.footer.pack_forget()
        self.point_frame.pack_forget()
        self.new_temp_frame.pack_forget()

        if is_new:
            self.point_frame.pack(in_=target, fill="x", padx=10, pady=(8, 8))
            self.new_temp_frame.pack(in_=target, fill="both", expand=True, padx=10, pady=(0, 10))
            self.temp_tree = self.new_temp_tree
        else:
            self.toolbar.pack(in_=target, fill="x")
            self.main_paned.pack(in_=target, fill="both", expand=True, padx=10, pady=(0, 10))
            self.footer.pack(in_=target, side="bottom", fill="x")
            self.temp_tree = getattr(self, "_old_temp_tree", self.temp_tree)

        if not is_new:
            self._old_temp_tree = self.temp_tree

    def load_point_structures(self):
        pole_rows = self.connection.execute(
            "SELECT m.codigo, m.descricao "
            "FROM mnemonicos m "
            "JOIN categorias c ON c.id = m.categoria_id "
            "WHERE c.nome = 'POSTE' "
            "ORDER BY m.descricao "
            "LIMIT 5000"
        ).fetchall()
        pole_values = [""] + [
            f"{row['codigo']} - {row['descricao']}" for row in pole_rows
        ]
        self.all_pole_values = pole_values
        pole_field = "point_pole_type"
        primary_field = "point_primary"
        secondary_field = "point_secondary"
        self.point_widgets[pole_field]["values"] = pole_values
        self.point_widgets[primary_field]["values"] = [""]
        self.point_widgets[secondary_field]["values"] = [""]
        self.point_widgets[pole_field].bind(
            "<<ComboboxSelected>>",
            lambda _event: self.filter_point_structures("point"),
        )
        self.point_widgets[pole_field].bind(
            "<KeyRelease>",
            lambda _event: self.filter_pole_choices("point"),
        )
        for field in (primary_field, secondary_field):
            self.point_widgets[field].bind(
                "<KeyRelease>",
                lambda _event, f=field: self.filter_point_choice(f),
            )

    def filter_pole_choices(self, prefix):
        pole_field = f"{prefix}_pole_type"
        text = self.point_vars[pole_field].get().strip().lower()
        all_values = list(self.all_pole_values)
        filtered = [value for value in all_values if not text or text in value.lower()]
        self.point_widgets[pole_field]["values"] = filtered
        exact_matches = [value for value in filtered if value.lower() == text]
        if exact_matches:
            self.filter_point_structures(prefix)

    def filter_point_choice(self, field):
        text = self.point_vars[field].get().strip().lower()
        prefix = field.rsplit("_", 1)[0]
        category = "PRIMARIO" if field.endswith("_primary") else "SECUNDARIO"
        family = self.pole_family(prefix)
        capacity = self.pole_capacity(prefix)
        rows = self.connection.execute(
            "SELECT m.codigo, m.descricao "
            "FROM mnemonicos m "
            "JOIN categorias c ON c.id = m.categoria_id "
            "WHERE c.nome = ? "
            "ORDER BY m.descricao "
            "LIMIT 5000",
            (category,),
        ).fetchall()
        values = [""]
        for row in rows:
            label = f"{row['codigo']} - {row['descricao']}"
            description = f" {row['descricao'].upper()} "
            matches_family = not family or bool(re.search(rf"\b{family}\b", description))
            matches_capacity = True
            if capacity:
                if capacity == "MIL":
                    matches_capacity = bool(re.search(r"\b(?:MIL|1000)\b", description))
                else:
                    matches_capacity = bool(re.search(rf"\b{re.escape(capacity)}\b", description))
            if matches_family and matches_capacity and (
                not text or text in label.lower()
            ):
                values.append(label)
        self.point_widgets[field]["values"] = values

    def pole_family(self, prefix):
        value = self.point_vars[f"{prefix}_pole_type"].get().strip()
        code = value.split(" - ", 1)[0].upper()
        if code.startswith("PD") or re.search(r"\bDT\b", value.upper()):
            return "DT"
        if code.startswith("PM") or re.search(r"\bMD\b", value.upper()):
            return "MD"
        if code.startswith("PC") or re.search(r"\bCC\b", value.upper()):
            return "CC"
        return None

    def pole_capacity(self, prefix):
        value = self.point_vars[f"{prefix}_pole_type"].get().upper()
        match = re.search(r"(?:-|\s)(\d{2,4})\s*(?:DAN|DAN)", value)
        if match:
            capacity = match.group(1)
            return "MIL" if capacity == "1000" else capacity
        if re.search(r"\b(?:MIL|1000)\b", value):
            return "MIL"
        return None

    def filter_point_structures(self, prefix):
        family = self.pole_family(prefix)
        capacity = self.pole_capacity(prefix)
        primary_field = f"{prefix}_primary"
        secondary_field = f"{prefix}_secondary"
        self.point_vars[primary_field].set("")
        self.point_vars[secondary_field].set("")
        for field, category in (
            (primary_field, "PRIMARIO"),
            (secondary_field, "SECUNDARIO"),
        ):
            rows = []
            if family:
                rows = self.connection.execute(
                    "SELECT m.codigo, m.descricao "
                    "FROM mnemonicos m "
                    "JOIN categorias c ON c.id = m.categoria_id "
                    "WHERE c.nome = ? "
                    "ORDER BY m.descricao "
                    "LIMIT 5000",
                    (category,),
                ).fetchall()
            values = [""]
            for row in rows:
                description = f" {row['descricao'].upper()} "
                matches_family = re.search(rf"\b{family}\b", description)
                matches_capacity = True
                if capacity:
                    if capacity == "MIL":
                        matches_capacity = bool(re.search(r"\b(?:MIL|1000)\b", description))
                    else:
                        matches_capacity = bool(
                            re.search(rf"\b{re.escape(capacity)}\b", description)
                        )
                if matches_family and matches_capacity:
                    values.append(f"{row['codigo']} - {row['descricao']}")
            self.point_widgets[field]["values"] = values

    def sync_poste_from_point(self):
        if self.point_vars["point_poste"].get() != self.poste_entry.get():
            self.poste_entry.delete(0, "end")
            self.poste_entry.insert(0, self.point_vars["point_poste"].get())

    def sync_point_from_poste(self):
        if self.point_vars["point_poste"].get() != self.poste_entry.get():
            self.point_vars["point_poste"].set(self.poste_entry.get())

    def point_structure_code(self, field):
        value = self.point_vars[field].get().strip()
        return value.split(" - ", 1)[0] if value else None

    def load_selected_point_operations(self):
        if not self.install_var.get() and not self.remove_var.get():
            messagebox.showwarning(
                "Operação",
                "Selecione Instalar, Retirar ou ambos.",
            )
            return
        poste = self.require_poste()
        if poste is None:
            return
        mnemonicos = []
        for suffix in ("pole_type", "primary", "secondary"):
            code = self.point_structure_code(f"point_{suffix}")
            if code:
                mnemonicos.append(code)
        if not mnemonicos:
            messagebox.showwarning(
                "Estruturas",
                "Selecione pelo menos uma estrutura existente para carregar a retirada.",
            )
            return

        selected_values = {
            "pole_type": self.point_vars["point_pole_type"].get().strip(),
            "primary": self.point_vars["point_primary"].get().strip(),
            "secondary": self.point_vars["point_secondary"].get().strip(),
        }
        operations = []
        if self.install_var.get():
            operations.append("Instalar")
        if self.remove_var.get():
            operations.append("Retirar")
        for operation in operations:
            operation_summary = self.point_operation_summary.setdefault(operation, {})
            for field, value in selected_values.items():
                if not value:
                    continue
                field_values = operation_summary.setdefault(field, [])
                if value not in field_values:
                    field_values.append(value)

        previous_mode = self.mnemonico_mode
        for operation in operations:
            self.mnemonico_mode = operation
            for mnemonic in mnemonicos:
                rows = self.get_composition_rows(mnemonic)
                if not rows:
                    continue
                cable_quantities = {}
                for row in rows:
                    code = normalize_sap_code(row["codigo"])
                    unit = (row["unidade"] or "").upper()
                    category = str(row["categoria"]).upper()
                    if unit in ("M", "KG") and (
                        "CONDUTOR" in category or "RAMAL" in category
                    ):
                        cable_quantities[code] = float(row["quantidade"])
                self.insert_kit_rows(poste, rows, cable_quantities, mnemonic)
        self.mnemonico_mode = previous_mode
        for field in ("point_pole_type", "point_primary", "point_secondary"):
            self.point_vars[field].set("")
        for field in ("point_primary", "point_secondary"):
            self.point_widgets[field]["values"] = [""]
        self.install_var.set(False)
        self.remove_var.set(False)
        messagebox.showinfo(
            "Operação",
            "Materiais das estruturas selecionadas foram carregados.",
        )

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

        PONTO DE TRABALHO
        1. Informe o Ponto de Trabalho.
        2. Selecione o Tipo do Poste. As estruturas primária e secundária serão
        filtradas conforme o tipo selecionado.
        Deixe um campo em branco quando não houver substituição desse item.
        3. Selecione Instalar, Retirar ou ambos e clique em "Carregar seleção".
        Os materiais das estruturas selecionadas serão adicionados à lista conforme
        as operações escolhidas.
        4. Depois, selecione os kits ou materiais que serão instalados no local.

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
Clique em Exportar Excel.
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
        rows = self.temp_connection.execute(
            "SELECT rowid, poste, codigo, descricao, quantidade, unidade, operacao, "
            "categoria, reaproveitar, kit_codigo "
            "FROM lista_temporaria "
            "ORDER BY categoria, poste, descricao, operacao"
        ).fetchall()
        old_temp_tree = getattr(self, "_old_temp_tree", self.temp_tree)
        for tree, count_label in (
            (old_temp_tree, self.temp_count_label),
            (self.new_temp_tree, self.new_temp_count_label),
        ):
            for item in tree.get_children():
                tree.delete(item)
            tree.tag_configure(
                "categoria",
                background="#5A5A5A",
                foreground="white",
                font=("TkDefaultFont", 9, "bold"),
            )
            tree.tag_configure(
                "codigo_repetido",
                background="#FFF2CC",
                foreground="#7F6000",
            )
            code_operations = {}
            for row in rows:
                code = normalize_sap_code(row["codigo"])
                code_operations.setdefault(code, set()).add(row["operacao"])
            highlighted_codes = {
                code
                for code, operations in code_operations.items()
                if "Instalar" in operations and "Retirar" in operations
            }
            categories = {}
            for row in rows:
                category = row["categoria"]
                if category not in categories:
                    category_summary = self.category_operation_summary(category)
                    categories[category] = tree.insert(
                        "",
                        "end",
                        iid=f"CATEGORY:{category}",
                        text=category,
                        open=True,
                        tags=("categoria",),
                        values=("", "", category_summary or category, "", "", "", ""),
                    )
                reaproveitar = "Sim" if row["reaproveitar"] == 1 else ""
                if row["operacao"] != "Retirar":
                    reaproveitar = ""
                code = normalize_sap_code(row["codigo"])
                tree.insert(
                    categories[category],
                    "end",
                    iid=f"ROW:{row['rowid']}",
                    tags=("codigo_repetido",) if code in highlighted_codes else (),
                    values=(
                        row["poste"],
                        code,
                        row["descricao"],
                        f"{row['quantidade']:g}",
                        row["unidade"] or "",
                        row["operacao"],
                        reaproveitar,
                    ),
                )
            count_label.config(text=f"{len(rows)} itens")

    def category_operation_summary(self, category):
        category_key = {
            "POSTE": "pole_type",
            "PRIMARIO": "primary",
            "SECUNDARIO": "secondary",
        }.get(category)
        if not category_key:
            return ""

        labels = {
            "pole_type": "Tipo de Poste",
            "primary": "Estrutura Primária",
            "secondary": "Estrutura Secundária",
        }
        summary_parts = []
        for operation_name in ("Retirar", "Instalar"):
            values = self.point_operation_summary.get(operation_name, {}).get(
                category_key,
                [],
            )
            for value in values:
                summary_parts.append(
                    f"{operation_name}: {labels[category_key]}: {value}"
                )
        return " | ".join(summary_parts)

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
        dialog.geometry("800x580")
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

        permanent_frame = ttk.LabelFrame(
            dialog,
            text="Alterar no banco de dados:",
            padding=(10, 5),
        )
        permanent_frame.pack(fill="x", padx=10, pady=(0, 5))
        permanent_var = tk.StringVar(value="Não")
        ttk.Radiobutton(
            permanent_frame,
            text="SIM",
            value="Sim",
            variable=permanent_var,
        ).pack(side="left", padx=(0, 15))
        ttk.Radiobutton(
            permanent_frame,
            text="NÃO",
            value="Não",
            variable=permanent_var,
        ).pack(side="left")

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

            permanent = permanent_var.get() == "Sim"

            if permanent:
                old_item = self.connection.execute(
                    "SELECT id FROM itens WHERE codigo = ?",
                    (current["codigo"],),
                ).fetchone()
                new_item_id = self.connection.execute(
                    "SELECT id FROM itens WHERE codigo = ?",
                    (new_item["codigo"],),
                ).fetchone()
                if old_item is not None and new_item_id is not None:
                    old_item_id = old_item["id"]
                    replacement_item_id = new_item_id["id"]
                    if old_item_id != replacement_item_id:
                        with self.connection:
                            mnemonico_ids = [
                                row["mnemonico_id"]
                                for row in self.connection.execute(
                                    "SELECT mnemonico_id FROM composicao "
                                    "WHERE item_id = ?",
                                    (old_item_id,),
                                ).fetchall()
                            ]
                            for mnemonico_id in mnemonico_ids:
                                self.connection.execute(
                                    "DELETE FROM composicao "
                                    "WHERE mnemonico_id = ? AND item_id = ?",
                                    (mnemonico_id, replacement_item_id),
                                )
                            self.connection.execute(
                                "UPDATE composicao SET item_id = ? "
                                "WHERE item_id = ?",
                                (replacement_item_id, old_item_id),
                            )
                            self.connection.execute(
                                "DELETE FROM itens WHERE id = ?",
                                (old_item_id,),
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

    def calculate_reaproveitamento(self):
        rows = self.temp_connection.execute(
            "SELECT poste, codigo, descricao, quantidade, operacao "
            "FROM lista_temporaria "
            "WHERE operacao IN ('Instalar', 'Retirar')"
        ).fetchall()
        if not rows:
            messagebox.showwarning(
                "Reaproveitamento",
                "Não há materiais instalados ou retirados para calcular.",
            )
            return

        totals = {}
        descriptions = {}
        for row in rows:
            code = normalize_sap_code(row["codigo"])
            key = (row["poste"], code)
            totals.setdefault(key, {"Instalar": 0.0, "Retirar": 0.0})
            totals[key][row["operacao"]] += abs(float(row["quantidade"]))
            descriptions[key] = row["descricao"]

        calculations = []
        for (poste, code), quantities in sorted(totals.items()):
            installed = quantities["Instalar"]
            removed = quantities["Retirar"]
            reused = min(installed, removed)
            returned = max(removed - reused, 0.0)
            if removed or installed:
                calculations.append(
                    (poste, code, descriptions[(poste, code)], removed, reused, returned)
                )

        dialog = tk.Toplevel(self)
        dialog.title("Cálculo de reaproveitamento")
        dialog.transient(self)
        dialog.geometry("900x520")
        dialog.minsize(750, 400)

        ttk.Label(
            dialog,
            text="Reutilizado = menor quantidade entre retirada e instalação. "
                 "Devolver = retirada que não será reutilizada.",
            padding=(10, 10),
            wraplength=850,
        ).pack(anchor="w")

        tree = ttk.Treeview(
            dialog,
            columns=("poste", "codigo", "descricao", "retirar", "reutilizar", "devolver"),
            show="headings",
        )
        for column, label, width in (
            ("poste", "Ponto", 90),
            ("codigo", "Código", 90),
            ("descricao", "Descrição", 390),
            ("retirar", "Retirado", 90),
            ("reutilizar", "Reutilizar", 90),
            ("devolver", "Devolver", 90),
        ):
            tree.heading(column, text=label)
            tree.column(column, width=width, stretch=column == "descricao")
        tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        for poste, code, description, removed, reused, returned in calculations:
            tree.insert(
                "",
                "end",
                values=(
                    poste,
                    code,
                    description,
                    f"{removed:g}",
                    f"{reused:g}",
                    f"{returned:g}",
                ),
            )

        def apply_reaproveitamento():
            removal_rows = self.temp_connection.execute(
                "SELECT rowid, poste, codigo "
                "FROM lista_temporaria "
                "WHERE operacao = 'Retirar'"
            ).fetchall()
            for (poste, code), quantities in totals.items():
                reused = min(quantities["Instalar"], quantities["Retirar"])
                for removal in removal_rows:
                    if (
                        removal["poste"] == poste
                        and normalize_sap_code(removal["codigo"]) == code
                    ):
                        self.temp_connection.execute(
                            "UPDATE lista_temporaria SET reaproveitar = ? "
                            "WHERE rowid = ?",
                            (1 if reused > 0 else 0, removal["rowid"]),
                        )
            self.temp_connection.commit()
            self.refresh_temp_items()
            dialog.destroy()
            messagebox.showinfo(
                "Reaproveitamento",
                "Cálculo concluído e itens reaproveitados marcados.",
            )

        buttons = ttk.Frame(dialog, padding=(10, 0, 10, 10))
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Fechar", command=dialog.destroy).pack(side="right")
        ttk.Button(
            buttons,
            text="Aplicar marcação",
            command=apply_reaproveitamento,
        ).pack(side="right", padx=(0, 5))

    def clear_temp_items(self):
        if not self.temp_connection.execute(
            "SELECT 1 FROM lista_temporaria LIMIT 1"
        ).fetchone():
            return
        if messagebox.askyesno("Limpar lista", "Remover todos os itens temporários?"):
            self.temp_connection.execute("DELETE FROM lista_temporaria")
            self.temp_connection.commit()
            self.point_operation_summary = {}
            self.refresh_temp_items()

    def export_excel(self):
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
            (str(row["poste"]), normalize_sap_code(row["codigo"]))
            for row in rows
            if row["operacao"] == "Retirar" and row["reaproveitar"]
        }

        grouped = {}
        for row in rows:
            key = (str(row["poste"]), normalize_sap_code(row["codigo"]))
            operation = row["operacao"]
            if operation not in ("Instalar", "Retirar"):
                continue
            group = grouped.setdefault(
                key,
                {
                    "poste": row["poste"],
                    "codigo": normalize_sap_code(row["codigo"]),
                    "descricao": row["descricao"],
                    "unidade": row["unidade"] or "",
                    "categoria": row["categoria"],
                    "Instalar": 0.0,
                    "Retirar": 0.0,
                },
            )
            group[operation] += abs(float(row["quantidade"]))

        export_rows = []
        for (poste, code), quantities in grouped.items():
            metadata = quantities
            if (poste, code) in reaproveitar_keys:
                installed = quantities["Instalar"]
                removed = quantities["Retirar"]
                balance = installed - removed
                if balance > 0:
                    export_rows.append(
                        {
                            **metadata,
                            "quantidade": balance,
                            "operacao": "Instalar",
                        }
                    )
                elif balance < 0:
                    export_rows.append(
                        {
                            **metadata,
                            "quantidade": abs(balance),
                            "operacao": "Retirar",
                        }
                    )
                continue

            for operation in ("Instalar", "Retirar"):
                quantity = quantities[operation]
                if quantity > 0:
                    export_rows.append(
                        {
                            **metadata,
                            "quantidade": quantity,
                            "operacao": operation,
                        }
                    )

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
            text="Exportar Excel",
            command=confirm_export,
        ).pack(side="right", padx=5)
        summary_dialog.wait_window()
        if not confirmed["value"]:
            return

        path = filedialog.asksaveasfilename(
            title="Exportar lista de materiais",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Lista de Materiais"
        sheet.append(
            ["Poste", "Codigo", "Descricao", "Quantidade", "Unidade",
             "Operacao", "Classificacao"]
        )
        for row in export_rows:
            sheet.append(
                [
                    row["poste"],
                    row["codigo"],
                    row["descricao"],
                    float(row["quantidade"]),
                    row["unidade"],
                    row["operacao"],
                    row["categoria"],
                ]
            )
        workbook.save(path)
        messagebox.showinfo("Exportar", "Lista temporária exportada com sucesso.")

    def destroy(self):
        if getattr(self, "connection", None):
            self.connection.close()
        if getattr(self, "temp_connection", None):
            self.temp_connection.close()
        super().destroy()


if __name__ == "__main__":
    Application().mainloop()
