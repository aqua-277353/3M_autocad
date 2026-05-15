import tkinter as tk
from tkinter import ttk

import customtkinter as ctk


class BlocksTab(ctk.CTkFrame):
    def __init__(self, parent, schema_names=None, active_schema: str = "schema_1") -> None:
        super().__init__(parent)
        self.pack(fill="both", expand=True)
        self._schema_names = list(schema_names or [active_schema])

        toolbar = ctk.CTkFrame(self)
        toolbar.pack(fill="x", pady=(0, 8))

        schema_label = ctk.CTkLabel(toolbar, text="Table type")
        schema_label.pack(side="left", padx=(0, 8))

        self.schema_var = ctk.StringVar(value=active_schema)
        self.schema_combo = ctk.CTkComboBox(
            toolbar,
            values=self._schema_names,
            variable=self.schema_var,
            width=160,
            state="readonly",
        )
        self.schema_combo.pack(side="left", padx=(0, 12))

        scale_label = ctk.CTkLabel(toolbar, text="Scale")
        scale_label.pack(side="left", padx=(0, 8))

        self.scale_entry = ctk.CTkEntry(toolbar, width=90)
        self.scale_entry.insert(0, "1.0")
        self.scale_entry.pack(side="left", padx=(0, 12))

        self.excel_to_cad_button = ctk.CTkButton(toolbar, text="Excel → CAD")
        self.excel_to_cad_button.pack(side="left", padx=(0, 8))

        self.cad_to_excel_button = ctk.CTkButton(toolbar, text="CAD → Excel")
        self.cad_to_excel_button.pack(side="left", padx=(0, 8))

        table_frame = ctk.CTkFrame(self)
        table_frame.pack(fill="both", expand=True)

        columns = ("index", "name", "x", "y")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        self.tree.heading("index", text="#")
        self.tree.heading("name", text="Block Name")
        self.tree.heading("x", text="X")
        self.tree.heading("y", text="Y")

        self.tree.column("index", width=60, anchor=tk.CENTER)
        self.tree.column("name", width=300, anchor=tk.W)
        self.tree.column("x", width=140, anchor=tk.E)
        self.tree.column("y", width=140, anchor=tk.E)

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def set_callbacks(self, on_excel_to_cad, on_cad_to_excel, on_schema_change=None) -> None:
        self.excel_to_cad_button.configure(command=on_excel_to_cad)
        self.cad_to_excel_button.configure(command=on_cad_to_excel)

        if on_schema_change:
            self.schema_combo.configure(command=on_schema_change)

    def set_schema_options(self, schema_names, active_schema: str | None = None) -> None:
        schema_names = list(schema_names or [])
        if not schema_names:
            schema_names = [active_schema] if active_schema else [self.schema_var.get()]

        self._schema_names = schema_names
        self.schema_combo.configure(values=schema_names)

        if active_schema and active_schema in schema_names:
            self.schema_var.set(active_schema)
            self.schema_combo.set(active_schema)
        elif schema_names:
            self.schema_var.set(schema_names[0])
            self.schema_combo.set(schema_names[0])

    def get_table_scale(self) -> float:
        try:
            return float(self.scale_entry.get())
        except (TypeError, ValueError):
            return 1.0

    def set_blocks(self, blocks) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)

        for block in blocks:
            self.tree.insert(
                "",
                "end",
                values=(
                    block.index,
                    block.name,
                    f"{block.x:.3f}",
                    f"{block.y:.3f}",
                ),
            )
