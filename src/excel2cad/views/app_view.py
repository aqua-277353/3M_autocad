import queue

import customtkinter as ctk

from excel2cad.schemas.registry import get_available_schema_names
from excel2cad.views.blocks_tab import BlocksTab
from excel2cad.views.logs_tab import LogsTab


class AppView(ctk.CTk):
    def __init__(self, ui_queue, active_schema: str = "schema_1") -> None:
        super().__init__()
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")

        self.ui_queue = ui_queue
        self.title("Excel to AutoCAD Sync")
        self.geometry("900x600")

        schema_names = get_available_schema_names()

        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=12, pady=12)

        self.blocks_tab = BlocksTab(
            self.tabview.add("Block Management"),
            schema_names=schema_names,
            active_schema=active_schema,
        )
        self.logs_tab = LogsTab(self.tabview.add("System Logs"))
        self.blocks_tab.set_schema_options(schema_names, active_schema)

        self.after(200, self._process_ui_queue)

    def set_callbacks(self, on_excel_to_cad, on_cad_to_excel, on_schema_change=None) -> None:
        self.blocks_tab.set_callbacks(
            on_excel_to_cad=on_excel_to_cad,
            on_cad_to_excel=on_cad_to_excel,
            on_schema_change=on_schema_change,
        )

    def get_table_scale(self) -> float:
        return self.blocks_tab.get_table_scale()

    def _process_ui_queue(self) -> None:
        while True:
            try:
                event_type, payload = self.ui_queue.get_nowait()
            except queue.Empty:
                break

            if event_type == "log":
                self.logs_tab.append_log(payload)
            elif event_type == "blocks":
                self.blocks_tab.set_blocks(payload)

        self.after(200, self._process_ui_queue)

    def run(self) -> None:
        self.mainloop()
