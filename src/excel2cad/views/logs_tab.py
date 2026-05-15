import customtkinter as ctk


class LogsTab(ctk.CTkFrame):
    def __init__(self, parent) -> None:
        super().__init__(parent)
        self.pack(fill="both", expand=True)

        self.textbox = ctk.CTkTextbox(self, wrap="none")
        self.textbox.pack(fill="both", expand=True)
        self.textbox.configure(state="disabled")

    def append_log(self, message: str) -> None:
        self.textbox.configure(state="normal")
        self.textbox.insert("end", message + "\n")
        self.textbox.see("end")
        self.textbox.configure(state="disabled")
