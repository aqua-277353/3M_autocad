import json
import os
from pathlib import Path


class ConfigStore:
    def __init__(self, app_name: str = "Excel2Cad_App") -> None:
        self.app_name = app_name
        self.base_dir = self._resolve_appdata_dir()
        self.config_path = self.base_dir / "config.json"
        self.log_path = self.base_dir / "app.log"
        self.data = {}
        self._ensure_base_dir()
        self.load()

    def _resolve_appdata_dir(self) -> Path:
        appdata = os.environ.get("APPDATA")
        if appdata:
            return Path(appdata) / self.app_name
        return Path.home() / "AppData" / "Roaming" / self.app_name

    def _ensure_base_dir(self) -> None:
        self.base_dir.mkdir(parents=True, exist_ok=True)

    def default_config(self) -> dict:
        return {
            "active_schema": "schema_1",
            "schema_options": {
                "schema_1": {
                    "min_rows": 1,
                    "min_columns": 1,
                }
            },
            "table_scale": 1.0,
            "excel_layout": {
                "start_row": 1,
                "tag_col": 1,
                "value_col": 2,
            },
        }

    def load(self) -> None:
        defaults = self.default_config()
        if not self.config_path.exists():
            self.data = defaults
            self.save()
            return
        try:
            with self.config_path.open("r", encoding="utf-8") as handle:
                self.data = json.load(handle)
        except (OSError, json.JSONDecodeError):
            self.data = defaults
            self.save()
            return

        changed = False
        for key, value in defaults.items():
            if key not in self.data:
                self.data[key] = value
                changed = True

        for obsolete_key in (
            "tag_map",
            "block_name_map",
            "identity_tag",
            "panel_block_names",
            "auto_update_after_scan",
        ):
            if obsolete_key in self.data:
                self.data.pop(obsolete_key, None)
                changed = True

        if "excel_layout" in defaults:
            layout = self.data.get("excel_layout")
            if not isinstance(layout, dict):
                self.data["excel_layout"] = defaults["excel_layout"]
                changed = True
            else:
                for key, value in defaults["excel_layout"].items():
                    if key not in layout:
                        layout[key] = value
                        changed = True

        schema_options = self.data.get("schema_options")
        if not isinstance(schema_options, dict):
            self.data["schema_options"] = defaults["schema_options"]
            changed = True
        else:
            schema_1_options = schema_options.get("schema_1")
            if not isinstance(schema_1_options, dict):
                schema_options["schema_1"] = defaults["schema_options"]["schema_1"]
                changed = True
            else:
                for key, value in defaults["schema_options"]["schema_1"].items():
                    if key not in schema_1_options:
                        schema_1_options[key] = value
                        changed = True

        if changed:
            self.save()

    def save(self) -> None:
        with self.config_path.open("w", encoding="utf-8") as handle:
            json.dump(self.data, handle, indent=2)

    def get_active_schema(self) -> str:
        return str(self.data.get("active_schema", "schema_1")).strip()

    def set_active_schema(self, schema_name: str) -> None:
        schema_name = str(schema_name or "").strip()
        if not schema_name:
            return
        if self.data.get("active_schema") == schema_name:
            return
        self.data["active_schema"] = schema_name
        self.save()

    def get_schema_options(self, schema_name: str) -> dict:
        all_options = self.data.get("schema_options", {})
        if not isinstance(all_options, dict):
            return {}
        options = all_options.get(schema_name, {})
        return options if isinstance(options, dict) else {}

    def get_excel_layout(self) -> dict:
        return self.data.get("excel_layout", self.default_config()["excel_layout"])

    def get_table_scale(self) -> float:
        try:
            return float(self.data.get("table_scale", 1.0))
        except (TypeError, ValueError):
            return 1.0

    def set_table_scale(self, table_scale: float) -> None:
        try:
            self.data["table_scale"] = float(table_scale)
            self.save()
        except (TypeError, ValueError):
            return
