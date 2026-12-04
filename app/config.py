"""
Configuration manager for BPS Automated Statistical Report System.
Loads settings from config.json with environment variable overrides and sensible defaults.
"""

import json
import os
from typing import Dict, Any, Optional

PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
DEFAULT_CONFIG_PATH = os.path.join(PROJECT_ROOT, "config.json")

DEFAULT_CONFIG = {
    "google_cloud": {
        "service_account_key_file": "",
        "spreadsheet_id": "",
        "drive_folder_id": ""
    },
    "data": {
        "local_tpk_file": ""
    },
    "report": {
        "template_pptx": "BRS_Pariwisata_2026_07.pptx"
    },
    "bps_metadata": {
        "region_name": "Kota Tasikmalaya",
        "head_name": "Agung Hartadi, S.ST.,M.E",
        "head_title": "Kepala BPS Kota Tasikmalaya",
        "contact_phone": "(0265) 346022",
        "contact_email": "bps3278@bps.go.id"
    },
    "gemini": {
        "api_key": ""
    },
    "server": {
        "host": "127.0.0.1",
        "port": 8000
    }
}


class AppConfig:
    _instance = None

    def __new__(cls, config_path: Optional[str] = None):
        if cls._instance is None:
            cls._instance = super(AppConfig, cls).__new__(cls)
            cls._instance.config_path = config_path or DEFAULT_CONFIG_PATH
            cls._instance.data = cls._instance._load()
        return cls._instance

    def _load(self) -> Dict[str, Any]:
        data = DEFAULT_CONFIG.copy()
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    user_data = json.load(f)
                    for section, values in user_data.items():
                        if isinstance(values, dict) and section in data:
                            data[section].update(values)
                        else:
                            data[section] = values
            except Exception as e:
                print(f"Warning: Failed to parse {self.config_path}: {e}")

        # Environment variable overrides
        sa_env = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS")
        if sa_env:
            data["google_cloud"]["service_account_key_file"] = sa_env

        sheet_env = os.environ.get("GOOGLE_SPREADSHEET_ID")
        if sheet_env:
            data["google_cloud"]["spreadsheet_id"] = sheet_env

        gemini_env = os.environ.get("GEMINI_API_KEY")
        if gemini_env:
            data["gemini"]["api_key"] = gemini_env

        return data

    def get(self, section: str, key: Optional[str] = None, default: Any = None) -> Any:
        sec_val = self.data.get(section, {})
        if key is None:
            return sec_val
        if isinstance(sec_val, dict):
            return sec_val.get(key, default)
        return default

    def save(self, new_data: Dict[str, Any]):
        self.data.update(new_data)
        with open(self.config_path, "w", encoding="utf-8") as f:
            json.dump(self.data, f, indent=2)


def get_config(config_path: Optional[str] = None) -> AppConfig:
    return AppConfig(config_path)
