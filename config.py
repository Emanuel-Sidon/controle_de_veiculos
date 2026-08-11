import os
import sys
import json
from typing import Optional

# RESOURCE_DIR: where resources are located when bundled (read-only)
RESOURCE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))

# Default DATA_DIR (per-user)
DEFAULT_APPDATA = os.getenv("APPDATA") or os.path.expanduser("~")
DEFAULT_DATA_DIR = os.path.join(DEFAULT_APPDATA, "ControleDeVeiculos")

# Try to locate a config.json either in DATA_DIR (user editable) or RESOURCE_DIR (bundle template)
CONFIG_FILENAME = "config.json"

# Resolve paths
# If a config in DATA_DIR provides "data_dir", it will override DEFAULT_DATA_DIR
_data_dir = DEFAULT_DATA_DIR

# First, try to read config from DATA_DIR if exists
user_config_path = os.path.join(_data_dir, CONFIG_FILENAME)
if os.path.exists(user_config_path):
    try:
        with open(user_config_path, "r", encoding="utf-8") as f:
            _cfg = json.load(f)
            if _cfg.get("data_dir"):
                _data_dir = os.path.expanduser(_cfg.get("data_dir"))
    except Exception:
        pass
else:
    # If no user config, try to read bundle template config
    bundle_config_path = os.path.join(RESOURCE_DIR, CONFIG_FILENAME)
    if os.path.exists(bundle_config_path):
        try:
            with open(bundle_config_path, "r", encoding="utf-8") as f:
                _cfg = json.load(f)
                if _cfg.get("data_dir"):
                    _data_dir = os.path.expanduser(_cfg.get("data_dir"))
        except Exception:
            pass

# Ensure DATA_DIR exists
os.makedirs(_data_dir, exist_ok=True)

DATA_DIR = _data_dir
RESOURCE_DIR = RESOURCE_DIR


def get_printer_name() -> Optional[str]:
    """Retorna o nome da impressora configurada (ou None para usar a padrão).

    Prioridade:
    1. config.json em DATA_DIR
    2. config.json empacotado em RESOURCE_DIR
    3. None
    """
    # check user config first
    try:
        user_config_path = os.path.join(DATA_DIR, CONFIG_FILENAME)
        if os.path.exists(user_config_path):
            with open(user_config_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
                if "printer_name" in cfg:
                    return cfg.get("printer_name") or None
    except Exception:
        pass

    # fallback to bundle config
    try:
        bundle_config_path = os.path.join(RESOURCE_DIR, CONFIG_FILENAME)
        if os.path.exists(bundle_config_path):
            with open(bundle_config_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
                if "printer_name" in cfg:
                    return cfg.get("printer_name") or None
    except Exception:
        pass

    return None
