"""暫存資料夾：環境變數 EQ_DATA_DIR（打包時設成 build/eqdata）。"""
import os
from pathlib import Path


def data_dir():
    p = Path(os.environ.get("EQ_DATA_DIR") or Path(__file__).resolve().parent.parent.parent / "build" / "eqdata")
    p.mkdir(parents=True, exist_ok=True)
    return p


def cache_dir():
    p = data_dir() / "cache"
    p.mkdir(parents=True, exist_ok=True)
    return p
