# -*- coding: utf-8 -*-
"""
後方互換エントリポイント：
従来の `python -m streamlit run tests/oem_bousai_puzzle_proto.py --server.port 8503` でも
新しい `oem_puzzle_app.py`（実データ読込＋部材組み合わせBOM対応版）が起動するようにするラッパー。
"""
import os
import runpy
import sys

_ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

runpy.run_path(os.path.join(_ROOT_DIR, "oem_puzzle_app.py"), run_name="__main__")
