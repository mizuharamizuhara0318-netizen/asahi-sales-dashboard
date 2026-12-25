# -*- coding: utf-8 -*-
"""
後方互換エントリポイント：
Streamlit Cloud（`tests/oem_bousai_puzzle_proto.py`）や従来のローカル起動コマンドから
`oem_puzzle_app.main()` を通常 import 経由で安定実行するラッパー。
"""
import os
import sys

_ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

from oem_puzzle_app import main  # noqa: E402

main()
