import os
import sys
from pathlib import Path

# GUIを画面に出さずにテストする
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
