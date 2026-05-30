"""Hugging Face Spaces 入口文件"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent / "06_project"))

from pm_workbench import build_ui

demo = build_ui()
