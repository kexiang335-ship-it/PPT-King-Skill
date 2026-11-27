# -*- coding: utf-8 -*-
"""重放 E16：只生成原生 PPT 对象，无 AI 生图/SVG/整页贴图。"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from _day1_builders import build_E16
if __name__ == '__main__':
    build_E16()
