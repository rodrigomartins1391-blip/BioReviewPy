# -*- coding: utf-8 -*-
"""Legacy compatibility launcher for the BioReviewPy GUI.

The maintained source entry point is BioReviewPy.pyw (v0.30.42).
"""
from pathlib import Path
import runpy

if __name__ == "__main__":
    runpy.run_path(str(Path(__file__).with_name("BioReviewPy.pyw")), run_name="__main__")
