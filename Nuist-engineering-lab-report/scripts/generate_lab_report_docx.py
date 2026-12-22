#!/usr/bin/env python3
"""Compatibility wrapper: python scripts/generate_lab_report_docx.py report.md

This is kept for backward compatibility. New usage:
    python -m scripts report.md
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from scripts.cli import main

main()