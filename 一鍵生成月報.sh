#!/usr/bin/env bash
cd "$(dirname "$0")"
python3 run_report.py
echo
echo "完成。報表在 output/ 資料夾。"
