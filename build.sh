#!/usr/bin/env bash
# 모델, 대조 검증, 보고서, 테스트를 순서대로 실행한다. LibreOffice와 Noto CJK 글꼴이 필요하다.
set -euo pipefail
cd "$(dirname "$0")"
python3 src/build_workbook.py
python3 src/recalc.py
python3 src/verify.py
python3 src/build_memo.py
python3 src/build_deck.py
python3 -m pytest -q tests
