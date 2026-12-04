"""전체 생성: 엑셀 사양 -> spec -> 샘플 데이터 -> 모델(TMDL) -> 리포트(PBIR) -> 엑셀 다운로드용 Paginated Report(RDL)
엑셀(D365 Report Description Management.xlsx)이나 config/*.json을 고친 뒤 이것만 실행하면 됨.
"""
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
for step in ("extract_spec.py", "make_sample_data.py", "build_model.py", "build_report.py", "build_paginated.py"):
    print(f"== {step}")
    subprocess.run([sys.executable, str(HERE / step)], check=True, cwd=HERE.parent)
