#!/usr/bin/env bash
# 인사포털 실행 (Linux/macOS). 처음 실행 시 가상환경과 패키지를 자동 설치합니다.
set -e
cd "$(dirname "$0")"
if [ ! -x .venv/bin/python ]; then
  echo "[설치] 가상환경을 만드는 중..."
  python3 -m venv .venv
  if [ -d wheels ]; then
    .venv/bin/python -m pip install --no-index --find-links wheels -r requirements.txt
  else
    .venv/bin/python -m pip install -r requirements.txt
  fi
fi
exec .venv/bin/python run.py serve "$@"
