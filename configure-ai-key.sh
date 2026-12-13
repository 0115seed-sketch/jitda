#!/bin/sh
set -eu
cd "$(dirname "$0")"

if [ ! -f package.json ]; then
  printf '%s\n' '이 스크립트를 프로젝트 폴더에 넣고 다시 실행해 주세요.'
  exit 1
fi

printf '%s' 'Upstage API 키를 입력하세요 (입력 내용은 화면에 표시되지 않습니다): '
stty -echo
trap 'stty echo 2>/dev/null || true; unset UPSTAGE_API_KEY' EXIT INT TERM
IFS= read -r UPSTAGE_API_KEY
stty echo
printf '\n%s\n' '키를 파일에 저장하지 않고 이 로컬 서버 실행에만 전달합니다.'
export UPSTAGE_API_KEY
npm start
