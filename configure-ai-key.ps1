$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot

if (-not (Test-Path -LiteralPath '.\package.json')) {
  Write-Host '이 파일을 jitda-main 프로젝트 폴더에 넣고 다시 실행해 주세요.' -ForegroundColor Red
  Read-Host '종료하려면 Enter'
  exit 1
}

$secureKey = Read-Host 'Upstage API 키를 입력하세요 (입력 내용은 화면에 표시되지 않습니다)' -AsSecureString
$pointer = [IntPtr]::Zero
$plainKey = $null

try {
  $pointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secureKey)
  $plainKey = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($pointer)
  if ([string]::IsNullOrWhiteSpace($plainKey)) {
    throw 'API 키가 비어 있습니다.'
  }

  $env:UPSTAGE_API_KEY = $plainKey
  Write-Host '키를 파일에 저장하지 않고 이 로컬 서버 실행에만 전달합니다.' -ForegroundColor Green
  Write-Host '서버를 종료하려면 Ctrl+C를 누르세요.'
  npm start
}
finally {
  Remove-Item Env:UPSTAGE_API_KEY -ErrorAction SilentlyContinue
  $plainKey = $null
  if ($pointer -ne [IntPtr]::Zero) {
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($pointer)
  }
  if ($secureKey) {
    $secureKey.Dispose()
  }
}
