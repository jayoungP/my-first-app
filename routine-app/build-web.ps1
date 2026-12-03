# routine-app/index.html (Claude artifact body) -> mission-board/index.html (GitHub Pages page)
# The repo is public: stop if any kid name or schedule title from the private backup file shows up in the code.
param([string]$Backup = (Join-Path ([Environment]::GetFolderPath("Desktop")) "미션보드-백업.json"))
$root = Split-Path -Parent $PSScriptRoot
$src = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "index.html"), [Text.Encoding]::UTF8)
if (Test-Path $Backup) {
  $b = [IO.File]::ReadAllText($Backup, [Text.Encoding]::UTF8) | ConvertFrom-Json
  $words = @($b.config.kids | ForEach-Object { $_.name; $_.schedule | ForEach-Object { $_.title } }) | Where-Object { $_ -and $_.Length -ge 2 } | Sort-Object -Unique
  $common = @("영어","수학","피아노","수영","서예","유치원")   # 흔한 과목 이름은 예시 코드에도 쓰여서 제외
  foreach ($w in $words) { if ($common -notcontains $w -and $src.Contains($w)) { throw "개인 정보로 보이는 '$w'가 코드에 있어요. 빼고 다시 실행하세요." } }
} else { Write-Warning "백업 파일이 없어 개인 정보 검사를 건너뛰었어요: $Backup" }
$head = @"
<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="robots" content="noindex,nofollow">
<meta name="theme-color" content="#EDF2F9">
<meta name="mobile-web-app-capable" content="yes">
<style>body{margin:0}</style>
</head>
<body>

"@
$out = Join-Path $root "mission-board"
New-Item -ItemType Directory -Force $out | Out-Null
[IO.File]::WriteAllText((Join-Path $out "index.html"), $head + $src + "`n</body>`n</html>`n", (New-Object Text.UTF8Encoding $false))
"built " + (Join-Path $out "index.html")