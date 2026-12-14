$rootFolder = Get-Location

# 1. 현재 위치 및 하위 폴더 내 전체 *.txt 파일 탐색
$files = Get-ChildItem -LiteralPath $rootFolder -Filter *.txt -Recurse -File | Sort-Object FullName

if ($files.Count -eq 0) {
    Write-Host "대상 TXT 파일이 존재하지 않습니다." -ForegroundColor Yellow
    exit
}

# ①~⑤로 시작(앞쪽 공백 허용)하고, 행 내부에 '「' 문자가 포함된 패턴
$pattern = '^\s*[①②③④⑤].*「'
$utf16Le = [System.Text.Encoding]::Unicode

$matchedFileCount = 0
$totalMatchCount = 0

foreach ($file in $files) {
    # UTF-16 LE 기준으로 파일 읽기 (줄바꿈 정규화)
    $content = [System.IO.File]::ReadAllText($file.FullName, $utf16Le)
    $content = $content -replace "`r`n", "`n" -replace "`r", "`n"
    $lines = $content -split "`n"

    $fileHasMatch = $false

    for ($i = 0; $i -lt $lines.Count; $i++) {
        $lineNum = $i + 1
        $lineText = $lines[$i]

        if ($lineText -match $pattern) {
            $fileHasMatch = $true
            $totalMatchCount++
            $displayLine = $lineText.Trim()
            Write-Host "[파일명: $($file.Name)] 행번호: $lineNum | $displayLine" -ForegroundColor Cyan
        }
    }

    if ($fileHasMatch) {
        $matchedFileCount++
    }
}

Write-Host ""
Write-Host "=============================================================="
Write-Host "검색 완료: 총 $matchedFileCount 개 파일에서 $totalMatchCount 건 발견됨"
Write-Host "=============================================================="