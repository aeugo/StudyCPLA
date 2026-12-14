$rootFolder = Get-Location

# 1. 현재 위치 및 하위 폴더 내 전체 *.txt 파일 탐색
$files = Get-ChildItem -LiteralPath $rootFolder -Filter *.txt -Recurse -File | Sort-Object FullName

if ($files.Count -eq 0) {
    Write-Host "대상 TXT 파일이 존재하지 않습니다." -ForegroundColor Yellow
    exit
}

# 숫자를 제외한 글자(한글, 영문) 사이에 공백 없이 '.'이 있는 패턴 (예: 근로기준법.노동조합법)
# 2026.12.13, 제1조.제2조, 1.5 등 숫자가 포함된 경우는 제외
$pattern = '(?<![0-9])(?<=[가-힣A-Za-z])\.(?=[가-힣A-Za-z])(?![0-9])'
$snippetPattern = '[가-힣A-Za-z]+\.[가-힣A-Za-z]+'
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

        $matches = [regex]::Matches($lineText, $pattern)
        if ($matches.Count -gt 0) {
            $fileHasMatch = $true
            $totalMatchCount += $matches.Count

            $foundItems = foreach ($m in $matches) {
                $startIdx = [Math]::Max(0, $m.Index - 30)
                $endIdx = [Math]::Min($lineText.Length, $m.Index + $m.Length + 30)
                $subStr = $lineText.Substring($startIdx, $endIdx - $startIdx)
                $snippetMatches = [regex]::Matches($subStr, $snippetPattern)

                foreach ($sm in $snippetMatches) {
                    $relDotPos = $m.Index - $startIdx
                    if ($sm.Index -lt $relDotPos -and ($sm.Index + $sm.Length) -gt $relDotPos) {
                        $sm.Value
                    }
                }
            }

            $uniqueItems = ($foundItems | Where-Object { $_ } | Select-Object -Unique) -join ", "
            Write-Host "[파일명: $($file.Name)] 행번호: $lineNum | 매칭: $uniqueItems" -ForegroundColor Cyan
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