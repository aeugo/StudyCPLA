$rootFolder = Get-Location

# 1. 현재 디렉토리 및 하위 디렉토리 내 전체 *.txt 파일 탐색
$files = Get-ChildItem -LiteralPath $rootFolder -Filter *.txt -Recurse -File | Sort-Object FullName

if ($files.Count -eq 0) {
    Write-Host "대상 TXT 파일이 존재하지 않습니다." -ForegroundColor Yellow
    exit
}

# UTF-16 LE(BOM 포함) 인코딩 설정
$utf16LeWithBom = New-Object System.Text.UnicodeEncoding($false, $true)
$utf16LeRead    = [System.Text.Encoding]::Unicode

$modifiedFileCount = 0

foreach ($file in $files) {
    $content = [System.IO.File]::ReadAllText($file.FullName, $utf16LeRead)
    $updated = $content

    # 2. ": " -> " : " 변경
    # 3. "  : " -> " : " 변경 (연속 공백이 생기는 경우 방지 위해 먼저 처리 후 일반 ": " 치환)
    $updated = $updated -replace '  : ', ' : '
    $updated = $updated -replace '(?<! ): ', ' : '

    # 이미 " : "인 부분은 중복 공백이 생기지 않도록 유지
    while ($updated -match '  +: ') {
        $updated = $updated -replace '  +: ', ' : '
    }

    if ($updated -ne $content) {
        [System.IO.File]::WriteAllText($file.FullName, $updated, $utf16LeWithBom)
        $modifiedFileCount++
        Write-Host "[수정 완료] $($file.FullName)" -ForegroundColor Cyan
    }
}

Write-Host ""
Write-Host "=============================================================="
Write-Host "처리 완료: 총 $($files.Count)개 파일 중 $modifiedFileCount개 파일 수정됨"
Write-Host "=============================================================="