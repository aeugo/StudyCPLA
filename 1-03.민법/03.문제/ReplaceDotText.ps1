$rootFolder = Get-Location

# 현재 위치 및 모든 하위 폴더의 *.txt 파일 탐색
$files = Get-ChildItem -LiteralPath $rootFolder -Filter *.txt -Recurse -File | Sort-Object FullName

if ($files.Count -eq 0) {
    Write-Host "수정할 TXT 파일이 존재하지 않습니다." -ForegroundColor Yellow
    exit
}

$updatedCount = 0
$totalReplacements = 0
$utf16Le = [System.Text.Encoding]::Unicode

# 치환 대상 문자(ㆍ U+318D, · U+00B7) 및 목표 문자(・ U+30FB)
# $targets = @("`u{318D}", "`u{00B7}")
# $replacement = "`u{30FB}"

# 치환하고 싶은 텍스트
$targets = @("`u{318D}", "`u{00B7}")
$replacement = "`u{30FB}"

foreach ($file in $files) {
    # UTF-16 LE 인코딩으로 파일 내용 읽기
    $content = [System.IO.File]::ReadAllText($file.FullName, $utf16Le)

    $fileReplacements = 0
    $newContent = $content

    foreach ($t in $targets) {
        $m = [regex]::Matches($newContent, [regex]::Escape($t))
        if ($m.Count -gt 0) {
            $fileReplacements += $m.Count
            $newContent = $newContent.Replace($t, $replacement)
        }
    }

    if ($fileReplacements -gt 0) {
        [System.IO.File]::WriteAllText($file.FullName, $newContent, $utf16Le)
        $updatedCount++
        $totalReplacements += $fileReplacements
        Write-Host "[수정] $($file.FullName) ($fileReplacements 건)" -ForegroundColor Green
    }
}

Write-Host ""
Write-Host "=============================================================="
Write-Host "작업 완료: 총 $updatedCount 개 파일에서 $totalReplacements 건 수정됨"
Write-Host "=============================================================="