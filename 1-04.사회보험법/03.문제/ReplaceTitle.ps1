$rootFolder = Get-Location

# 1. 현재 위치 및 하위 폴더 내 전체 *.txt 파일 탐색
$files = Get-ChildItem -LiteralPath $rootFolder -Filter *.txt -Recurse -File | Sort-Object FullName

if ($files.Count -eq 0) {
    Write-Host "대상 TXT 파일이 존재하지 않습니다." -ForegroundColor Yellow
    exit
}

# UTF-16 LE (BOM 포함) 인코딩 설정
$utf16LeRead    = [System.Text.Encoding]::Unicode
$utf16LeWithBom = New-Object System.Text.UnicodeEncoding($false, $true)

# 연속된 1행 이상의 〈법령:...〉 블록 바로 뒤에 〈교재:...〉 1행이 오는 패턴
# (기존 줄바꿈 문자 \r\n 또는 \n 을 그대로 보존하기 위해 캡처)
$pattern = '(?m)((?:^[ \t]*〈법령:[^\r\n]*〉[ \t]*\r?\n)+)(^[ \t]*〈교재:[^\r\n]*〉[ \t]*)(\r?\n|$)'

$modifiedFileCount = 0

foreach ($file in $files) {
    $content = [System.IO.File]::ReadAllText($file.FullName, $utf16LeRead)

    $updated = [regex]::Replace($content, $pattern, {
        param($m)
        $lawBlock = $m.Groups[1].Value      # 1행 이상의 법령 블록 (끝에 줄바꿈 포함)
        $bookLine = $m.Groups[2].Value      # 교재 행 (줄바꿈 제외)
        $lineEnd  = $m.Groups[3].Value      # 교재 행 뒤의 기존 줄바꿈(또는 파일 끝)

        # 법령 블록 끝의 줄바꿈 종류를 유지하며 교재 행을 맨 위로 이동
        if ($lawBlock.EndsWith("`r`n")) {
            $sep = "`r`n"
        } else {
            $sep = "`n"
        }

        $lawBlockTrimmed = $lawBlock.TrimEnd("`r", "`n")
        return "$bookLine$sep$lawBlockTrimmed$lineEnd"
    })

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