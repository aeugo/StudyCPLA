# 기본서 및 2차 기출 문제 PDF 변환 및 병합 자동화 스크립트
$folder = Get-Location
$afterFolder = Join-Path $folder "AFTER"
$mergedOutputPath = Join-Path $afterFolder "Merged.pdf"

if (!(Test-Path -LiteralPath $afterFolder)) { 
    New-Item -ItemType Directory -Path $afterFolder | Out-Null 
}

# -------------------------------------------------------------
# [단계 1] 사용자 선택 기능 분기 입력창
# -------------------------------------------------------------
Write-Host "========================================================="
Write-Host "              PDF 변환 및 병합 자동화 프로세스              "
Write-Host "========================================================="

$keepHighlight = ""
while ($keepHighlight -notmatch "^[YN]$") {
    $keepHighlight = (Read-Host "1. [쟁점, 법령(학자), 판례(저술)]의 배경 강조를 유지하겠습니까? (Y/N)").ToUpper().Trim()
}

$keepKeywordHighlight = ""
while ($keepKeywordHighlight -notmatch "^[YN]$") {
    $keepKeywordHighlight = (Read-Host "2. [키워드, 중요 키워드]의 배경 강조를 유지하겠습니까? (Y/N)").ToUpper().Trim()
}

$deleteOriginals = ""
while ($deleteOriginals -notmatch "^[YN]$") {
    $deleteOriginals = (Read-Host "3. PDF 파일 병합 후 원본 PDF 파일을 삭제하겠습니까? (Y/N)").ToUpper().Trim()
}

$deleteTxtOriginals = ""
while ($deleteTxtOriginals -notmatch "^[YN]$") {
    $deleteTxtOriginals = (Read-Host "4. PDF 파일 병합 후 원본 TXT 파일을 삭제하겠습니까? (Y/N)").ToUpper().Trim()
}
Write-Host "---------------------------------------------------------"

# -------------------------------------------------------------
# [환경 검증] 가용 인프라(Edge 및 Ghostscript) 확인
# -------------------------------------------------------------
$edgePath = "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
if (!(Test-Path -LiteralPath $edgePath)) {
    $edgePath = "C:\Program Files\Microsoft\Edge\Application\msedge.exe"
}
if (!(Test-Path -LiteralPath $edgePath)) {
    Write-Host "[오류] Microsoft Edge를 찾을 수 없어 PDF 변환을 진행할 수 없습니다." -ForegroundColor Red
    exit
}

$gs = Get-ChildItem "C:\Program Files\gs\*\bin\gswin64c.exe" | Sort-Object FullName -Descending | Select-Object -First 1
if (!$gs) {
    Write-Host "[오류] Ghostscript가 설치되어 있지 않아 PDF 병합을 진행할 수 없습니다." -ForegroundColor Red
    exit
}

# 변환 대상 TXT 파일 탐색
$files = Get-ChildItem -LiteralPath $folder -Filter *.txt | Sort-Object Name
$total = $files.Count
if ($total -eq 0) {
    Write-Host "가공할 TXT 파일이 존재하지 않습니다." -ForegroundColor Yellow
    exit 
}

# -------------------------------------------------------------
# [단계 2] HTML 변환 및 마크업 엔진 함수
# -------------------------------------------------------------
function Convert-TxtToHtml {
    param(
        [string]$filePath,
        [string]$highlightOption,
        [string]$keywordOption
    )

    $lines = Get-Content -LiteralPath $filePath -Encoding UTF-8
    $fullText = $lines -join "`n"
    $fullText = [System.Net.WebUtility]::HtmlDecode($fullText)

    # ---------------------------------------------------------
    # [항상 실행] 《...》 내부 배경 강조 배제를 위한 마스킹
    # ---------------------------------------------------------
    $regexDoubleAngle = [regex]'《[\s\S]*?》'
    $match = $regexDoubleAngle.Matches($fullText)
    $protectedTexts = @()

    foreach ($m in $match) {
        $protectedTexts += $m.Value
    }

    for ($i = 0; $i -lt $protectedTexts.Count; $i++) {
        $placeholder = "___EXCLUDED_DOUBLE_ANGLE_${i}___"
        $index = $fullText.IndexOf($protectedTexts[$i])
        if ($index -ge 0) {
            $fullText = $fullText.Remove($index, $protectedTexts[$i].Length).Insert($index, $placeholder)
        }
    }

    $fullText = $fullText.Replace("★", '<span class="star-red">★</span>')
    $fullText = $fullText.Replace("☆", '<span class="star-red">☆</span>')
    $fullText = $fullText.Replace("#기출", '<span class="star-red">#기출</span>')

    # ---------------------------------------------------------
    # [1번 질의 분기] 쟁점, 법령, 판례 배경 강조 처리
    # ---------------------------------------------------------
    if ($highlightOption -eq "Y") {
        $fullText = [regex]::Replace($fullText, '〈([^〉]+)〉', '<span class="case-blue">〈$1〉</span>') #쟁점
        #법령(조항인용) - HTML 태그 제외
        $fullText = [regex]::Replace($fullText, '(<[^>]+>)|"([^"]+)"', {
            param($m)
            if ($m.Groups[1].Success) {
                return $m.Groups[1].Value  # 이미 생성된 HTML 태그는 치환하지 않고 원본 유지
            }
            return "<span class=`"quote-purple`">$($m.Groups[2].Value)</span>" # 본문 큰따옴표 텍스트만 강조 태그로 감쌈
        })
        
        $fullText = [regex]::Replace($fullText, '「([^」]+)」', '<span class="corner-bracket">$1</span>') #법령(전체인용)
        $fullText = [regex]::Replace($fullText, '“([^”]+)”', '<span class="quote-pink">$1</span>') #판례
    } 

    # ---------------------------------------------------------
    # [2번 질의 분기] 키워드, 중요 키워드 배경 강조 처리
    # ---------------------------------------------------------
    if ($keywordOption -eq "Y") {
        $fullText = [regex]::Replace($fullText, "'([^']+)'", '<span class="keyword-yellow">$1</span>') #키워드
        $fullText = [regex]::Replace($fullText, "‘([^’]+)’", '<span class="keyword-gold">$1</span>') #중요키워드
    }

    #질의와 상관없이 특수문자(작은 따옴표(')와 큰 따옴표(")) 삭제(HTML 태그 제외)
    $fullText = [regex]::Replace($fullText, '(<[^>]+>)|[''""]', {
        param($m)
        if ($m.Groups[1].Success) {
            return $m.Groups[1].Value
        }
        return ""
    })

    #질의와 상관없이 특수문자(작은 따옴표(')와 큰 따옴표(")를 제외한 전체) 삭제
    $fullText = $fullText.Replace([string][char]0x2018, "") # ‘ (왼쪽 둥근 작은따옴표)
    $fullText = $fullText.Replace([string][char]0x2019, "") # ’ (오른쪽 둥근 작은따옴표)
    $fullText = $fullText.Replace([string][char]0x201C, "") # “ (왼쪽 둥근 큰따옴표)
    $fullText = $fullText.Replace([string][char]0x201D, "") # ” (오른쪽 둥근 큰따옴표)
    $fullText = $fullText.Replace([string][char]0x3008, "") # 〈 (홑화살괄호 열기)
    $fullText = $fullText.Replace([string][char]0x3009, "") # 〉 (홑화살괄호 닫기)
    $fullText = $fullText.Replace([string][char]0x300C, "") # 「 (낫표 열기)
    $fullText = $fullText.Replace([string][char]0x300D, "") # 」 (낫표 닫기)

    $fullText = $fullText.Replace("<img:", "<img src=") # img:를 html태그로 치환
    $fullText = [regex]::Replace($fullText, '(?i)(<img\b[^>]*>)\s*[\r\n]+(\s*[\r\n]+)*', "`$1`n") # <img ...> 태그 직후에 존재하는 연속 빈 행(공백 행) 일괄 제거

    # ---------------------------------------------------------
    # [항상 실행] 마스킹해둔 《...》 원본 복원 (배경 강조 차단 래퍼 적용)
    # ---------------------------------------------------------
    for ($k = 0; $k -lt $protectedTexts.Count; $k++) {
        $placeholder = "___EXCLUDED_DOUBLE_ANGLE_${k}___"
        $restoredContent = $protectedTexts[$k].Replace("`n", "<br>")
        $wrappedContent = "<span class=`"no-highlight`">$restoredContent</span>"
        $fullText = $fullText.Replace($placeholder, $wrappedContent)
    }

    # 개별 행 단위 처리 진행
    $processedLines = $fullText -split "`n"
    $htmlLines = @()

    foreach ($line in $processedLines) {
        $cleanLine = $line

        $cleanLine = [regex]::Replace($cleanLine, '(<(?:제\d+|인사.|경조.|보충|입문)[^>]*>)', '<span class="chapter">$1</span>')

        $cleanTrimmed = $cleanLine.Trim()

        if ([string]::IsNullOrEmpty($cleanTrimmed)) {
            $htmlLines += "<p class=`"blank-line`">&nbsp;</p>"
            continue
        }

        # 문단 선두 분류 스타일 적용
        $pClass = "bold-text"
        if ($cleanTrimmed.StartsWith("－")) {
            $pClass = "normal-text"
        }
        if ($cleanTrimmed -match '^<문제\d') {
            $pClass = "problem-title"
        }

        # 목차 기호 치환 처리 (《...》 보호 span 내부는 제외)
        $processedText = $cleanLine
        $processedText = [regex]::Replace($processedText, '^( *)(?![^<]*</span>)([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.)', '$1<span class="idx-roman">$2</span>')
        $processedText = [regex]::Replace($processedText, '^( *)(?![^<]*</span>)(\d{1,2}\.)', '$1<span class="idx-bracket">$2</span>')
        $processedText = [regex]::Replace($processedText, '^( *)(?![^<]*</span>)(\(\d{1,2}\))', '$1<span class="idx-parenthesis">$2</span>')
        $processedText = [regex]::Replace($processedText, '^( *)(?![^<]*</span>)([①-㉚])', '$1<span class="idx-circle">$2</span>')
        $processedText = [regex]::Replace($processedText, '^( *)(?![^<]*</span>)([㉮-㉻])', '$1<span class="idx-circle2">$2</span>')
        $processedText = [regex]::Replace($processedText, '^( *)(?![^<]*</span>)([㉠-㉭])', '$1<span class="idx-circle3">$2</span>') #원자음
        $processedText = [regex]::Replace($processedText, '^( *)(?![^<]*</span>)([ⓐ-ⓩ])', '$1<span class="idx-circle4">$2</span>') #원영문
        $processedText = [regex]::Replace($processedText, '^( *)(?![^<]*</span>)([⒜-⒵])', '$1<span class="idx-circle5">$2</span>') #괄호영문
        $processedText = [regex]::Replace($processedText, '^([ \t]*)(?![^<]*</span>)([ａ-ｚ])(?![A-Za-z0-9가-힣])', '$1<span class="idx-circle6">$2</span>') #특수문자영문

        # ---------------------------------------------------------
        # [우선순위 치환] 1. 판결요지([1], [2]) 배경 강조 ("－[1]" 형태만 적용)
        # ---------------------------------------------------------
        $processedText = [regex]::Replace($processedText, '^([ \t]*－[ \t]*)(\[\d+\])', '$1<span class="case-num-bg">$2</span>')

        # ---------------------------------------------------------
        # [우선순위 치환] 2. 목차 라인(로마숫자 등으로 시작하는 행)에 포함된 법 조문 번호 대괄호만 파란색 강조
        # (본문 내 텍스트는 제외)
        # ---------------------------------------------------------
        if ($cleanTrimmed -match '^([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|\d+\.|\(\d+\)|[①-㉚]|[㉮-㉻]|[㉠-㉭]|[ⓐ-ⓩ]|[⒜-⒵][ａ-ｚ])') {
            $processedText = [regex]::Replace($processedText, '(<[^>]+>)|(\[[^\]]+\])', {
                param($m)
                if ($m.Groups[1].Success) {
                    return $m.Groups[1].Value
                }
                return "<span class=`"statute-blue`">$($m.Groups[2].Value)</span>"
            })
        }

        $htmlLines += "<p class=`"$pClass`">$processedText</p>"
    }

    # HTML 구조 정의
    $htmlContent = @"
<!DOCTYPE html>
<html>
    <head>
        <meta charset="UTF-8">
        <style>
            @page { size: A4; margin: 1cm 1.3cm 1cm 1.3cm; }
            body {  
                font-family: "함초롬돋움", sans-serif;
                font-size: 7.7pt;
                line-height: 1.6;
                margin: 0;
                padding: 0;
            }
            p {
                margin: 0;
                padding: 0;
                white-space: pre-wrap;
                word-break: break-all;
                text-align: justify;
                text-justify:
                inter-character;
            }
            span {
                vertical-align: baseline;
                line-height: inherit;
                display: inline;
            }
            .no-highlight {
                background: none !important;
                background-color: transparent !important;
                background-image: none !important;
                display: inline;
            }

            .blank-line {
                height: 8pt; 
            }
            .bold-text {
                font-weight: bold;
            }
            .normal-text {
                font-weight: normal;
                color: "#000000";
            }
            .problem-title {
                color: #0000FF;
                font-weight:bold;
            }
            .chapter {
                color: #FF0000;
                font-weight: bold;
            }
            .star-red {
                color: #FF0000;
            }

            /* 목차 내 대괄호(법령번호) 파란색 강조 */
            .statute-blue {
                color: #009999;
            }
            /* 판결요지 번호 [1], [2] 배경색 강조 */
            .case-num-bg {
                background: linear-gradient(to top, #B7CCE4 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.6px;
                padding-bottom: 1.2px;
                padding-left: 0.5px;
                padding-right: 1px;
            }
            /*목차*/
            .idx-roman {
                background: linear-gradient(to top, #FF0000 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 1px;
                padding-bottom: 1px;
                padding-left: 0px;
                padding-right: 1px;
            }
            .idx-bracket {
                background: linear-gradient(to top, #FFC000 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 1px;
                padding-bottom: 1px;
                padding-left: 2.5px;
                padding-right: 2.5px;
            }
            .idx-parenthesis {
                background: linear-gradient(to top, #92D050 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.6px;
                padding-bottom: 1.2px;
                padding-left: 0.5px;
                padding-right: 1px;
            }
            .idx-circle {
                background: linear-gradient(to top, #8CDBF8 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 1.2px;
                padding-right: 2.2px;
            }
            .idx-circle2 {
                background: linear-gradient(to top, #E2E2E2 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 1.2px;
                padding-right: 2.2px;
            }
            /*원자음*/
            .idx-circle3 {
                background: linear-gradient(to top, #FFE1FF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 1.2px;
                padding-right: 2.2px;
            }
            /*원영문*/
            .idx-circle4 {
                background: linear-gradient(to top, #C6E0B4 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 1.2px;
                padding-right: 2.2px;
            }
            /*괄호영문*/
            .idx-circle5 {
                background: linear-gradient(to top, #CCFFFF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 1.2px;
                padding-right: 2.2px;
            }
            /*특수문자영문*/
            .idx-circle6 {
                background: linear-gradient(to top, #ECD9FF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 1.2px;
                padding-right: 2.2px;
            }

            /*쟁점*/
            .case-blue {
                background: linear-gradient(to top, #CCE0FF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 0.5px;
                padding-right: 0.5px;
            }
            /*법령(조항 인용)*/
            .quote-purple {
                background: linear-gradient(to top, #DCBEFF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 0.5px;
                padding-right: 0.5px;
            }
            /*법령(전체 인용)*/
            .corner-bracket {
                background: linear-gradient(to top, #C382D2 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 0.5px;
                padding-right: 0.5px;
            }
            /*판례*/
            .quote-pink {
                background: linear-gradient(to top, #FF89FF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 0.5px;
                padding-right: 0.5px;
            }
            /*키워드*/
            .keyword-yellow {
                background: linear-gradient(to top, #FFFC00 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 0.5px;
                padding-right: 0.5px;
            }
            /*중요 키워드*/
            .keyword-gold {
                background: linear-gradient(to top, #DCB406 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding-top: 0.8px;
                padding-bottom: 1.2px;
                padding-left: 0.5px;
                padding-right: 0.5px;
            }
        </style>
    </head>
    <body>$($htmlLines -join "`n")</body>
</html>
"@
    return $htmlContent
}

# -------------------------------------------------------------
# [루프 구동] 개별 파일 PDF 변환 수행
# -------------------------------------------------------------
$createdPdfPaths = @()
$idx = 1

foreach ($file in $files) {
    Write-Host "[$idx/$total] 처리중 : $($file.Name)"
    
    $firstLine = (Get-Content -LiteralPath $file.FullName -Encoding UTF-8 -TotalCount 1).Trim()
    $firstLine = $firstLine.Replace('<', '[').Replace('>', ']')
    foreach ($c in [System.IO.Path]::GetInvalidFileNameChars()) { $firstLine = $firstLine.Replace($c, ' ') }
    $firstLine = ($firstLine -replace '\s+', ' ').Trim()

    Write-Host "  1. HTML 변환 및 스타일 가공 ([쟁점, 법령(학자), 판례(저술)] 강조 : $keepHighlight, [키워드, 중요 키워드] 강조 : $keepKeywordHighlight)" -ForegroundColor Gray
    $htmlResult = Convert-TxtToHtml $file.FullName $keepHighlight $keepKeywordHighlight
    
    $tempHtmlPath = Join-Path $folder "$($file.BaseName).html"
    [System.IO.File]::WriteAllText($tempHtmlPath, $htmlResult, [System.Text.Encoding]::UTF8)

    Write-Host "  2. 백그라운드 PDF 인쇄 진행" -ForegroundColor Gray
    $pdfName = "$firstLine$($file.BaseName).pdf"
    $pdfPath = Join-Path $afterFolder $pdfName

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $edgePath
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Hidden
    $psi.RedirectStandardError = $true
    $psi.RedirectStandardOutput = $true

    [void]$psi.ArgumentList.Add("--headless")
    [void]$psi.ArgumentList.Add("--disable-gpu")
    [void]$psi.ArgumentList.Add("--no-pdf-header-footer")
    [void]$psi.ArgumentList.Add("--print-to-pdf-no-header")
    [void]$psi.ArgumentList.Add("--enable-print-browser")
    [void]$psi.ArgumentList.Add("--print-to-pdf=$pdfPath")
    [void]$psi.ArgumentList.Add($tempHtmlPath)

    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $psi
    $null = $process.Start()
    $process.WaitForExit()

    if (Test-Path -LiteralPath $tempHtmlPath) { Remove-Item -LiteralPath $tempHtmlPath -Force }

    if (Test-Path -LiteralPath $pdfPath) {
        $createdPdfPaths += $pdfPath
    }

    Write-Host "  3. 변환 완료"
    Write-Host ""
    $idx++
}

# -------------------------------------------------------------
# [단계 3] Ghostscript 활용 PDF 병합
# -------------------------------------------------------------
Write-Host "[단계 3] Ghostscript 결합 및 병합 작업 시작..."

$mergeList = Get-ChildItem -LiteralPath $afterFolder -Filter *.pdf | 
             Where-Object { $_.FullName -ne $mergedOutputPath } | 
             Sort-Object Name

if ($mergeList.Count -eq 0) {
    Write-Host "병합할 PDF 파일이 존재하지 않아 종료합니다." -ForegroundColor Yellow
    exit
}

$gsPsi = New-Object System.Diagnostics.ProcessStartInfo
$gsPsi.FileName = $gs.FullName
$gsPsi.UseShellExecute = $false
$gsPsi.CreateNoWindow = $true

[void]$gsPsi.ArgumentList.Add("-dBATCH")
[void]$gsPsi.ArgumentList.Add("-dNOPAUSE")
[void]$gsPsi.ArgumentList.Add("-q")
[void]$gsPsi.ArgumentList.Add("-sDEVICE=pdfwrite")
[void]$gsPsi.ArgumentList.Add("-sOutputFile=$mergedOutputPath")

foreach ($pdf in $mergeList) {
    [void]$gsPsi.ArgumentList.Add($pdf.FullName)
}

$gsProcess = New-Object System.Diagnostics.Process
$gsProcess.StartInfo = $gsPsi
$null = $gsProcess.Start()
$gsProcess.WaitForExit()

if (Test-Path -LiteralPath $mergedOutputPath) {
    Write-Host ">> 전체 병합 완료 : $mergedOutputPath"
    
    if ($deleteOriginals -eq "Y") {
        Write-Host ">> 3. 옵션(Y)에 따라 개별 원본 PDF 파일 청소를 시작합니다."
        foreach ($pdf in $mergeList) {
            if (Test-Path -LiteralPath $pdf.FullName) {
                Remove-Item -LiteralPath $pdf.FullName -Force
            }
        }
        Write-Host ">> 개별 원본 PDF 파일 삭제 완료."
    } else {
        Write-Host ">> 3. 옵션(N)에 따라 개별 원본 PDF 파일들을 그대로 보존합니다."
    }

    if ($deleteTxtOriginals -eq "Y") {
        Write-Host ">> 4. 옵션(Y)에 따라 원본 TXT 파일 청소를 시작합니다."
        foreach ($txtFile in $files) {
            if (Test-Path -LiteralPath $txtFile.FullName) {
                Remove-Item -LiteralPath $txtFile.FullName -Force
            }
        }
        Write-Host ">> 원본 TXT 파일 삭제 완료."
    } else {
        Write-Host ">> 4. 옵션(N)에 따라 원본 TXT 파일들을 그대로 보존합니다."
    }
} else {
    Write-Host "[오류] PDF 병합 중 예상치 못한 문제가 발생했습니다." -ForegroundColor Red
}

Write-Host "=============================================================="
Write-Host " 모든 자동화 변환 및 제어 공정이 성공적으로 종결되었습니다."
Write-Host "=============================================================="