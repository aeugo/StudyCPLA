# 1차 기출 문제 PDF 변환 및 병합 자동화 스크립트 (하위 폴더・.lnk 원본・스크립트 폴더 AFTER 병합)
$rootFolder = (Get-Location).Path
$scriptFolder = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($scriptFolder)) {
    if ($MyInvocation.MyCommand.Path) {
        $scriptFolder = [System.IO.Path]::GetDirectoryName($MyInvocation.MyCommand.Path)
    } else {
        $scriptFolder = $rootFolder
    }
}
$scriptFolder = ([string]$scriptFolder).TrimEnd('\')
$afterFolder = Join-Path $scriptFolder "AFTER"
if (!(Test-Path -LiteralPath $afterFolder)) {
    New-Item -ItemType Directory -Path $afterFolder | Out-Null
}

# -------------------------------------------------------------
# [단계 1] 사용자 선택 기능 분기 입력창
# -------------------------------------------------------------
Write-Host "========================================================="
Write-Host "     PDF 변환 및 병합 자동화 프로세스(스크립트 AFTER 출력)    "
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
    $deleteOriginals = (Read-Host "3. PDF 파일 병합 후 개별 PDF 파일을 삭제하겠습니까? (Y/N)").ToUpper().Trim()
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

$gs = Get-ChildItem "C:\Program Files\gs\*\bin\gswin64c.exe" -ErrorAction SilentlyContinue | Sort-Object FullName -Descending | Select-Object -First 1
if (!$gs) {
    Write-Host "[오류] Ghostscript가 설치되어 있지 않아 PDF 병합을 진행할 수 없습니다." -ForegroundColor Red
    exit
}

# -------------------------------------------------------------
# [보조 함수] .lnk 원본 경로 해석 (COM + 바이너리 폴백)
# -------------------------------------------------------------
function Get-ShortcutTargetPath {
    param(
        [string]$lnkPath,
        [object]$wshShell,
        [object]$shellApp
    )

    $candidate = ""

    # 1차: WScript.Shell COM
    try {
        $sc = $wshShell.CreateShortcut($lnkPath)
        if ($sc -and -not [string]::IsNullOrWhiteSpace($sc.TargetPath)) {
            $candidate = $sc.TargetPath.Trim([char]0, ' ', "`r", "`n")
            if (Test-Path -LiteralPath $candidate) {
                return $candidate
            }
        }
    } catch {}

    # 2차: Shell.Application COM
    try {
        if ($shellApp) {
            $folder = [System.IO.Path]::GetDirectoryName($lnkPath)
            $name = [System.IO.Path]::GetFileName($lnkPath)
            $ns = $shellApp.NameSpace($folder)
            if ($ns) {
                $item = $ns.ParseName($name)
                if ($item -and $item.IsLink) {
                    $linkObj = $item.GetLink
                    if ($linkObj -and -not [string]::IsNullOrWhiteSpace($linkObj.Path)) {
                        $candidate = $linkObj.Path.Trim([char]0, ' ', "`r", "`n")
                        if (Test-Path -LiteralPath $candidate) {
                            return $candidate
                        }
                    }
                }
            }
        }
    } catch {}

    # 3차: .lnk 바이너리 LinkInfo 파싱 폴백
    try {
        $bytes = [System.IO.File]::ReadAllBytes($lnkPath)
        if ($bytes.Length -ge 0x4C) {
            $flags = [System.BitConverter]::ToUInt32($bytes, 0x14)
            $pos = 0x4C

            # HasLinkTargetIDList (bit 0)
            if (($flags -band 0x01) -ne 0) {
                if ($pos + 2 -le $bytes.Length) {
                    $idListSize = [System.BitConverter]::ToUInt16($bytes, $pos)
                    $pos += 2 + $idListSize
                }
            }

            # HasLinkInfo (bit 1)
            if (($flags -band 0x02) -ne 0 -and ($pos + 4 -le $bytes.Length)) {
                $linkInfoSize = [System.BitConverter]::ToUInt32($bytes, $pos)
                if ($linkInfoSize -ge 0x1C -and ($pos + $linkInfoSize -le $bytes.Length)) {
                    $linkInfoFlags = [System.BitConverter]::ToUInt32($bytes, $pos + 0x08)
                    $localBasePathOffset = [System.BitConverter]::ToUInt32($bytes, $pos + 0x10)
                    $commonPathSuffixOffset = [System.BitConverter]::ToUInt32($bytes, $pos + 0x18)

                    $basePath = ""
                    if (($linkInfoFlags -band 0x01) -ne 0 -and $localBasePathOffset -lt $linkInfoSize) {
                        $start = $pos + $localBasePathOffset
                        $end = $start
                        while ($end -lt ($pos + $linkInfoSize) -and $bytes[$end] -ne 0) { $end++ }
                        if ($end -gt $start) {
                            $basePath = [System.Text.Encoding]::Default.GetString($bytes, $start, $end - $start)
                        }
                    }

                    $suffixPath = ""
                    if ($commonPathSuffixOffset -lt $linkInfoSize) {
                        $start = $pos + $commonPathSuffixOffset
                        $end = $start
                        while ($end -lt ($pos + $linkInfoSize) -and $bytes[$end] -ne 0) { $end++ }
                        if ($end -gt $start) {
                            $suffixPath = [System.Text.Encoding]::Default.GetString($bytes, $start, $end - $start)
                        }
                    }

                    if (-not [string]::IsNullOrWhiteSpace($basePath)) {
                        $combined = if ([string]::IsNullOrWhiteSpace($suffixPath)) { $basePath } else { Join-Path $basePath $suffixPath }
                        $combined = $combined.Trim([char]0, ' ', "`r", "`n")
                        if (Test-Path -LiteralPath $combined) {
                            return $combined
                        }
                    }
                }
            }
        }
    } catch {}

    return $candidate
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
    $svgCircle = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" style="width:1em;height:1em;vertical-align:-0.15em;display:inline;"><circle cx="12" cy="12" r="8.5" fill="none" stroke="#E53935" stroke-width="3"/></svg>'
    $svgCross  = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" style="width:1em;height:1em;vertical-align:-0.15em;display:inline;"><line x1="5" y1="5" x2="19" y2="19" stroke="#E53935" stroke-width="3" stroke-linecap="round"/><line x1="19" y1="5" x2="5" y2="19" stroke="#E53935" stroke-width="3" stroke-linecap="round"/></svg>'

    $fullText = $fullText.Replace("⭕", $svgCircle)
    $fullText = $fullText.Replace("❌", $svgCross)

    if ($highlightOption -eq "Y") {
        $fullText = [regex]::Replace($fullText, '〈([^〉]+)〉', '<span class="case-blue">〈$1〉</span>')
        $fullText = [regex]::Replace($fullText, '(<[^>]+>)|"([^"]+)"', {
            param($m)
            if ($m.Groups[1].Success) {
                return $m.Groups[1].Value
            }
            return '<span class="quote-purple">' + $m.Groups[2].Value + '</span>'
        })
        $fullText = [regex]::Replace($fullText, '「([^」]+)」', '<span class="corner-bracket">「$1」</span>')
        $fullText = [regex]::Replace($fullText, '“([^”]+)”', '<span class="quote-pink">$1</span>')
    }

    if ($keywordOption -eq "Y") {
        $fullText = [regex]::Replace($fullText, "'([^']+)'", '<span class="keyword-yellow">$1</span>')
        $fullText = [regex]::Replace($fullText, "‘([^’]+)’", '<span class="keyword-gold">$1</span>')
    }

    $fullText = [regex]::Replace($fullText, '(<[^>]+>)|[''""]', {
        param($m)
        if ($m.Groups[1].Success) {
            return $m.Groups[1].Value
        }
        return ""
    })

    $fullText = $fullText.Replace([string][char]0x2018, "")
    $fullText = $fullText.Replace([string][char]0x2019, "")
    $fullText = $fullText.Replace([string][char]0x201C, "")
    $fullText = $fullText.Replace([string][char]0x201D, "")

    $fullText = $fullText.Replace("<img:", "<img src=")
    $fullText = [regex]::Replace($fullText, '(?i)(<img\b[^>]*>)\s*[\r\n]+(\s*[\r\n]+)*', "`$1`n")

    for ($k = 0; $k -lt $protectedTexts.Count; $k++) {
        $placeholder = "___EXCLUDED_DOUBLE_ANGLE_${k}___"
        $restoredContent = $protectedTexts[$k].Replace("`n", "<br>")
        $fullText = $fullText.Replace($placeholder, $restoredContent)
    }

    $processedLines = $fullText -split "`n"
    $htmlLines = @()

    foreach ($line in $processedLines) {
        $cleanLine = $line
        $cleanLine = [regex]::Replace($cleanLine, '(<(?:제\d+|인사.|경조.|보충|입문)[^>]*>)', '<span class="chapter">$1</span>')
        $cleanTrimmed = $cleanLine.Trim()

        if ([string]::IsNullOrEmpty($cleanTrimmed)) {
            $htmlLines += '<p class="blank-line">&nbsp;</p>'
            continue
        }

        $pClass = "bold-text"
        if ($cleanTrimmed.StartsWith("－")) {
            $pClass = "normal-text"
        }
        if ($cleanTrimmed -match '^<문제\d') {
            $pClass = "problem-title"
        }

        $processedText = $cleanLine

        $processedText = [regex]::Replace($processedText, '(<[^>]+>)|(\[각주\])', {
            param($m)
            if ($m.Groups[1].Success) { return $m.Groups[1].Value }
            return '<span class="statute-blue">' + $m.Groups[2].Value + '</span>'
        })

        $processedText = [regex]::Replace($processedText, '(<[^>]+>)|(\[\d+\])', {
            param($m)
            if ($m.Groups[1].Success) { return $m.Groups[1].Value }
            return '<span class="case-num-bg">' + $m.Groups[2].Value + '</span>'
        })

        if ($cleanTrimmed -match '^([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|\d+\.|\(\d+\)|[①-㉚]|[㉮-㉻]|[㉠-㉭]|[ⓐ-ⓩ]|[⒜-⒵][ａ-ｚ])') {
            $processedText = [regex]::Replace($processedText, '(<[^>]+>)|(\[[^\]]+\])', {
                param($m)
                if ($m.Groups[1].Success) { return $m.Groups[1].Value }
                return '<span class="statute-blue">' + $m.Groups[2].Value + '</span>'
            })
        }

        $htmlLines += '<p class="' + $pClass + '">' + $processedText + '</p>'
    }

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
                text-justify: inter-character;
            }
            span {
                vertical-align: baseline;
                line-height: inherit;
                display: inline;
            }
            .blank-line { height: 8pt; }
            .bold-text { font-weight: bold; }
            .normal-text { font-weight: normal; color: '#000000'; }
            .problem-title { color: #0000FF; font-weight:bold; }
            .chapter { color: #FF0000; font-weight: bold; }
            .star-red { color: #FF0000; }
            .statute-blue { color: #009999; }
            .case-num-bg {
                background: linear-gradient(to top, #B7CCE4 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding: 0.6px 1px 1.2px 0.5px;
            }
            .case-blue {
                background: linear-gradient(to top, #CCE0FF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding: 0.8px 0.5px 1.2px 0.5px;
            }
            .quote-purple {
                background: linear-gradient(to top, #DCBEFF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding: 0.8px 0.5px 1.2px 0.5px;
            }
            .corner-bracket {
                background: linear-gradient(to top, #C382D2 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding: 0.8px 0.5px 1.2px 0.5px;
            }
            .quote-pink {
                background: linear-gradient(to top, #FF89FF 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding: 0.8px 0.5px 1.2px 0.5px;
            }
            .keyword-yellow {
                background: linear-gradient(to top, #FFFC00 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding: 0.8px 0.5px 1.2px 0.5px;
            }
            .keyword-gold {
                background: linear-gradient(to top, #DCB406 90%, transparent 90%);
                display: inline;
                box-decoration-break: clone;
                -webkit-box-decoration-break: clone;
                padding: 0.8px 0.5px 1.2px 0.5px;
            }
        </style>
    </head>
    <body>$($htmlLines -join "`n")</body>
</html>
"@
    return $htmlContent
}

# -------------------------------------------------------------
# [단계 3] 하위 디렉토리 포함 .lnk 수집 및 폴더별 그룹화
# -------------------------------------------------------------
$shell = New-Object -ComObject WScript.Shell
$shellApp = New-Object -ComObject Shell.Application
$lnkFiles = Get-ChildItem -LiteralPath $rootFolder -Filter *.lnk -Recurse -File |
            Sort-Object FullName

if ($lnkFiles.Count -eq 0) {
    Write-Host "처리할 바로가기(.lnk) 파일이 존재하지 않습니다." -ForegroundColor Yellow
    exit
}

$foldersMap = @{}
foreach ($lnk in $lnkFiles) {
    $dirPath = ([string]$lnk.DirectoryName).TrimEnd('\')
    if (-not $foldersMap.ContainsKey($dirPath)) {
        $foldersMap[$dirPath] = @()
    }
    $foldersMap[$dirPath] += $lnk
}

$sortedDirs = @($foldersMap.Keys | Sort-Object)

# -------------------------------------------------------------
# [단계 4] 각 디렉토리 변환 및 스크립트 AFTER 폴더 병합 수행
# -------------------------------------------------------------
$dirIdx = 1
$totalDirs = $sortedDirs.Count

foreach ($dirPath in $sortedDirs) {
    $cleanDirPath = ([string]$dirPath).TrimEnd('\')
    $folderName = [System.IO.Path]::GetFileName($cleanDirPath)
    if ([string]::IsNullOrWhiteSpace($folderName)) {
        $folderName = "Merged"
    }

    $mergedOutputPath = Join-Path $afterFolder "${folderName}.pdf"
    $dirLnks = $foldersMap[$dirPath] | Sort-Object Name
    $createdPdfs = @()
    $fileSeq = 1

    Write-Host "[$dirIdx/$totalDirs] 폴더 처리중 : $cleanDirPath (바로가기 $($dirLnks.Count)개)"

    foreach ($lnk in $dirLnks) {
        $targetPath = Get-ShortcutTargetPath -lnkPath $lnk.FullName -wshShell $shell -shellApp $shellApp

        if ([string]::IsNullOrWhiteSpace($targetPath) -or !(Test-Path -LiteralPath $targetPath)) {
            Write-Host "  [경고] 원본 없음 또는 경로 비어 있음 : $($lnk.Name)" -ForegroundColor Yellow
            continue
        }

        if ([System.IO.Path]::GetExtension($targetPath).ToLower() -ne ".txt") {
            Write-Host "  [건너뜀] TXT 원본이 아님 : $($lnk.Name) -> $targetPath" -ForegroundColor DarkGray
            continue
        }

        $htmlResult = Convert-TxtToHtml $targetPath $keepHighlight $keepKeywordHighlight

        $safeBase = "{0:D3}_{1}" -f $fileSeq, $lnk.BaseName
        $tempHtmlPath = Join-Path $cleanDirPath "${safeBase}.html"
        $pdfPath = Join-Path $cleanDirPath "${safeBase}.pdf"

        [System.IO.File]::WriteAllText($tempHtmlPath, $htmlResult, [System.Text.Encoding]::UTF8)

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

        if ((Test-Path -LiteralPath $pdfPath) -and ($pdfPath -ne $mergedOutputPath)) {
            $createdPdfs += $pdfPath
        }
        $fileSeq++
    }

    if ($createdPdfs.Count -gt 0) {
        $gsPsi = New-Object System.Diagnostics.ProcessStartInfo
        $gsPsi.FileName = $gs.FullName
        $gsPsi.UseShellExecute = $false
        $gsPsi.CreateNoWindow = $true

        [void]$gsPsi.ArgumentList.Add("-dBATCH")
        [void]$gsPsi.ArgumentList.Add("-dNOPAUSE")
        [void]$gsPsi.ArgumentList.Add("-q")
        [void]$gsPsi.ArgumentList.Add("-sDEVICE=pdfwrite")
        [void]$gsPsi.ArgumentList.Add("-sOutputFile=$mergedOutputPath")

        foreach ($pdf in $createdPdfs) {
            [void]$gsPsi.ArgumentList.Add($pdf)
        }

        $gsProcess = New-Object System.Diagnostics.Process
        $gsProcess.StartInfo = $gsPsi
        $null = $gsProcess.Start()
        $gsProcess.WaitForExit()

        if (Test-Path -LiteralPath $mergedOutputPath) {
            Write-Host "  >> 병합 완료 : $mergedOutputPath" -ForegroundColor Green

            if ($deleteOriginals -eq "Y") {
                foreach ($pdf in $createdPdfs) {
                    if ((Test-Path -LiteralPath $pdf) -and ($pdf -ne $mergedOutputPath)) {
                        Remove-Item -LiteralPath $pdf -Force
                    }
                }
            }
        } else {
            Write-Host "  [오류] 병합 실패 : $mergedOutputPath" -ForegroundColor Red
        }
    } else {
        Write-Host "  [안내] 병합할 PDF가 없어 건너뜁니다 : $cleanDirPath" -ForegroundColor Yellow
    }

    $dirIdx++
}

Write-Host "=============================================================="
Write-Host " 모든 하위 폴더 바로가기 PDF 변환 및 병합이 완료되었습니다."
Write-Host "=============================================================="