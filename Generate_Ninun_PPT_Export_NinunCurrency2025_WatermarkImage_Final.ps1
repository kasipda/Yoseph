<#
Generate_Ninun_PPT_Export_NinunCurrency2025_WatermarkImage_Final.ps1
Versi final — gabungan fitur lengkap:
 - Create or open PPTX
 - Add image watermark (tagged)
 - Remove image watermark (with logging & thumbnails)
 - DryRun mode
 - List all shapes to CSV
 - Export slides to images (PNG/JPG/TIF)
 - Export watermark thumbnails (PNG/JPG)
 - Create ZIP with token {ts} in ZipName
 - Include Export_Log_NinunCurrency2025.csv inside ZIP
 - Optionally open ZIP folder after export
 - ExportOnly mode to work with existing PPTX

Usage examples are included in the script comments and also described in the chat.
#>

Param(
    [string]$OutputPath = "C:\Users\Public\Ninun_Currency_2025.pptx",
    [string]$ProjectRoot = "C:\project\ninun",

    # Slide export options
    [ValidateSet("PNG","JPG","TIF")] [string]$ExportFormat = "PNG",
    [int]$Width = 1920,
    [int]$Height = 1080,
    [switch]$ShowPowerPoint,
    [switch]$StartSlideShowAfterSave,

    # Image watermark options
    [switch]$AddImageWatermark,
    [string]$WatermarkImagePath = "",            # default: $ProjectRoot\assets\logo_ninun.png
    [double]$WatermarkWidthPct = 0.18,           # 0..1
    [int]$WatermarkWidthPx = 0,                  # if >0 overrides pct
    [double]$WatermarkOpacity = 0.45,            # 0..1
    [int]$WatermarkMarginRight = 20,
    [int]$WatermarkMarginBottom = 18,
    [switch]$WatermarkOnCover,                   # watermark also on slide 1

    # Remove / export workflow
    [switch]$RemoveImageWatermark,
    [switch]$ExportAndThenRemoveWatermark,       # export first, then remove watermarks & save PPT

    # Logging/listing shapes
    [switch]$ListAllShapesToCsv,
    [switch]$SaveWatermarkThumbnails,
    [string]$ThumbnailsFolder = "",              # default: Slides_Export\Thumbnails
    [switch]$DryRun,
    [switch]$IncludeImageFilePathInCsv,

    # Export-only mode (use existing PPT)
    [switch]$ExportOnly,

    # Thumbnail export options
    [ValidateSet("PNG","JPG")] [string]$ExportThumbnailsFormat = "PNG",
    [int]$ThumbnailSizePx = 800,

    # ZIP options
    [switch]$CreateZipExport,
    [string]$ZipName = "",
    [switch]$IncludeExportLogInZip,
    [switch]$OpenZipFolderAfterExport,

    # Misc
    [switch]$VerboseOutput
)

# ---------- Helpers ----------
function Sanitize-FileName {
    param([string]$name, [int]$maxLen = 60)
    if ($null -eq $name) { $name = "" }
    $normalized = $name.Normalize([Text.NormalizationForm]::FormD)
    $chars = $normalized.ToCharArray() | Where-Object { -not ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -eq [Globalization.UnicodeCategory]::NonSpacingMark) }
    $clean = -join $chars
    $clean = [Regex]::Replace($clean, '[\\/:*?"<>|\x00-\x1F]', '_')
    $clean = [Regex]::Replace($clean, '\s+', '_').Trim('_')
    $clean = [Regex]::Replace($clean, '[^\w\-.]', '_')
    if ($clean.Length -gt $maxLen) { $clean = $clean.Substring(0,$maxLen) }
    if ([string]::IsNullOrWhiteSpace($clean)) { $clean = "Slide" }
    return $clean
}
function TimestampNow { return (Get-Date).ToString("yyyyMMdd_HHmmss") }

# effect map
$effectMap = @{ "None"=0;"Cut"=1;"Fade"=2;"PushLeft"=19;"PushRight"=20;"Wipe"=23;"SplitHorizontal"=33 }
function Safe-EffectNum($name) {
    if ($null -eq $name) { return 2 }
    if ($effectMap.ContainsKey($name)) { return $effectMap[$name] }
    $k = $effectMap.Keys | Where-Object { $_.ToLower() -eq $name.ToLower() }
    if ($k) { return $effectMap[$k] } else { return 2 }
}

# ---------- Slide defaults ----------
[string[]]$SlideTitles = @(
    "Cover – Ninun Bureau",
    "Bab I – Pendahuluan",
    "Bab II – Dasar Filosofi",
    "Bab III – Desain Visual",
    "Bab IV – Sistem Moneter",
    "Bab V – Keamanan",
    "Bab VI – Blueprint Ekonomi",
    "Bab VII – Penutup",
    "Lampiran Visual",
    "Akhir – Ninun Blueprint"
)
[string[]]$Effects = @("Fade","PushLeft","Fade","Wipe","PushRight","Fade","SplitHorizontal","Fade","PushLeft","Fade")
[double[]]$Durations = @(1.0,1.2,1.0,0.9,1.1,1.0,1.2,1.0,0.8,1.0)
[double[]]$AdvanceTimes = @(4,4,3,4,3,4,5,3,4,5)

# Asset defaults
$defaultLogo = Join-Path $ProjectRoot "assets\logo_ninun.png"
$panoramaPath = Join-Path $ProjectRoot "panorama.png"
$logoPath = $defaultLogo
if (-not [string]::IsNullOrWhiteSpace($WatermarkImagePath)) { $logoPath = $WatermarkImagePath }

# Output folders & CSV
$dir = Split-Path -Parent $OutputPath
if (-not (Test-Path $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
$exportFolder = Join-Path $dir "Slides_Export"
if (-not (Test-Path $exportFolder)) { New-Item -Path $exportFolder -ItemType Directory | Out-Null }
if ([string]::IsNullOrWhiteSpace($ThumbnailsFolder)) { $thumbFolder = Join-Path $exportFolder "Thumbnails" } else { $thumbFolder = $ThumbnailsFolder }
if ($SaveWatermarkThumbnails -and (-not (Test-Path $thumbFolder))) { New-Item -Path $thumbFolder -ItemType Directory -Force | Out-Null }

$csvLog = Join-Path $exportFolder "Export_Log_NinunCurrency2025.csv"
"SlideNumber,Title,FileName,FullPath" | Out-File $csvLog -Encoding UTF8

if ($VerboseOutput) { Write-Host "Debug: exportFolder=$exportFolder, thumbFolder=$thumbFolder, csvLog=$csvLog" -ForegroundColor DarkCyan }

# ---------- PowerPoint COM ----------
$ppt = $null; $pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = $true

    # Open existing if requested
    if ($ExportOnly -and (Test-Path $OutputPath)) {
        $pres = $ppt.Presentations.Open($OutputPath, $false, $false, $true)
        Write-Host "📂 Membuka presentasi untuk EXPORT ONLY: $OutputPath" -ForegroundColor Cyan
    } elseif ($RemoveImageWatermark -and (Test-Path $OutputPath) -and -not $AddImageWatermark -and -not $ExportOnly) {
        $pres = $ppt.Presentations.Open($OutputPath, $false, $false, $true)
        Write-Host "📂 Membuka presentasi untuk penghapusan watermark: $OutputPath" -ForegroundColor Cyan
    } else {
        # create new presentation
        $pres = $ppt.Presentations.Add()
        Write-Host "🪙 Membuat presentasi baru Ninun Currency 2025..." -ForegroundColor Cyan

        for ($i=0; $i -lt $SlideTitles.Count; $i++) {
            $slideIndex = $i + 1
            $slide = $pres.Slides.Add($slideIndex,1) # ppLayoutTitle
            try { $slide.Shapes.Title.TextFrame.TextRange.Text = $SlideTitles[$i] } catch {}
            try {
                if ($slide.Shapes.Placeholders.Count -ge 2) {
                    $slide.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Blueprint Presentation – Ninun Bureau"
                } else {
                    $slide.Shapes.AddTextbox(1,50,80,600,60).TextFrame.TextRange.Text = "Blueprint Presentation – Ninun Bureau" | Out-Null
                }
            } catch {}

            if (($i -eq 0) -and (Test-Path $panoramaPath)) {
                try { $slide.FollowMasterBackground = $false; $slide.Background.Fill.UserPicture($panoramaPath) } catch {}
            }

            if (Test-Path $defaultLogo) {
                try {
                    $slideWidth = $pres.PageSetup.SlideWidth
                    $slide.Shapes.AddPicture($defaultLogo,$false,$true,$slideWidth-180,10,160,-1) | Out-Null
                } catch {}
            }

            try {
                $slide.SlideShowTransition.EntryEffect = Safe-EffectNum $Effects[$i]
                $slide.SlideShowTransition.Duration = $Durations[$i]
                $slide.SlideShowTransition.AdvanceOnTime = $true
                $slide.SlideShowTransition.AdvanceTime = $AdvanceTimes[$i]
                $slide.SlideShowTransition.AdvanceOnClick = $false
            } catch {}

            if ($VerboseOutput) { Write-Host ("  Debug: created slide {0}" -f ($slideIndex)) }
        }

        # Save initial PPTX if created new
        $pres.SaveAs($OutputPath)
        Write-Host "✅ PowerPoint disimpan: $OutputPath" -ForegroundColor Green
    }

    if ($StartSlideShowAfterSave) { $pres.SlideShowSettings.Run() | Out-Null }

    # ---------- Helper functions ----------
    function Add-ImageWatermarkToSlide($slide, $imgPath, $widthPx, $opacity, $marginRight, $marginBottom) {
        try {
            if (-not (Test-Path $imgPath)) { Write-Warning "File watermark tidak ditemukan: $imgPath"; return $null }

            $slideWidth = $pres.PageSetup.SlideWidth
            $slideHeight = $pres.PageSetup.SlideHeight

            if ($widthPx -gt 0) { $targetWidth = $widthPx } else { $targetWidth = [int]([Math]::Round($slideWidth * $WatermarkWidthPct)) }

            $tmp = $slide.Shapes.AddPicture($imgPath, $false, $true, -1000, -1000, -1, -1)
            $origW = $tmp.Width
            $origH = $tmp.Height
            try { $tmp.Delete() } catch {}

            if ($origW -le 0 -or $origH -le 0) { $targetHeight = [int]($targetWidth * 0.4) } else { $targetHeight = [int]([Math]::Round(($targetWidth / $origW) * $origH)) }
            $left = $pres.PageSetup.SlideWidth - $targetWidth - $marginRight
            $top = $pres.PageSetup.SlideHeight - $targetHeight - $marginBottom

            $rect = $slide.Shapes.AddShape(1, $left, $top, $targetWidth, $targetHeight)
            $rect.Fill.UserPicture($imgPath)
            try { $rect.Fill.Transparency = [double]$opacity } catch {}
            try { $rect.Line.Visible = $false } catch {}

            $tagName = "Ninun_Watermark_Image_{0:yyyyMMddHHmmss}_{1}" -f (Get-Date), ([Guid]::NewGuid().ToString().Substring(0,8))
            try {
                $rect.Name = $tagName
                $rect.AlternativeText = "Ninun_Watermark_Image|$imgPath"
            } catch {}

            try { $rect.ZOrder(1) } catch {} # send to back
            return $rect
        } catch {
            Write-Warning "Gagal menambahkan image watermark: $_"
            return $null
        }
    }

    function Find-WatermarkShapesInPresentation($presentation) {
        $found = @()
        for ($si = 1; $si -le $presentation.Slides.Count; $si++) {
            $sld = $presentation.Slides.Item($si)
            for ($sh = 1; $sh -le $sld.Shapes.Count; $sh++) {
                $shape = $sld.Shapes.Item($sh)
                $name = "" ; $alt = ""
                try { $name = $shape.Name } catch {}
                try { $alt = $shape.AlternativeText } catch {}
                $isCandidate = $false
                if ($null -ne $name -and $name -like "*Ninun_Watermark_Image*") { $isCandidate = $true }
                if ($null -ne $alt -and $alt -like "Ninun_Watermark_Image*") { $isCandidate = $true }
                if (-not $isCandidate) {
                    try {
                        $hasFill = $false; $trans = $null
                        try { $hasFill = $shape.Fill.Visible -ne $false } catch {}
                        try { $trans = $shape.Fill.Transparency } catch {}
                        if ($hasFill -and $trans -ne $null -and $trans -gt 0) { $isCandidate = $true }
                    } catch {}
                }
                if ($isCandidate) {
                    $imgPath = ""
                    if ($alt -and $alt -match "Ninun_Watermark_Image\|(.+)$") { $imgPath = $Matches[1] }
                    $meta = [PSCustomObject]@{
                        SlideNumber = $si
                        ShapeIndex = $sh
                        ShapeName = ($name -as [string])
                        AlternativeText = ($alt -as [string])
                        ImageFilePath = ($imgPath -as [string])
                        Left = ([math]::Round(($shape.Left),2))
                        Top = ([math]::Round(($shape.Top),2))
        
                        Width = ([math]::Round(($shape.Width),2))
                        Height = ([math]::Round(($shape.Height),2))
                        ShapeType = ($shape.Type -as [string])
                    }
                    $found += $meta
                }
            }
        }
        return $found
    }

    function Export-ShapeThumbnail($presentation, $slideNumber, $shapeIndex, $outFolder, $baseName, $exportWidth=800, $format="PNG") {
        try {
            try { $tempSlide = $presentation.Slides.Add($presentation.Slides.Count + 1, 12) } catch { $tempSlide = $presentation.Slides.Add($presentation.Slides.Count + 1, 1) }
            $srcSlide = $presentation.Slides.Item($slideNumber)
            $shape = $srcSlide.Shapes.Item($shapeIndex)
            $shape.Copy()
            Start-Sleep -Milliseconds 100
            $pasted = $tempSlide.Shapes.Paste()
            $p = $pasted.Item(1)
            $p.Left = 10
            $p.Top = 10
            $p.Width = $exportWidth
            $thumbExt = $format.ToUpper()
            $thumbPath = Join-Path $outFolder ("${baseName}.${($thumbExt.ToLower())}")
            try { $tempSlide.Export($thumbPath, $thumbExt, $exportWidth, 0) } catch { $tempSlide.Export($thumbPath, $thumbExt, $exportWidth, $exportWidth) }
            try { $tempSlide.Delete() } catch {}
            return $thumbPath
        } catch {
            try { $tempSlide.Delete() } catch {}
            Write-Warning "Gagal membuat thumbnail untuk slide $slideNumber shape $shapeIndex: $_"
            return ""
        }
    }

    function Remove-ImageWatermarkShapesAndLog($presentation, $logFolder, $saveThumbs, $dryRun, $includeImagePath) {
        $found = Find-WatermarkShapesInPresentation -presentation $presentation
        $ts = TimestampNow
        $outCsv = Join-Path $logFolder ("Removed_Watermarks_NinunCurrency2025_$ts.csv")
        $header = "SlideNumber,ShapeIndex,ShapeName,AlternativeText,ImageFilePath,ThumbnailPath,Left,Top,Width,Height,ShapeType,Notes"
        $header | Out-File $outCsv -Encoding UTF8

        $removed = 0
        foreach ($f in $found) {
            $thumbPath = ""
            if ($saveThumbs) {
                $base = "{0:00}_Watermark_{1}" -f $f.SlideNumber, (Sanitize-FileName ($f.ShapeName -replace '[^A-Za-z0-9]','') )
                $thumbPath = Export-ShapeThumbnail -presentation $presentation -slideNumber $f.SlideNumber -shapeIndex $f.ShapeIndex -outFolder $logFolder -baseName $base -exportWidth $ThumbnailSizePx -format $ExportThumbnailsFormat
            }
            $note = ""
            if ($dryRun) { $note = "DryRun_NotDeleted" }
            else {
                $deleted = $false
                try {
                    if (-not [string]::IsNullOrEmpty($f.ShapeName)) {
                        try {
                            $sld = $presentation.Slides.Item($f.SlideNumber)
                            $shByName = $sld.Shapes.Item($f.ShapeName) 2>$null
                            if ($shByName -ne $null) { $shByName.Delete(); $deleted = $true }
                        } catch {}
                    }
                } catch {}
                if (-not $deleted) {
                    try {
                        $sld = $presentation.Slides.Item($f.SlideNumber)
                        for ($si = $sld.Shapes.Count; $si -ge 1; $si--) {
                            $candidate = $sld.Shapes.Item($si)
                            try {
                                if ([math]::Round($candidate.Left,2) -eq $f.Left -and [math]::Round($candidate.Top,2) -eq $f.Top -and [math]::Round($candidate.Width,2) -eq $f.Width) {
                                    $candidate.Delete(); $deleted = $true; break
                                }
                            } catch {}
                        }
                    } catch {}
                }
                $note = $deleted ? "Deleted" : "NotDeleted"
                if ($deleted) { $removed++ }
            }

            $imagePathCol = ""
            if ($includeImagePath -and -not [string]::IsNullOrEmpty($f.ImageFilePath)) { $imagePathCol = $f.ImageFilePath }

            $line = "{0},{1},`"{2}`",`"{3}`",`"{4}`",`"{5}`",{6},{7},{8},{9},{10},`"{11}`"" -f $f.SlideNumber, $f.ShapeIndex, ($f.ShapeName -replace '"','""'), ($f.AlternativeText -replace '"','""'), ($imagePathCol -replace '"','""'), ($thumbPath -replace '"','""'), $f.Left, $f.Top, $f.Width, $f.Height, $f.ShapeType, $note
            $line | Out-File -Append $outCsv -Encoding UTF8
        }
        return @{ RemovedCount = $removed; LogPath = $outCsv; FoundCount = $found.Count }
    }

    function List-AllShapesToCsv($presentation, $logFolder) {
        $ts = TimestampNow
        $outCsv = Join-Path $logFolder ("All_Shapes_NinunCurrency2025_$ts.csv")
        "SlideNumber,ShapeIndex,ShapeName,AlternativeText,ImageFilePath,Left,Top,Width,Height,ShapeType" | Out-File $outCsv -Encoding UTF8
        for ($si = 1; $si -le $presentation.Slides.Count; $si++) {
            $sld = $presentation.Slides.Item($si)
            for ($sh = 1; $sh -le $sld.Shapes.Count; $sh++) {
                $shape = $sld.Shapes.Item($sh)
                $name = "" ; $alt = "" ; $left=0; $top=0; $w=0; $h=0; $type=""
                try { $name = $shape.Name } catch {}
                try { $alt = $shape.AlternativeText } catch {}
                try { $left = [math]::Round($shape.Left,2) } catch {}
                try { $top = [math]::Round($shape.Top,2) } catch {}
                try { $w = [math]::Round($shape.Width,2) } catch {}
                try { $h = [math]::Round($shape.Height,2) } catch {}
                try { $type = $shape.Type } catch {}
                $imgPath = ""
                if ($alt -and $alt -match "Ninun_Watermark_Image\|(.+)$") { $imgPath = $Matches[1] }
                $line = "{0},{1},`"{2}`",`"{3}`",`"{4}`",{5},{6},{7},{8},{9}" -f $si, $sh, ($name -replace '"','""'), ($alt -replace '"','""'), ($imgPath -replace '"','""'), $left, $top, $w, $h, $type
                $line | Out-File -Append $outCsv -Encoding UTF8
            }
        }
        return $outCsv
    }

    # ---------- Execute requested operations ----------
    if ($ListAllShapesToCsv) {
        Write-Host "`n📋 Menyimpan daftar semua shape ke CSV..."
        $csvAll = List-AllShapesToCsv -presentation $pres -logFolder $exportFolder
        Write-Host "✅ Daftar semua shape tersimpan: $csvAll" -ForegroundColor Green
    }

    if ($RemoveImageWatermark) {
        Write-Host "`n🧽 Menemukan & (opsional) menghapus watermark gambar..."
        $res = Remove-ImageWatermarkShapesAndLog -presentation $pres -logFolder $thumbFolder -saveThumbs $SaveWatermarkThumbnails -dryRun $DryRun -includeImagePath $IncludeImageFilePathInCsv
        Write-Host "🔎 Ditemukan $($res.FoundCount) candidate; Dihapus: $($res.RemovedCount). Log: $($res.LogPath)" -ForegroundColor Green
        if (-not $DryRun) { try { $pres.Save() } catch {} }
    }

    if ($AddImageWatermark) {
        Write-Host "`n🖼 Menambahkan watermark gambar ke slide..."
        for ($i=1; $i -le $pres.Slides.Count; $i++) {
            if (($i -eq 1) -and (-not $WatermarkOnCover)) { continue }
            $s = $pres.Slides.Item($i)
            $shape = Add-ImageWatermarkToSlide -slide $s -imgPath $logoPath -widthPx $WatermarkWidthPx -opacity $WatermarkOpacity -marginRight $WatermarkMarginRight -marginBottom $WatermarkMarginBottom
        }
        Write-Host "✅ Watermark gambar ditambahkan." -ForegroundColor Green
        try { $pres.Save() } catch {}
    }

    # ---------- Export slides ----------
    Write-Host "`n📸 Mengekspor setiap slide Ninun Currency 2025..."
    for ($i=1; $i -le $pres.Slides.Count; $i++) {
        $slide = $pres.Slides.Item($i)
        $title = ""
        try { $title = $slide.Shapes.Title.TextFrame.TextRange.Text } catch {}
        if ([string]::IsNullOrWhiteSpace($title)) { $title = "Slide_$i" }

        $safeTitle = Sanitize-FileName $title
        $prefix = "{0:D2}" -f $i
        $base = "${prefix}_Ninun_Currency_2025_${safeTitle}"
        $ext = $ExportFormat.ToLower()
        $filePath = Join-Path $exportFolder ("${base}.${ext}")

        if ($Width -gt 0 -and $Height -gt 0) {
            $slide.Export($filePath,$ExportFormat,$Width,$Height)
        } else {
            $slide.Export($filePath,$ExportFormat)
        }

        "$i,`"$title`",`"$base.$ext`",`"$filePath`"" | Out-File -Append $csvLog -Encoding UTF8
        Write-Host "  -> $filePath"
    }

    # ---------- ZIP handling (with {ts}, include log, open folder) ----------
    if ($CreateZipExport) {
        try {
            $timestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")

            if ([string]::IsNullOrWhiteSpace($ZipName)) {
                $zipPath = Join-Path $dir "Slides_Export.zip"
            } else {
                if ($ZipName -match "\{ts\}") { $ZipName = $ZipName -replace "\{ts\}", $timestamp }
                if ([System.IO.Path]::IsPathRooted($ZipName)) { $zipPath = $ZipName } else { $zipPath = Join-Path $dir $ZipName }
                if ([System.IO.Path]::GetExtension($zipPath) -eq "") { $zipPath = "$zipPath.zip" }
            }

            if (Test-Path $zipPath) { Remove-Item $zipPath -Force }

            Write-Host "`n🗜 Membuat ZIP hasil ekspor: $zipPath" -ForegroundColor Cyan

            $tempZipDir = Join-Path $dir "_ZipTemp"
            if (Test-Path $tempZipDir) { Remove-Item $tempZipDir -Recurse -Force }
            New-Item -ItemType Directory -Path $tempZipDir | Out-Null

            Copy-Item -Path (Join-Path $exportFolder "*") -Destination $tempZipDir -Recurse -Force

            if ($IncludeExportLogInZip -and (Test-Path $csvLog)) {
                Copy-Item -Path $csvLog -Destination (Join-Path $tempZipDir (Split-Path $csvLog -Leaf)) -Force
                Write-Host "📄 Menambahkan Export_Log_NinunCurrency2025.csv ke dalam ZIP..." -ForegroundColor Green
            }

            Compress-Archive -Path (Join-Path $tempZipDir "*") -DestinationPath $zipPath -Force

            Remove-Item $tempZipDir -Recurse -Force

            Write-Host "✅ ZIP selesai dibuat: $zipPath" -ForegroundColor Green

            if ($OpenZipFolderAfterExport) {
                try {
                    $zipFolder = Split-Path -Path $zipPath -Parent
                    Write-Host "📂 Membuka folder ZIP: $zipFolder" -ForegroundColor Cyan
                    Start-Process -FilePath "explorer.exe" -ArgumentList $zipFolder
                } catch {
                    Write-Warning "Gagal membuka folder ZIP: $_"
                }
            }
        } catch {
            Write-Warning "⚠️ Gagal membuat ZIP: $_"
        }
    }

    # If ExportAndThenRemoveWatermark requested
    if ($ExportAndThenRemoveWatermark -and $AddImageWatermark) {
        Write-Host "`n🧾 Menghapus watermark setelah ekspor & menyimpan daftar..."
        $res2 = Remove-ImageWatermarkShapesAndLog -presentation $pres -logFolder $thumbFolder -saveThumbs $SaveWatermarkThumbnails -dryRun $false -includeImagePath $IncludeImageFilePathInCsv
        Write-Host "🔎 Ditemukan $($res2.FoundCount) candidate; Dihapus: $($res2.RemovedCount). Log: $($res2.LogPath)" -ForegroundColor Green
        try { $pres.Save(); Write-Host "✅ PPTX tersimpan tanpa watermark: $OutputPath" -ForegroundColor Yellow } catch {}
    }

    Write-Host "`n💰 Semua slide Ninun Currency 2025 diekspor ke: $exportFolder" -ForegroundColor Green
    if ($SaveWatermarkThumbnails) { Write-Host "🖼 Thumbnail watermark disimpan di: $thumbFolder" -ForegroundColor Green }

    if (-not $ShowPowerPoint) {
        try { $pres.Close() } catch {}
        try { $ppt.Quit() } catch {}
    }

} catch {
    Write-Error "Terjadi kesalahan: $_"
} finally {
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    function Release-Com([ref]$o){ if($o.Value){ try{ [System.Runtime.Interopservices.Marshal]::ReleaseComObject($o.Value) | Out-Null } catch {} $o.Value=$null } }
    Release-Com ([ref]$pres)
    Release-Com ([ref]$ppt)
    Write-Host "`n🧹 COM dibersihkan dan proses selesai." -ForegroundColor Cyan
}
