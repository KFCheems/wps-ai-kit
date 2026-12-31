param(
    [string]$Path = '',
    [switch]$FromClipboard,
    [int]$TargetWidth = 2200
)

# Windows PowerShell 5.1 OCR helper: supports file path OR clipboard (screenshot bitmap / copied file path)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
$tempFiles = New-Object System.Collections.Generic.List[string]

try {
    Add-Type -AssemblyName System.Drawing, System.Runtime.WindowsRuntime, System.Windows.Forms

    $sourceKind = 'file'
    $inputPath = $Path

    if ($FromClipboard) {
        if ([System.Windows.Forms.Clipboard]::ContainsImage()) {
            $clipImg = [System.Windows.Forms.Clipboard]::GetImage()
            $clipFile = Join-Path $env:TEMP ("ocr_clip_" + [guid]::NewGuid().ToString('N') + '.png')
            $clipImg.Save($clipFile, [System.Drawing.Imaging.ImageFormat]::Png)
            $clipImg.Dispose()
            $tempFiles.Add($clipFile)
            $inputPath = $clipFile
            $sourceKind = 'clipboard-image'
        } elseif ([System.Windows.Forms.Clipboard]::ContainsFileDropList()) {
            $files = [System.Windows.Forms.Clipboard]::GetFileDropList()
            $imgDrop = $files | Where-Object { $_ -match '\.(png|jpe?g|bmp|tiff?|webp)$' } | Select-Object -First 1
            if ($imgDrop) {
                $inputPath = $imgDrop
                $sourceKind = 'clipboard-file'
            }
        }
        if (-not $inputPath -and [System.Windows.Forms.Clipboard]::ContainsText()) {
            $txt = ([System.Windows.Forms.Clipboard]::GetText() -replace '^["'']|["'']$', '').Trim()
            if ($txt -and (Test-Path -LiteralPath $txt -PathType Leaf) -and ($txt -match '\.(png|jpe?g|bmp|tiff?|webp)$')) {
                $inputPath = $txt
                $sourceKind = 'clipboard-path'
            }
        }
        if (-not $inputPath) {
            throw '剪贴板里没有截图或图片文件路径（可直接 Win+Shift+S 截图后再点）'
        }
    }

    if (-not $inputPath -or -not (Test-Path -LiteralPath $inputPath -PathType Leaf)) {
        throw "找不到图片文件：$inputPath"
    }

    $resolvedPath = (Resolve-Path -LiteralPath $inputPath).Path
    $src = [System.Drawing.Image]::FromFile($resolvedPath)
    $scale = $TargetWidth / $src.Width
    if ($scale -lt 0.45) { $scale = 0.45 }
    if ($scale -gt 3.0) { $scale = 3.0 }
    $needScale = ([math]::Abs($scale - 1.0) -gt 0.15)
    if ($needScale) {
        $w = [int]($src.Width * $scale); $h = [int]($src.Height * $scale)
        $bmp = New-Object System.Drawing.Bitmap $w, $h
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.Clear([System.Drawing.Color]::White)
        $g.InterpolationMode = 'HighQualityBicubic'
        $g.PixelOffsetMode = 'HighQuality'
        $g.DrawImage($src, 0, 0, $w, $h)
        $g.Dispose()
        $work = Join-Path $env:TEMP ("ocr_norm_" + [guid]::NewGuid().ToString('N') + '.png')
        $bmp.Save($work, [System.Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose()
        $tempFiles.Add($work)
    } else {
        $work = $resolvedPath
    }
    $src.Dispose()

    [void][Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    [void][Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
    [void][Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]

    $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
            $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
            $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
        })[0]

    function Await($op, [Type]$t) {
        $x = $asTask.MakeGenericMethod($t).Invoke($null, @($op))
        $x.Wait(-1) | Out-Null
        $x.Result
    }

    $file   = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($work)) ([Windows.Storage.StorageFile])
    $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $dec    = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp2   = Await ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])

    $eng = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    if (-not $eng) {
        $eng = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage((New-Object Windows.Globalization.Language 'zh-Hans-CN'))
    }
    if (-not $eng) { throw '本机没有可用的 OCR 语言包' }

    $res = Await ($eng.RecognizeAsync($bmp2)) ([Windows.Media.Ocr.OcrResult])
    $lines = @($res.Lines | ForEach-Object { $_.Text })
    $stream.Dispose()

    @{ lines = $lines; lang = $eng.RecognizerLanguage.LanguageTag; scaled = $needScale; source = $sourceKind } |
        ConvertTo-Json -Depth 3 -Compress
} catch {
    @{ error = $_.Exception.Message } | ConvertTo-Json -Compress
    exit 1
} finally {
    foreach ($f in $tempFiles) { Remove-Item $f -Force -ErrorAction SilentlyContinue }
}
