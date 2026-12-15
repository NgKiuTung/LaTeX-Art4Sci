param([Parameter(Mandatory=$true)][string]$JobsFile,[Parameter(Mandatory=$true)][string]$FontsRoot)
$ErrorActionPreference = 'Stop'
$workspace = Split-Path -Parent $MyInvocation.MyCommand.Path
$jobs = Get-Content -LiteralPath $JobsFile -Raw -Encoding utf8 | ConvertFrom-Json
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class Art4SciFontResource {
 [DllImport("gdi32.dll",CharSet=CharSet.Unicode)] public static extern int AddFontResourceEx(string p,uint flags,IntPtr z);
 [DllImport("gdi32.dll",CharSet=CharSet.Unicode)] public static extern bool RemoveFontResourceEx(string p,uint flags,IntPtr z);
}
'@
$loadedFonts = @()
Get-ChildItem -LiteralPath $FontsRoot -Recurse -Filter '*.ttf' | ForEach-Object {
    if ([Art4SciFontResource]::AddFontResourceEx($_.FullName,0,[IntPtr]::Zero) -gt 0) { $loadedFonts += $_.FullName }
}
function Normalize-ShapeText($shape) {
    if ($shape.Type -eq 6) {
        for ($i=1; $i -le $shape.GroupItems.Count; $i++) { Normalize-ShapeText $shape.GroupItems.Item($i) }
    }
    if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {
        $range = $shape.TextFrame.TextRange
        $originalLines = $shape.TextFrame2.TextRange.Lines().Count
        $originalHeight = [double]$shape.TextFrame2.TextRange.BoundHeight
        $runs = $range.Runs().Count
        $runSizes = @()
        for ($i=1; $i -le $runs; $i++) {
            $run = $range.Runs($i,1)
            $runSizes += [double]$run.Font.Size
            $name = [string]$run.Font.Name
            if ($name -notmatch '(?i)symbol|wingdings|webdings|awesome|dingbat') {
                $run.Font.Name = 'Times New Roman'
                $run.Font.NameAscii = 'Times New Roman'
                $run.Font.NameFarEast = 'SimSun'
                $run.Font.NameOther = 'Times New Roman'
                $run.Font.NameComplexScript = 'Times New Roman'
                $run.Font.Italic = 0
            }
        }
        # Preserve the source's line-count/height envelope after changing fonts.
        # Do not move or resize any shape to accommodate the text.
        $shape.TextFrame2.AutoSize = 0
        $factor = 1.0
        for ($attempt=0; $attempt -lt 30; $attempt++) {
            $currentLines = $shape.TextFrame2.TextRange.Lines().Count
            $currentHeight = [double]$shape.TextFrame2.TextRange.BoundHeight
            if ($currentLines -le $originalLines -and $currentHeight -le [Math]::Max(1.0,$originalHeight*1.03)) { break }
            $factor *= 0.96
            for ($i=1; $i -le $runs; $i++) {
                if ($runSizes[$i-1] -gt 0) { $range.Runs($i,1).Font.Size = [Math]::Max(1.0,$runSizes[$i-1]*$factor) }
            }
        }
    }
}
$app = New-Object -ComObject PowerPoint.Application
$previous = $app.Presentations.Count
$app.AutomationSecurity = 3
$app.DisplayAlerts = 1
$done = 0
$total = ($jobs | Measure-Object -Property slides -Sum).Sum
try {
    foreach ($job in $jobs) {
        $folder = $job.output
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        $deck = $app.Presentations.Open($job.source_file,-1,0,0)
        try {
            $width = [double]$deck.PageSetup.SlideWidth
            $height = [double]$deck.PageSetup.SlideHeight
            if ($deck.Slides.Count -ne $job.slides) { throw "Source slide count mismatch: $($job.slug)" }
            if (-not (Test-Path -LiteralPath (Join-Path $folder 'original.pdf'))) {
                $deck.SaveCopyAs((Join-Path $folder 'original.pdf'),32)
                # PowerPoint silently ignores a second PDF SaveCopyAs on the
                # same presentation. Reopen the untouched input for the second
                # export, so fresh conversions also get normalized.pdf.
                $deck.Close()
                $deck = $app.Presentations.Open($job.source_file,-1,0,0)
            }
            for ($n=1; $n -le $deck.Slides.Count; $n++) {
                $slide = $deck.Slides.Item($n)
                $count = $slide.Shapes.Count
                for ($s=1; $s -le $count; $s++) { Normalize-ShapeText $slide.Shapes.Item($s) }
            }
            $deck.SaveCopyAs((Join-Path $folder 'normalized.pdf'),32)
            if (-not (Test-Path -LiteralPath (Join-Path $folder 'normalized.pdf'))) { throw 'PowerPoint did not produce normalized.pdf' }
            $metadata = @{slug=$job.slug;category=$job.category;source_sha256=$job.source_sha256;width_pt=$width;height_pt=$height;slides=$job.slides;font_policy='Times New Roman / SimSun, upright regular and bold';pages=@()}
            for ($n=1; $n -le $deck.Slides.Count; $n++) {
                $slide = $deck.Slides.Item($n)
                $stem = 'slide_{0:D3}' -f $n
                $svg = Join-Path $folder ($stem+'.svg')
                $png = Join-Path $folder ($stem+'.png')
                $shapeCount = $slide.Shapes.Count
                $canvas = $slide.Shapes.AddShape(1,0,0,$width,$height)
                $canvas.Fill.Visible = -1
                $canvas.Fill.Solid()
                $canvas.Fill.ForeColor.RGB = $slide.Background.Fill.ForeColor.RGB
                $canvas.Fill.Transparency = $slide.Background.Fill.Transparency
                $canvas.Line.Visible = 0
                $canvas.ZOrder(1)
                try {
                    $slide.Shapes.Range().Export($svg,6)
                    $slide.Export($png,'PNG',1200,[int][Math]::Round(1200*$height/$width))
                } finally { $canvas.Delete() }
                $metadata.pages += @{slide=$n;original_top_level_shapes=$shapeCount;svg=$stem+'.svg';preview=$stem+'.png'}
                $done++
                Write-Output "[$done/$total] $($job.slug)/$stem source exported"
            }
            $metadata | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $folder 'metadata.json') -Encoding utf8
        } finally { $deck.Close() }
    }
} finally {
    if ($previous -eq 0) { $app.Quit() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    foreach ($font in $loadedFonts) { [void][Art4SciFontResource]::RemoveFontResourceEx($font,0,[IntPtr]::Zero) }
}
