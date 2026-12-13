param(
    [Parameter(Mandatory=$true)][string]$Pptx,
    [Parameter(Mandatory=$true)][string]$OutDir,
    [int]$Width=1920,
    [int[]]$Slides=@()
)
$ErrorActionPreference='Stop'
$source=(Resolve-Path -LiteralPath $Pptx).Path
$sourceHash=(Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
$target=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
New-Item -ItemType Directory -Path $target -Force | Out-Null
if (Get-ChildItem -LiteralPath $target -Force) { throw 'Choose a new, empty preview directory.' }
$taskApp=$null; $deck=$null; $createdApp=$false
try {
    try { $taskApp=[Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
    catch { $taskApp=New-Object -ComObject PowerPoint.Application; $createdApp=$true }
    $deck=$taskApp.Presentations.Open($source,-1,0,0)
    $height=[int][Math]::Round($Width*$deck.PageSetup.SlideHeight/$deck.PageSetup.SlideWidth)
    $records=New-Object Collections.Generic.List[object]
    foreach ($slide in $deck.Slides) {
        if ($Slides.Count -gt 0 -and $slide.SlideIndex -notin $Slides) { continue }
        $png=Join-Path $target ('slide-{0:D2}.png' -f $slide.SlideIndex)
        $slide.Export($png,'PNG',$Width,$height)
        $texts=New-Object Collections.Generic.List[object]
        function Read-Shape($shape) {
            if ($shape.Type -eq 6) { foreach ($child in $shape.GroupItems) { Read-Shape $child }; return }
            if ($shape.HasTable -eq -1) {
                for($row=1;$row -le $shape.Table.Rows.Count;$row++){
                    for($col=1;$col -le $shape.Table.Columns.Count;$col++){
                        Read-Shape $shape.Table.Cell($row,$col).Shape
                    }
                }
                return
            }
            if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {
                $tf=$shape.TextFrame2; $range=$tf.TextRange
                $boundW=[double]$range.BoundWidth; $boundH=[double]$range.BoundHeight
                $availableW=[double]$shape.Width-$tf.MarginLeft-$tf.MarginRight
                $availableH=[double]$shape.Height-$tf.MarginTop-$tf.MarginBottom
                $texts.Add([ordered]@{name=$shape.Name;text=$range.Text;font=$range.Font.Name;fontSize=$range.Font.Size;
                    x=$shape.Left;y=$shape.Top;width=$shape.Width;height=$shape.Height;
                    textWidth=$boundW;textHeight=$boundH;availableWidth=$availableW;availableHeight=$availableH;
                    overflow=($boundW -gt $availableW+2 -or $boundH -gt $availableH+2)})
            }
        }
        foreach ($shape in $slide.Shapes) { Read-Shape $shape }
        $records.Add([ordered]@{slide=$slide.SlideIndex;preview=(Split-Path $png -Leaf);
            sha256=(Get-FileHash -LiteralPath $png -Algorithm SHA256).Hash;
            shapeCount=$slide.Shapes.Count;textObjects=$texts.ToArray()})
    }
    $report=[ordered]@{source=(Split-Path $source -Leaf);sha256=$sourceHash;renderer='Microsoft PowerPoint';version=$taskApp.Version;
        slideCount=$deck.Slides.Count;slideSizePoints=@($deck.PageSetup.SlideWidth,$deck.PageSetup.SlideHeight);
        previews=$records.ToArray();visualReview='pending';note='Automatic text bounds are diagnostics. An agent must inspect each PNG.'}
    $report | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath (Join-Path $target 'render-report.json') -Encoding UTF8
    $warnings=@($records | ForEach-Object { $_.textObjects | Where-Object overflow })
    Write-Output ('Rendered {0} slides; text-fit warnings: {1}; PowerPoint {2}' -f $records.Count,$warnings.Count,$taskApp.Version)
    foreach($warning in $warnings){Write-Output ('WARNING: {0}; text height={1:N2}pt; available={2:N2}pt' -f $warning.name,$warning.textHeight,$warning.availableHeight)}
} finally {
    if ($null -ne $deck) { $deck.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($deck) }
    if ($null -ne $taskApp) { if ($createdApp -and $taskApp.Presentations.Count -eq 0) { $taskApp.Quit() }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($taskApp) }
}
if ((Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash -ne $sourceHash) { throw 'Source hash changed during rendering.' }
