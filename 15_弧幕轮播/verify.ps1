param([Parameter(Mandatory=$true)][string]$PptPath,[switch]$Video)
$ErrorActionPreference='Stop'
$file=(Resolve-Path -LiteralPath $PptPath).Path
$folder=Split-Path -Parent $file
$ppt=New-Object -ComObject PowerPoint.Application
$deck=$ppt.Presentations.Open($file,$true,$false,$false)
try {
    $deck.Export((Join-Path $folder 'slides'),'PNG',1600,900)
    $overflow=@()
    foreach($slide in $deck.Slides){foreach($shape in $slide.Shapes){
        if($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1 -and $shape.Top -ge 0 -and $shape.Top -lt 540){
            if($shape.TextFrame2.TextRange.BoundHeight -gt ($shape.Height+3)){
                $overflow+=@{slide=$slide.SlideIndex;shape=$shape.Name}
            }
        }
    }}
    $status=0
    if($Video){
        $out=Join-Path $folder 'preview-verified.mp4'
        if(Test-Path -LiteralPath $out){throw 'preview-verified.mp4 already exists; move it before exporting again.'}
        $deck.CreateVideo($out,$false,6,1080,30,85)
        $deadline=(Get-Date).AddMinutes(15)
        while($deck.CreateVideoStatus -in 1,2){
            if((Get-Date) -gt $deadline){throw 'PowerPoint video export timed out.'}
            Start-Sleep -Seconds 2
        }
        $status=$deck.CreateVideoStatus
        if($status -ne 3){throw "PowerPoint video export failed: $status"}
    }
    @{slides=$deck.Slides.Count;overflow=@($overflow);video_status=$status;renderer='Microsoft PowerPoint';visual_review_required=$true} |
        ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $folder 'verification.json') -Encoding utf8
    if($overflow.Count){throw "Text overflow found: $($overflow.Count). See verification.json."}
} finally {$deck.Close()}
