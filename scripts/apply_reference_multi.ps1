param(
 [Parameter(Mandatory=$true)][string]$ContentPptx,
 [Parameter(Mandatory=$true)][string]$ReferencePptx,
 [Parameter(Mandatory=$true)][string]$OutputPptx,
 [int]$ReferenceSlide=1
)
$ErrorActionPreference='Stop'
$content=(Resolve-Path -LiteralPath $ContentPptx).Path
$reference=(Resolve-Path -LiteralPath $ReferencePptx).Path
$output=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPptx)
if(Test-Path -LiteralPath $output){throw 'Refusing to overwrite output'}
if([IO.Path]::GetExtension($reference) -ine '.pptx'){throw 'Use a .pptx reference'}
$originalHash=(Get-FileHash -LiteralPath $reference).Hash
$app=$null;$sourceDeck=$null;$targetDeck=$null;$createdApp=$false
try {
 try{$app=[Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')}
 catch{$app=New-Object -ComObject PowerPoint.Application;$createdApp=$true}
 $targetDeck=$app.Presentations.Open($reference,-1,-1,0)
 $sourceDeck=$app.Presentations.Open($content,-1,0,0)
 if([Math]::Abs($sourceDeck.PageSetup.SlideWidth-$targetDeck.PageSetup.SlideWidth) -gt 0.1 -or
    [Math]::Abs($sourceDeck.PageSetup.SlideHeight-$targetDeck.PageSetup.SlideHeight) -gt 0.1){throw 'Slide sizes differ'}
 if($ReferenceSlide -lt 1 -or $ReferenceSlide -gt $targetDeck.Slides.Count){throw 'Invalid reference slide'}
 # Fresh slides avoid inheriting speaker notes, comments or transitions from the example page.
 $layout=$targetDeck.Slides.Item($ReferenceSlide).CustomLayout
 $originalCount=$targetDeck.Slides.Count
 for($i=1;$i -le $sourceDeck.Slides.Count;$i++){
  $page=$targetDeck.Slides.AddSlide($originalCount+$i,$layout)
  for($j=$page.Shapes.Count;$j -ge 1;$j--){$page.Shapes.Item($j).Delete()}
  $sourcePage=$sourceDeck.Slides.Item($i)
  $sourcePage.Shapes.Range().Copy()
  [void]$page.Shapes.Paste()
  foreach($note in $sourcePage.NotesPage.Shapes){
   if($note.Type -eq 14 -and $note.PlaceholderFormat.Type -eq 2 -and $note.TextFrame.HasText -eq -1){
    foreach($dest in $page.NotesPage.Shapes){
     if($dest.Type -eq 14 -and $dest.PlaceholderFormat.Type -eq 2){
      $dest.TextFrame.TextRange.Text=$note.TextFrame.TextRange.Text
     }
    }
   }
  }
 }
 for($i=$originalCount;$i -ge 1;$i--){$targetDeck.Slides.Item($i).Delete()}
 New-Item -ItemType Directory -Force -Path (Split-Path -Parent $output) | Out-Null
 $targetDeck.SaveAs($output,24)
 Write-Output ('Composed '+$targetDeck.Slides.Count+' native slides over reference master: '+$output)
}finally{
 if($null -ne $sourceDeck){$sourceDeck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($sourceDeck)}
 if($null -ne $targetDeck){$targetDeck.Close();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($targetDeck)}
 if($null -ne $app){if($createdApp -and $app.Presentations.Count -eq 0){$app.Quit()};[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
}
if((Get-FileHash -LiteralPath $reference).Hash -ne $originalHash){throw 'Reference file changed'}
