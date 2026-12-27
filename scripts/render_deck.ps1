[CmdletBinding()]
param(
 [Parameter(Mandatory=$true)][string]$PresentationPath,
 [Parameter(Mandatory=$true)][string]$OutputDirectory,
 [ValidateRange(320,7680)][int]$Width=1920,
 [string]$Slides,
 [switch]$Overwrite
)
$ErrorActionPreference='Stop'
if($PSVersionTable.PSEdition -ne 'Desktop'){
 if(!$IsWindows){throw 'Rendering requires Windows with PowerPoint.'}
 $pass=@('-NoProfile','-NonInteractive','-File',$PSCommandPath,'-PresentationPath',$PresentationPath,'-OutputDirectory',$OutputDirectory,'-Width',$Width)
 if($Slides){$pass+=@('-Slides',$Slides)}
 if($Overwrite){$pass+='-Overwrite'}
 & "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" @pass
 exit $LASTEXITCODE
}
$path=(Resolve-Path -LiteralPath $PresentationPath).Path
$out=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if((Test-Path -LiteralPath $out) -and (Get-ChildItem -LiteralPath $out -File) -and !$Overwrite){throw 'Preview directory is not empty. Use -Overwrite for intended updates.'}
[IO.Directory]::CreateDirectory($out)|Out-Null
$created=$false
$opened=$false
$app=$null
$deck=$null
try {
try {$app=[Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')}
catch {$app=New-Object -ComObject PowerPoint.Application; $created=$true}
for($i=1;$i -le $app.Presentations.Count;$i++){
 $candidate=$app.Presentations.Item($i)
 if([string]::Equals($candidate.FullName,$path,[StringComparison]::OrdinalIgnoreCase)){
  if($candidate.Saved -eq 0){throw 'The open file has unsaved changes. Render a saved copy.'}
  $deck=$candidate; break
 }
}
if($null -eq $deck){$deck=$app.Presentations.Open($path,-1,0,0);$opened=$true}
$issues=@()
 $height=[int][Math]::Round($Width*$deck.PageSetup.SlideHeight/$deck.PageSetup.SlideWidth)
 $pages=@(1..$deck.Slides.Count)
 if($Slides){
  if($Slides -notmatch '^\d+(,\d+)*$'){throw 'Expected -Slides 1,3,5 as a single string'}
  $pages=@($Slides.Split(',') | ForEach-Object {[int]$_} | Sort-Object -Unique)
  if($pages[0] -lt 1 -or $pages[-1] -gt $deck.Slides.Count){throw 'Page outside slide range'}
 }
 foreach($s in $pages){
  $slide=$deck.Slides.Item($s)
  $slide.Export((Join-Path $out ('slide_{0:D2}.png' -f $s)),'PNG',$Width,$height)
  foreach($shape in $slide.Shapes){
   if($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1){
    $tf=$shape.TextFrame2
    $tr=$tf.TextRange
    $lines=$shape.TextFrame.TextRange.Lines().Count
    for($j=2;$j -le $lines;$j++){
     $line=([string]$shape.TextFrame.TextRange.Lines($j,1).Text).Trim()
     if($line -match '^[\u3002\uff0c\uff1b\uff1a\u3001\uff09\u300b\uff1f\uff01]' -or $line -match '^[\u4e00-\u9fff][\u3002\uff01\uff1f]?$'){
      $issues += ('Slide {0}: {1} (ID {2}): isolated punctuation or short Chinese line {3}' -f $s,$shape.Name,$shape.Id,$j)
     }
    }
    if($tr.BoundHeight -gt ($shape.Height-$tf.MarginTop-$tf.MarginBottom+3) -or $tr.BoundWidth -gt ($shape.Width-$tf.MarginLeft-$tf.MarginRight+3)){
     $issues += ('Slide {0}: {1} (ID {2}): text bounds {3:N1} x {4:N1}, box {5:N1} x {6:N1} pt' -f $s,$shape.Name,$shape.Id,$tr.BoundWidth,$tr.BoundHeight,$shape.Width,$shape.Height)
    }
   }
  }
 }
 Write-Output ('Rendered {0}/{1} slides at {2}x{3}; text geometry findings: {4}' -f $pages.Count,$deck.Slides.Count,$Width,$height,$issues.Count)
 $issues | Write-Output
} finally {
 if($opened){$deck.Close()}
 if($created -and $null -ne $app -and $app.Presentations.Count -eq 0){$app.Quit()}
}
if($issues.Count -gt 0){exit 2}
