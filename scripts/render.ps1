param(
 [Parameter(Mandatory)][string]$Deck,
 [Parameter(Mandatory)][string]$Out,
 [ValidateRange(0,999)][int]$VideoPage=0,
 [ValidateRange(2,120)][int]$Hold=7
)
$ErrorActionPreference='Stop'
$source=(Resolve-Path -LiteralPath $Deck).Path
$target=[IO.Path]::GetFullPath($Out)
if([IO.Directory]::Exists($target) -and [IO.Directory]::GetFileSystemEntries($target).Length){
 throw 'Use a new or empty output directory.'
}
[IO.Directory]::CreateDirectory($target) | Out-Null
$powerpoint=New-Object -ComObject PowerPoint.Application
$existing=$powerpoint.Presentations.Count
$doc=$null
try{
 $doc=$powerpoint.Presentations.Open($source,-1,0,0)
 if($VideoPage -gt $doc.Slides.Count){throw 'Page outside this deck.'}
 $width=1920
 $height=[math]::Round($width*$doc.PageSetup.SlideHeight/$doc.PageSetup.SlideWidth)
 for($i=1;$i -le $doc.Slides.Count;$i++){
   $doc.Slides($i).Export((Join-Path $target ('page-{0:D2}.png' -f $i)),'PNG',$width,$height)
 }
 if($VideoPage){
   # Opened read-only: remove neighbouring slides from memory only, never save this copy.
   for($i=$doc.Slides.Count;$i -ge 1;$i--){if($i -ne $VideoPage){$doc.Slides($i).Delete()}}
   $doc.Slides(1).SlideShowTransition.AdvanceOnTime=-1
   $doc.Slides(1).SlideShowTransition.AdvanceTime=$Hold
   $doc.CreateVideo((Join-Path $target ('motion-{0:D2}.mp4' -f $VideoPage)),$true,$Hold,1080,60,90)
   $limit=(Get-Date).AddMinutes(5)
   do{Start-Sleep -Milliseconds 400;$state=$doc.CreateVideoStatus;if((Get-Date) -gt $limit){throw 'MP4 render timeout'}}while($state -in @(0,1,2))
   if($state -ne 3){throw "PowerPoint video status $state"}
 }
}finally{
 if($doc){$doc.Saved=-1;$doc.Close()}
 if($existing -eq 0 -and $powerpoint.Presentations.Count -eq 0){$powerpoint.Quit()}
}
