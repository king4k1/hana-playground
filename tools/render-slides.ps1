# 발표 자료를 슬라이드별 PNG로 내보내 화면을 확인합니다 (PowerPoint 설치 필요).
$root = Split-Path -Parent $PSScriptRoot
$pptx = Get-ChildItem (Join-Path $root "04_발표") -Filter *.pptx | Where-Object { $_.Name -notlike '~$*' } | Select-Object -First 1
$out = Join-Path $PSScriptRoot "render"
New-Item -ItemType Directory -Force $out | Out-Null
$pp = New-Object -ComObject PowerPoint.Application
$p = $pp.Presentations.Open($pptx.FullName, $true, $false, $false)
$i = 1
foreach ($s in $p.Slides) { $s.Export((Join-Path $out "slide-$i.png"), "PNG", 1600, 900); $i++ }
$p.Close(); $pp.Quit()
Write-Output "$($i-1)장을 $out 에 저장했습니다"
