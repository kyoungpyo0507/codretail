param([string]$dir, [string]$name)
$enc = New-Object System.Text.UTF8Encoding($false)
$html = [IO.File]::ReadAllText((Join-Path $dir 'src\page.src.html'), $enc)
function DataUri($p, $mime) { 'data:' + $mime + ';base64,' + [Convert]::ToBase64String([IO.File]::ReadAllBytes($p)) }
$html = $html.Replace('{{LOGO}}', (DataUri (Join-Path $dir 'img\logo.png') 'image/png'))
$html = $html.Replace('{{VANGUARD}}', (DataUri (Join-Path $dir 'img\vanguard.jpg') 'image/jpeg'))
$html = $html.Replace('{{VANGUARD_EM}}', (DataUri (Join-Path $dir 'img\vanguard-ember.jpg') 'image/jpeg'))
$html = $html.Replace('{{HSTN}}', (DataUri (Join-Path $dir 'img\hstn.jpg') 'image/jpeg'))
$html = $html.Replace('{{LIFE_VG}}', (DataUri (Join-Path $dir 'img\life-vanguard.jpg') 'image/jpeg'))
$html = $html.Replace('{{LIFE_HS}}', (DataUri (Join-Path $dir 'img\life-hstn.jpg') 'image/jpeg'))
# 제품 사진 넘겨보기: 폴더 안 AVIF를 정해진 순서로 [키, data URI] 배열로 만듭니다
function GalArr($folder, $order) {
  $items = foreach ($k in $order) {
    $f = Get-ChildItem (Join-Path $dir "img\$folder") -Filter "*__$k*.avif" | Select-Object -First 1
    if ($f) { "['" + $k + "','" + (DataUri $f.FullName 'image/avif') + "']" }
  }
  '[' + ($items -join ',') + ']'
}
# 변색 전후 사진 (첫 장에서 번갈아 보임)
foreach ($k in @('hstn-before','hstn-after','vanguard-ember-before','vanguard-ember-after')) {
  $html = $html.Replace('{{FX_' + $k + '}}', (DataUri (Join-Path $dir "img\fx\$k.webp") 'image/webp'))
}
$html = $html.Replace('{{GAL_VG}}', (GalArr 'gallery-vanguard' @('qt','fr','lt','bk','al1','adv')))
$html = $html.Replace('{{GAL_VE}}', (GalArr 'gallery-vanguard-ember' @('al5','fr','lt','bk','adv')))
$html = $html.Replace('{{GAL_HS}}', (GalArr 'gallery-hstn' @('qt','fr','al5','lt','bk','al1','adv')))
$out = Join-Path $dir $name
[IO.File]::WriteAllText($out, $html, $enc)
Get-Item $out | Select-Object Name, Length
