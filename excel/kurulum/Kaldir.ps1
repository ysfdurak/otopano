# Otopano eklentisini kaldırır; diğer eklentilerin yükleme sırası korunur.
$ErrorActionPreference = 'Stop'
# Excel OPEN, OPEN1, OPEN2... sırasını boşluksuz okur; aradaki bir boşluk sonrakileri yüklemez.
# Bu yüzden Otopano kaydı çıkarılınca diğer eklentiler yeniden sıraya dizilir.
function Yeniden-Diz([string]$anahtar, [string[]]$ekle) {
  $ozellik = Get-ItemProperty -Path $anahtar
  $kayit = @($ozellik.PSObject.Properties | Where-Object { $_.Name -match '^OPEN(\d*)$' } |
    Sort-Object { if ($_.Name -eq 'OPEN') { 0 } else { [int]$_.Name.Substring(4) } })
  $kalan = @($kayit | Where-Object { $_.Value -notlike '*Otopano.xlam*' } | ForEach-Object { $_.Value })
  foreach ($k in $kayit) { Remove-ItemProperty -Path $anahtar -Name $k.Name }
  $i = 0
  foreach ($v in @($kalan + $ekle)) {
    $ad = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
    New-ItemProperty -Path $anahtar -Name $ad -Value $v -PropertyType String -Force | Out-Null
    $i++
  }
}
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { Write-Host 'Önce Excel''i kapat, sonra yeniden çalıştır.'; exit 1 }
$anahtar = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
if (Test-Path $anahtar) { Yeniden-Diz $anahtar @() }
$hedef = Join-Path $env:APPDATA 'Microsoft\AddIns\Otopano.xlam'
if (Test-Path $hedef) { Remove-Item $hedef -Force }
Write-Host 'Otopano kaldırıldı.'
