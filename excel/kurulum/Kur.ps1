# Otopano eklentisini bu bilgisayardaki Excel'e kurar (yönetici yetkisi gerekmez).
# Kullanım: Otopano.xlam ile aynı klasörde Kur.cmd dosyasına çift tıkla.
param([string]$Dosya = (Join-Path $PSScriptRoot 'Otopano.xlam'))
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
if (-not (Test-Path $Dosya)) { Write-Host "Otopano.xlam bulunamadı: $Dosya"; exit 1 }
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { Write-Host 'Önce Excel''i kapat, sonra yeniden çalıştır.'; exit 1 }
# 1) İnternetten gelen dosya işaretini kaldır (yoksa Excel makroyu engeller)
Unblock-File -Path $Dosya
# 2) Excel'in güvendiği eklenti klasörüne kopyala
$klasor = Join-Path $env:APPDATA 'Microsoft\AddIns'
New-Item -ItemType Directory -Force -Path $klasor | Out-Null
$hedef = Join-Path $klasor 'Otopano.xlam'
Copy-Item -Path $Dosya -Destination $hedef -Force
Unblock-File -Path $hedef
# 3) Excel her açıldığında yüklesin (Excel 2016, 2019, 2021, 2024 ve Microsoft 365: 16.0)
$anahtar = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
if (-not (Test-Path $anahtar)) { New-Item -Path $anahtar -Force | Out-Null }
Yeniden-Diz $anahtar @('/R "' + $hedef + '"')
Write-Host "Kuruldu: $hedef"
Write-Host 'Excel''i aç: şeritte Otopano sekmesi görünür.'
