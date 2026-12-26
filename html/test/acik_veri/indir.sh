#!/usr/bin/env bash
# Kullanım: ./indir.sh [liste.tsv] [dosyalar]   (ikinci küme: ./indir.sh liste_yeni.tsv dosyalar_yeni)
# Listedeki açık veri dosyalarını indirir (hepsi GitHub'da duran açık derlemeler; depoya konmaz, ~600 MB).
# "RD:<paket>/<ad>" = github.com/vincentarelbundock/Rdatasets. Berka banka verisi ayrı bir depodan zip olarak gelir.
set -euo pipefail
cd "$(dirname "$0")"; L="${1:-liste.tsv}"; D="${2:-dosyalar}"; mkdir -p "$D"
while IFS=$'\t' read -r alan ad url; do
  [ -n "$ad" ] || continue; [ -s "$D/$ad" ] && continue
  case "$url" in RD:*) url="https://raw.githubusercontent.com/vincentarelbundock/Rdatasets/master/csv/${url#RD:}.csv";; esac
  curl -fsSL -m 300 -o "$D/$ad" "$url" || { rm -f "$D/$ad"; echo "inmedi: $ad"; }
done < "$L"
if [ "$L" = liste.tsv ] && [ ! -s "$D/bnk_berka_trans.csv" ]; then
  t=$(mktemp -d); curl -fsSL -m 300 -o "$t/b.zip" https://codeload.github.com/ldaniel/R_Bank_Berka/zip/refs/heads/master && unzip -qo "$t/b.zip" -d "$t"
  for f in trans loan account order card client disp district; do cp "$t"/*/data/$f.asc "$D/bnk_berka_$f.csv"; done; rm -rf "$t"
fi
ls "$D" | wc -l
