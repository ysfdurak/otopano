#!/usr/bin/env bash
# liste.tsv'deki açık veri dosyalarını ./dosyalar altına indirir (hepsi GitHub'da duran açık derlemeler; depoya konmaz, ~600 MB).
# "RD:<paket>/<ad>" = github.com/vincentarelbundock/Rdatasets. Berka banka verisi ayrı bir depodan zip olarak gelir.
set -euo pipefail
cd "$(dirname "$0")"; mkdir -p dosyalar
while IFS=$'\t' read -r alan ad url; do
  [ -n "$ad" ] || continue; [ -s "dosyalar/$ad" ] && continue
  case "$url" in RD:*) url="https://raw.githubusercontent.com/vincentarelbundock/Rdatasets/master/csv/${url#RD:}.csv";; esac
  curl -fsSL -m 300 -o "dosyalar/$ad" "$url" || { rm -f "dosyalar/$ad"; echo "inmedi: $ad"; }
done < liste.tsv
if [ ! -s dosyalar/bnk_berka_trans.csv ]; then
  t=$(mktemp -d); curl -fsSL -m 300 -o "$t/b.zip" https://codeload.github.com/ldaniel/R_Bank_Berka/zip/refs/heads/master && unzip -qo "$t/b.zip" -d "$t"
  for f in trans loan account order card client disp district; do cp "$t"/*/data/$f.asc "dosyalar/bnk_berka_$f.csv"; done; rm -rf "$t"
fi
ls dosyalar | wc -l
