// Kullanıcıya giden dosya (dist/Otopano.html, dist/Otopano.bas) değiştiyse sürüm de artmış olmalı (OTO-05). Artmazsa iki farklı
// dosya aynı numarayı taşır ve elindekinin eski olduğu anlaşılmaz. Kullanım: node tools/surum-kontrol.mjs [origin/main]
import { execFileSync } from 'node:child_process';
const taban = process.argv[2] || 'origin/main';
const git = (...a) => execFileSync('git', a, { encoding: 'utf8', maxBuffer: 1 << 28 });
const surum = metin => JSON.parse(metin).version;
const sayi = v => v.split('.').map(Number).reduce((a, x) => a * 1000 + x, 0);
const degisen = git('diff', '--name-only', taban, '--', 'dist').trim();
const eski = surum(git('show', `${taban}:html/package.json`)), yeni = surum(git('show', 'HEAD:html/package.json'));
if (degisen && sayi(yeni) <= sayi(eski)) {
  console.error(`dist değişti ama sürüm ${yeni} (taban ${eski}). html/package.json'da version ve surumTarihi'ni, package-lock.json ve DURUM.md'yi artır, iki derlemeyi yeniden çalıştır.`);
  process.exit(1);
}
console.log(degisen ? `Sürüm ${eski} → ${yeni}` : 'dist değişmedi, sürüm denetimi gerekmiyor');
