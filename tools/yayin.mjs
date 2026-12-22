// Yayın klasörü (yayin/): Otopano.html'yi otopano.ysfdurak.com için index.html yapar; arama ve paylaşım etiketlerini ekler.
// Betiklere dokunmaz (CSP özetleri bozulmaz). Kullanım: node tools/yayin.mjs
import { readFileSync, writeFileSync, mkdirSync, copyFileSync, existsSync } from 'node:fs';
const kok = new URL('../', import.meta.url), oku = (y) => readFileSync(new URL(y, kok), 'utf8'), A = 'https://otopano.ysfdurak.com/';
const ek = `<link rel="canonical" href="${A}">
<meta property="og:title" content="Otopano · Excel raporunu yöneticiye hazır özete çevir">
<meta property="og:description" content="Raporu olduğu gibi okur, tek sayfa özet çıkarır, toplamların tutup tutmadığını denetler. Dosyan bilgisayarından çıkmaz.">
<meta property="og:url" content="${A}">
<meta property="og:type" content="website">
<meta property="og:image" content="${A}paylasim.png">
<meta name="twitter:card" content="summary_large_image">
`;
const html = oku('dist/Otopano.html');
if (html.split('</head>').length < 2) throw new Error('</head> bulunamadı');
mkdirSync(new URL('yayin/', kok), { recursive: true });
writeFileSync(new URL('yayin/index.html', kok), html.replace('</head>', () => ek + '</head>'));
if (existsSync(new URL('tanitim/paylasim.png', kok))) copyFileSync(new URL('tanitim/paylasim.png', kok), new URL('yayin/paylasim.png', kok));
writeFileSync(new URL('yayin/robots.txt', kok), `User-agent: *\nAllow: /\nSitemap: ${A}sitemap.xml\n`);
writeFileSync(new URL('yayin/sitemap.xml', kok), `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9"><url><loc>${A}</loc></url></urlset>\n`);
writeFileSync(new URL('yayin/_headers', kok), `/*
  Content-Security-Policy: frame-ancestors 'none'
  X-Content-Type-Options: nosniff
  Strict-Transport-Security: max-age=31536000
  Referrer-Policy: no-referrer
  Permissions-Policy: camera=(), microphone=(), geolocation=(), payment=(), usb=(), interest-cohort=()
  X-Frame-Options: DENY
  Cross-Origin-Opener-Policy: same-origin
  Cache-Control: public, max-age=300, must-revalidate
`);
console.log('yayin/ hazır');
