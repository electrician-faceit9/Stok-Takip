// urun_takip.py içindeki arama kurallarının tarayıcı karşılığı.

const kucult = (m) => String(m).replace(/I/g, "ı").replace(/İ/g, "i").toLowerCase();

// direnç = direnc, 4K7 = 4,7K = 4.7 kohm, 0805 = 805, 8 MHz = 8.000 MHz, %5 = 5%
function aramaMetni(metin) {
  return kucult(metin).replace(/ı/g, "i").replace(/ω/g, "ohm")
    .normalize("NFKD").replace(/\p{M}/gu, "").replace(/μ/g, "u")
    .replace(/(?<=\d),(?=\d)/g, ".")
    .replace(/(\d)\s+(?=(?:[pnu]f|[num]h|[km]?hz|[km]?ohm|k|ma)\b)/g, "$1")
    .replace(/([\dkm])\s*ohm\b/g, (_, h) => (/\d/.test(h) ? h + "r" : h))
    .replace(/\b(\d+)([rkpnu])(\d+)\b/g, "$1.$3$2")
    .replace(/\b0(402|603|805)\b/g, "$1")
    .replace(/%(\d[\d.]*)/g, "$1%")
    .replace(/(\d+)\.(\d*?)0+(?=[a-z])/g, (_, tam, kesir) => tam + (kesir ? "." + kesir : ""));
}

function kelimeUyuyor(kelime, metin) {
  if (/^\d[\d.]*(?:[a-z]{1,3}|%)$/.test(kelime)) {
    // Değer araması: "1r" yazınca 0.1R veya 11R gelmesin
    return new RegExp("(?<![\\w.])" + kelime.replace(/\./g, "\\.")).test(metin);
  }
  const sade = kelime.replace(/-/g, "");
  return metin.includes(kelime) || (sade !== "" && metin.replace(/-/g, "").includes(sade));
}

function urunAra(urunler, arama) {
  // "A-1" veya "a1" yazılınca yalnızca o çekmece gelsin, A-10 gelmesin
  const yalin = (m) => kucult(m).replace(/[\s-]/g, "");
  if (/^\p{L}\d+$/u.test(yalin(arama))) {
    const cekmece = urunler.filter((u) => yalin(u.konum) === yalin(arama));
    if (cekmece.length) return cekmece;
  }
  const kelimeler = aramaMetni(arama).split(/\s+/).filter(Boolean);
  return urunler.filter((u) => {
    const metin = aramaMetni([u.kod, u.ad, u.kategori, u.konum, u.aciklama].join(" "));
    return kelimeler.every((k) => kelimeUyuyor(k, metin));
  });
}
