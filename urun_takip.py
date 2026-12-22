"""
Ürün Takip - masaüstü ürün ve stok takip uygulaması

Çalıştırma : python urun_takip.py
Excel için : pip install openpyxl   (yalnızca içe/dışa aktarmada gerekir)

Veriler bu dosyanın yanındaki "urun_takip.db" dosyasında tutulur.
Yedek almak için uygulama kapalıyken o dosyayı kopyalaman yeterli.
"""

import math
import random
import re
import sqlite3
import sys
import tkinter as tk
import unicodedata
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

KLASOR = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
VT_YOLU = KLASOR / "urun_takip.db"

GIRIS, CIKIS, SAYIM = "Giriş", "Çıkış", "Sayım"


# ------------------------------------------------------------ yardımcılar

def kucult(metin):
    """Türkçe'ye uygun küçük harf (I -> ı, İ -> i)."""
    return str(metin).replace("I", "ı").replace("İ", "i").lower()


def arama_metni(metin):
    """Aynı malzemenin farklı yazımlarını tek biçime getirir.

    direnç = direnc, 4R7 = 4,7R = 4.7 ohm, 0805 = 805, 8 MHz = 8.000 MHz, %5 = 5%
    """
    metin = unicodedata.normalize("NFKD", kucult(metin).replace("ı", "i").replace("ω", "ohm"))
    metin = "".join(h for h in metin if not unicodedata.combining(h)).replace("μ", "u")
    metin = re.sub(r"(?<=\d),(?=\d)", ".", metin)
    metin = re.sub(r"(\d)\s+(?=(?:[pnu]f|[num]h|[km]?hz|[km]?ohm|k|ma)\b)", r"\1", metin)
    metin = re.sub(r"(?<=[\dkm])\s*ohm\b", lambda e: "r" if metin[e.start() - 1].isdigit() else "", metin)
    metin = re.sub(r"\b(\d+)([rkpnu])(\d+)\b", r"\1.\3\2", metin)
    metin = re.sub(r"\b0(402|603|805)\b", r"\1", metin)
    metin = re.sub(r"%(\d[\d.]*)", r"\1%", metin)
    return re.sub(r"(\d+)\.(\d*?)0+(?=[a-z])",
                  lambda e: e[1] + ("." + e[2] if e[2] else ""), metin)


def kelime_uyuyor(kelime, metin):
    if re.fullmatch(r"\d[\d.]*(?:[a-z]{1,3}|%)", kelime):
        # Değer araması: "1r" yazınca 0.1R veya 11R gelmesin
        return re.search(r"(?<![\w.])" + re.escape(kelime), metin) is not None
    sade = kelime.replace("-", "")
    return kelime in metin or bool(sade) and sade in metin.replace("-", "")


def dogal_sira(metin):
    """A-2, A-10'dan önce gelsin."""
    return [(0, int(p), "") if p.isdecimal() else (1, 0, p)
            for p in re.split(r"(\d+)", kucult(metin)) if p]


def sayi_oku(deger):
    """'1.250,5', '12,5', '12.5' veya sayı tipini float'a çevirir."""
    if isinstance(deger, bool):
        raise ValueError(f"Geçersiz sayı: {deger}")
    if isinstance(deger, (int, float)):
        sonuc = float(deger)
    else:
        metin = str(deger).strip().replace(" ", "")
        if "," in metin:
            metin = metin.replace(".", "").replace(",", ".")
        elif re.fullmatch(r"-?[1-9]\d{0,2}(\.\d{3})+", metin):
            metin = metin.replace(".", "")  # 1.250 -> 1250
        try:
            sonuc = float(metin)
        except ValueError:
            raise ValueError(f"Geçersiz sayı: {deger}") from None
    if not math.isfinite(sonuc):
        raise ValueError(f"Geçersiz sayı: {deger}")
    return round(sonuc, 4)


def sayi_yaz(deger):
    """12.0 -> '12', 12.5 -> '12,5'"""
    return f"{deger:.4f}".rstrip("0").rstrip(".").replace(".", ",")


# ------------------------------------------------------------ hazır malzeme listesi
# (harf, bölüm, kod ön eki, malzemeler) - sıra numarası çekmece numarasıdır.
# B, C, E: direnc.net ürün sayfaları (22.12.2026). A: sık kullanılan değerler.
# D: otopilot ve İHA güç dağıtım kartlarında kullanılan sensörler.

HAZIR_LISTE = (
    ("A", "SMD Direnç", "DIR", (
        "0R 5% 1/8W 805 SMD Direnç",
        "10R 1% 1/8W 805 SMD Direnç",
        "22R 1% 1/8W 805 SMD Direnç",
        "47R 1% 1/8W 805 SMD Direnç",
        "100R 1% 1/8W 805 SMD Direnç",
        "120R 1% 1/4W 1206 SMD Direnç",
        "220R 1% 1/8W 805 SMD Direnç",
        "330R 1% 1/8W 805 SMD Direnç",
        "470R 1% 1/8W 805 SMD Direnç",
        "1K 1% 1/8W 805 SMD Direnç",
        "2.2K 1% 1/8W 805 SMD Direnç",
        "3.3K 1% 1/8W 805 SMD Direnç",
        "4.7K 1% 1/8W 805 SMD Direnç",
        "5.1K 1% 1/8W 805 SMD Direnç",
        "10K 1% 1/8W 805 SMD Direnç",
        "22K 1% 1/8W 805 SMD Direnç",
        "47K 1% 1/8W 805 SMD Direnç",
        "100K 1% 1/8W 805 SMD Direnç",
        "1M 1% 1/8W 805 SMD Direnç",
        "0.001R 1% 2W 2512 Şönt SMD Direnç",
    )),
    ("B", "SMD Kondansatör", "KND", (
        "1pF 50V 0.5% NP0 1206 SMD Kondansatör",
        "1pF 50V 5% NP0 805 SMD Kondansatör",
        "1pF 50V ±0.1pF NP0 805 SMD Kondansatör",
        "1pF 50VDC ±0.1pF 603 SMD Kondansatör",
        "2.2pF 50V 0.25% NP0 805 SMD Kondansatör",
        "2.2pF 50V 0.25pF NP0 1206 SMD Kondansatör",
        "2.2pF 50V 0.5% NP0 1206 SMD Kondansatör",
        "2.2pF 50V ±0.25pF NP0 805 SMD Kondansatör",
        "10nF 50V 10% x7R 603 SMD Kondansatör",
        "3.3pF 50VDC ±0.1pF 603 SMD Kondansatör",
        "3.3pF 50V 0.25% NP0 1206 SMD Kondansatör",
        "3.3pF 50V 0.25% NP0 805 SMD Kondansatör",
        "3.3pF 50V ±0.25pF NP0 805 SMD Kondansatör",
        "3.9pF 50V %0.25 NP0 1206 SMD Kondansatör",
        "3.9pF 50V 10% x7R 805 SMD Kondansatör",
        "4.7pF 50V 0.25% NP0 1206 SMD Kondansatör",
        "4.7pF 50V 10% x7R 805 SMD Kondansatör",
        "4.7pF 50V ±0.25pF 603 SMD Kondansatör",
        "4.7pF 50V ±0.25pF NP0 805 SMD Kondansatör",
        "5.6pF 50V 0.25% NP0 805 SMD Kondansatör",
    )),
    ("C", "SMD Bobin", "BOB", (
        "100NH 2.29X1.73 400mA - SMD Sabit Bobin",
        "200R 330mA 805 Kılıf - SMD Bobin",
        "330UH 70mA 12.3 OHM 1210 Kılıf Bobin Smd",
        "4.7uH 12X12 12A - SMD Güç Bobini - SRI1207",
        "4.7UH 10X9 6.3A SMD Bobin - FPI1005",
        "1uH 3.3X3 4A - SMD Güç Bobini - FPI0302",
        "3.3nH 603 Kılıf SMD Bobin",
        "15nH 805 Kılıf SMD Bobin",
        "10UH NP7850-100K 2.30A - SMD Bobin - LNP7850-100K",
        "10uH 10.3X10.5 2.5A SMD Bobin - SDI105R",
        "4.7uH 12X12 15A - SMD Güç Bobini - SRI1209",
        "2.2UH 5x5 2.2A - SMD Güç Bobini - SCI4D18",
        "22nH 805 Kılıf SMD Bobin",
        "22UH 7.8x7.8 1.50A - SMD Bobin - LNP7850-220K",
        "6.8nH 603 Kılıf SMD Bobin",
        "10uH 12X12 10A - SMD Güç Bobini - SRI1209",
        "3.3uH 3.3X3 2.4A - SMD Güç Bobini - FPI0302",
        "4.7UH 5x5 1.4A - SMD Güç Bobini - SCI4D18",
        "33uH 7X7.8 2A SMD Bobin - FPI0705",
        "10uH 12X12 5.8A - SMD Güç Bobini - SRI1204",
    )),
    ("D", "Sensör (IC)", "", (
        ("ICM-42688-P", "ICM-42688-P 6 eksen IMU (ivme + jiroskop)", "TDK InvenSense"),
        ("ICM-45686", "ICM-45686 6 eksen IMU (ivme + jiroskop)", "TDK InvenSense"),
        ("ICM-20649", "ICM-20649 6 eksen IMU (ivme + jiroskop)", "TDK InvenSense"),
        ("MPU-6000", "MPU-6000 6 eksen IMU (ivme + jiroskop)", "TDK InvenSense"),
        ("BMI088", "BMI088 6 eksen IMU (ivme + jiroskop)", "Bosch"),
        ("BMI270", "BMI270 6 eksen IMU (ivme + jiroskop)", "Bosch"),
        ("BMP388", "BMP388 Barometre (basınç / irtifa)", "Bosch"),
        ("BMP581", "BMP581 Barometre (basınç / irtifa)", "Bosch"),
        ("DPS310", "DPS310 Barometre (basınç / irtifa)", "Infineon"),
        ("MS5611", "MS5611 Barometre (basınç / irtifa)", "TE Connectivity"),
        ("ICP-20100", "ICP-20100 Barometre (basınç / irtifa)", "TDK InvenSense"),
        ("BMM150", "BMM150 Manyetometre (pusula)", "Bosch"),
        ("IST8310", "IST8310 Manyetometre (pusula)", "iSentek"),
        ("QMC5883L", "QMC5883L Manyetometre (pusula)", "QST"),
        ("INA226", "INA226 Akım / gerilim / güç sensörü I2C", "Texas Instruments, güç dağıtım"),
        ("INA228", "INA228 Akım / gerilim / güç sensörü I2C", "Texas Instruments, güç dağıtım"),
        ("INA238", "INA238 Akım / gerilim / güç sensörü I2C", "Texas Instruments, güç dağıtım"),
        ("INA139", "INA139 Akım sensörü, analog çıkışlı", "Texas Instruments, güç dağıtım"),
        ("ACS758", "ACS758 Hall etkili akım sensörü", "Allegro, güç dağıtım"),
        ("MS4525DO", "MS4525DO Hava hızı (fark basınç) sensörü", "TE Connectivity"),
    )),
    ("E", "Kristal", "KRS", (
        "32.768KHz 2-SMD Dik Kristal",
        "2.000 MHz Kristal HC49S",
        "32.768 KHz Kristal GWX-26",
        "32.768KHZ 12.5pF 20PPM 4-SMD Kristal",
        "3.5795 MHz Kristal HC-49S",
        "4.000 MHz Kristal GWX-26",
        "3.5795 MHz SMD Kristal HC-49Us",
        "4.000 MHz Kristal HC-49S",
        "8.000 MHz Kristal GWX-26",
        "4.000 MHz SMD Kristal HC-49Us",
        "12.000 MHz Kristal GWX-26",
        "4.096 MHz Kristal",
        "16.000 MHz Kristal GWX-26",
        "8.000 MHz 5032 2-SMD Kristal",
        "8.000 MHz SMD Kristal HC-49Us",
        "20.000 MHz Kristal GWX-26",
        "5.625 MHz Kristal",
        "6.000 MHz Kristal HC-49S",
        "10.000 MHz 5032 2-SMD Kristal",
        "10.000 MHz SMD Kristal HC-49Us",
    )),
)


# Sonradan eklenenler: (harf, bölüm, ilk çekmece no, malzemeler)
EK_LISTE = (
    ("D", "Sensör (IC)", 21, (
        ("MPU-6050", "MPU-6050 6 eksen IMU (ivme + jiroskop) I2C", "TDK InvenSense, GY-521"),
        ("ADXL375", "ADXL375 ±200g ivmeölçer (darbe / şok)", "Analog Devices"),
        ("ADXL345", "ADXL345 ±16g ivmeölçer", "Analog Devices"),
        ("BNO055", "BNO055 9 eksen IMU (ivme + jiroskop + pusula)", "Bosch"),
        ("BME280", "BME280 Sıcaklık / nem / basınç sensörü", "Bosch"),
    )),
    ("F", "Geliştirme kartı", 1, (
        ("ESP32-C3-SM", "ESP32-C3 SuperMini", "WiFi, Bluetooth LE, USB-C"),
        ("ESP32-DEVKIT", "ESP32 DevKit V1", "WiFi, Bluetooth, ESP-WROOM-32"),
        ("STM32F103C8T6", "STM32F103C8T6 Blue Pill", "ARM Cortex-M3"),
        ("ARD-NANO", "Arduino Nano", "ATmega328P"),
    )),
)


# ------------------------------------------------------------ veritabanı

class Depo:
    """Bütün veri işlemleri. Stok yalnızca hareket kaydıyla değişir."""

    SECIM = ("SELECT u.*, EXISTS (SELECT 1 FROM hareketler h WHERE h.urun_id = u.id) "
             "AS sayildi FROM urunler u")
    ALANLAR = ("kod", "ad", "kategori", "birim", "konum", "min_stok", "aciklama")

    def __init__(self, yol):
        self.vt = sqlite3.connect(yol)
        self.vt.row_factory = sqlite3.Row
        self.vt.execute("PRAGMA foreign_keys = ON")
        self.vt.executescript("""
            CREATE TABLE IF NOT EXISTS urunler (
                id        INTEGER PRIMARY KEY,
                kod       TEXT NOT NULL UNIQUE COLLATE NOCASE,
                ad        TEXT NOT NULL,
                kategori  TEXT NOT NULL DEFAULT '',
                birim     TEXT NOT NULL DEFAULT 'adet',
                konum     TEXT NOT NULL DEFAULT '',
                min_stok  REAL NOT NULL DEFAULT 0,
                aciklama  TEXT NOT NULL DEFAULT '',
                stok      REAL NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS hareketler (
                id      INTEGER PRIMARY KEY,
                urun_id INTEGER NOT NULL REFERENCES urunler(id) ON DELETE CASCADE,
                tarih   TEXT NOT NULL,
                tur     TEXT NOT NULL,
                miktar  REAL NOT NULL,
                kalan   REAL NOT NULL,
                kisi    TEXT NOT NULL DEFAULT '',
                aciklama TEXT NOT NULL DEFAULT ''
            );
            CREATE INDEX IF NOT EXISTS ix_hareket_urun ON hareketler(urun_id);
        """)
        self._hazir_liste()
        self._ek_liste()

    def _hazir_liste(self):
        """Hazır malzeme listesini bir kez kurar; silinen ürün geri gelmez.

        Sayımı girilmiş (hareketi olan) ürünlere hiç dokunmaz.
        """
        surum = self.vt.execute("PRAGMA user_version").fetchone()[0]
        if surum >= 2:
            return
        sayilmadi = "NOT EXISTS (SELECT 1 FROM hareketler h WHERE h.urun_id = urunler.id)"
        with self.vt:
            if surum == 1:  # ilk listedeki arayüz entegrelerinin yerini sensörler aldı
                self.vt.execute("DELETE FROM urunler WHERE kategori = 'D - Entegre (IC)' "
                                f"AND {sayilmadi}")
            for harf, bolum, on_ek, malzemeler in HAZIR_LISTE:
                kategori = f"{harf} - {bolum}"
                kodlar = []
                for no, malzeme in enumerate(malzemeler, start=1):
                    kod, ad, aciklama = malzeme if not on_ek else (f"{on_ek}-{no:02}", malzeme, "")
                    kodlar.append(kod)
                    if surum == 1 and on_ek:
                        self.vt.execute("UPDATE urunler SET ad = ? WHERE kod = ? AND kategori = ? "
                                        f"AND {sayilmadi}", (ad, kod, kategori))
                        continue
                    while self.vt.execute("SELECT 1 FROM urunler WHERE konum = ?",
                                          (f"{harf}-{no}",)).fetchone():
                        no += 20  # çekmece doluysa
                    self.vt.execute(
                        "INSERT OR IGNORE INTO urunler (kod, ad, kategori, konum, aciklama) "
                        "VALUES (?, ?, ?, ?, ?)", (kod, ad, kategori, f"{harf}-{no}", aciklama))
                self._ornek_stok(harf, kategori, kodlar)
            self.vt.execute("PRAGMA user_version = 2")

    def _ek_liste(self):
        if self.vt.execute("PRAGMA user_version").fetchone()[0] >= 3:
            return
        with self.vt:
            for harf, bolum, no, malzemeler in EK_LISTE:
                kategori = f"{harf} - {bolum}"
                for kod, ad, aciklama in malzemeler:
                    if self.koddan_bul(kod):
                        continue  # kullanıcı kendisi eklemiş
                    while self.vt.execute("SELECT 1 FROM urunler WHERE konum = ?",
                                          (f"{harf}-{no}",)).fetchone():
                        no += 1
                    self.vt.execute(
                        "INSERT INTO urunler (kod, ad, kategori, konum, aciklama) "
                        "VALUES (?, ?, ?, ?, ?)", (kod, ad, kategori, f"{harf}-{no}", aciklama))
                    self._ornek_stok(harf, kategori, [kod], az_olan=0)
            self.vt.execute("PRAGMA user_version = 3")

    def _ornek_stok(self, harf, kategori, kodlar, az_olan=2):
        """Rastgele stok: az_olan kadar ürün tükenmiş, bir o kadarı kritik olur."""
        az, cok, sinir = {"D": (6, 40, 5), "E": (15, 100, 10),
                          "F": (3, 15, 2)}.get(harf, (60, 500, 50))
        secilen = random.sample(kodlar, 2 * az_olan)
        for kod in kodlar:
            urun = self.koddan_bul(kod)
            if not urun or urun["sayildi"] or urun["kategori"] != kategori:
                continue
            if kod in secilen[:az_olan]:
                stok = 0
            elif kod in secilen:
                stok = random.randint(1, sinir)
            else:
                stok = random.randint(az, cok)
            self.vt.execute("UPDATE urunler SET min_stok = ? WHERE id = ? AND min_stok = 0",
                            (sinir, urun["id"]))
            self._hareket(urun["id"], SAYIM, stok, "", "Rastgele örnek stok")

    def _dogrula(self, veri):
        veri = {a: veri.get(a, "") for a in self.ALANLAR}
        for alan in self.ALANLAR:
            if alan != "min_stok":
                veri[alan] = str(veri[alan]).strip()
        veri["birim"] = veri["birim"] or "adet"
        veri["min_stok"] = sayi_oku(veri["min_stok"] or 0)
        if not veri["kod"]:
            raise ValueError("Ürün kodu boş olamaz.")
        if not veri["ad"]:
            raise ValueError("Ürün adı boş olamaz.")
        if veri["min_stok"] < 0:
            raise ValueError("Minimum stok eksi olamaz.")
        return veri

    def urun_ekle(self, veri, ilk_stok="", kisi=""):
        """ilk_stok boşsa ürün 'Sayılmadı' olarak kalır."""
        veri = self._dogrula(veri)
        sayildi = ilk_stok != ""
        ilk_stok = sayi_oku(ilk_stok) if sayildi else 0
        if ilk_stok < 0:
            raise ValueError("Başlangıç stoğu eksi olamaz.")
        try:
            with self.vt:
                urun_id = self.vt.execute(
                    f"INSERT INTO urunler ({', '.join(self.ALANLAR)}) "
                    f"VALUES ({', '.join(':' + a for a in self.ALANLAR)})", veri).lastrowid
                if sayildi:
                    self._hareket(urun_id, GIRIS if ilk_stok else SAYIM, ilk_stok, kisi, "Başlangıç stoğu")
        except sqlite3.IntegrityError:
            raise ValueError(f"'{veri['kod']}' kodlu ürün zaten var.") from None
        return urun_id

    def urun_guncelle(self, urun_id, veri):
        veri = self._dogrula(veri)
        try:
            with self.vt:
                self.vt.execute(
                    f"UPDATE urunler SET {', '.join(f'{a} = :{a}' for a in self.ALANLAR)} "
                    "WHERE id = :id", {**veri, "id": urun_id})
        except sqlite3.IntegrityError:
            raise ValueError(f"'{veri['kod']}' kodlu başka bir ürün var.") from None

    def urun_sil(self, urun_id):
        with self.vt:
            self.vt.execute("DELETE FROM urunler WHERE id = ?", (urun_id,))

    def hareket_ekle(self, urun_id, tur, miktar, kisi="", aciklama=""):
        miktar = sayi_oku(miktar)
        with self.vt:
            self._hareket(urun_id, tur, miktar, kisi.strip(), aciklama.strip())

    def _hareket(self, urun_id, tur, miktar, kisi, aciklama):
        """Giriş/çıkışta miktar eklenir/düşülür; sayımda stok o değere eşitlenir."""
        urun = self.urun(urun_id)
        if tur == SAYIM:
            if miktar < 0:
                raise ValueError("Sayım sonucu eksi olamaz.")
            fark, kalan = round(miktar - urun["stok"], 4), miktar
        else:
            if miktar <= 0:
                raise ValueError("Miktar sıfırdan büyük olmalı.")
            fark = miktar if tur == GIRIS else -miktar
            kalan = round(urun["stok"] + fark, 4)
            if kalan < 0:
                raise ValueError(
                    f"Stok yetersiz. Mevcut: {sayi_yaz(urun['stok'])} {urun['birim']}")
        self.vt.execute("UPDATE urunler SET stok = ? WHERE id = ?", (kalan, urun_id))
        self.vt.execute(
            "INSERT INTO hareketler (urun_id, tarih, tur, miktar, kalan, kisi, aciklama) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (urun_id, datetime.now().strftime("%Y-%m-%d %H:%M"), tur, fark, kalan, kisi, aciklama))

    def urun(self, urun_id):
        return self.vt.execute(self.SECIM + " WHERE u.id = ?", (urun_id,)).fetchone()

    def koddan_bul(self, kod):
        return self.vt.execute(self.SECIM + " WHERE u.kod = ?", (kod,)).fetchone()

    def urunler(self, arama="", kategori="", sadece_kritik=False):
        kelimeler = arama_metni(arama).split()
        hepsi = self.vt.execute(self.SECIM).fetchall()
        # "A-1" veya "a1" yazılınca yalnızca o çekmece gelsin, A-10 gelmesin
        def yalin(m):
            return re.sub(r"[\s-]", "", kucult(m))
        if re.fullmatch(r"[^\W\d_]\d+", yalin(arama)):
            hepsi = [u for u in hepsi if yalin(u["konum"]) == yalin(arama)] or hepsi
            if hepsi and yalin(hepsi[0]["konum"]) == yalin(arama):
                kelimeler = []
        sonuc = []
        for u in hepsi:
            metin = arama_metni(" ".join((u["kod"], u["ad"], u["kategori"], u["konum"], u["aciklama"])))
            if (all(kelime_uyuyor(k, metin) for k in kelimeler)
                    and (not kategori or u["kategori"] == kategori)
                    and (not sadece_kritik or durum(u) in ("Kritik", "Tükendi"))):
                sonuc.append(u)
        return sorted(sonuc, key=lambda u: kucult(u["ad"]))

    def kategoriler(self):
        return [s[0] for s in self.vt.execute(
            "SELECT DISTINCT kategori FROM urunler WHERE kategori <> '' ORDER BY kategori")]

    def hareketler(self, urun_id=None):
        kosul, deger = ("WHERE h.urun_id = ?", (urun_id,)) if urun_id else ("", ())
        return self.vt.execute(
            "SELECT h.*, u.kod, u.ad, u.birim FROM hareketler h "
            f"JOIN urunler u ON u.id = h.urun_id {kosul} ORDER BY h.id DESC", deger).fetchall()


def durum(urun):
    if not urun["sayildi"]:
        return "Sayılmadı"
    if urun["stok"] <= 0:
        return "Tükendi"
    if urun["stok"] <= urun["min_stok"]:
        return "Kritik"
    return "Yeterli"


# ------------------------------------------------------------ Excel

BASLIKLAR = {
    "kod": ("ürün kodu", "kod", "stok kodu", "malzeme kodu", "parça no", "barkod", "code"),
    "ad": ("ürün adı", "ad", "adı", "ürün", "malzeme", "malzeme adı", "stok adı", "name"),
    "kategori": ("kategori", "grup", "tür", "cins"),
    "stok": ("stok", "miktar", "adet", "mevcut", "stok miktarı", "kalan"),
    "birim": ("birim", "ölçü birimi"),
    "min_stok": ("min. stok", "min stok", "minimum stok", "kritik stok"),
    "konum": ("çekmece", "konum", "raf", "yer", "depo", "lokasyon"),
    "aciklama": ("açıklama", "not", "notlar"),
}


def _baslik_esle(satir):
    esleme = {}
    for sutun, hucre in enumerate(satir):
        metin = " ".join(kucult(hucre).split()) if hucre is not None else ""
        for alan, adlar in BASLIKLAR.items():
            if metin in adlar and alan not in esleme:
                esleme[alan] = sutun
                break
    return esleme


def _hucre_metni(deger):
    if deger is None:
        return ""
    if isinstance(deger, float) and deger.is_integer():
        deger = int(deger)
    return str(deger).strip()


def excel_ice_aktar(depo, yol):
    """(eklenen, güncellenen, hatalar) döndürür. Kodu kayıtlı olan ürün güncellenir."""
    from openpyxl import load_workbook

    kitap = load_workbook(yol, data_only=True)
    satirlar = list(kitap.active.iter_rows(values_only=True))
    for baslik_no, satir in enumerate(satirlar[:15]):
        esleme = _baslik_esle(satir)
        if "kod" in esleme and "ad" in esleme:
            break
    else:
        raise ValueError(
            "Başlık satırı bulunamadı.\n\nİlk sayfada en az 'Ürün Kodu' ve 'Ürün Adı' "
            "başlıklı sütunlar olmalı.")

    eklenen = guncellenen = 0
    hatalar, gorulen = [], set()
    for no, satir in enumerate(satirlar[baslik_no + 1:], start=baslik_no + 2):
        veri = {alan: _hucre_metni(satir[s]) for alan, s in esleme.items()}
        if not any(veri.values()):
            continue
        try:
            for alan in ("stok", "min_stok"):
                if veri.get(alan):
                    veri[alan] = sayi_oku(satir[esleme[alan]])
            anahtar = veri["kod"].lower()
            if anahtar and anahtar in gorulen:
                raise ValueError(f"'{veri['kod']}' kodu dosyada birden fazla kez var, atlandı")
            stok = veri.pop("stok", "")
            if stok != "" and stok < 0:
                raise ValueError("Stok eksi olamaz")
            mevcut = depo.koddan_bul(veri["kod"])
            if mevcut:
                # Dosyada boş olan hücreler kayıtlı bilgiyi silmez
                depo.urun_guncelle(mevcut["id"], {
                    **{a: mevcut[a] for a in Depo.ALANLAR},
                    **{a: d for a, d in veri.items() if d != ""}})
                if stok != "" and (stok != mevcut["stok"] or not mevcut["sayildi"]):
                    depo.hareket_ekle(mevcut["id"], SAYIM, stok, aciklama="Excel'den aktarıldı")
                guncellenen += 1
            else:
                depo.urun_ekle(veri, stok)
                eklenen += 1
            gorulen.add(anahtar)
        except ValueError as hata:
            hatalar.append(f"Satır {no}: {hata}")
    return eklenen, guncellenen, hatalar


def excel_disa_aktar(depo, yol):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    kitap = Workbook()
    urunler = kitap.active
    urunler.title = "Ürünler"
    urunler.append(["Ürün Kodu", "Ürün Adı", "Kategori", "Stok", "Birim",
                    "Min. Stok", "Çekmece", "Durum", "Açıklama"])
    for u in depo.urunler():
        urunler.append([u["kod"], u["ad"], u["kategori"],
                        u["stok"] if u["sayildi"] else None, u["birim"],
                        u["min_stok"], u["konum"], durum(u), u["aciklama"]])
    gecmis = kitap.create_sheet("Hareketler")
    gecmis.append(["Tarih", "Ürün Kodu", "Ürün Adı", "İşlem", "Değişim", "Kalan",
                   "Birim", "Kişi", "Açıklama"])
    for h in depo.hareketler():
        gecmis.append([datetime.strptime(h["tarih"], "%Y-%m-%d %H:%M"), h["kod"], h["ad"],
                       h["tur"], h["miktar"], h["kalan"], h["birim"], h["kisi"], h["aciklama"]])
        gecmis.cell(gecmis.max_row, 1).number_format = "dd.mm.yyyy hh:mm"

    for sayfa in kitap:
        for satir in sayfa.iter_rows(min_row=2):
            for hucre in satir:
                if hucre.data_type == "f":  # "=" ile başlayan metin formül sayılmasın
                    hucre.data_type = "s"
        for hucre in sayfa[1]:
            hucre.font = Font(bold=True, color="FFFFFF")
            hucre.fill = PatternFill("solid", fgColor="1F4E5F")
        for no, sutun in enumerate(sayfa.columns, start=1):
            genislik = max(len(str(h.value)) if h.value is not None else 0 for h in sutun)
            sayfa.column_dimensions[get_column_letter(no)].width = min(max(genislik + 3, 11), 45)
        sayfa.freeze_panes = "A2"
        sayfa.auto_filter.ref = sayfa.dimensions
    kitap.save(yol)


# ------------------------------------------------------------ arayüz

class Pencere(tk.Toplevel):
    """Form pencerelerinin ortak kısmı: Enter kaydeder, Esc kapatır."""

    def __init__(self, ana, baslik):
        super().__init__(ana)
        self.title(baslik)
        self.transient(ana)
        self.resizable(False, False)
        self.govde = ttk.Frame(self, padding=18)
        self.govde.pack(fill="both", expand=True)
        self.govde.columnconfigure(1, weight=1)
        self.satir = 0
        self.bind("<Escape>", lambda _: self.destroy())
        self.bind("<Return>", lambda _: self.kaydet())

    def alan(self, etiket, deger="", secenekler=None, **ayar):
        ttk.Label(self.govde, text=etiket).grid(
            row=self.satir, column=0, sticky="w", pady=5, padx=(0, 14))
        degisken = tk.StringVar(value=deger)
        if secenekler is None:
            kutu = ttk.Entry(self.govde, textvariable=degisken, width=34, **ayar)
        else:
            kutu = ttk.Combobox(self.govde, textvariable=degisken, values=secenekler,
                                width=32, **ayar)
        kutu.grid(row=self.satir, column=1, sticky="ew", pady=5)
        self.satir += 1
        return degisken, kutu

    def dugmeler(self, metin="Kaydet"):
        cubuk = ttk.Frame(self.govde)
        cubuk.grid(row=self.satir, column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(cubuk, text="Vazgeç", command=self.destroy).pack(side="left", padx=6)
        ttk.Button(cubuk, text=metin, style="Ana.TButton", command=self.kaydet).pack(side="left")
        self.update_idletasks()
        ana = self.master
        x = ana.winfo_rootx() + (ana.winfo_width() - self.winfo_reqwidth()) // 2
        y = ana.winfo_rooty() + (ana.winfo_height() - self.winfo_reqheight()) // 3
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.wait_visibility()
        self.grab_set()

    def dene(self, islem):
        try:
            islem()
        except ValueError as hata:
            messagebox.showwarning("Kontrol et", str(hata), parent=self)
            return
        self.destroy()
        self.master.yenile()

    def kaydet(self):
        raise NotImplementedError


class UrunPenceresi(Pencere):
    def __init__(self, ana, urun=None, kod=""):
        super().__init__(ana, "Ürünü düzenle" if urun else "Yeni ürün")
        self.urun = urun
        al = (lambda a: urun[a]) if urun else (lambda a: {"kod": kod, "birim": "adet"}.get(a, ""))
        self.d = {}
        self.d["kod"], kod_kutu = self.alan("Ürün kodu / barkod *", al("kod"))
        self.d["ad"], ad_kutu = self.alan("Ürün adı *", al("ad"))
        self.d["kategori"], _ = self.alan("Kategori", al("kategori"), ana.depo.kategoriler())
        self.d["birim"], _ = self.alan(
            "Birim", al("birim"), ["adet", "metre", "kg", "paket", "kutu", "takım"])
        if not urun:
            self.ilk_stok, _ = self.alan("Stok (boşsa sayılmadı)")
        self.d["min_stok"], _ = self.alan(
            "Minimum stok", sayi_yaz(urun["min_stok"]) if urun else "0")
        self.d["konum"], _ = self.alan("Çekmece", al("konum"))
        self.d["aciklama"], _ = self.alan("Açıklama", al("aciklama"))
        self.dugmeler()
        (ad_kutu if kod or urun else kod_kutu).focus_set()

    def kaydet(self):
        veri = {a: v.get() for a, v in self.d.items()}
        if self.urun:
            self.dene(lambda: self.master.depo.urun_guncelle(self.urun["id"], veri))
        else:
            self.dene(lambda: self.master.depo.urun_ekle(veri, self.ilk_stok.get().strip()))


class HareketPenceresi(Pencere):
    BASLIK = {GIRIS: "Stok girişi", CIKIS: "Stok çıkışı", SAYIM: "Sayım düzeltme"}

    def __init__(self, ana, urun, tur):
        super().__init__(ana, self.BASLIK[tur])
        self.urun, self.tur = urun, tur
        ttk.Label(self.govde, text=urun["ad"], style="Baslik.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(self.govde, text=f"{urun['kod']}   |   Mevcut: "
                  f"{sayi_yaz(urun['stok'])} {urun['birim']}").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(2, 10))
        self.satir = 2
        self.miktar, kutu = self.alan(
            f"Sayılan miktar ({urun['birim']}) *" if tur == SAYIM else f"Miktar ({urun['birim']}) *")
        self.kisi, _ = self.alan("İşlemi yapan", ana.son_kisi)
        self.aciklama, _ = self.alan("Açıklama")
        self.dugmeler()
        kutu.focus_set()

    def kaydet(self):
        def islem():
            self.master.depo.hareket_ekle(self.urun["id"], self.tur, self.miktar.get(),
                                          self.kisi.get(), self.aciklama.get())
            self.master.son_kisi = self.kisi.get().strip()
        self.dene(islem)


def tablo_kur(ust, sutunlar):
    """sutunlar: (anahtar, başlık, genişlik, hizalama)"""
    cerceve = ttk.Frame(ust)
    tablo = ttk.Treeview(cerceve, columns=[s[0] for s in sutunlar], show="headings",
                         selectmode="browse")
    for anahtar, baslik, genislik, hiza in sutunlar:
        tablo.heading(anahtar, text=baslik, anchor=hiza)
        tablo.column(anahtar, width=genislik, minwidth=60, anchor=hiza,
                     stretch=anahtar in ("ad", "aciklama"))
    kaydirma = ttk.Scrollbar(cerceve, command=tablo.yview)
    tablo.configure(yscrollcommand=kaydirma.set)
    kaydirma.pack(side="right", fill="y")
    tablo.pack(side="left", fill="both", expand=True)
    return cerceve, tablo


class Uygulama(tk.Tk):
    TUMU = "Tüm kategoriler"

    def __init__(self, depo):
        super().__init__()
        self.depo = depo
        self.son_kisi = ""
        self.sirala, self.ters = "konum", False
        self.title("Ürün Takip")
        self.geometry("1280x700")
        self.minsize(900, 520)
        self._stil()
        self._arayuz()
        self.yenile()
        self.arama_kutusu.focus_set()

    def _stil(self):
        stil = ttk.Style(self)
        stil.theme_use("clam")
        yazi = "Segoe UI" if sys.platform == "win32" else "TkDefaultFont"
        zemin, koyu, cizgi = "#F4F6F7", "#1F4E5F", "#CBD3D8"
        self.configure(bg=zemin)
        stil.configure(".", font=(yazi, 10), background=zemin, foreground="#1E2A30",
                       bordercolor=cizgi, lightcolor=zemin, darkcolor=zemin)
        stil.configure("TEntry", fieldbackground="white", padding=5)
        stil.configure("TCombobox", fieldbackground="white", padding=5)
        stil.map("TCombobox", fieldbackground=[("readonly", "white")],
                 foreground=[("readonly", "#1E2A30")],
                 selectbackground=[("readonly", "white")],
                 selectforeground=[("readonly", "#1E2A30")])
        stil.configure("TButton", background="white", padding=(12, 6))
        stil.map("TButton", background=[("active", "#E3EAED")],
                 foreground=[("disabled", "#9AA5AB")])
        stil.configure("Ana.TButton", background=koyu, foreground="white")
        stil.map("Ana.TButton", background=[("active", "#2B6A80")])
        stil.configure("Baslik.TLabel", font=(yazi, 13, "bold"))
        stil.configure("Sonuc.TFrame", background="white")
        stil.configure("Cekmece.TLabel", font=(yazi, 24, "bold"), background="white",
                       foreground=koyu)
        stil.configure("Sonuc.TLabel", font=(yazi, 11), background="white")
        stil.configure("TNotebook.Tab", padding=(16, 7), background="#DDE4E7")
        stil.map("TNotebook.Tab", padding=[("selected", (16, 7))],
                 background=[("selected", "white")], foreground=[("selected", koyu)])
        stil.configure("Treeview", rowheight=28, background="white", fieldbackground="white")
        stil.configure("Treeview.Heading", background="#E3EAED", font=(yazi, 10, "bold"),
                       padding=(4, 6))
        stil.map("Treeview", background=[("selected", koyu)], foreground=[("selected", "white")])

    def _arayuz(self):
        ust = ttk.Frame(self, padding=(14, 12, 14, 8))
        ust.pack(fill="x")
        ttk.Button(ust, text="+ Yeni ürün", style="Ana.TButton",
                   command=self.yeni).pack(side="left")
        ttk.Button(ust, text="Excel'e aktar", command=self.disa_aktar).pack(side="right")
        ttk.Button(ust, text="Excel'den al", command=self.ice_aktar).pack(side="right", padx=6)

        sekmeler = ttk.Notebook(self)
        sekmeler.pack(fill="both", expand=True, padx=14)
        self._urun_sekmesi(sekmeler)
        self._gecmis_sekmesi(sekmeler)

        self.ozet = ttk.Label(self, padding=(16, 8))
        self.ozet.pack(fill="x")

    def _urun_sekmesi(self, sekmeler):
        sayfa = ttk.Frame(sekmeler, padding=10)
        sekmeler.add(sayfa, text="Ürünler")

        suzgec = ttk.Frame(sayfa)
        suzgec.pack(fill="x", pady=(0, 8))
        ttk.Label(suzgec, text="Malzeme ara").pack(side="left", padx=(0, 8))
        self.arama = tk.StringVar()
        self.arama_kutusu = ttk.Entry(suzgec, textvariable=self.arama, width=34)
        self.arama_kutusu.pack(side="left")
        self.arama_kutusu.bind("<Return>", self.barkod)
        self.kategori = tk.StringVar(value=self.TUMU)
        self.kategori_kutusu = ttk.Combobox(
            suzgec, textvariable=self.kategori, state="readonly", width=20)
        self.kategori_kutusu.pack(side="left", padx=10)
        self.kritik = tk.BooleanVar()
        ttk.Checkbutton(suzgec, text="Yalnızca azalanlar", variable=self.kritik,
                        command=self.urunleri_goster).pack(side="left")
        self.arama.trace_add("write", lambda *_: self.arama_degisti())
        self.kategori_kutusu.bind("<<ComboboxSelected>>", lambda _: self.urunleri_goster())

        sonuc = ttk.Frame(sayfa, style="Sonuc.TFrame", padding=(16, 8))
        sonuc.pack(fill="x", pady=(0, 8))
        self.cekmece = ttk.Label(sonuc, style="Cekmece.TLabel")
        self.cekmece.pack(side="left", padx=(0, 18))
        self.sonuc = ttk.Label(sonuc, style="Sonuc.TLabel")
        self.sonuc.pack(side="left")

        islem = ttk.Frame(sayfa)
        islem.pack(side="bottom", fill="x", pady=(10, 0))
        self.secim_dugmeleri = []
        for metin, komut, yan in (
                ("Stok girişi", lambda: self.hareket(GIRIS), "left"),
                ("Stok çıkışı", lambda: self.hareket(CIKIS), "left"),
                ("Sayım düzeltme", lambda: self.hareket(SAYIM), "left"),
                ("Sil", self.sil, "right"),
                ("Düzenle", self.duzenle, "right")):
            dugme = ttk.Button(islem, text=metin, command=komut)
            dugme.pack(side=yan, padx=(0, 6) if yan == "left" else (6, 0))
            self.secim_dugmeleri.append(dugme)

        cerceve, self.tablo = tablo_kur(sayfa, (
            ("konum", "Çekmece", 90, "w"), ("ad", "Ürün adı", 420, "w"),
            ("kategori", "Bölüm", 200, "w"), ("kod", "Kod", 140, "w"), ("stok", "Stok", 80, "e"),
            ("birim", "Birim", 70, "w"), ("min_stok", "Min. stok", 90, "e"), ("durum", "Durum", 90, "w")))
        cerceve.pack(fill="both", expand=True)
        for sutun in self.tablo["columns"]:
            self.tablo.heading(sutun, command=lambda s=sutun: self.basliga_tikla(s))
        self.tablo.tag_configure("Kritik", background="#FFF1D0")
        self.tablo.tag_configure("Tükendi", background="#FADCD9")
        self.tablo.bind("<<TreeviewSelect>>", lambda _: self.secim_degisti())
        self.tablo.bind("<Double-1>", lambda o: self.tablo.identify_row(o.y) and self.duzenle())
        self.tablo.bind("<Delete>", lambda _: self.sil())

    def _gecmis_sekmesi(self, sekmeler):
        sayfa = ttk.Frame(sekmeler, padding=10)
        sekmeler.add(sayfa, text="Hareket geçmişi")
        self.sadece_secili = tk.BooleanVar()
        ttk.Checkbutton(sayfa, text="Yalnızca Ürünler sekmesinde seçili olan ürün",
                        variable=self.sadece_secili,
                        command=self.gecmisi_goster).pack(anchor="w", pady=(0, 8))
        cerceve, self.gecmis = tablo_kur(sayfa, (
            ("tarih", "Tarih", 130, "w"), ("kod", "Kod", 110, "w"),
            ("ad", "Ürün adı", 220, "w"), ("tur", "İşlem", 70, "w"),
            ("miktar", "Değişim", 90, "e"), ("kalan", "Kalan", 80, "e"),
            ("kisi", "İşlemi yapan", 130, "w"), ("aciklama", "Açıklama", 180, "w")))
        cerceve.pack(fill="both", expand=True)

    # --- görüntüleme

    def yenile(self):
        kategoriler = self.depo.kategoriler()
        self.kategori_kutusu["values"] = [self.TUMU, *kategoriler]
        if self.kategori.get() not in kategoriler:
            self.kategori.set(self.TUMU)
        self.urunleri_goster()
        self.gecmisi_goster()
        hepsi = [durum(u) for u in self.depo.urunler()]
        self.ozet["text"] = (f"{len(hepsi)} ürün   |   {hepsi.count('Kritik')} kritik   |   "
                             f"{hepsi.count('Tükendi')} tükendi   |   "
                             f"{hepsi.count('Sayılmadı')} sayılmadı")

    def arama_degisti(self):
        self.tablo.selection_set(())
        self.urunleri_goster()
        satirlar = self.tablo.get_children()
        if self.arama.get().strip() and len(satirlar) == 1:
            self.tablo.selection_set(satirlar[0])
            self.secim_degisti()

    def sonucu_goster(self):
        """Aranan veya seçilen malzemenin çekmecesini büyük yazıyla gösterir."""
        satirlar, aranan = self.tablo.get_children(), self.arama.get().strip()
        if self.secili_id():
            u = self.depo.urun(self.secili_id())
            stok = (f"{sayi_yaz(u['stok'])} {u['birim']}, {durum(u).lower()}"
                    if u["sayildi"] else "stok henüz sayılmadı")
            self.cekmece["text"] = u["konum"] or "?"
            self.sonuc["text"] = f"{u['ad']}\n{u['kategori']}   |   {stok}"
        elif not satirlar:
            self.cekmece["text"] = "Yok"
            self.sonuc["text"] = (f"'{aranan}' ile eşleşen malzeme kayıtlı değil."
                                  if aranan else "Bu süzgece uyan malzeme yok.")
        elif aranan:
            yerler = [self.tablo.set(s, "konum") or "?" for s in satirlar]
            self.cekmece["text"] = f"{len(satirlar)} sonuç"
            self.sonuc["text"] = ("Çekmeceler: " + ", ".join(yerler[:12])
                                  + (" ..." if len(yerler) > 12 else ""))
        else:
            self.cekmece["text"] = "Ne arıyorsun?"
            self.sonuc["text"] = "Örnek: 4.7K, 10nF, 16 MHz, barometre, INA226 veya A-1"

    def urunleri_goster(self):
        secili = self.secili_id()
        kategori = self.kategori.get()
        urunler = self.depo.urunler(self.arama.get(), "" if kategori == self.TUMU else kategori,
                                    self.kritik.get())

        def anahtar(u):
            deger = durum(u) if self.sirala == "durum" else u[self.sirala]
            return deger if isinstance(deger, (int, float)) else dogal_sira(deger)
        urunler.sort(key=anahtar, reverse=self.ters)

        self.tablo.delete(*self.tablo.get_children())
        for u in urunler:
            self.tablo.insert("", "end", iid=str(u["id"]), tags=(durum(u),), values=(
                u["konum"], u["ad"], u["kategori"], u["kod"],
                sayi_yaz(u["stok"]) if u["sayildi"] else "-", u["birim"],
                sayi_yaz(u["min_stok"]), durum(u)))
        if secili and self.tablo.exists(str(secili)):
            self.tablo.selection_set(str(secili))
        self.secim_degisti()

    def gecmisi_goster(self):
        self.gecmis.delete(*self.gecmis.get_children())
        secili = self.secili_id()
        if self.sadece_secili.get() and not secili:
            return
        for h in self.depo.hareketler(secili if self.sadece_secili.get() else None)[:2000]:
            tarih = datetime.strptime(h["tarih"], "%Y-%m-%d %H:%M").strftime("%d.%m.%Y %H:%M")
            isaret = "+" if h["miktar"] > 0 else ""
            self.gecmis.insert("", "end", values=(
                tarih, h["kod"], h["ad"], h["tur"], isaret + sayi_yaz(h["miktar"]),
                sayi_yaz(h["kalan"]), h["kisi"], h["aciklama"]))

    def basliga_tikla(self, sutun):
        self.ters = not self.ters if self.sirala == sutun else False
        self.sirala = sutun
        self.urunleri_goster()

    def secili_id(self):
        secim = self.tablo.selection()
        return int(secim[0]) if secim else None

    def secim_degisti(self):
        for dugme in self.secim_dugmeleri:
            dugme.state(["!disabled" if self.tablo.selection() else "disabled"])
        self.sonucu_goster()
        if self.sadece_secili.get():
            self.gecmisi_goster()

    # --- işlemler

    def barkod(self, _=None):
        """Enter: kod kayıtlıysa ürünü seçer, hiç sonuç yoksa eklemeyi önerir."""
        metin = self.arama.get().strip()
        if not metin:
            return
        urun = self.depo.koddan_bul(metin)
        if urun and self.tablo.exists(str(urun["id"])):
            self.tablo.selection_set(str(urun["id"]))
            self.tablo.see(str(urun["id"]))
        elif len(self.tablo.get_children()) == 1:
            self.tablo.selection_set(self.tablo.get_children()[0])
        elif not urun and not self.tablo.get_children():
            if messagebox.askyesno("Bulunamadı", f"'{metin}' kayıtlı değil. Yeni ürün eklensin mi?"):
                self.arama.set("")
                UrunPenceresi(self, kod=metin)
        self.arama_kutusu.select_range(0, "end")

    def yeni(self):
        UrunPenceresi(self)

    def duzenle(self):
        if self.secili_id():
            UrunPenceresi(self, self.depo.urun(self.secili_id()))

    def hareket(self, tur):
        if self.secili_id():
            HareketPenceresi(self, self.depo.urun(self.secili_id()), tur)

    def sil(self):
        if not self.secili_id():
            return
        urun = self.depo.urun(self.secili_id())
        if messagebox.askyesno(
                "Ürünü sil", f"'{urun['ad']}' ve bütün hareket geçmişi silinecek.\n"
                "Bu işlem geri alınamaz. Devam edilsin mi?", icon="warning", default="no"):
            self.depo.urun_sil(urun["id"])
            self.yenile()

    def _excel(self, islem):
        try:
            return islem()
        except ImportError:
            messagebox.showerror("openpyxl gerekli", "Excel işlemleri için komut satırında "
                                 "şunu çalıştır:\n\npip install openpyxl")
        except PermissionError:
            messagebox.showerror("Dosya açık", "Dosya Excel'de açık görünüyor. Kapatıp tekrar dene.")
        except Exception as hata:
            messagebox.showerror("Excel işlemi yapılamadı", str(hata))

    def ice_aktar(self):
        yol = filedialog.askopenfilename(
            title="Ürün listesini seç", filetypes=[("Excel dosyası", "*.xlsx *.xlsm")])
        if not yol or not messagebox.askokcancel(
                "Excel'den al", "Yeni kodlar eklenecek. Kodu zaten kayıtlı olan ürünlerin "
                "bilgileri ve stoğu dosyadakiyle güncellenecek."):
            return
        sonuc = self._excel(lambda: excel_ice_aktar(self.depo, yol))
        self.yenile()
        if sonuc:
            eklenen, guncellenen, hatalar = sonuc
            metin = f"{eklenen} ürün eklendi, {guncellenen} ürün güncellendi."
            if hatalar:
                metin += f"\n\n{len(hatalar)} satır alınamadı:\n" + "\n".join(hatalar[:12])
                if len(hatalar) > 12:
                    metin += f"\n... ve {len(hatalar) - 12} satır daha"
            messagebox.showinfo("Aktarım bitti", metin)

    def disa_aktar(self):
        yol = filedialog.asksaveasfilename(
            title="Excel olarak kaydet", defaultextension=".xlsx",
            initialfile=f"urun_takip_{datetime.now():%Y-%m-%d}.xlsx",
            filetypes=[("Excel dosyası", "*.xlsx")])
        if yol and self._excel(lambda: excel_disa_aktar(self.depo, yol) or True):
            messagebox.showinfo("Kaydedildi", f"Dosya kaydedildi:\n{yol}")


def main():
    if sys.platform == "win32":
        try:  # yüksek çözünürlüklü ekranda bulanık görünmesin
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except (AttributeError, OSError):
            pass
    Uygulama(Depo(VT_YOLU)).mainloop()


if __name__ == "__main__":
    main()
