#!/usr/bin/env python3
"""
Türkiye borç saati: sayaç verisini hazırlar ve data/borc_saati.json dosyasını üretir.

Önce veri_cek.py çalışmış olmalı. Bu betik:
  1) borc_saati_taban.json içindeki son bilinen değerleri alır (otomatik kaynağı olmayanlar burada elle güncellenir),
  2) data/veri.json ve data/bddk_tum.json'daki serilerden gelenleri günceller,
  3) EVDS_API_KEY varsa gelir vergisi, ÖTV, gümrük vergileri, M2 ve altın rezervini EVDS'ten ekler.
EVDS seri kodları elle yazılmaz: kod, EVDS'in seri listesinden ada göre bulunur ve açıklanmış bir değerle
doğrulanır. Doğrulanamayan seri kullanılmaz, taban değeri kalır.

Sayaç: şu an = v + s * (şimdi - b). a=1 ise yıl içi toplamdır, yıl sonunda durur.
"""
import json, os, re
from datetime import date, timedelta
from pathlib import Path

TABAN = Path("borc_saati_taban.json")
OUT = Path("data/borc_saati.json")
GUN = 86400
_F = str.maketrans("İıÇçĞğÖöŞşÜüâî", "IiCcGgOoSsUuai")


def sade(s):
    s = re.sub(r"[^a-z0-9]+", " ", str(s).translate(_F).lower())
    return re.sub(r"^(\d+ )+", "", s.strip())


def sonraki_gun(donem):
    """Verinin ait olduğu dönem bittikten sonraki gün."""
    if m := re.fullmatch(r"(\d{4})-(\d\d)-(\d\d)", donem):
        return date(*map(int, m.groups())) + timedelta(1)
    y, a = int(donem[:4]), int(donem[-1]) * 3 if "Ç" in donem else int(donem[5:7])
    return date(y + a // 12, a % 12 + 1, 1)


def zaman(d):
    return f"{d.isoformat()}T00:00:00+03:00"


def onceki(p, son, tolerans=10):
    """Bir yıl önceki aynı dönemin değeri; haftalık seride en yakın gözlem. Yoksa None."""
    m = dict(p)
    k = f"{int(son[:4]) - 1}{son[4:]}"
    if k in m or len(son) < 10:
        return m.get(k)
    hedef = date(*map(int, son.split("-"))) - timedelta(365)
    yakin = min(p, key=lambda x: abs((date(*map(int, x[0].split("-"))) - hedef).days))
    return yakin[1] if abs((date(*map(int, yakin[0].split("-"))) - hedef).days) <= tolerans else None


def degisim(yeni, eski, esas="y"):
    """c: değişim (oran), cb: y = geçen yılın aynı dönemine, b = yılbaşına göre."""
    return dict(c=yeni / eski - 1, cb=esas) if eski else dict(c=None, cb="")


def yil_ici(p, carpan=1):
    """Aylık akım serisi -> yıl içi toplam ve son 12 ayın saniyelik hızı."""
    son = p[-1][0]
    ytd = [v for k, v in p if k[:4] == son[:4]]
    if len(p) < 12 or len(ytd) != int(son[5:7]):
        raise ValueError(f"eksik ay var ({son})")
    donem = son[:4] if len(ytd) == 12 else son
    gecen = [v for k, v in p if k[:4] == str(int(son[:4]) - 1) and k[5:] <= son[5:]]
    return dict(**degisim(sum(ytd), sum(gecen) if len(gecen) == len(ytd) else None), v=sum(ytd) * carpan, s=sum(v for _, v in p[-12:]) * carpan / 365 / GUN, a=1,
                b=zaman(sonraki_gun(son)), p=f"{donem} sonuna kadar, yıl içi", d="Son 12 ay toplamı / 365", t="Resmi")


def stok(p, carpan=1):
    """Stok serisi -> son değer ve bir yıl öncesine (yoksa en eski gözleme) göre saniyelik hız."""
    son, v = p[-1]
    bit = sonraki_gun(son)
    es = min(p[:-1], key=lambda x: abs((bit - sonraki_gun(x[0])).days - 365))
    gun = (bit - sonraki_gun(es[0])).days
    if gun < 90:
        raise ValueError("hız için yeterli geçmiş yok")
    return dict(**degisim(v, es[1], "y" if gun > 355 else "b"), v=v * carpan, s=(v - es[1]) * carpan / gun / GUN, a=0, b=zaman(bit), p=son,
                d=f"{es[0]} - {son} ortalama artışı", t="Resmi")


def sabit(p, carpan=1):
    son, v = p[-1]
    eski = onceki(p, son)
    if carpan == .01:  # oranlarda fark yüzde puan olarak verilir
        ek = dict(c=v - eski, cb="p") if eski is not None else dict(c=None, cb="")
    else:
        ek = degisim(v, eski)
    return dict(**ek, v=p[-1][1] * carpan, s=0, a=0, b=0, p=p[-1][0], t="Resmi")


def birikimli(p, carpan=1):
    """Yıl içi birikimli seri (BDDK kâr zarar) -> son değer ve yıl içi ortalama saniyelik hız."""
    son, v = p[-1]
    bit = sonraki_gun(son)
    gun = (bit - date(int(son[:4]), 1, 1)).days
    return dict(v=v * carpan, s=v * carpan / gun / GUN, a=1, b=zaman(bit), p=f"{son} sonuna kadar, yıl içi",
                d="Yıl içi toplam / geçen gün", t="Resmi")


# ---------------------------------------------------------------- resmi tablodan elle alınan aylık vergi serileri
# Hazine ve Maliye Bakanlığı, Ekonomik Göstergeler (14.12.2026), Tablo IV.2.10, milyon TL. Gelir vergisi ve ÖTV'nin Kasım değeri: Kasım 2026 Aylık Bütçe Gerçekleşme Raporu. EVDS anahtarı varsa EVDS geçerli olur.
def _aylik(*yillar):
    return [(f"{2025 + i}-{j:02d}", v) for i, y in enumerate(yillar) for j, v in enumerate(y, 1)]


HMB_LINK = "https://ms.hmb.gov.tr/uploads/2026/12/ekonomikgosterge14122026_yeniversiyon-ae51498c18941df4.pdf"
VERGI = {
    "Gelir vergisi (yıl içi)": _aylik(
        (197357, 131494, 172588, 235199, 213521, 204303, 292072, 245920, 255084, 303370, 280157, 282169),
        (338285, 220239, 312337, 321314, 91064, 502050, 432007, 351225, 324501, 398205, 369708)),
    "ÖTV (yıl içi)": _aylik(
        (135059, 125977, 132558, 141811, 143604, 163851, 181453, 189459, 180386, 186189, 206546, 237423),
        (172091, 152599, 171058, 125153, 129916, 163634, 190674, 165540, 166218, 149348, 185116)),
    "Gümrük vergileri (yıl içi)": _aylik(
        (23381, 19634, 26583, 28189, 25408, 24332, 29056, 27485, 29921, 30494, 27346, 31813),
        (26980, 28406, 32828, 33975, 26495, 34833, 36572, 34620, 38994, 37052)),
}


# ---------------------------------------------------------------- panel serilerinden gelen ek göstergeler
KAMU, VATANDAS, FIYAT, BANKA = ("Kamu borcu ve bütçe", "Vatandaşın borcu ve para", "Fiyatlar ve faizler",
                                "Bankalar ve işletmeler")
GELIR, ADALET, DIS, ISGUCU = ("Milli gelir ve sosyal güvenlik", "İcra ve adalet", "Dış denge", "Nüfus ve iş gücü")
HAZINE, TUIK, TCMB = "Hazine ve Maliye Bakanlığı (EVDS)", "TÜİK (EVDS)", "TCMB (EVDS)"
HAFTA, AYLIK, UYAP = "BDDK Haftalık Bülten", "BDDK Aylık Bülten", "Adalet Bakanlığı, UYAP"
_IC = "uyap-icra-dairelerindeki-icra-esas-ve-iflas-dosya-sayilari-"
# (ad, grup, birim, kaynak, seri, dönüşüm, çarpan, not)
EK = [
    ("Personel giderleri (yıl içi)", KAMU, "TL", HAZINE, "evds-101", yil_ici, 1e3, ""),
    ("Cari transferler (yıl içi)", KAMU, "TL", HAZINE, "evds-104", yil_ici, 1e3, ""),
    ("Mal ve hizmet alımları (yıl içi)", KAMU, "TL", HAZINE, "evds-103", yil_ici, 1e3, ""),
    ("Sermaye giderleri (yıl içi)", KAMU, "TL", HAZINE, "evds-105", yil_ici, 1e3, "Bütçeden yapılan yatırım harcamaları."),
    ("İhtiyaç kredisi borcu", VATANDAS, "TL", HAFTA, "bddkh-1.0.6-TOPLAM", stok, 1e6, ""),
    ("Konut kredisi borcu", VATANDAS, "TL", HAFTA, "bddkh-1.0.4-TOPLAM", stok, 1e6, ""),
    ("Kredili mevduat hesabı borcu", VATANDAS, "TL", HAFTA, "bddkh-1.0.23-TOPLAM", stok, 1e6, "Yalnızca bireysel hesaplar. İhtiyaç kredisi toplamının içinde yer alır."),
    ("Takipteki bireysel borç", VATANDAS, "TL", HAFTA, "bddkh-2.0.9-TOPLAM", stok, 1e6, "Tüketici kredileri ve bireysel kredi kartları."),
    ("Tüketici kredisine ödenen faiz (yıl içi)", VATANDAS, "TL", AYLIK, "bddk-0", birikimli, 1e6, "Bankaların tüketici kredilerinden faiz geliri."),
    ("Kredi kartına ödenen faiz (yıl içi)", VATANDAS, "TL", AYLIK, "bddk-1", birikimli, 1e6, "Bankaların kredi kartlarından faiz geliri."),
    ("Yıllık enflasyon", FIYAT, "%", TUIK, "evds-1", sabit, .01, "TÜFE, bir önceki yılın aynı ayına göre."),
    ("Aylık enflasyon", FIYAT, "%", TUIK, "evds-2", sabit, .01, "TÜFE, bir önceki aya göre."),
    ("Yılbaşından bu yana enflasyon", FIYAT, "%", TUIK, "evds-3", sabit, .01, "TÜFE, bir önceki yılın aralık ayına göre."),
    ("Yıllık gıda enflasyonu", FIYAT, "%", TUIK, "evds-4", sabit, .01, "Gıda ve alkolsüz içecekler."),
    ("İhtiyaç kredisi faizi", FIYAT, "%", TCMB, "evds-123", sabit, .01, "Haftalık ortalama, yıllık oran."),
    ("Konut kredisi faizi", FIYAT, "%", TCMB, "evds-125", sabit, .01, "Haftalık ortalama, yıllık oran."),
    ("Taşıt kredisi faizi", FIYAT, "%", TCMB, "evds-124", sabit, .01, "Haftalık ortalama, yıllık oran."),
    ("Ticari kredi faizi", FIYAT, "%", TCMB, "evds-126", sabit, .01, "Haftalık ortalama, yıllık oran."),
    ("Toplam banka kredileri", BANKA, "TL", HAFTA, "bddkh-1.0.1-TOPLAM", stok, 1e6, ""),
    ("Toplam mevduat", BANKA, "TL", HAFTA, "bddkh-4.0.1-TOPLAM", stok, 1e6, "Katılım fonları dahil."),
    ("KOBİ kredileri", BANKA, "TL", HAFTA, "bddkh-1.0.11-TOPLAM", stok, 1e6, ""),
    ("Takipteki krediler", BANKA, "TL", HAFTA, "bddkh-2.0.1-TOPLAM", stok, 1e6, "Bireysel ve ticari toplam."),
    ("Bankaların net kârı (yıl içi)", BANKA, "TL", AYLIK, "bddka-2-53-Toplam", birikimli, 1e6, ""),
    ("Mevduata ödenen faiz (yıl içi)", BANKA, "TL", AYLIK, "bddka-2-16-Toplam", birikimli, 1e6, "Katılım fonlarına ödenen kâr payları dahil."),
    ("Kapanan şirket (yıl içi)", BANKA, "adet", "TOBB (EVDS)", "evds-82", yil_ici, 1, ""),
    ("Esnaf ve sanatkâr sayısı", "Sosyal göstergeler", "kişi", "Ticaret Bakanlığı", "tb-esnaf-esnaf-ve-sanatkar-sayisi", sabit, 1, ""),
    ("Yıllık büyüme", GELIR, "%", TUIK, "evds-9", sabit, .01, "GSYH, bir önceki yılın aynı çeyreğine göre."),
    ("Kişi başı gelir", GELIR, "$", TUIK, "evds-10", sabit, 1, ""),
    ("Özel sektör kredisi / GSYH", GELIR, "%", "BIS", "dk-ozel-sektor-kredi-gsyh-orani", sabit, .01, ""),
    ("Bekleyen icra dosyası", ADALET, "dosya", UYAP, _IC + "derdest-ay-sonu-20", stok, 1, "İcra dairelerindeki derdest icra ve iflas dosyaları."),
    ("Yeni icra dosyası (yıl içi)", ADALET, "dosya", UYAP, _IC + "yil-icinde-gelen-birikimli-21-aylik", yil_ici, 1, ""),
    ("Yeni hukuk davası (yıl içi)", ADALET, "dosya", UYAP, "uyap-hukuk-mahkemeleri-yil-icinde-gelen-birikimli-4-aylik", yil_ici, 1, "Hukuk mahkemelerine yıl içinde gelen dosyalar."),
    ("Yeni ceza davası (yıl içi)", ADALET, "dosya", UYAP, "uyap-ceza-mahkemeleri-yil-icinde-gelen-birikimli-1-aylik", yil_ici, 1, "Ceza mahkemelerine yıl içinde gelen dosyalar."),
    ("Bekleyen hukuk davası", ADALET, "dosya", UYAP, "uyap-hukuk-mahkemeleri-derdest-ay-sonu-3", sabit, 1, ""),
    ("Bekleyen ceza davası", ADALET, "dosya", UYAP, "uyap-ceza-mahkemeleri-derdest-ay-sonu-0", sabit, 1, ""),
    ("Süren soruşturma", ADALET, "dosya", UYAP, "uyap-cumhuriyet-bassavciligi-sorusturma-sayilari-derdest-ay-sonu-9", sabit, 1, "Cumhuriyet başsavcılıklarındaki derdest soruşturmalar."),
    ("Denetimli serbestlik", ADALET, "dosya", UYAP, "uyap-denetim-serbestlik-toplam-ay-sonu-18", sabit, 1, "Ay sonundaki toplam."),
    ("Kamunun dış borcu", DIS, "$", TCMB, "evds-117", stok, 1e6, ""),
    ("Özel sektörün dış borcu", DIS, "$", TCMB, "evds-118", stok, 1e6, ""),
    ("1 yıl içinde ödenecek dış borç", DIS, "$", TCMB, "evds-122", sabit, 1e6, "Vadesine 1 yıl ya da daha az kalan toplam dış borç."),
    ("İhracat (yıl içi)", DIS, "$", "Ticaret Bakanlığı", "tb-dt-ihracat", yil_ici, 1e6, ""),
    ("İthalat (yıl içi)", DIS, "$", "Ticaret Bakanlığı", "tb-dt-ithalat", yil_ici, 1e6, ""),
    ("Cari açık (son 12 ay)", DIS, "$", TCMB, "evds-95", sabit, -1e6, ""),
    ("TCMB brüt rezervi", DIS, "$", TCMB, "evds-72", sabit, 1e6, "Resmi rezerv varlıkları, altın dahil."),
    ("İstihdam", ISGUCU, "kişi", TUIK, "evds-23", sabit, 1e3, "Mevsim etkisinden arındırılmış."),
    ("İşsizlik oranı", ISGUCU, "%", TUIK, "evds-26", sabit, .01, "Mevsim etkisinden arındırılmış."),
    ("Kadın işsizlik oranı", ISGUCU, "%", TUIK, "evds-28", sabit, .01, "Mevsim etkisinden arındırılmış."),
    ("Genç işsizlik oranı", ISGUCU, "%", TUIK, "evds-29", sabit, .01, "15-24 yaş, mevsim etkisinden arındırılmış."),
]
KAYNAK_LINK = {HAFTA: "https://www.bddk.org.tr/BultenHaftalik/", AYLIK: "https://www.bddk.org.tr/BultenAylik/",
               UYAP: "https://istatistikler.uyap.gov.tr/", "Ticaret Bakanlığı": "https://ticaret.gov.tr/istatistikler",
               "BIS": "https://data.bis.org/"}


# ---------------------------------------------------------------- EVDS: ada göre seri bulma
# hedef: (sayaç adı, veri grubu ya da grup adında aranacak söz, seri adları, çarpan, dönüşüm, doğrulama)
# doğrulama: (dönem, açıklanmış değer) ya da (en az, en çok) aralığı; ham birimle değil, çarpılmış değerle
EVDS_HEDEF = [
    ("Gelir vergisi (yıl içi)", "bie_kbmgel", ["gelir vergisi"], 1e3, yil_ici, ("2026-01", 338285e6)),
    ("ÖTV (yıl içi)", "bie_kbmgel", ["ozel tuketim vergisi"], 1e3, yil_ici, ("2026-01", 172091e6)),
    ("Gümrük vergileri (yıl içi)", "bie_kbmgel", ["gumruk vergileri", "gumruk vergisi"], 1e3, yil_ici, ("2026-01", 26980e6)),
    ("M2 para arzı", "?para arzi", ["m2", "m2 para arzi", "para arzi m2"], 1e3, stok, (25e12, 60e12)),
    ("TCMB altın rezervi", "bie_abres2", ["altin", "altin rezervleri", "altin milyon abd dolari"], 1e6, sabit, (3e10, 3e11)),
]


def evds_json(oturum, anahtar, yol):
    from veri_cek import EVDS_URL
    r = oturum.get(EVDS_URL + yol, headers={"key": anahtar}, timeout=60)
    r.raise_for_status()
    j = r.json()
    return j if isinstance(j, list) else j.get("items", [])


def seri_adaylari(oturum, anahtar, grup, adlar):
    if grup.startswith("?"):
        hepsi = evds_json(oturum, anahtar, "datagroups/mode=0&type=json")
        gruplar = [g["DATAGROUP_CODE"] for g in hepsi if grup[1:] in sade(g.get("DATAGROUP_NAME", ""))]
    else:
        gruplar = [grup]
    bulunan = []
    for g in gruplar[:8]:
        for s in evds_json(oturum, anahtar, f"serieList/type=json&code={g}"):
            if sade(s.get("SERIE_NAME", "")) in adlar:
                bulunan.append((s["SERIE_CODE"], s["SERIE_NAME"]))
    return bulunan


def dogru_mu(p, carpan, kural):
    if isinstance(kural[0], str):
        m = dict(p)
        return kural[0] in m and abs(m[kural[0]] * carpan / kural[1] - 1) < 0.01
    return bool(p) and kural[0] <= p[-1][1] * carpan <= kural[1]


def evds_ekle(yaz):
    anahtar = os.environ.get("EVDS_API_KEY", "").strip()
    if not anahtar:
        print("EVDS_API_KEY yok, EVDS adımı atlandı")
        return
    import requests
    from veri_cek import evds_cek
    oturum = requests.Session()
    for ad, grup, adlar, carpan, cevir, kural in EVDS_HEDEF:
        try:
            adaylar = seri_adaylari(oturum, anahtar, grup, adlar)
            for kod, evds_ad in adaylar:
                p = evds_cek(requests, anahtar, kod, 0)
                if dogru_mu(p, carpan, kural):
                    yaz(ad, dict(cevir(p, carpan), k=f"TCMB EVDS {kod}", l="https://evds3.tcmb.gov.tr/", x="", q=""))
                    print(f"  {ad}: {kod} ({evds_ad})")
                    break
            else:
                print(f"  UYARI {ad}: doğrulanan seri yok, taban değeri kaldı. Adaylar: {adaylar}")
        except (Exception, SystemExit) as ex:
            print(f"  UYARI {ad}: {type(ex).__name__}: {str(ex)[:140]}")


# Elle güncellenen girdiler (otomasyonda EVDS'den alınacak)
AYLAR = "Ocak Şubat Mart Nisan Mayıs Haziran Temmuz Ağustos Eylül Ekim Kasım Aralık".split()
KUR = (51.3992, "2026-12-23")  # TCMB döviz alış, 1 ABD doları
ASGARI = {2026: 28075.50, 2027: 36521.10}  # net, TL
KIRA = {"2021-11": 11.57, "2026-11": 162.72}  # gerçek kira endeksi, 2025=100 (Eurostat HICP CP041, veri TÜİK)


def turet(kayit, V):
    """Ana sayaç (TL cinsinden dış borç), asgari ücret ve 5 yıllık fiyat artışları."""
    tr = lambda x, n: f"{x:,.{n}f}".replace(",", " ").replace(".", ",").replace(" ", ".")
    d = kayit["Brüt dış borç stoku"]
    y, a, g = KUR[1].split("-")
    kayit["Brüt dış borç stoku (TL)"] = dict(
        d, n="Brüt dış borç stoku (TL)", g="Ana sayaç", u="TL", v=d["v"] * KUR[0], s=d["s"] * KUR[0], t="Hesaplandı",
        k="TCMB EVDS (TP.BRUTDBORCLU.G1), TCMB döviz alış kuru",
        x=f"{tr(d['v'] / 1e9, 1)} milyar $, TCMB'nin {g}.{a}.{y} tarihli döviz alış kuruyla ({tr(KUR[0], 4)}) TL'ye çevrildi. "
          "Hız yalnızca dolar borcundaki artıştır, kur sabit tutulur. Kamu, Merkez Bankası ve özel sektör borcunun toplamıdır.")
    for k in ("c", "cb"):
        kayit["Brüt dış borç stoku (TL)"].pop(k, None)
    son = V["evds-1"][-1][0]
    for e in ("Asgari ücret artışı, 2005'ten bu yana (kat)", "Asgari ücretin bugünkü alım gücü", "Asgari ücret mutfağa kaç gün yetiyor?"):
        kayit.pop(e, None)
    yil, sinir = date.today().year, kayit["Yoksulluk sınırı"]
    net = ASGARI[int(sinir["p"][:4])]
    ortak = dict(g="Vatandaşın borcu ve para", b=0, s=0, a=0, d="", q="")
    kayit["Net asgari ücret"] = dict(
        ortak, n="Net asgari ücret", v=ASGARI[yil], u="TL", o=2, p=str(yil), t="Resmi", k="Çalışma ve Sosyal Güvenlik Bakanlığı",
        l="https://www.csgb.gov.tr/", x="Kesintilerden sonra ele geçen aylık tutar.")
    if yil + 1 in ASGARI:  # açıklanmış yeni ücret, yılbaşında sayfada kendiliğinden geçerli olur
        kayit["Net asgari ücret"]["y"] = [f"{yil + 1}-01-01T00:00:00+03:00", ASGARI[yil + 1], str(yil + 1)]
    kayit["Yoksulluk sınırı kaç asgari ücret?"] = dict(
        ortak, n="Yoksulluk sınırı kaç asgari ücret?", v=sinir["v"] / net, u="maaş", p=sinir["p"], t="Hesaplandı",
        k="TÜRK-İŞ (yoksulluk sınırı), Çalışma ve Sosyal Güvenlik Bakanlığı (asgari ücret)", l=sinir["l"],
        x=f"Dört kişilik ailenin yoksulluk sınırı {tr(sinir['v'], 2)} TL, net asgari ücret {tr(net, 2)} TL.")
    ilk = f"{int(son[:4]) - 5}{son[4:]}"

    def zincir(sid):
        m, x = dict(V[sid]), 100
        for yil in range(int(son[:4]) - 4, int(son[:4]) + 1):
            x *= 1 + m[f"{yil}{son[4:]}"] / 100
        return x

    evds = ("TÜİK (EVDS)", "https://evds3.tcmb.gov.tr/")
    for ad, v, (k, l), notu in (
            ("Kira", KIRA[son] / KIRA[ilk] * 100, ("TÜİK verisi, Eurostat (HICP, CP041)", "https://ec.europa.eu/eurostat/databrowser/view/prc_hicp_minr/default/table"), "Kiracıların ödediği gerçek kira endeksi."),
            ("Gıda", zincir("evds-4"), evds, "Gıda ve alkolsüz içecekler endeksi. Yıllık değişimler zincirlendi."),
            ("Tüm fiyatlar", zincir("evds-1"), evds, "TÜFE genel endeksi. Yıllık değişimler zincirlendi.")):
        n = "5 yıl önce 100 TL: " + ad
        kayit[n] = dict(n=n, g="Fiyat endeksi", v=v, u="TL", p=son, b=0, s=0, a=0, d="", t="Hesaplandı", k=k, l=l, q="",
                        x=f"{notu} {AYLAR[int(ilk[5:]) - 1]} {ilk[:4]} = 100.")


# ---------------------------------------------------------------- kaynak bağlantıları: verinin bulunduğu sayfa
# w: sayfada nereye bakılacağı. Bültenler her ay değişir; otomasyonda yeni dönemle birlikte yenilenmeli.
_T = "https://www.tcmb.gov.tr/wps/wcm/connect/TR/TCMB+TR/Main+Menu/Istatistikler/"
_OD = _T + "Odemeler+Dengesi+ve+Ilgili+Istatistikler/"
_P = "https://veriportali.tuik.gov.tr/tr/press/"
_BUTCE = "https://ms.hmb.gov.tr/uploads/sites/23/2026/12/Kasim-2026-Aylik-Butce-Gerceklesme-Raporu-6547637f5742552d.pdf"
_DISBORC = "https://evds3.tcmb.gov.tr/raporSayfasi/NjljM2YxZTRkNzc4MmUzMjhkZTdmN2Y2"
_REZERV = "https://evds3.tcmb.gov.tr/raporSayfasi/Njk3MjI0ODNmYTZlZDc0NGFhNzVjMjI3"
_FAIZ = _T + "Faiz+Istatistikleri/Haftalik/Kredi+Faiz+Oranlari/"
_M2 = _T + "Parasal+ve+Finansal+Istatistikler/Haftalik+Para+ve+Banka+Istatistikleri/"
_BIS = "https://data.bis.org/topics/TOTAL_CREDIT/BIS,WS_TC,2.0/Q.TR.P.A.M.770.A"
_DT = "https://ticaret.gov.tr/haberler/2026-yili-kasim-ayi-dis-ticaret-verileri"
_HF, _AY = "https://www.bddk.org.tr/BultenHaftalik/", "https://www.bddk.org.tr/BultenAylik/"
_UY = "https://istatistikler.uyap.gov.tr/vatandas_giris/tr/{g}/rapor.html"
BAGLANTI = {
    "Bütçe giderleri (yıl içi)": (_BUTCE, "Ocak-Kasım tablosu, Bütçe Giderleri satırı"),
    "Bütçe açığı (yıl içi)": (_BUTCE, "Ocak-Kasım tablosu, Bütçe Dengesi satırı"),
    "Vergi gelirleri (yıl içi)": (_BUTCE, "Ocak-Kasım tablosu, Vergi Gelirleri satırı"),
    "Kişi başı vergi geliri (yıl içi)": (_BUTCE, "Vergi Gelirleri satırı, nüfusa bölündü"),
    "Bütçe faiz giderleri (yıl içi)": (_BUTCE, "Ocak-Kasım tablosu, Faiz Giderleri satırı"),
    "Kişi başı bütçe faizi (yıl içi)": (_BUTCE, "Faiz Giderleri satırı, nüfusa bölündü"),
    "Personel giderleri (yıl içi)": (_BUTCE, "Bütçe giderleri tablosu, Personel Giderleri satırı"),
    "Cari transferler (yıl içi)": (_BUTCE, "Bütçe giderleri tablosu, Cari Transferler satırı"),
    "Mal ve hizmet alımları (yıl içi)": (_BUTCE, "Bütçe giderleri tablosu, Mal ve Hizmet Alım Giderleri satırı"),
    "Sermaye giderleri (yıl içi)": (_BUTCE, "Bütçe giderleri tablosu, Sermaye Giderleri satırı"),
    "Brüt dış borç stoku": (_DISBORC, "Grafikte TP_BRUTDBORCLU_G1 serisi"),
    "Brüt dış borç stoku (TL)": (_DISBORC, "Grafikte TP_BRUTDBORCLU_G1 serisi"),
    "Kamunun dış borcu": (_DISBORC, "Grafikte TP_BRUTDBORCLU_G2 serisi"),
    "Özel sektörün dış borcu": (_DISBORC, "Grafikte TP_BRUTDBORCLU_G14 serisi"),
    "1 yıl içinde ödenecek dış borç": (_OD + "Kisa+Vadeli+Dis+Borc+Istatistiklerii/", "Veri (Tablolar), kalan vadeye göre kısa vadeli dış borç"),
    "Cari açık (son 12 ay)": (_OD + "Odemeler+Dengesi+Istatistikleri/", "Veri (Tablolar), cari işlemler hesabı, son 12 ayın toplamı"),
    "TCMB altın rezervi": (_REZERV, "Grafikte TP_AB_C1 serisi"),
    "TCMB brüt rezervi": (_REZERV, "Grafikte altın ve dövizin toplamı"),
    "M2 para arzı": (_M2, "Veri (Tablolar), para arzı tablosu, M2 satırı"),
    "M2'ye eklenen TL (yıl içi)": (_M2, "Veri (Tablolar), para arzı tablosu, M2 satırı"),
    "İhtiyaç kredisi faizi": (_FAIZ, "Veri bağlantısı, İhtiyaç Kredisi (TL)"),
    "Konut kredisi faizi": (_FAIZ, "Veri bağlantısı, Konut Kredisi (TL)"),
    "Taşıt kredisi faizi": (_FAIZ, "Veri bağlantısı, Taşıt Kredisi (TL)"),
    "Ticari kredi faizi": (_FAIZ, "Veri bağlantısı, Ticari Krediler (TL)"),
    "Yıllık enflasyon": (_P + "58299", "İlk tablo, bir önceki yılın aynı ayına göre"),
    "Aylık enflasyon": (_P + "58299", "İlk tablo, bir önceki aya göre"),
    "Yılbaşından bu yana enflasyon": (_P + "58299", "İlk tablo, bir önceki yılın Aralık ayına göre"),
    "Yıllık gıda enflasyonu": (_P + "58299", "Gıda ve alkolsüz içecekler, yıllık değişim"),
    "5 yıl önce 100 TL: Gıda": (_P + "58299", "Gıda ve alkolsüz içecekler. Eski yıllar için sayfanın altındaki önceki bültenler"),
    "5 yıl önce 100 TL: Tüm fiyatlar": (_P + "58299", "Yıllık değişim. Eski yıllar için sayfanın altındaki önceki bültenler"),
    "5 yıl önce 100 TL: Kira": ("https://ec.europa.eu/eurostat/databrowser/view/prc_hicp_minr/default/table", "Ülke: Türkiye, kalem: CP041 (Actual rentals for housing)"),
    "Kişi başı gelir": (_P + "58198", "Kişi başına GSYH, ABD doları"),
    "Yıllık büyüme": (_P + "58214", "Bir önceki yılın aynı çeyreğine göre değişim"),
    "Türkiye nüfusu": (_P + "53899", "Toplam nüfus, 31 Aralık 2025"),
    "İmalat sanayi ücretli çalışan": (_P + "57957", "Sektör tablosu, C-İmalat satırı"),
    "Bireysel kredi kartı borcu": (_HF, "Krediler tablosu, Bireysel Kredi Kartları satırı"),
    "Tüketici kredileri + bireysel kartlar": (_HF, "Krediler tablosu, Tüketici Kredileri ve Bireysel Kredi Kartları satırı"),
    "Kişi başı bireysel borç": (_HF, "Krediler tablosu, Tüketici Kredileri ve Bireysel Kredi Kartları satırı, nüfusa bölündü"),
    "İhtiyaç kredisi borcu": (_HF, "Krediler tablosu, İhtiyaç satırı"),
    "Konut kredisi borcu": (_HF, "Krediler tablosu, Konut satırı"),
    "Kredili mevduat hesabı borcu": (_HF, "Krediler tablosu, Kredili Mevduat Hesapları-Tüketici Kredileri satırı"),
    "Takipteki bireysel borç": (_HF, "Takipteki Alacaklar tablosu, Tüketici Kredileri ve Bireysel Kredi Kartları satırı"),
    "Toplam banka kredileri": (_HF, "Krediler tablosu, Toplam Krediler satırı"),
    "Toplam mevduat": (_HF, "Mevduat tablosu, Mevduat (Katılım Fonu) satırı"),
    "KOBİ kredileri": (_HF, "Krediler tablosu, KOBİ Kredileri satırı"),
    "Takipteki krediler": (_HF, "Takipteki Alacaklar tablosu, ilk satır"),
    "Kişi başı mevduat": (_AY, "Mevduat toplamı, nüfusa bölündü"),
    "Bankaların türev işlemleri": (_AY, "Türev Finansal Araçlar satırı"),
    "Tüketici kredisine ödenen faiz (yıl içi)": (_AY, "Kâr Zarar tablosu, Tüketici Kredilerinden Alınan Faizler"),
    "Kredi kartına ödenen faiz (yıl içi)": (_AY, "Kâr Zarar tablosu, Kredi Kartlarından Alınan Faizler"),
    "Bankaların net kârı (yıl içi)": (_AY, "Kâr Zarar tablosu, Dönem Net Kârı satırı"),
    "Mevduata ödenen faiz (yıl içi)": (_AY, "Kâr Zarar tablosu, Mevduata Verilen Faizler satırı"),
    "Bekleyen icra dosyası": (_UY, "İcra tablosu, Seçili Gün Derdest"),
    "Yeni icra dosyası (yıl içi)": (_UY, "İcra tablosu, Seçili Yıl Gelen"),
    "Yeni hukuk davası (yıl içi)": (_UY, "Hukuk Mahkemeleri satırı, Seçili Yıl Gelen"),
    "Yeni ceza davası (yıl içi)": (_UY, "Ceza Mahkemeleri satırı, Seçili Yıl Gelen"),
    "Bekleyen hukuk davası": (_UY, "Hukuk Mahkemeleri satırı, Seçili Gün Derdest"),
    "Bekleyen ceza davası": (_UY, "Ceza Mahkemeleri satırı, Seçili Gün Derdest"),
    "Süren soruşturma": (_UY, "Soruşturma Sayıları satırı, Seçili Gün Derdest"),
    "Denetimli serbestlik": (_UY, "Denetim Serbestlik satırı, Toplam"),
    "Dış ticaret açığı (yıl içi)": (_DT, "Ocak-Kasım dönemi, ithalat eksi ihracat"),
    "İhracat (yıl içi)": (_DT, "Ocak-Kasım dönemi, ihracat"),
    "İthalat (yıl içi)": (_DT, "Ocak-Kasım dönemi, ithalat"),
    "Esnaf ve sanatkâr sayısı": ("https://esnafkoop.ticaret.gov.tr/yayinlar/e-bultenler", "Kasım/2026 Esnaf ve Sanatkârlar Özet Bülteni"),
    "Kapanan şirket (yıl içi)": ("https://www.tobb.org.tr/Sayfalar/Detay.php?rid=16026&lst=Haberler", "Kapanan şirket sayısı, ilk 11 ay"),
    "Özel sektör kredisi / GSYH": (_BIS, "Türkiye serisinin son değeri"),
    "Toplam borç (kamu + özel sektör)": (_BIS, "Özel sektör kısmı. Kamu kısmı Hazine borç istatistiklerinden"),
    "Net asgari ücret": ("https://www.csgb.gov.tr/Media/gm2fekds/asgari-%C3%BCcret-2026.pdf", "Net Asgari Ücret satırı"),
}
for _ad in ("İşgücü", "İşgücüne dahil olmayanlar", "İşsiz sayısı", "İstihdam", "İşsizlik oranı", "Kadın işsizlik oranı", "Genç işsizlik oranı", "Atıl işgücü oranı"):
    BAGLANTI[_ad] = (_P + "57989", "Mevsim etkisinden arındırılmış göstergeler tablosu")


KAYNAK_ADI = {  # açılan sayfanın adı, kaynak satırında yazar
    _BUTCE: "Hazine ve Maliye Bakanlığı, Kasım 2026 Bütçe Gerçekleşme Raporu",
    _P + "58299": "TÜİK, Tüketici Fiyat Endeksi bülteni", _P + "57989": "TÜİK, İşgücü İstatistikleri bülteni",
    _P + "58198": "TÜİK, Yıllık GSYH bülteni", _P + "58214": "TÜİK, Dönemsel GSYH bülteni",
    _P + "53899": "TÜİK, Adrese Dayalı Nüfus Kayıt Sistemi bülteni", _P + "57957": "TÜİK, Ücretli Çalışan İstatistikleri bülteni",
    _OD + "Kisa+Vadeli+Dis+Borc+Istatistiklerii/": "TCMB, Kısa Vadeli Dış Borç İstatistikleri",
    _OD + "Odemeler+Dengesi+Istatistikleri/": "TCMB, Ödemeler Dengesi İstatistikleri",
    _DISBORC: "TCMB, Brüt Dış Borç Stoku", _REZERV: "TCMB, Merkez Bankası Rezervleri", _FAIZ: "TCMB, Kredi Faiz Oranları",
    _M2: "TCMB, Haftalık Para ve Banka İstatistikleri", _DT: "Ticaret Bakanlığı, Kasım 2026 Dış Ticaret Verileri",
    "https://www.tobb.org.tr/Sayfalar/Detay.php?rid=16026&lst=Haberler": "TOBB, Kurulan ve Kapanan Şirket İstatistikleri",
}


def bagla(kayit):
    from calendar import monthrange
    for ad, (link, yer) in BAGLANTI.items():
        r = kayit.get(ad)
        if r is None:
            print(f"  UYARI bağlantı: {ad} yok")
            continue
        if "{g}" in link:
            y, a = int(r["p"][:4]), int(r["p"][5:7])
            link = link.format(g=f"{monthrange(y, a)[1]:02d}_{a:02d}_{y}")
        r.update(l=link, w=yer)
        if link in KAYNAK_ADI:
            r["k"] = KAYNAK_ADI[link] + (", TCMB döviz alış kuru" if ad.endswith("(TL)") else ", TÜİK nüfusu" if ad.startswith("Kişi başı") and _P not in link else "")
    if kayit["Net asgari ücret"].get("y"):
        kayit["Net asgari ücret"]["y"][3:] = ["https://www.csgb.gov.tr/Media/5o0gwuqm/asgari-%C3%BCcret-2027.pdf"]


def main():
    taban = json.loads(TABAN.read_text(encoding="utf-8"))
    kayit = {r["n"]: r for r in taban}
    V = {s["id"]: s["p"] for s in json.loads(Path("data/veri.json").read_text(encoding="utf-8"))["seriler"]}
    B = {s["id"]: s["p"] for s in json.loads(Path("data/bddk_tum.json").read_text(encoding="utf-8"))["seriler"]}
    guncel = []

    def yaz(ad, yeni):
        kayit[ad].update(yeni)
        guncel.append(ad)

    def dene(ad, fn):
        try:
            yaz(ad, fn())
        except Exception as ex:  # tek gösterge ötekileri durdurmasın
            print(f"  UYARI {ad}: {type(ex).__name__}: {str(ex)[:140]}")

    acik = lambda: [(k, v - dict(V["evds-110"])[k]) for k, v in V["evds-99"] if k in dict(V["evds-110"])]
    dene("Bütçe giderleri (yıl içi)", lambda: yil_ici(V["evds-99"], 1e3))
    dene("Bütçe açığı (yıl içi)", lambda: yil_ici(acik(), 1e3))
    dene("Vergi gelirleri (yıl içi)", lambda: yil_ici(V["evds-111"], 1e3))
    dene("Bütçe faiz giderleri (yıl içi)", lambda: yil_ici(V["evds-109"], 1e3))
    dene("Brüt dış borç stoku", lambda: stok(V["evds-116"], 1e6))
    dene("Dış ticaret açığı (yıl içi)", lambda: yil_ici([(k, -v) for k, v in V["tb-dt-dis-ticaret-dengesi"]], 1e6))
    dene("Tüketici kredileri + bireysel kartlar", lambda: stok(B["bddkh-1.0.2-TOPLAM"], 1e6))
    dene("Bireysel kredi kartı borcu", lambda: stok(B["bddkh-1.0.8-TOPLAM"], 1e6))
    dene("Bankaların türev işlemleri", lambda: stok(B["bddka-1-59-Toplam"], 1e6))
    for ad, sid in (("İşgücü", "evds-22"), ("İşgücüne dahil olmayanlar", "evds-25"), ("İşsiz sayısı", "evds-24")):
        dene(ad, lambda sid=sid: sabit(V[sid], 1e3))
    dene("Atıl işgücü oranı", lambda: sabit(V["tuik-isgucu_aylik_tamamlayici_gosterge_c-11-y-t"], .01))
    dene("İmalat sanayi ücretli çalışan", lambda: sabit(V["tuik-ucretli_calisan_istatistikleri_c-20-c-y"]))
    for ad, grup, birim, kaynak, sid, cevir, carpan, notu in EK:
        kayit.setdefault(ad, {}).update(n=ad, g=grup, u=birim, k=kaynak, x=notu,
                                        l=KAYNAK_LINK.get(kaynak, "https://evds3.tcmb.gov.tr/"))
        kayit[ad].setdefault("d", "")
        dene(ad, lambda: cevir(V[sid] if sid in V else B[sid], carpan))
        if "v" not in kayit[ad]:  # ne yeni veri ne taban değeri var
            del kayit[ad]
    for ad, p in VERGI.items():
        kayit[ad].update(k="Hazine ve Maliye Bakanlığı, Ekonomik Göstergeler", l=HMB_LINK, x="", q="")
        dene(ad, lambda: yil_ici(p, 1e6))
    evds_ekle(yaz)

    # kişi başı sayaçlar ana sayaçtan türetilir
    nufus = kayit["Türkiye nüfusu"]["v"]
    for ad, ana, bolen in (("Kişi başı merkezi yönetim borcu", "Merkezi yönetim brüt borç stoku", nufus),
                           ("Kişi başı vergi geliri (yıl içi)", "Vergi gelirleri (yıl içi)", nufus),
                           ("Kişi başı bütçe faizi (yıl içi)", "Bütçe faiz giderleri (yıl içi)", nufus),
                           ("Kişi başı yerel yönetim borcu", "Mahalli idareler borç stoku", nufus),
                           ("Aktif sigortalı başı borç", "Merkezi yönetim brüt borç stoku", 26824266),
                           ("Kişi başı bireysel borç", "Tüketici kredileri + bireysel kartlar", nufus),
                           ("Kredi kartı başına borç", "Bireysel kredi kartı borcu", 157410340)):
        m = kayit[ana]
        kayit[ad].update(v=m["v"] / bolen, s=m["s"] / bolen, b=m["b"], p=m["p"])
    if "M2 para arzı" in guncel:
        yil = date.today().year
        kayit["M2'ye eklenen TL (yıl içi)"].update(v=0, s=kayit["M2 para arzı"]["s"], b=zaman(date(yil, 1, 1)), p=str(yil),
                                                k=kayit["M2 para arzı"]["k"], t="Hesaplandı", x="")
    turet(kayit, V)
    bagla(kayit)
    OUT.write_text(json.dumps(dict(guncelleme=date.today().isoformat(), seriler=list(kayit.values())),
                              ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(f"Borç saati: {len(kayit)} gösterge, {len(guncel)} tanesi otomatik güncellendi -> {OUT}")


if __name__ == "__main__":
    main()
