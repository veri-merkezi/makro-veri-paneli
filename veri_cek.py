#!/usr/bin/env python3
"""
Makro veri toplayıcı.

Üç kaynağı birleştirir ve data/veri.json dosyasını üretir:
  1) TCMB EVDS      -> katalogdaki "EVDS'ten çekilecek" göstergeler (API anahtarı gerekir)
  2) PDF raporlar   -> pdfler/ klasöründeki Türk-İş ve KOSGEB aylık PDF'leri
     BDDK            -> aylık ve haftalık bültenlerden doğrudan çekim (çalışmazsa bddk/ klasöründeki Excel'ler yedek)
  3) Elle veri      -> manuel_veri.csv (icra, atıl işgücü gibi otomatik gelmeyenler)

Kullanım:
  export EVDS_API_KEY="..."          # anahtarı koda yazma
  python veri_cek.py                 # hepsi
  python veri_cek.py --sadece pdf    # yalnızca PDF'ler
  python veri_cek.py --dene          # yazmadan, ne bulduğunu ekrana basar
  python veri_cek.py --bddk-tum      # BDDK'nın tüm sekmelerini data/bddk_tum.json'a yazar (uzun sürer)

Gerekenler: pip install requests openpyxl pypdf
"""
import argparse, csv, io, json, os, re, sys, time
try:
    sys.stdout.reconfigure(line_buffering=True)  # GitHub Actions logunda satırlar anında görünsün
except Exception:
    pass
from datetime import date
from pathlib import Path

KATALOG = "Gosterge_Katalogu_Taslak_v2.xlsx"
PDF_DIR = Path("pdfler")
MANUEL = Path("manuel_veri.csv")
OUT = Path("data/veri.json")
EVDS_URL = "https://evds3.tcmb.gov.tr/igmevdsms-dis/"
BASLANGIC = "01-01-2015"

AYLAR = {"OCAK": 1, "SUBAT": 2, "MART": 3, "NISAN": 4, "MAYIS": 5, "HAZIRAN": 6,
         "TEMMUZ": 7, "AGUSTOS": 8, "EYLUL": 9, "EKIM": 10, "KASIM": 11, "ARALIK": 12}
_FOLD = str.maketrans("İıÇçĞğÖöŞşÜü", "IiCcGgOoSsUu")


def fold(s):
    """Türkçe harfleri sadeleştirip büyük harfe çevirir (regex'ler bu biçime göre)."""
    return s.translate(_FOLD).upper()


def sayi(s):
    """'31.224' -> 31224.0, '3,58' -> 3.58, '-10,6' -> -10.6"""
    s = s.strip().replace("%", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    return float(s)


# ---------------------------------------------------------------- EVDS
def evds_tarih(t):
    t = str(t).strip()
    if m := re.fullmatch(r"(\d{4})-(\d{1,2})", t):
        return f"{m[1]}-{int(m[2]):02d}"
    if m := re.fullmatch(r"(\d{1,2})-(\d{1,2})-(\d{4})", t):
        return f"{m[3]}-{int(m[2]):02d}-{int(m[1]):02d}"
    if m := re.fullmatch(r"(\d{4})-Q(\d)", t):
        return f"{m[1]}-Ç{m[2]}"
    return t


def evds_cek(requests, anahtar, kod, formul, bas=BASLANGIC):
    bit = date.today().strftime("%d-%m-%Y")
    url = (f"{EVDS_URL}series={kod}&startDate={bas}&endDate={bit}&type=json"
           + (f"&formulas={formul}" if formul else ""))
    for deneme in range(3):
        r = requests.get(url, headers={"key": anahtar}, timeout=60)
        if r.status_code == 200:
            break
        if r.status_code == 403:
            raise SystemExit("EVDS 403: API anahtarı eksik veya hatalı.")
        time.sleep(2 * (deneme + 1))
    else:
        raise RuntimeError(f"{kod}: HTTP {r.status_code}")
    pts = {}
    for it in r.json().get("items", []):
        # değer alanı seri koduyla başlar (TP_AB_TOPLAM); Tarih, UNIXTIME, YEARWEEK gibi yardımcı alanlar atlanır
        on = kod.upper().replace(".", "_")
        alan = [k for k in it if k.upper().startswith(on)] or \
               [k for k in it if k not in ("Tarih", "UNIXTIME", "YEARWEEK")]
        if not alan or it.get(alan[0]) in (None, ""):
            continue
        try:
            pts[evds_tarih(it["Tarih"])] = round(float(it[alan[0]]), 4)
        except (TypeError, ValueError):
            continue
    return sorted(pts.items())


def katalog_oku(yol):
    import openpyxl
    ws = openpyxl.load_workbook(yol, data_only=True)["Gösterge Kataloğu"]
    rows = list(ws.iter_rows(values_only=True))
    h = {k: i for i, k in enumerate(rows[0])}
    out = []
    for r in rows[1:]:
        if r[h["EVDS Durumu"]] not in ("Doğrudan seri", "EVDS dönüşümü") or not r[h["EVDS Seri Kodu"]]:
            continue
        m = re.search(r"formulas=(\d)", str(r[h["EVDS Dönüşümü / Hesap"]] or ""))
        out.append(dict(no=r[h["No"]], g=r[h["Blok"]], n=r[h["Gösterge"]], u=r[h["Birim"]] or "",
                        f=r[h["Sıklık"]], kod=r[h["EVDS Seri Kodu"]], formul=int(m[1]) if m else 0))
    return out


def evds_modulu(args):
    import requests
    anahtar = os.environ.get("EVDS_API_KEY")
    if not anahtar:
        raise SystemExit("EVDS_API_KEY ortam değişkeni tanımlı değil.")
    gostergeler = katalog_oku(args.katalog)
    onbellek, sonuc, hata = {}, [], []
    for g in gostergeler:
        k = (g["kod"], g["formul"])
        try:
            if k not in onbellek:
                onbellek[k] = evds_cek(requests, anahtar, *k)
            p = onbellek[k]
        except Exception as e:  # tek seri hatası tümünü durdurmasın
            hata.append(f'{g["no"]} {g["kod"]}: {e}')
            continue
        if p:
            sonuc.append(dict(id=f'evds-{g["no"]}', g=g["g"], n=g["n"], u=g["u"], f=g["f"],
                              src=f'TCMB EVDS {g["kod"]}' + (f' (formül {g["formul"]})' if g["formul"] else ""), p=p))
    print(f"EVDS: {len(sonuc)} gösterge, {len(onbellek)} benzersiz çağrı, {len(hata)} hata")
    for h in hata:
        print("  HATA", h)
    return sonuc


# ---------------------------------------------------------------- PDF'ler
def donem_bul(metin, dosya):
    m = re.search(r"(OCAK|SUBAT|MART|NISAN|MAYIS|HAZIRAN|TEMMUZ|AGUSTOS|EYLUL|EKIM|KASIM|ARALIK)\s+(20\d\d)", fold(metin[:3000]))
    if not m:
        m = re.search(r"(OCAK|SUBAT|MART|NISAN|MAYIS|HAZIRAN|TEMMUZ|AGUSTOS|EYLUL|EKIM|KASIM|ARALIK)\D{0,3}(20\d\d)", fold(dosya))
    return f"{m[2]}-{AYLAR[m[1]]:02d}" if m else None


def turkis_ayristir(metin):
    t = re.sub(r"\s+", " ", fold(metin))
    v = {}
    if m := re.search(r"ACLIK SINIRI\)?\s*([\d.]+)\s*TL", t):
        v["Açlık Sınırı"] = ("TL", sayi(m[1]))
    if m := re.search(r"YOKSULLUK SINIRI\)?\s*(?:[^\d]{0,60}?)([\d.]{5,})\s*TL", t):
        v["Yoksulluk Sınırı"] = ("TL", sayi(m[1]))
    if m := re.search(r"MUTFAK ENFLASYONU AYLIK %\s*(-?[\d,]+) ON IKI AYLIK %\s*(-?[\d,]+)", t):
        v["TÜRK-İŞ mutfak enflasyonu (aylık)"] = ("%", sayi(m[1]))
        v["TÜRK-İŞ mutfak enflasyonu (12 aylık)"] = ("%", sayi(m[2]))
    return v


def kosgeb_ayristir(metin):
    """Tablo 2/3: satır = 'Etiket önceki_yıl bu_yıl değişim%'. İkinci sayı içinde bulunulan yıl."""
    v, bolum = {}, None
    for satir in metin.splitlines():
        s = fold(satir).strip()
        if s.startswith("KURULAN"):
            bolum = "Kurulan"
        elif s.startswith("KAPANAN"):
            bolum = "Kapanan"
        elif s.startswith("TASFIYE"):
            bolum = None
        for etiket, ad in (("SIRKET", "şirket"), ("KOOPERATIF", "kooperatif"),
                           ("GERCEK KISI TICARI ISLETMESI", "gerçek kişi ticari işletmesi")):
            if bolum and s.startswith(etiket) and (m := re.findall(r"-?\d[\d.]*(?:,\d+)?", s[len(etiket):])):
                if len(m) >= 2 and f"{bolum} {ad}" not in v:
                    v[f"{bolum} {ad} (TOBB)"] = ("Adet", sayi(m[1]))
        for etiket, ad in (("SICIL TERKIN", "Esnaf sicil terkin"), ("MESLEK TERKIN", "Esnaf meslek terkin")):
            if s.startswith(etiket) and (m := re.findall(r"-?\d[\d.]*(?:,\d+)?", s[len(etiket):])) and len(m) >= 2 and ad not in v:
                v[ad] = ("Adet", sayi(m[1]))
    return v


def pdf_metni(yol):
    from pypdf import PdfReader
    return "\n".join((p.extract_text() or "") for p in PdfReader(str(yol)).pages)


def pdf_modulu(args):
    seri = {}
    if not PDF_DIR.exists():
        print(f"PDF: {PDF_DIR}/ klasörü yok, atlandı")
        return []
    for yol in sorted(PDF_DIR.glob("*.pdf")):
        metin = pdf_metni(yol)
        f = fold(yol.name)
        if "ACLIK" in f or "TURK-IS" in f or "TURK_IS" in f:
            kaynak, v = "Türk-İş", turkis_ayristir(metin)
        elif "KURULAN" in f or "KOSGEB" in f:
            kaynak, v = "KOSGEB (TOBB/TESK)", kosgeb_ayristir(metin)
        else:
            print(f"PDF {yol.name}: tür anlaşılamadı, atlandı")
            continue
        donem = donem_bul(metin, yol.name)
        print(f"PDF {yol.name}: dönem={donem}, bulunan={len(v)} -> {', '.join(f'{k}={x[1]}' for k, x in v.items()) or 'HİÇBİR ŞEY'}")
        if not donem:
            continue
        for ad, (birim, deger) in v.items():
            s = seri.setdefault(ad, dict(id=f"pdf-{fold(ad)[:30]}", g="PDF raporlar", n=ad, u=birim, f="Aylık", src=kaynak, p={}))
            s["p"][donem] = deger
    for s in seri.values():
        s["p"] = sorted(s["p"].items())
    return list(seri.values())


# ---------------------------------------------------------------- BDDK (canlı çekim + Excel yedek)
BDDK_DIR = Path("bddk")
BDDK_ONBELLEK = Path("bddk_onbellek")
BDDK_AYLIK = "https://www.bddk.org.tr/BultenAylik/"
BDDK_HAFTALIK = "https://www.bddk.org.tr/BultenHaftalik/"
BDDK_TABLO_NO = {"KARZARAR": 2, "TUKETICI": 4, "KOBI": 6}  # aylık bülten sekme numaraları
# tür -> [(satır no, seri adı, sütun başlığı)]; başlık None ise "Toplam" sütunu alınır
BDDK_ISTEK = {
    "TUKETICI": [(1, "Tüketici kredileri", None), (9, "Bireysel kredi kartları", None),
                 (13, "Takipteki tüketici kredileri", None), (17, "Takipteki bireysel kredi kartları", None),
                 (18, "Takipteki tüketici kredileri ve kredi kartları toplamı", None)],
    "KOBI": [(1, "KOBİ nakdi kredileri", "TOPLAM NAKDI KREDILER"), (1, "Takipteki KOBİ kredileri", "TOPLAM TAKIPTEKI KREDILER")],
    "KARZARAR": [(2, "Bankaların tüketici kredi faiz gelirleri", None), (3, "Bankaların kredi kartı faiz gelirleri", None)],
}
BDDK_BIRIKIMLI = {"KARZARAR"}  # Kar-Zarar yıl içi birikimli; aylığı fark alınarak çıkarılır
# haftalık bülten: sekme id -> [(satır kodu, seri adı)]  (son sütun TOPLAM alınır, birim milyon TL)
BDDK_HAFTALIK_ISTEK = {
    289: [("1.0.1", "Toplam krediler"), ("1.0.2", "Tüketici kredileri ve bireysel kredi kartları"), ("1.0.11", "KOBİ kredileri")],
    290: [("2.0.1", "Takipteki alacaklar"), ("2.0.9", "Takipteki tüketici kredileri ve bireysel kredi kartları"),
          ("2.0.4", "Takipteki KOBİ kredileri")],
}


def bddk_ayristir(tur, baslik, satirlar):
    """baslik: sütun adları; satirlar: [taraf, no, ad, ...değerler] listeleri (Excel ve JSON için ortak)."""
    sonuc = {}
    for no, ad, bas in BDDK_ISTEK[tur]:
        for r in satirlar:
            if r[0] != "Sektör" or r[1] != no:
                continue
            if bas:
                idx = next((i for i, h in enumerate(baslik) if fold(str(h or "")) == bas), None)
            else:
                idx = max(i for i, v in enumerate(r) if isinstance(v, (int, float)))
            if idx is not None and idx < len(r) and isinstance(r[idx], (int, float)):
                sonuc[ad] = float(r[idx])
            break
    return sonuc


def bddk_tur_donem(baslik_metni):
    metin = fold(str(baslik_metni or ""))
    tur = "TUKETICI" if metin.startswith("TUKETICI KREDILERI") else "KOBI" if metin.startswith("KOBI") \
        else "KARZARAR" if metin.startswith("KAR") else None
    m = re.search(r"DONEM:\s*(\d{4})/(\d{1,2})", metin)
    return (tur, f"{m[1]}-{int(m[2]):02d}") if tur and m else (None, None)


def bddk_excel_kayitlari():
    """bddk/ klasöründeki Excel dışa aktarımları -> [(tür, dönem, {ad: değer})]"""
    if not BDDK_DIR.exists():
        return []
    import openpyxl
    out = []
    for yol in sorted(BDDK_DIR.glob("*.xlsx")):
        rows = [list(r) for r in openpyxl.load_workbook(yol, data_only=True).worksheets[0].iter_rows(values_only=True)]
        tur, donem = bddk_tur_donem(rows[0][2] if rows and len(rows[0]) > 2 else "")
        if not tur:
            print(f"BDDK {yol.name}: tür veya dönem anlaşılamadı, atlandı")
            continue
        out.append((tur, donem, bddk_ayristir(tur, rows[0], rows[1:])))
    return out


def ay_listesi(baslangic):
    y, m = map(int, baslangic.split("-"))
    bugun = date.today()
    while (y, m) <= (bugun.year, bugun.month):
        yield y, m
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)


def bddk_aylik_canli(oturum, baslangic):
    BDDK_ONBELLEK.mkdir(exist_ok=True)
    oturum.get(BDDK_AYLIK, timeout=60)
    bugun = date.today()
    out = []
    for y, m in ay_listesi(baslangic):
        taze = (bugun.year * 12 + bugun.month) - (y * 12 + m) <= 2  # son 2 ay her seferinde yeniden çekilir
        for tur, tablo in BDDK_TABLO_NO.items():
            onb = BDDK_ONBELLEK / f"aylik_{tablo}_{y}-{m:02d}.json"
            if onb.exists() and not taze:
                metin = onb.read_text(encoding="utf-8")
            else:
                r = oturum.post(BDDK_AYLIK + "tr/Home/BasitRaporGetir",
                                data=dict(tabloNo=tablo, yil=y, ay=m, paraBirimi="TL", taraf=10001),
                                headers={"X-Requested-With": "XMLHttpRequest", "Referer": BDDK_AYLIK}, timeout=60)
                metin = r.text
                time.sleep(0.4)
            try:
                j = json.loads(metin).get("Json") or {}
                rows = [x["cell"] for x in j["data"]["rows"]]
            except Exception:
                continue  # henüz yayımlanmamış dönem
            t, donem = bddk_tur_donem(j.get("caption"))
            if t != tur or donem != f"{y}-{m:02d}":
                continue
            onb.write_text(metin, encoding="utf-8")
            out.append((tur, donem, bddk_ayristir(tur, j["colNames"], rows)))
    return out


AYAD = {"OCAK": 1, "SUBAT": 2, "MART": 3, "NISAN": 4, "MAYIS": 5, "HAZIRAN": 6, "TEMMUZ": 7, "AGUSTOS": 8,
        "EYLUL": 9, "EKIM": 10, "KASIM": 11, "ARALIK": 12}


def bddk_haftalik_tablo(html_metni, istek):
    import html as _h
    s = html_metni[html_metni.index('id="Tablo"'):]
    s = s[:s.index("</table>")]
    kod_deger = {}
    for m in re.finditer(r'<tr class="satir".*?</tr>', s, re.S):
        r = m.group(0)
        kod = re.search(r"ShowModalGraph\('([^']+)'", r)
        vals = re.findall(r'class="sutun solaYasla"[^>]*>\s*([^<]*)<', r)
        if kod and vals:
            kod_deger[kod[1]] = sayi(_h.unescape(vals[-1]).strip())
    return {ad: kod_deger[k] for k, ad in istek if k in kod_deger}


def bddk_haftalik_canli(oturum, baslangic):
    r = oturum.get(BDDK_HAFTALIK, timeout=60)
    tok = re.search(r'name="__RequestVerificationToken" type="hidden" value="([^"]+)"', r.text)
    if not tok:
        raise RuntimeError("haftalık bültende doğrulama kodu bulunamadı")
    tok = tok[1]
    donemler = []
    for m in re.finditer(r'<option value="(\d+)" class="Yil-(\d{4}) YilDonem"[^>]*>\s*([^</]+)/(\d+)', r.text):
        import html as _h
        ay = AYAD.get(fold(_h.unescape(m[3]).strip()))
        if ay:
            donemler.append((int(m[1]), date(int(m[2]), ay, int(m[4]))))
    by, bm = map(int, baslangic.split("-"))
    donemler = sorted(d for d in donemler if d[1] >= date(by, bm, 1))
    BDDK_ONBELLEK.mkdir(exist_ok=True)
    out, son = [], donemler[-3:]
    for did, tarih in donemler:
        onb = BDDK_ONBELLEK / f"haftalik_{did}.json"
        if onb.exists() and (did, tarih) not in son:
            v = json.loads(onb.read_text(encoding="utf-8"))
        else:
            oturum.post(BDDK_HAFTALIK + "tr/Home/DonemDegistir",
                        data={"__RequestVerificationToken": tok, "yil": tarih.year, "donemId": did, "para": "TL"}, timeout=60)
            v = {}
            for tablo, istek in BDDK_HAFTALIK_ISTEK.items():
                h = oturum.post(BDDK_HAFTALIK, data={"__RequestVerificationToken": tok, "tabloId": tablo}, timeout=60).text
                if f"{tarih.day} " not in h[h.find("Tarih:"):h.find("Tarih:") + 120] and "Tarih:" in h:
                    print(f"  uyarı: haftalık dönem {did} beklenen tarihle ({tarih}) eşleşmedi")
                v.update(bddk_haftalik_tablo(h, istek))
            onb.write_text(json.dumps(v, ensure_ascii=False), encoding="utf-8")
            time.sleep(0.4)
        out.append((tarih.isoformat(), v))
    return out


def bddk_seri_olustur(aylik, haftalik):
    seri = {}
    for tur, donem, v in aylik:
        for ad, deger in v.items():
            ad2 = ad + (" (yıl içi birikimli)" if tur in BDDK_BIRIKIMLI else "")
            s = seri.setdefault(ad2, dict(id=f"bddk-{len(seri)}", g="Banka ve Finans", n=ad2, u="Milyon TL", f="Aylık",
                                          src="BDDK Aylık Bülten", p={}, _b=tur in BDDK_BIRIKIMLI, _ad=ad))
            s["p"][donem] = deger
    for s in list(seri.values()):
        b, ad = s.pop("_b"), s.pop("_ad")
        if b:
            aylik_d = {}
            for d, x in s["p"].items():
                onceki = f"{d[:4]}-{int(d[5:]) - 1:02d}"
                if d[5:] == "01":
                    aylik_d[d] = x
                elif onceki in s["p"]:
                    aylik_d[d] = round(x - s["p"][onceki], 3)  # önceki ay yoksa hesaplanamaz
            seri[ad + " (aylık)"] = dict(id=s["id"] + "-a", g=s["g"], n=ad + " (aylık)", u=s["u"], f="Aylık",
                                         src=s["src"] + ", birikimliden fark", p=sorted(aylik_d.items()))
    for tarih, v in haftalik:
        for ad, deger in v.items():
            s = seri.setdefault(ad + " (haftalık)", dict(id=f"bddk-h{len(seri)}", g="Para, Kredi, Borç", n=ad + " (haftalık)",
                                                         u="Milyon TL", f="Haftalık", src="BDDK Haftalık Bülten", p={}))
            s["p"][tarih] = deger
    for s in seri.values():
        if isinstance(s["p"], dict):
            s["p"] = sorted(s["p"].items())
    return [s for s in seri.values() if s["p"]]  # boş seri (ör. tek ayda aylık fark) çıkmaz



def bddk_eksik_ara_sertifika(host, port=443, taban=None):
    """Sunucu ara sertifikayı göndermiyorsa, yaprak sertifikadaki "CA Issuers" (AIA) adresinden
    ara sertifikayı indirir ve güvenilen kök listesiyle birleştirip dosya yolunu döndürür.
    Doğrulama kapatılmaz: zincir yine güvenilen köke kadar doğrulanır."""
    import ssl, tempfile, requests, certifi
    from cryptography import x509
    from cryptography.x509.oid import ExtensionOID, AuthorityInformationAccessOID
    from cryptography.hazmat.primitives import serialization, hashes
    pem = ssl.get_server_certificate((host, port))  # yalnızca herkese açık sertifikayı okur
    cert = x509.load_pem_x509_certificate(pem.encode())
    ekler = []
    for _ in range(4):
        try:
            aia = cert.extensions.get_extension_for_oid(ExtensionOID.AUTHORITY_INFORMATION_ACCESS).value
        except x509.ExtensionNotFound:
            break
        adres = next((d.access_location.value for d in aia
                      if d.access_method == AuthorityInformationAccessOID.CA_ISSUERS), None)
        if not adres:
            break
        ham = requests.get(adres, timeout=30).content
        try:
            cert = x509.load_der_x509_certificate(ham)
        except ValueError:
            cert = x509.load_pem_x509_certificate(ham)
        ekler.append(cert.public_bytes(serialization.Encoding.PEM).decode())
        if cert.issuer == cert.subject:
            break
    if not ekler:
        return None
    with open(taban or certifi.where(), encoding="utf-8") as f:
        kok = f.read()
    # Güvenlik: indirilen zincir, güvenilen kök listesindeki bir köke imza zinciriyle bağlanmalı.
    # Aksi halde sunucunun gösterdiği adres sahte bir sertifika yedirmek için kullanılabilirdi.
    zincir = [x509.load_pem_x509_certificate(e.encode()) for e in ekler]
    kokler = [x509.load_pem_x509_certificate(b.encode()) for b in
              re.findall(r"-----BEGIN CERTIFICATE-----.*?-----END CERTIFICATE-----", kok, re.S)]
    try:
        onceki = x509.load_pem_x509_certificate(pem.encode())
        for c in zincir:
            onceki.verify_directly_issued_by(c)
            onceki = c
    except Exception:
        return None
    if not any(onceki.fingerprint(hashes.SHA256()) == k.fingerprint(hashes.SHA256()) for k in kokler):
        baglandi = False
        for k in kokler:
            if k.subject == onceki.issuer:
                try:
                    onceki.verify_directly_issued_by(k)
                    baglandi = True
                    break
                except Exception:
                    continue
        if not baglandi:
            return None
    yol = Path(tempfile.gettempdir()) / "bddk_ca_paketi.pem"
    yol.write_text(kok + "\n" + "\n".join(ekler), encoding="utf-8")
    return str(yol)


def bddk_ssl_ayarla(oturum):
    """Önce normal doğrulamayla dener. BDDK ara sertifikayı göndermediği için GitHub Actions gibi
    ortamlarda hata alınabiliyor; bu durumda eksik ara sertifika indirilip doğrulama açık kalarak denenir."""
    import requests
    try:
        oturum.get(BDDK_AYLIK, timeout=60)
        return
    except requests.exceptions.SSLError:
        print("BDDK: sertifika zinciri eksik, ara sertifika indiriliyor (doğrulama açık kalıyor).")
    yol = bddk_eksik_ara_sertifika("www.bddk.org.tr")
    if not yol:
        raise SystemExit("BDDK sertifika zinciri tamamlanamadı.")
    oturum.verify = yol
    oturum.get(BDDK_AYLIK, timeout=60)
    print("BDDK: zincir tamamlandı.")

def bddk_modulu(args):
    aylik, haftalik = [], []
    try:
        import requests
        oturum = requests.Session()
        oturum.headers["User-Agent"] = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/159.0 Safari/537.36"
        bddk_ssl_ayarla(oturum)
        aylik = bddk_aylik_canli(oturum, args.bddk_baslangic)
        print(f"BDDK aylık: {len(aylik)} tablo/dönem")
        haftalik = bddk_haftalik_canli(oturum, args.bddk_baslangic)
        print(f"BDDK haftalık: {len(haftalik)} hafta")
    except Exception as e:
        print(f"BDDK canlı çekim hatası: {e}")
    if not aylik:  # canlı çekim çalışmadıysa bddk/ klasöründeki Excel'lere dön
        aylik = bddk_excel_kayitlari()
        print(f"BDDK Excel yedeği: {len(aylik)} dosya")
    return bddk_seri_olustur(aylik, haftalik)


# ---------------------------------------------------------------- BDDK: tüm sekmeler (aylık 17, haftalık 9)
BDDK_AYLIK_SEKMELER = {1: "Bilanço", 2: "Kar Zarar", 3: "Krediler", 4: "Tüketici Kredileri", 5: "Sektörel Kredi Dağılımı",
                       6: "KOBİ Kredileri", 7: "Sendikasyon Sekürizasyon Kredileri", 8: "Menkul Kıymetler",
                       9: "Mevduat Türler İtibarıyla", 10: "Mevduat Vade İtibarıyla", 11: "Likidite Durumu",
                       12: "Sermaye Yeterliliği", 13: "Yabancı Para Pozisyonu", 14: "Bilanço Dışı İşlemler",
                       15: "Rasyolar", 16: "Diğer Bilgiler", 17: "Yurt Dışı Şube Rasyoları"}
BDDK_HAFTALIK_SEKMELER = {289: "Krediler", 290: "Takipteki Alacaklar", 291: "Menkul Değerler", 292: "Mevduat",
                          293: "Diğer Bilanço Kalemleri", 294: "Bilanço Dışı İşlemler",
                          295: "Bankalarda Saklanan Menkul Değerler - 1", 296: "Bankalarda Saklanan Menkul Değerler - 2",
                          297: "Yabancı Para Pozisyonu"}


def bddk_aylik_tum_satirlar(j):
    """JSON yanıtı -> (birim, [(sıra, ad, kolon, değer, birim)]). Hücre düzeni: taraf, sıra, ad, font, değerler..."""
    m = re.search(r"\(([^)]*)\)", j.get("caption") or "")
    birim = m[1].strip() if m else ""
    out = []
    for x in j["data"]["rows"]:
        c = x["cell"]
        for i in range(4, len(c)):
            if i >= len(j["colNames"]):
                break
            v = c[i]
            if isinstance(v, str):  # Rasyolar gibi sekmelerde sayılar metin ("12,5") gelebilir
                try:
                    v = sayi(v)
                except ValueError:
                    continue
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                ad_ = str(c[2]).strip()
                kol_ = str(j["colNames"][i]).strip()
                bu = birim
                if not bu:  # Rasyolar gibi sekmelerde birim başlıkta değil, etiketin sonunda: "... (%)", "(Bin TL)"
                    mm = re.search(r"\(([^()]*)\)\s*$", ad_)
                    bu = mm[1].strip() if mm and mm[1].strip() in ("%", "Bin TL", "Kişi", "Gün", "Adet", "Milyon TL") \
                        else ("%" if kol_ == "Rasyo" else kol_)
                out.append((c[1], ad_, kol_, float(v), bu))
    return birim, out


def bddk_haftalik_tum_tablo(html_metni):
    """HTML -> (tablo başlığı, [(kod, etiket, {kolon: değer})])"""
    import html as _h
    if 'id="Tablo"' not in html_metni:
        return "", []
    s = html_metni[html_metni.index('id="Tablo"'):]
    s = s[:s.index("</table>")]
    ths = [re.sub(r"\s+", " ", _h.unescape(re.sub(r"<[^>]+>", "", t))).strip() for t in re.findall(r"<th[^>]*>(.*?)</th>", s, re.S)]
    baslik = ths[1] if len(ths) > 1 else ""
    satirlar = []
    for m in re.finditer(r'<tr class="satir".*?</tr>', s, re.S):
        r = m.group(0)
        kod = re.search(r"ShowModalGraph\('([^']+)'", r)
        et = re.search(r'<td class="ortala">(.*?)</td>', r, re.S)
        if not kod or not et:
            continue
        label = re.sub(r"\s+", " ", _h.unescape(re.sub(r"<[^>]+>", "", et[1])).replace("\xa0", " ")).strip()
        vals = {}
        for kol, ham in re.findall(r'<td data-label="([^"]*)"[^>]*class="sutun[^"]*"[^>]*>\s*([^<]*)<', r):
            try:
                vals[_h.unescape(kol).strip()] = sayi(_h.unescape(ham).strip())
            except ValueError:
                pass
        if vals:
            satirlar.append((kod[1], label, vals))
    return baslik, satirlar


def bddk_tum_modulu(args):
    import requests
    BDDK_ONBELLEK.mkdir(exist_ok=True)
    o = requests.Session()
    o.headers["User-Agent"] = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/159.0 Safari/537.36"
    bddk_ssl_ayarla(o)
    seri = {}

    def ekle(id_, g, n, u, f, src, nokta, deger):
        s = seri.setdefault(id_, dict(id=id_, g=g, n=n, u=u, f=f, src=src, p={}))
        s["p"][nokta] = deger

    # --- aylık
    o.get(BDDK_AYLIK, timeout=60)
    bugun = date.today()
    gecerli_aylar = set()  # başlığında "Dönem:" yazan sekmelerle doğrulanmış aylar
    for y, m in ay_listesi(args.bddk_baslangic):
        taze = (bugun.year * 12 + bugun.month) - (y * 12 + m) <= 2
        durum = []
        for tablo, ad in BDDK_AYLIK_SEKMELER.items():
            onb = BDDK_ONBELLEK / f"aylik_{tablo}_{y}-{m:02d}.json"
            if onb.exists() and not taze:
                metin = onb.read_text(encoding="utf-8")
            else:
                try:
                    metin = o.post(BDDK_AYLIK + "tr/Home/BasitRaporGetir",
                                   data=dict(tabloNo=tablo, yil=y, ay=m, paraBirimi="TL", taraf=10001),
                                   headers={"X-Requested-With": "XMLHttpRequest", "Referer": BDDK_AYLIK}, timeout=60).text
                except Exception as e:
                    durum.append(f"{tablo}:HATA"); continue
                time.sleep(0.4)
            try:
                j = json.loads(metin)["Json"]
                birim, satirlar = bddk_aylik_tum_satirlar(j)
            except Exception:
                durum.append(f"{tablo}:yok")
                if m == 10:
                    (BDDK_ONBELLEK / f"yok_aylik_{tablo}_{y}-{m:02d}.txt").write_text(metin[:20000], encoding="utf-8")
                continue
            baslik_f = fold(j.get("caption") or "")
            donem_var = "DONEM:" in baslik_f
            donem_ok = bool(re.search(rf"DONEM:\s*{y}/{m}\b", baslik_f)) if donem_var else (y, m) in gecerli_aylar
            if donem_ok and donem_var:
                gecerli_aylar.add((y, m))
            if not satirlar or not donem_ok:
                durum.append(f"{tablo}:yok")
                if m == 10 or (y, m) == (bugun.year, bugun.month - 1):  # tanı için ham yanıtı sakla
                    (BDDK_ONBELLEK / f"yok_aylik_{tablo}_{y}-{m:02d}.txt").write_text(metin[:20000], encoding="utf-8")
                continue
            onb.write_text(metin, encoding="utf-8")
            for sira, ad2, kol, deger, bu in satirlar:
                ekle(f"bddka-{tablo}-{sira}-{kol}", f"BDDK Aylık › {ad}", f"{ad2} [{kol}]", bu, "Aylık",
                     "BDDK Aylık Bülten", f"{y}-{m:02d}", deger)
            durum.append(f"{tablo}:{len(satirlar)}")
        print(f"aylık {y}-{m:02d}: " + " ".join(durum))

    # --- haftalık
    r = o.get(BDDK_HAFTALIK, timeout=60)
    tok = re.search(r'name="__RequestVerificationToken" type="hidden" value="([^"]+)"', r.text)
    if tok:
        import html as _h
        tok = tok[1]
        donemler = []
        for m in re.finditer(r'<option value="(\d+)" class="Yil-(\d{4}) YilDonem"[^>]*>\s*([^</]+)/(\d+)', r.text):
            ay = AYAD.get(fold(_h.unescape(m[3]).strip()))
            if ay:
                donemler.append((int(m[1]), date(int(m[2]), ay, int(m[4]))))
        by, bm = map(int, args.bddk_baslangic.split("-"))
        donemler = sorted(d for d in donemler if d[1] >= date(by, bm, 1))
        son = donemler[-3:]
        for did, tarih in donemler:
            onb = BDDK_ONBELLEK / f"haftalik_tum_{did}.json"
            if onb.exists() and (did, tarih) not in son:
                veri = json.loads(onb.read_text(encoding="utf-8"))
            else:
                o.post(BDDK_HAFTALIK + "tr/Home/DonemDegistir",
                       data={"__RequestVerificationToken": tok, "yil": tarih.year, "donemId": did, "para": "TL"}, timeout=60)
                veri = {}
                for tablo in BDDK_HAFTALIK_SEKMELER:
                    try:
                        h = o.post(BDDK_HAFTALIK, data={"__RequestVerificationToken": tok, "tabloId": tablo}, timeout=60).text
                        veri[str(tablo)] = bddk_haftalik_tum_tablo(h)
                    except Exception:
                        veri[str(tablo)] = ["", []]
                    time.sleep(0.3)
                onb.write_text(json.dumps(veri, ensure_ascii=False), encoding="utf-8")
            n = 0
            for tablo, (baslik, satirlar) in veri.items():
                for kod, et, vals in satirlar:
                    for kol, deger in vals.items():
                        ekle(f"bddkh-{kod}-{kol}", f"BDDK Haftalık › {BDDK_HAFTALIK_SEKMELER[int(tablo)]}", f"{et} [{kol}]",
                             "Milyon TL", "Haftalık", "BDDK Haftalık Bülten", tarih.isoformat(), deger)
                        n += 1
            print(f"haftalık {tarih}: {n} değer")
    else:
        print("haftalık: doğrulama kodu bulunamadı")
    for s in seri.values():
        s["p"] = sorted(s["p"].items())
    print(f"BDDK tüm sekmeler: {len(seri)} seri")
    return list(seri.values())


# ---------------------------------------------------------------- Elle veri
def manuel_modulu(args):
    """manuel_veri.csv sütunları: grup;gosterge;birim;siklik;donem;deger;kaynak"""
    if not MANUEL.exists():
        return []
    seri = {}
    with open(MANUEL, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f, delimiter=";"):
            if not r.get("deger", "").strip():
                continue
            s = seri.setdefault(r["gosterge"], dict(id=f"manuel-{len(seri)}", g=r["grup"], n=r["gosterge"], u=r["birim"],
                                                     f=r["siklik"], src=r.get("kaynak") or "Elle giriş", p={}))
            s["p"][r["donem"]] = sayi(r["deger"])
    for s in seri.values():
        s["p"] = sorted(s["p"].items())
    print(f"Elle veri: {len(seri)} gösterge")
    return list(seri.values())


# ---------------------------------------------------------------- Uluslararası kıyaslama
ULKELER = {"TUR": "Türkiye", "DEU": "Almanya", "USA": "ABD", "CHN": "Çin", "BRA": "Brezilya", "IND": "Hindistan",
           "POL": "Polonya", "MEX": "Meksika", "ZAF": "Güney Afrika", "IDN": "Endonezya", "HUN": "Macaristan",
           "ROU": "Romanya", "KOR": "Güney Kore"}
# (kod, konu adı, birim) — Dünya Bankası WDI, yıllık
ULKE_GOSTERGE = [
    ("NY.GDP.MKTP.KD.ZG", "Büyüme (GSYH, reel yıllık değişim)", "%"),
    ("FP.CPI.TOTL.ZG", "Enflasyon (TÜFE, yıllık ortalama)", "%"),
    ("SL.UEM.TOTL.ZS", "İşsizlik oranı (ILO tahmini)", "%"),
    ("SL.TLF.CACT.ZS", "İşgücüne katılma oranı (15+, ILO tahmini)", "%"),
    ("NY.GDP.PCAP.CD", "Kişi başı GSYH (cari $)", "$"),
    ("BN.CAB.XOKA.GD.ZS", "Cari işlemler dengesi (% GSYH)", "%"),
    ("NE.TRD.GNFS.ZS", "Dış ticaret hacmi (% GSYH)", "%"),
    ("FI.RES.TOTL.CD", "Toplam rezervler, altın hariç (cari $)", "$"),
    ("GC.DOD.TOTL.GD.ZS", "Merkezi yönetim borcu (% GSYH)", "%"),
    ("GC.NLD.TOTL.GD.ZS", "Merkezi yönetim net borç verme/alma (% GSYH)", "%"),
]


# ---------------------------------------------------------------- UYAP adalet istatistikleri (tüm tablolar)
UYAP_RAPOR = "https://istatistikler.uyap.gov.tr/vatandas_giris/tr/{g:02d}_{a:02d}_{y}/rapor.html"
UYAP_ONBELLEK = Path("uyap_onbellek.json")
UYAP_ORNEK = Path("uyap_ornek.html")  # en son okunan sayfa, yapı değişirse incelemek için
UYAP_ICRA = "icra dairelerindeki icra (esas) ve iflas dosya sayilari"
UYAP_AD = "İcra Dairelerindeki İcra (Esas) ve İflas Dosya Sayıları"
UYAP_ICRA_GRUP = "Esnaf, Şirket ve İcra İstatistikleri"
UYAP_GRUP = "Adalet İstatistikleri (UYAP)"
_SAYI = re.compile(r"^-?\d{1,3}(?:\.\d{3})+$|^-?\d+$|^-?\d+,\d+$")


def _uyap_sayi(s):
    s = s.strip().replace("\xa0", " ").strip()
    if not _SAYI.match(s):
        return None
    return float(s.replace(".", "").replace(",", ".")) if "," in s else int(s.replace(".", ""))


def uyap_tablolari_oku(html_metni):
    """Sayfadaki her tabloyu okur. Sayfa iç içe tablolardan oluşur: bölüm başlığı, iç tablonun içinde bulunduğu
    üst tablonun bir önceki hücresidir. <style>/<script> içeriği yok sayılır."""
    from html.parser import HTMLParser

    class P(HTMLParser):
        def __init__(s):
            super().__init__(convert_charrefs=True)
            s.yigin, s.tablolar, s.atla = [], [], 0
        def handle_starttag(s, tag, a):
            if tag in ("style", "script", "title"):
                s.atla += 1
            elif tag == "table":
                ust = s.yigin[-1]["son_hucre"] if s.yigin else ""
                s.yigin.append(dict(baslik=ust, satirlar=[], satir=None, hucre=None, son_hucre=""))
            elif s.yigin and tag == "tr":
                s.yigin[-1]["satir"] = []
            elif s.yigin and tag in ("td", "th"):
                s.yigin[-1]["hucre"] = []
        def handle_endtag(s, tag):
            if tag in ("style", "script", "title"):
                s.atla = max(0, s.atla - 1)
                return
            if not s.yigin:
                return
            T = s.yigin[-1]
            if tag in ("td", "th") and T["hucre"] is not None:
                metin = re.sub(r"\s+", " ", "".join(T["hucre"])).strip()
                if T["satir"] is not None:
                    T["satir"].append(metin)
                if metin:
                    T["son_hucre"] = metin
                T["hucre"] = None
            elif tag == "tr" and T["satir"] is not None:
                if any(T["satir"]):
                    T["satirlar"].append(T["satir"])
                T["satir"] = None
            elif tag == "table":
                s.tablolar.append(s.yigin.pop())
        def handle_data(s, d):
            if not s.atla and s.yigin and s.yigin[-1]["hucre"] is not None:
                s.yigin[-1]["hucre"].append(d)

    p = P()
    p.feed(html_metni)
    cikti = []
    for T in p.tablolar:
        baslik = re.sub(r"^\d{1,2}\.\d{1,2}\.\d{4}\s*", "", T["baslik"]).strip() or "Diğer"
        sutun = None
        for satir in T["satirlar"]:
            sayilar = [_uyap_sayi(h) for h in satir[1:]]
            if any(x is not None for x in sayilar) and satir[0] and _uyap_sayi(satir[0]) is None:
                degerler = {}
                kay = 1 if (sutun and len(sutun) >= len(satir)) else 0
                for i, v in enumerate(sayilar):
                    if v is None:
                        continue
                    j = i + kay
                    ad = sutun[j] if sutun and j < len(sutun) and sutun[j] else f"Sütun {i + 1}"
                    degerler[ad] = v
                if degerler:
                    cikti.append(dict(bolum=baslik, etiket=satir[0], deger=degerler))
            elif not any(_uyap_sayi(h) is not None for h in satir):
                sutun = satir  # başlık satırı
    return cikti


def _uyap_sutun_turu(sutun):
    """Sütunun aylık seriye uygun olup olmadığını söyler: 'birikimli' (yıl içi), 'stok' (ay sonu) ya da None."""
    k = fold(sutun).lower()
    if k.startswith("gunluk"):
        return None  # tek günün değeri
    if "derdest" in k or "toplam" in k or "mevcut" in k:
        return "stok"
    if "yil" in k:
        return "birikimli"
    return None


def uyap_rapor_ayristir(html_metni):
    """Sayfadaki tüm tabloları okur. Sonuç {anahtar: sayı}; anahtar 'bölüm || satır || sütun'.
    İcra tablosu sağlamlık kontrolünden geçmezse sayfa reddedilir."""
    sonuc, icra_var = {}, False
    for s in uyap_tablolari_oku(html_metni):
        for sutun, v in s["deger"].items():
            if _uyap_sutun_turu(sutun) and s["etiket"].strip():
                sonuc[f"{s['bolum']} || {s['etiket']} || {sutun}"] = v
        if fold(s["etiket"]).lower() == UYAP_ICRA:
            d = {fold(k).lower(): v for k, v in s["deger"].items()}
            gelen = next((v for k, v in d.items() if "yil" in k and "gelen" in k), None)
            cikan = next((v for k, v in d.items() if "yil" in k and "cikan" in k), None)
            derdest = next((v for k, v in d.items() if "derdest" in k), None)
            if None in (gelen, cikan, derdest) or derdest < 100000 or gelen < 1:
                return None
            icra_var = True
    return sonuc if icra_var else None


def _uyap_getir(oturum, gun):
    import requests
    url = UYAP_RAPOR.format(g=gun.day, a=gun.month, y=gun.year)
    try:
        r = oturum.get(url, timeout=20)
    except requests.exceptions.SSLError:
        yol = bddk_eksik_ara_sertifika("istatistikler.uyap.gov.tr")  # doğrulama açık kalır
        if not yol:
            raise
        oturum.verify = yol
        r = oturum.get(url, timeout=20)
    if r.status_code != 200:
        return None
    for kod in ("utf-8", "cp1254"):
        try:
            metin = r.content.decode(kod)
        except UnicodeDecodeError:
            continue
        UYAP_ORNEK.write_text(metin, encoding="utf-8")
        return uyap_rapor_ayristir(metin)
    return None


def _uyap_seri_adi(anahtar):
    """(grup, ad, tür) üretir. İcra tablosu eski Excel adlarıyla eşleşir, böylece Excel'deki satırın yerini alır."""
    bolum, etiket, sutun = [x.strip() for x in anahtar.split("||")]
    k = fold(sutun).lower()
    tur = _uyap_sutun_turu(sutun) or "birikimli"
    if fold(etiket).lower() == UYAP_ICRA:
        if "yil" in k and "gelen" in k:
            return UYAP_ICRA_GRUP, f"{UYAP_AD} (Yıl İçinde Gelen/ Birikimli)", "birikimli"
        if "yil" in k and "cikan" in k:
            return UYAP_ICRA_GRUP, f"{UYAP_AD} (Yıl İçinde Çıkan/ Birikimli)", "birikimli"
        if "derdest" in k:
            return UYAP_ICRA_GRUP, f"{UYAP_AD} (Derdest, ay sonu)", "stok"
    if "derdest" in k:
        ek = "Derdest (ay sonu)"
    elif "toplam" in k or "mevcut" in k:
        ek = f"{sutun.strip().replace('I', 'ı').replace('İ', 'i').lower().capitalize()} (ay sonu)"
    else:
        ek = re.sub(r"(?i)^se[çc]ili y[ıi]l\s*", "Yıl içinde ", sutun.strip()).replace("Yıllık", "Yıl içi")
        ek = ek.replace("I", "ı").replace("İ", "i").lower().capitalize()
        ek = f"{ek} (birikimli)"
    return f"Adalet (UYAP) › {bolum}", f"{etiket} - {ek}", tur


def uyap_icra_modulu(args):
    """UYAP İstatistik Bilgi Sistemi'nin günlük raporlarından her ayın son gününe ait değerleri okur
    (sayfadaki tüm tablolar). Tamamlanmış aylar önbelleğe alınır."""
    import calendar, requests
    from datetime import timedelta
    baslangic = getattr(args, "icra_baslangic", "2024-01")
    by, bm = int(baslangic[:4]), int(baslangic[5:7])
    bugun = date.today()
    onbellek = json.loads(UYAP_ONBELLEK.read_text(encoding="utf-8")) if UYAP_ONBELLEK.exists() else {}
    if onbellek.get("_surum") != 3:  # ayrıştırıcı değişti, eski önbellek geçersiz
        onbellek = {"_surum": 3}
    oturum = requests.Session()
    oturum.headers["User-Agent"] = "makro-panel (kamu verisi okuma)"
    veri, hata, y, m = {}, [], by, bm
    bitis, ust_uste = time.time() + 300, 0  # en fazla 5 dakika, üst üste 3 ay başarısızsa dur
    while (y, m) <= (bugun.year, bugun.month):
        if time.time() > bitis or ust_uste >= 3:
            hata.append("UYAP: süre/hata sınırı, kalan aylar atlandı (önbellekteki aylar kullanıldı)")
            break
        anahtar = f"{y}-{m:02d}"
        ay_sonu = date(y, m, calendar.monthrange(y, m)[1])
        if ay_sonu >= bugun:  # ay henüz bitmedi
            break
        if isinstance(onbellek.get(anahtar), dict) and "v" in onbellek[anahtar]:
            veri[anahtar] = onbellek[anahtar]["v"]
        else:
            sonuc = None
            for geri in range(0, 4):  # rapor o gün yoksa en fazla 3 gün öncesine bak
                gun = ay_sonu - timedelta(days=geri)
                try:
                    sonuc = _uyap_getir(oturum, gun)
                except Exception as ex:
                    hata.append(f"{anahtar}: {str(ex)[:100]}")
                    break
                if sonuc:
                    onbellek[anahtar] = dict(tarih=gun.isoformat(), v=sonuc)
                    veri[anahtar] = sonuc
                    break
                time.sleep(0.5)
            ust_uste = 0 if sonuc else ust_uste + 1
            if not sonuc:
                hata.append(f"{anahtar}: rapor okunamadı")
            time.sleep(0.5)
        m += 1
        if m > 12:
            y, m = y + 1, 1
    if veri and not args.dene:
        UYAP_ONBELLEK.write_text(json.dumps(onbellek, ensure_ascii=False, indent=0), encoding="utf-8")
    aylar = sorted(veri)
    if not aylar:
        print(f"UYAP: veri yok, {len(hata)} hata", hata[:3])
        return []
    src = "UYAP İstatistik Bilgi Sistemi (Adalet Bakanlığı)"
    anahtarlar = sorted({k for a in aylar for k in veri[a]})
    cikti = []
    for i, k in enumerate(anahtarlar):
        grup, ad, tur = _uyap_seri_adi(k)
        nokta = [[a, veri[a][k]] for a in aylar if k in veri[a]]
        if len(nokta) < 1:
            continue
        kimlik = "uyap-" + re.sub(r"[^a-z0-9]+", "-", fold(ad).lower()).strip("-")[:90] + f"-{i}"
        cikti.append(dict(id=kimlik, g=grup, n=ad, u="Adet", f="Aylık", src=src, p=nokta))
        if tur == "birikimli":  # aylık fark: ocakta birikimli değerin kendisi
            fark, onceki = [], None
            for a, v in nokta:
                if a.endswith("-01"):
                    fark.append([a, v])
                elif onceki and onceki[0] == f"{a[:4]}-{int(a[5:7]) - 1:02d}":
                    fark.append([a, v - onceki[1]])
                onceki = (a, v)
            if fark:
                ad2 = ad.replace("(Yıl İçinde Gelen/ Birikimli)", "(Aylık Gelen)").replace("(Yıl İçinde Çıkan/ Birikimli)", "(Aylık Çıkan)")
                if ad2 == ad:
                    ad2 = ad.replace("(birikimli)", "(aylık)")
                cikti.append(dict(id=kimlik + "-aylik", g=grup, n=ad2, u="Adet", f="Aylık", src=src, p=fark))
    print(f"UYAP: {len(aylar)} ay ({aylar[0]} - {aylar[-1]}), {len(anahtarlar)} satır/sütun, {len(cikti)} seri, {len(hata)} hata")
    for h in hata[:5]:
        print("  hata:", h)
    return cikti


# ---------------------------------------------------------------- TÜİK SDMX (işgücü, kayıt dışı istihdam, ücretli çalışan)
TUIK_TOKEN_URL = "https://giris.tuik.gov.tr/realms/web/protocol/openid-connect/token"
TUIK_TABAN = "https://nsiws.tuik.gov.tr/rest/"
TUIK_ONBELLEK = Path("tuik_onbellek.json")  # akış başına son başarılı seriler + kod etiketleri
TUIK_AKISLAR = [  # (akış kimliği, grup, başlangıç dönemi)
    ("DF_ISGUCU_AYLIK_TAMAMLAYICI_GOSTERGE_C", "İşgücü ve işsizlik", "2014-01"),
    ("DF_ISGUCU_AYLIK_TEMEL_ISGUCU_C", "İşgücü ve işsizlik", "2014-01"),
    ("DF_ISGUCU_AYLIK_FIIL_CALISMA_SURE_C", "İşgücü ve işsizlik", "2014-01"),
    ("DF_ISGUCU_CEYREK_SGK_KAYIT_C", "İşgücü ve işsizlik", "2014-Q1"),
    ("DF_ISGUCU_CEYREK_SEKTOR_ISTIHDAM_C", "İşgücü ve işsizlik", "2014-Q1"),
    ("DF_UCRETLI_CALISAN_ISTATISTIKLERI_C", "İşgücü ve işsizlik", "2018-01"),
]
_TUIK_ATLA = {"STRUCTURE", "STRUCTURE_ID", "ACTION", "TIME_PERIOD", "OBS_VALUE", "UNIT_MEASURE", "OBS_STATUS", "DECIMAL",
              "TIME_FORMAT", "UNIT_MULT", "CONF_STATUS", "YAYIM_DONEMI", "INDICATOR", "FREQ"}
_XML_LANG = "{http://www.w3.org/XML/1998/namespace}lang"


def _tuik_token(oturum, anahtar):
    r = oturum.post(TUIK_TOKEN_URL, data={"grant_type": "password", "client_id": "nsi-ws-consumer", "api_key": anahtar}, timeout=30)
    if r.status_code != 200:
        raise RuntimeError(f"TÜİK token alınamadı (HTTP {r.status_code})")
    return r.json()["access_token"]


def _tuik_al(oturum, anahtar, yol, params=None, accept=None, deneme=2, zaman=90, bitis=None):
    """Yetkili GET. 401'de yeni token alır, zaman aşımı ve 5xx'te bekleyip tekrar dener. Yanıtı ya da None döndürür."""
    import requests
    token = _tuik_token(oturum, anahtar)
    for i in range(deneme):
        kalan = (bitis - time.time()) if bitis else zaman
        if kalan < 10:  # genel süre bitti
            return None
        baslik = {"Authorization": f"Bearer {token}"}
        if accept:
            baslik["Accept"] = accept
        try:
            r = oturum.get(TUIK_TABAN + yol, params=params, headers=baslik, timeout=(20, min(zaman, kalan)))
        except requests.exceptions.RequestException as ex:
            print(f"  TÜİK {yol[:45]}: {type(ex).__name__} (deneme {i + 1})")
            time.sleep(3)
            continue
        if r.status_code == 401:
            token = _tuik_token(oturum, anahtar)
            continue
        if r.status_code in (429, 500, 502, 503, 504):
            time.sleep(5)
            continue
        return r if r.status_code == 200 else None
    return None


def _tuik_yapi(xml_metni):
    """DSD boyut sırası ve kod listeleri: ({boyut: liste_kimliği}, {liste_kimliği: {kod: Türkçe ad}})."""
    import xml.etree.ElementTree as ET
    ad = lambda e: e.tag.split("}")[-1]
    kok = ET.fromstring(xml_metni)
    boyut, kodlar = {}, {}
    for e in kok.iter():
        if ad(e) == "Dimension" and e.attrib.get("id"):
            for x in e.iter():
                if ad(x) == "Enumeration":
                    for r in x:
                        boyut[e.attrib["id"]] = r.attrib.get("id")
        elif ad(e) == "Codelist" and e.attrib.get("id"):
            sozluk = {}
            for c in e:
                if ad(c) == "Code":
                    isim = {n.attrib.get(_XML_LANG, "?"): (n.text or "").strip() for n in c if ad(n) == "Name"}
                    sozluk[c.attrib.get("id", "")] = isim.get("tr") or isim.get("en") or ""
            kodlar[e.attrib["id"]] = sozluk
    return boyut, kodlar


def _tuik_donem(d):
    m = re.match(r"^(\d{4})-?Q(\d)$", d)
    if m:
        return f"{m.group(1)}-Ç{m.group(2)}", "Çeyreklik"
    m = re.match(r"^(\d{4})-M?(\d{2})$", d)
    if m:
        return f"{m.group(1)}-{m.group(2)}", "Aylık"
    if re.match(r"^\d{4}$", d):
        return d, "Yıllık"
    return None, None


def _tuik_birim(etiketler, varsayilan=""):
    bilinen = {"%": "%", "Bin Kişi": "Bin kişi", "Bin": "Bin", "Bin TL": "Bin TL", "Milyon TL": "Milyon TL"}
    for e in reversed(etiketler):
        m = re.search(r"\(([^)]*)\)\s*$", e)
        if m and m.group(1).strip() in bilinen:
            return bilinen[m.group(1).strip()]
        if "saat" in e.lower():
            return "Saat"
    return varsayilan


# Akış başına ayarlar: filtre(kod demeti) -> bool ve etiketten birim çıkmazsa varsayılan birim
TUIK_AYAR = {
    "DF_ISGUCU_CEYREK_SGK_KAYIT_C": dict(birim="Bin kişi"),
    "DF_ISGUCU_CEYREK_SEKTOR_ISTIHDAM_C": dict(birim="%"),
    "DF_UCRETLI_CALISAN_ISTATISTIKLERI_C": dict(
        birim="Kişi",
        # yalnızca ana sektör düzeyi (tek harfli bölümler, sanayi ve iş ekonomisi toplamları) ve mevsimsel arındırılmış seri
        filtre=lambda k: len(k) == 3 and bool(re.fullmatch(r"[A-Za-z]|[Bb]-[Ee]|[Bb]-[Nn]", k[1])) and k[2].lower() == "y"),
}


def tuik_seriler_olustur(satirlar, boyut_etiket, akis_ad, grup, kisa, sinir=150, filtre=None, birim=""):
    """SDMX-CSV satırlarından seriler üretir. Değeri değişen boyutlar serinin adını ve kimliğini oluşturur."""
    if not satirlar:
        return []
    sutunlar = [c for c in satirlar[0].keys() if c not in _TUIK_ATLA]
    degisen = [c for c in sutunlar if len({s[c] for s in satirlar}) > 1]
    gruplar = {}
    for s in satirlar:
        d, f = _tuik_donem(s["TIME_PERIOD"])
        try:
            v = round(float(s["OBS_VALUE"]), 3)
        except (ValueError, KeyError):
            continue
        if d:
            gruplar.setdefault(tuple(s[c] for c in degisen), dict(f=f, p={}))["p"][d] = v
    sonuc = []
    anahtarlar = [a for a in sorted(gruplar) if filtre is None or filtre(a)]
    for anahtar in anahtarlar[:sinir]:
        g = gruplar[anahtar]
        et = [boyut_etiket.get(c, {}).get(k) or k for c, k in zip(degisen, anahtar)]
        et = [e.replace("Mevsim ve takvim etkilerinden arındırılmış", "MA") for e in et]
        ad = akis_ad + (" - " + " · ".join(et) if et else "")
        kimlik = "tuik-" + kisa + "-" + re.sub(r"[^A-Za-z0-9]+", "-", "-".join(anahtar)).strip("-").lower()
        sonuc.append(dict(id=kimlik, g=grup, n=ad, u=_tuik_birim(et, birim), f=g["f"], src="TÜİK SDMX (Hanehalkı İşgücü Araştırması ve ilgili kayıtlar)",
                          p=sorted([k, v] for k, v in g["p"].items())))
    if len(anahtarlar) > sinir:
        print(f"  uyarı: {len(anahtarlar)} seriden ilk {sinir} tanesi alındı")
    return sonuc


def tuik_modulu(args):
    """TÜİK SDMX servisinden işgücü, kayıt dışı istihdam, sektörel istihdam ve ücretli çalışan serileri.
    Anahtar yalnızca TUIK_SDMX_API_KEY ortam değişkeninden okunur. Bir akış alınamazsa son başarılı kopyası kullanılır."""
    import csv, io, requests
    anahtar = os.environ.get("TUIK_SDMX_API_KEY", "").strip()
    if not anahtar:
        print("TÜİK: TUIK_SDMX_API_KEY yok, modül atlandı")
        return []
    onbellek = json.loads(TUIK_ONBELLEK.read_text(encoding="utf-8")) if TUIK_ONBELLEK.exists() else {}
    oturum = requests.Session()
    baslangic, tum, hata = time.time(), [], []
    bitis = baslangic + 420  # modülün tamamı en fazla 7 dakika
    katalog = {}
    try:
        for s in csv.DictReader(open("data/tuik_katalog.csv", encoding="utf-8")):
            katalog[s["id"]] = s["ad_tr"]
    except OSError:
        pass
    for akis, grup, bas in TUIK_AKISLAR:
        if time.time() > bitis - 20:
            hata.append(f"{akis}: süre doldu")
            continue
        kisa = akis.replace("DF_", "").lower()
        ad = katalog.get(akis) or akis
        k = onbellek.get(akis, {})
        try:
            etiket = k.get("etiket", {})
            r = _tuik_al(oturum, anahtar, f"dataflow/TR/{akis}/latest", params={"references": "descendants"}, zaman=60, bitis=bitis)
            if r is not None:
                boyut, kodlar = _tuik_yapi(r.content)
                etiket = {b: kodlar.get(l, {}) for b, l in boyut.items() if l}
            r = _tuik_al(oturum, anahtar, f"data/{akis}/all", params={"startPeriod": bas},
                         accept="application/vnd.sdmx.data+csv;version=2.0", zaman=120, bitis=bitis)
            if r is None and bas[:4] < "2020":  # büyük çekim zaman aşımına uğradıysa daha kısa dönemle dene
                r = _tuik_al(oturum, anahtar, f"data/{akis}/all", params={"startPeriod": "2022" + bas[4:]},
                             accept="application/vnd.sdmx.data+csv;version=2.0", zaman=120, bitis=bitis)
            if r is None:
                raise RuntimeError("veri alınamadı")
            satirlar = list(csv.DictReader(io.StringIO(r.content.decode("utf-8", errors="replace"))))
            seri = tuik_seriler_olustur(satirlar, etiket, ad, grup, kisa, **TUIK_AYAR.get(akis, {}))
            if not seri:
                raise RuntimeError("seri çıkmadı")
            onbellek[akis] = dict(etiket=etiket, seriler=seri)
            tum += seri
            print(f"  TÜİK {akis}: {len(satirlar)} satır, {len(seri)} seri")
        except Exception as ex:
            hata.append(f"{akis}: {str(ex)[:80]}")
            if k.get("seriler"):
                tum += k["seriler"]
                print(f"  TÜİK {akis}: alınamadı, son başarılı kopya kullanıldı ({len(k['seriler'])} seri)")
    if tum and not args.dene:
        TUIK_ONBELLEK.write_text(json.dumps(onbellek, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(f"TÜİK: {len(tum)} seri, {len(hata)} hata")
    for h in hata:
        print("  hata:", h)
    return tum


# ---------------------------------------------------------------- Eurostat (AB ve G20 kıyas serileri, anahtarsız)
EUROSTAT_TABAN = "https://ec.europa.eu/eurostat/api/dissemination/statistics/1.0/data/"
EUROSTAT_ULKE = {"TR": "Türkiye", "DE": "Almanya", "FR": "Fransa", "IT": "İtalya", "ES": "İspanya", "PL": "Polonya",
                 "HU": "Macaristan", "RO": "Romanya", "EU27_2020": "AB 27", "EA21": "Avro bölgesi", "US": "ABD", "CN": "Çin",
                 "IN": "Hindistan", "BR": "Brezilya", "MX": "Meksika", "ZA": "Güney Afrika", "ID": "Endonezya", "KR": "Güney Kore",
                 "GR": "Yunanistan", "BG": "Bulgaristan"}
_AB = ["TR"]
_G20 = []
_TUM = ["TR"]
_GUVEN = {"BS-ICI-BAL": ("Sanayi güven göstergesi", "Puan"), "BS-SCI-BAL": ("Hizmet güven göstergesi", "Puan"),
          "BS-RCI-BAL": ("Perakende güven göstergesi", "Puan"), "BS-CCI-BAL": ("İnşaat güven göstergesi", "Puan"),
          "BS-CSMCI-BAL": ("Tüketici güven göstergesi", "Puan"), "BS-ESI-I": ("Ekonomik duyarlılık endeksi", "Endeks")}
# etiket, veri seti, süzgeç, ülkeler, konu, birim, kaynak notu, [ayırıcı boyut ve kod->(konu, birim)]
EUROSTAT_SERILER = [
    dict(e="tufe", kod="prc_hicp_minr", f={"unit": ["RCH_A"], "coicop18": ["TOTAL"]}, geo=_AB,
         konu="Enflasyon (TÜFE) yıllık değişim, aylık, Eurostat", u="%", src="Eurostat HICP (uyumlaştırılmış TÜFE)"),
    dict(e="issiz", kod="une_rt_m", f={"s_adj": ["SA"], "unit": ["PC_ACT"], "age": ["TOTAL"], "sex": ["T"]}, geo=_TUM,
         konu="İşsizlik oranı, aylık, MA, Eurostat", u="%", src="Eurostat işgücü anketi"),
    dict(e="issizg", kod="une_rt_m", f={"s_adj": ["SA"], "unit": ["PC_ACT"], "age": ["Y_LT25"], "sex": ["T"]}, geo=_TUM,
         konu="Genç işsizlik oranı (25 yaş altı), aylık, MA, Eurostat", u="%", src="Eurostat işgücü anketi"),
    dict(e="issizk", kod="une_rt_m", f={"s_adj": ["SA"], "unit": ["PC_ACT"], "age": ["TOTAL"], "sex": ["F"]}, geo=_TUM,
         konu="İşsizlik oranı kadın, aylık, MA, Eurostat", u="%", src="Eurostat işgücü anketi"),
    dict(e="issize", kod="une_rt_m", f={"s_adj": ["SA"], "unit": ["PC_ACT"], "age": ["TOTAL"], "sex": ["M"]}, geo=_TUM,
         konu="İşsizlik oranı erkek, aylık, MA, Eurostat", u="%", src="Eurostat işgücü anketi"),
    dict(e="guven", kod="ei_bssi_m_r2", f={"s_adj": ["SA"]}, geo=_AB, ayir=("indic", _GUVEN),
         konu="Güven", u="Puan", src="Avrupa Komisyonu iş ve tüketici anketleri (Eurostat)"),
    dict(e="sanayi", kod="sts_inpr_m", f={"nace_r2": ["B-D"], "s_adj": ["SCA"], "unit": ["I21"]}, geo=_AB,
         konu="Sanayi üretim endeksi 2021=100, MA, Eurostat", u="Endeks", src="Eurostat kısa dönemli iş istatistikleri"),
    dict(e="sanayiy", kod="sts_inpr_m", f={"nace_r2": ["B-D"], "s_adj": ["CA"], "unit": ["PCH_SM"]}, geo=_AB,
         konu="Sanayi üretimi yıllık değişim, takvim etkisinden arındırılmış, Eurostat", u="%", src="Eurostat kısa dönemli iş istatistikleri"),
    dict(e="sanayia", kod="sts_inpr_m", f={"nace_r2": ["B-D"], "s_adj": ["SCA"], "unit": ["PCH_PRE"]}, geo=_AB,
         konu="Sanayi üretimi aylık değişim, MA, Eurostat", u="%", src="Eurostat kısa dönemli iş istatistikleri"),
    dict(e="gsyhc", kod="namq_10_gdp", f={"na_item": ["B1GQ"], "s_adj": ["SCA"], "unit": ["CLV_PCH_PRE"]}, geo=_AB,
         konu="Büyüme (GSYH) çeyreklik değişim, MA, Eurostat", u="%", src="Eurostat çeyreklik milli hesaplar"),
    dict(e="gsyhy", kod="namq_10_gdp", f={"na_item": ["B1GQ"], "s_adj": ["SCA"], "unit": ["CLV_PCH_SM"]}, geo=_AB,
         konu="Büyüme (GSYH) yıllık değişim, MA, Eurostat", u="%", src="Eurostat çeyreklik milli hesaplar"),
    dict(e="atil", kod="lfsi_sla_q", f={"wstatus": ["SLACK"], "unit": ["PC_ELF"], "age": ["Y15-74"], "s_adj": ["SA"], "sex": ["T"]}, geo=_AB,
         konu="Atıl işgücü oranı, çeyreklik, MA, Eurostat", u="%", src="Eurostat işgücü anketi"),
    dict(e="atilk", kod="lfsi_sla_q", f={"wstatus": ["SLACK"], "unit": ["PC_ELF"], "age": ["Y15-74"], "s_adj": ["SA"], "sex": ["F"]}, geo=_AB,
         konu="Atıl işgücü oranı kadın, çeyreklik, MA, Eurostat", u="%", src="Eurostat işgücü anketi"),
    dict(e="atile", kod="lfsi_sla_q", f={"wstatus": ["SLACK"], "unit": ["PC_ELF"], "age": ["Y15-74"], "s_adj": ["SA"], "sex": ["M"]}, geo=_AB,
         konu="Atıl işgücü oranı erkek, çeyreklik, MA, Eurostat", u="%", src="Eurostat işgücü anketi"),
]

# --- Gelir ve yaşam koşulları (EU-SILC, Eurostat 'ilc'): Türkiye, AB 27 ve seçili AB ülkeleri, yıllık
_ILC_GEO = ["TR", "EU27_2020", "DE", "FR", "IT", "ES", "PL", "HU", "RO", "BG", "GR"]
_ILC_SRC = "Eurostat AB-SILC (gelir ve yaşam koşulları anketi)"
_ILC_YAS = {"TOTAL": ("Yoksulluk veya sosyal dışlanma riski (AROPE), tüm nüfus", "%"),
            "Y_LT18": ("Yoksulluk veya sosyal dışlanma riski (AROPE), 18 yaş altı", "%"),
            "Y_GE65": ("Yoksulluk veya sosyal dışlanma riski (AROPE), 65 yaş ve üzeri", "%")}
EUROSTAT_SERILER += [
    dict(e="ilc-arope", kod="ilc_peps01n", f={"unit": ["PC"], "sex": ["T"]}, geo=_ILC_GEO, ayir=("age", _ILC_YAS), ek=", yıllık, Eurostat",
         konu="AROPE", u="%", src=_ILC_SRC, since="2005"),
    dict(e="ilc-yoksul", kod="ilc_li02", f={"statinfo": ["MED_EI", "MEAN_EI"], "unit": ["PC"], "rskpovth": ["A_60"], "sex": ["T"], "age": ["TOTAL"]}, geo=_ILC_GEO,
         ayir=("statinfo", {"MED_EI": ("Gelir yoksulluğu riski oranı (medyanın %60'ı eşiği)", "%"), "MEAN_EI": ("Gelir yoksulluğu riski oranı (ortalamanın %60'ı eşiği)", "%")}),
         ek=", yıllık, Eurostat", konu="x", u="%", src=_ILC_SRC, since="2005"),
    dict(e="ilc-yoksul-oncesi", kod="ilc_li10", f={"statinfo": ["MED_EI"], "unit": ["PC"], "rskpovth": ["B_60"], "sex": ["T"], "age": ["TOTAL"]}, geo=_ILC_GEO,
         konu="Gelir yoksulluğu riski oranı, sosyal transferlerden önce (emekli maaşları hariç), yıllık, Eurostat", u="%", src=_ILC_SRC, since="2005"),
    dict(e="ilc-gini", kod="ilc_di12", f={"age": ["TOTAL"], "statinfo": ["GINI_HND"]}, geo=_ILC_GEO,
         konu="Gini katsayısı (eşdeğer hanehalkı kullanılabilir geliri), yıllık, Eurostat", u="Katsayı", src=_ILC_SRC, since="2005"),
    dict(e="ilc-s80s20", kod="ilc_di11", f={"age": ["TOTAL"], "sex": ["T"], "unit": ["RAT"]}, geo=_ILC_GEO,
         konu="Gelir beşte bir dilimi oran (S80/S20), yıllık, Eurostat", u="Oran", src=_ILC_SRC, since="2005"),
    dict(e="ilc-gelir", kod="ilc_di03", f={"age": ["TOTAL"], "sex": ["T"], "unit": ["PPS"]}, geo=_ILC_GEO,
         ayir=("statinfo", {"MED_EI": ("Medyan eşdeğer net gelir (satın alma gücü paritesi, PPS)", "PPS"), "MEAN_EI": ("Ortalama eşdeğer net gelir (satın alma gücü paritesi, PPS)", "PPS")}),
         ek=", yıllık, Eurostat", konu="Gelir", u="PPS", src=_ILC_SRC, since="2005"),
    dict(e="ilc-calisan-yoksul", kod="ilc_iw01", f={"wstatus": ["EMP"], "sex": ["T"], "age": ["Y_GE18"], "unit": ["PC"]}, geo=_ILC_GEO,
         konu="Çalışan yoksulluğu riski oranı (18 yaş ve üzeri), yıllık, Eurostat", u="%", src=_ILC_SRC, since="2005"),
    dict(e="ilc-mahrumiyet", kod="ilc_mdsd07", f={"age": ["TOTAL"], "sex": ["T"], "unit": ["PC"]}, geo=_ILC_GEO,
         konu="Maddi ve sosyal yoksunluk oranı, yıllık, Eurostat", u="%", src=_ILC_SRC, since="2005"),
    dict(e="ilc-agir-mahrumiyet", kod="ilc_mdsd11", f={"age": ["TOTAL"], "sex": ["T"], "unit": ["PC"]}, geo=_ILC_GEO,
         konu="Ağır maddi ve sosyal yoksunluk oranı, yıllık, Eurostat", u="%", src=_ILC_SRC, since="2005"),
    dict(e="ilc-konut-yuku", kod="ilc_lvho07a", f={"unit": ["PC"], "rskpovth": ["TOTAL"], "age": ["TOTAL"], "sex": ["T"]}, geo=_ILC_GEO,
         konu="Konut maliyeti yükü oranı (gelirin %40'ından fazlası konuta), yıllık, Eurostat", u="%", src=_ILC_SRC, since="2005"),
    dict(e="ilc-kalabalik", kod="ilc_lvho05a", f={"unit": ["PC"], "rskpovth": ["TOTAL"], "age": ["TOTAL"], "sex": ["T"]}, geo=_ILC_GEO,
         konu="Kalabalık konutta yaşama oranı, yıllık, Eurostat", u="%", src=_ILC_SRC, since="2005"),
]


def eurostat_gozlemler(js):
    """JSON-stat 2.0 yanıtından (boyut kodları sözlüğü, dönem, değer) gözlemlerini çıkarır."""
    ids, boyut = js.get("id", []), js.get("size", [])
    kodlar = []
    for i in ids:
        idx = js["dimension"][i]["category"]["index"]
        if isinstance(idx, list):
            idx = {k: n for n, k in enumerate(idx)}
        kodlar.append(sorted(idx, key=lambda k: idx[k]))
    adim, say = [], 1
    for n in reversed(boyut):
        adim.insert(0, say)
        say *= n
    deger = js.get("value", {})
    if isinstance(deger, list):
        deger = {str(i): v for i, v in enumerate(deger) if v is not None}
    for anahtar, v in deger.items():
        if v is None:
            continue
        k, d = int(anahtar), {}
        for i, a, n, kd in zip(ids, adim, boyut, kodlar):
            d[i] = kd[(k // a) % n]
        yield d, d.get("time"), v


def eurostat_serileri(spec, js):
    cikti = {}
    for d, donem, v in eurostat_gozlemler(js):
        geo = d.get("geo")
        if geo not in EUROSTAT_ULKE:
            continue
        dn, fr = _tuik_donem(donem or "")
        if not dn:
            continue
        konu, birim, ek = spec["konu"], spec["u"], ""
        if spec.get("ayir"):
            kod = d.get(spec["ayir"][0])
            if kod not in spec["ayir"][1]:
                continue
            konu, birim = spec["ayir"][1][kod]
            konu += spec.get("ek", ", aylık, MA, Eurostat")
            ek = "-" + kod.lower()
        sid = f"eu-{spec['e']}-{geo.lower()}{ek}"
        e = cikti.setdefault(sid, dict(id=sid, g=f"Uluslararası › {konu}", n=f"{EUROSTAT_ULKE[geo]} · {konu}", u=birim,
                                       f=fr, src=spec["src"], p={}))
        e["p"][dn] = round(float(v), 3)
    sonuc = []
    for e in cikti.values():
        e["p"] = sorted([k, x] for k, x in e["p"].items())
        sonuc.append(e)
    return sonuc


def eurostat_modulu(args=None):
    """Eurostat'tan AB ülkeleri, Türkiye ve G20 için aylık ve çeyreklik kıyas serileri. Anahtar gerekmez.
    Bir çağrı başarısız olursa önceki başarılı seriler korunur."""
    import requests
    onceki = {}
    try:
        for s in json.loads((OUT.parent / "uluslararasi.json").read_text(encoding="utf-8"))["seriler"]:
            if s["id"].startswith("eu-"):
                onceki[s["id"]] = s
    except (OSError, ValueError, KeyError):
        pass
    oturum = requests.Session()
    oturum.headers["User-Agent"] = "makro-panel (kamu verisi okuma)"
    bitis, tum, hata = time.time() + 480, [], []
    for spec in EUROSTAT_SERILER:
        params = [("format", "JSON"), ("lang", "EN"), ("sinceTimePeriod", spec.get("since", "2015"))]
        params += [(b, k) for b, kodlar in spec["f"].items() for k in kodlar] + [("geo", g) for g in spec["geo"]]
        js, son = None, ""
        for deneme in range(2):
            kalan = bitis - time.time()
            if kalan < 10:
                son = "süre doldu"
                break
            try:
                r = oturum.get(EUROSTAT_TABAN + spec["kod"], params=params, timeout=min(60, kalan))
                if r.status_code == 200:
                    js = r.json()
                    break
                son = f"HTTP {r.status_code}"
                if r.status_code < 500:
                    break
            except Exception as ex:
                son = type(ex).__name__
            time.sleep(3)
        seri = []
        if js is not None:
            try:
                seri = eurostat_serileri(spec, js)
            except Exception as ex:
                son = f"ayrıştırma: {type(ex).__name__}"
        if seri:
            tum += seri
        else:
            hata.append(f"{spec['e']} ({spec['kod']}): {son or 'seri çıkmadı'}")
            tum += [s for i, s in onceki.items() if i.startswith(f"eu-{spec['e']}-")]
    print(f"Eurostat: {len(EUROSTAT_SERILER)} sorgu, {len(tum)} seri, {len(hata)} hata")
    for h in hata:
        print("  hata:", h)
    return tum



# ---- Türkiye için BIS ve OECD serileri (EVDS ve TÜİK'te bulunmayanlar) ----
DK_GRUP = "Dış kaynaklar (BIS, OECD) › "
BIS_TABAN = "https://stats.bis.org/api/v2/data/dataflow/BIS/"
OECD_TABAN = "https://sdmx.oecd.org/public/rest/data/"
# veri seti, süzgeç (sütun: değer), konu, birim, kaynak notu
BIS_SERILER = [
    ("WS_EER", dict(REF_AREA="TR", FREQ="M", EER_TYPE="R", EER_BASKET="B"), "Reel efektif döviz kuru (geniş sepet, 64 ekonomi)", "Endeks, 2020=100", "BIS efektif döviz kurları"),
    ("WS_EER", dict(REF_AREA="TR", FREQ="M", EER_TYPE="N", EER_BASKET="B"), "Nominal efektif döviz kuru (geniş sepet, 64 ekonomi)", "Endeks, 2020=100", "BIS efektif döviz kurları"),
    ("WS_CREDIT_GAP", dict(BORROWERS_CTY="TR", FREQ="Q", TC_BORROWERS="P", TC_LENDERS="A", CG_DTYPE="A"), "Özel sektör kredi/GSYH oranı", "%", "BIS kredi/GSYH açığı"),
    ("WS_CREDIT_GAP", dict(BORROWERS_CTY="TR", FREQ="Q", TC_BORROWERS="P", TC_LENDERS="A", CG_DTYPE="C"), "Özel sektör kredi/GSYH açığı (trendden sapma)", "Yüzde puan", "BIS kredi/GSYH açığı"),
    ("WS_DSR", dict(BORROWERS_CTY="TR", FREQ="Q", DSR_BORROWERS="P"), "Özel sektör borç servis oranı", "%", "BIS borç servis oranları"),
    ("WS_SPP", dict(REF_AREA="TR", FREQ="Q", VALUE="R", UNIT_MEASURE="771"), "Konut fiyatları, reel yıllık değişim", "%", "BIS konut fiyatları"),
    ("WS_SPP", dict(REF_AREA="TR", FREQ="Q", VALUE="N", UNIT_MEASURE="771"), "Konut fiyatları, nominal yıllık değişim", "%", "BIS konut fiyatları"),
]
_BIS_CPP = {("0", "B"): "Ofis fiyatları, Türkiye geneli", ("0", "C"): "Perakende mülk fiyatları, Türkiye geneli",
            ("0", "D"): "Ofis ve perakende fiyatları, Türkiye geneli", ("2", "B"): "Ofis fiyatları, İstanbul",
            ("2", "C"): "Perakende mülk fiyatları, İstanbul", ("2", "D"): "Ofis ve perakende fiyatları, İstanbul"}
OECD_SERILER = [
    ("OECD.SDD.STES", "DSD_STES@DF_CLI", "4.1", dict(MEASURE="LI", ADJUSTMENT="AA", TRANSFORMATION="IX", FREQ="M"),
     "Bileşik öncü gösterge (CLI, genlik uyarlamalı)", "Endeks, uzun dönem ort.=100", "OECD öncü göstergeler"),
    ("OECD.SDD.STES", "DSD_STES@DF_CLI", "4.1", dict(MEASURE="BCICP", ADJUSTMENT="AA", TRANSFORMATION="IX", FREQ="M"),
     "İş güveni (OECD, genlik uyarlamalı)", "Endeks, uzun dönem ort.=100", "OECD öncü göstergeler"),
    ("OECD.SDD.STES", "DSD_STES@DF_CLI", "4.1", dict(MEASURE="CCICP", ADJUSTMENT="AA", TRANSFORMATION="IX", FREQ="M"),
     "Tüketici güveni (OECD, genlik uyarlamalı)", "Endeks, uzun dönem ort.=100", "OECD öncü göstergeler"),
    ("OECD.ECO.MPD", "DSD_AN_HOUSE_PRICES@DF_HOUSE_PRICES", "1.0", dict(MEASURE="HPI", FREQ="Q"), "Nominal konut fiyat endeksi", "Endeks, 2015=100", "OECD analitik konut fiyatları"),
    ("OECD.ECO.MPD", "DSD_AN_HOUSE_PRICES@DF_HOUSE_PRICES", "1.0", dict(MEASURE="RHP", FREQ="Q"), "Reel konut fiyat endeksi", "Endeks, 2015=100", "OECD analitik konut fiyatları"),
    ("OECD.ECO.MPD", "DSD_AN_HOUSE_PRICES@DF_HOUSE_PRICES", "1.0", dict(MEASURE="RPI", FREQ="Q"), "Kira endeksi", "Endeks, 2015=100", "OECD analitik konut fiyatları"),
    ("OECD.ECO.MPD", "DSD_AN_HOUSE_PRICES@DF_HOUSE_PRICES", "1.0", dict(MEASURE="HPI_RPI", FREQ="Q"), "Konut fiyat/kira oranı", "Endeks, 2015=100", "OECD analitik konut fiyatları"),
]


def _dk_seri(ad, birim, kaynak, gozlem, ek=""):
    """gozlem: [(TIME_PERIOD, değer)] -> panel serisi. Günlük ve yıllık dönemler alınmaz."""
    p, sik = {}, None
    for d, v in gozlem:
        dn, f = _tuik_donem(d)
        if not dn or f == "Yıllık":
            continue
        try:
            p[dn] = round(float(v), 3)
        except ValueError:
            continue
        sik = f
    if not p:
        return None
    kimlik = "dk-" + re.sub(r"[^a-z0-9]+", "-", fold(ad).lower()).strip("-") + ek
    konu = next((v for k, v in (("efektif", "Kur ve rekabetçilik"), ("kredi/gsyh", "Kredi ve borç"), ("borç servis", "Kredi ve borç"),
                                ("konut", "Konut ve gayrimenkul"), ("gayrimenkul", "Konut ve gayrimenkul"), ("öncü", "Öncü göstergeler")) if k in kaynak.lower()), "Diğer")
    return dict(id=kimlik, g=DK_GRUP + konu, n=ad, u=birim, f=sik, src=kaynak + " (Türkiye)",
                p=sorted([k, v] for k, v in p.items()))


def _dk_al(oturum, url, params, zaman=120):
    for deneme in range(2):
        try:
            r = oturum.get(url, params=params, timeout=zaman)
        except Exception as ex:
            print(f"  {type(ex).__name__}")
            time.sleep(3)
            continue
        return r
    return None


def turkiye_dis_kaynak_modulu(args=None):
    """BIS ve OECD'den yalnızca Türkiye serileri. Anahtar gerekmez. Bir kaynak başarısız olursa o kaynağın
    önceki serileri data/veri.json'dan korunur."""
    import requests
    oturum = requests.Session()
    bitis = time.time() + 480
    seriler, hata = [], 0
    onceki = {}
    try:
        for s in json.loads(OUT.read_text(encoding="utf-8")).get("seriler", []):
            if s["id"].startswith("dk-"):
                onceki[s["id"]] = s
    except Exception:
        pass
    # --- BIS: veri setini bir kez alıp Türkiye satırlarını ayıklar
    onbellek = {}
    for kod, suzgec, ad, birim, kaynak in BIS_SERILER + [("WS_CPP", {}, "", "", "")]:
        if kod in onbellek:
            continue
        if time.time() > bitis:
            break
        r = _dk_al(oturum, BIS_TABAN + f"{kod}/1.0/*", {"format": "csv", "startPeriod": "2010-01"})
        if r is None or r.status_code != 200:
            print(f"  BIS {kod}: alınamadı ({getattr(r, 'status_code', '-')})")
            hata += 1
            onbellek[kod] = None
            continue
        okuyucu = csv.DictReader(io.StringIO(r.text))
        onbellek[kod] = [s for s in okuyucu if (s.get("REF_AREA") or s.get("BORROWERS_CTY")) == "TR"]
    for kod, suzgec, ad, birim, kaynak in BIS_SERILER:
        satirlar = onbellek.get(kod)
        if not satirlar:
            continue
        sec = [s for s in satirlar if all(s.get(k) == v for k, v in suzgec.items())]
        sr = _dk_seri(ad, birim, "BIS " + kaynak.replace("BIS ", ""), [(s["TIME_PERIOD"], s["OBS_VALUE"]) for s in sec])
        if sr:
            seriler.append(sr)
        else:
            print(f"  BIS {kod}: {ad} için veri bulunamadı")
            hata += 1
    for (alan, tur), ad in _BIS_CPP.items():
        satirlar = onbellek.get("WS_CPP") or []
        sec = [s for s in satirlar if s.get("FREQ") == "Q" and s.get("COVERED_AREA") == alan and s.get("RE_TYPE") == tur]
        sr = _dk_seri(ad, "Endeks", "BIS ticari gayrimenkul fiyatları", [(s["TIME_PERIOD"], s["OBS_VALUE"]) for s in sec], ek=f"-{alan}{tur}".lower())
        if sr:
                        seriler.append(sr)
        elif satirlar:
            hata += 1
    # --- OECD
    boyutlar = {}
    for ajans, akis, surum, suzgec, ad, birim, kaynak in OECD_SERILER:
        kod = (ajans, akis, surum)
        if kod not in onbellek:
            if time.time() > bitis:
                break
            boyut = boyutlar.get(kod, 11)
            r = None
            for _ in range(3):
                r = _dk_al(oturum, OECD_TABAN + f"{ajans},{akis},{surum}/TUR" + "." * (boyut - 1), {"format": "csvfile", "startPeriod": "2010-01"})
                m = re.search(r"expecting (\d+) got", r.text) if r is not None and r.status_code == 403 else None
                if m and int(m.group(1)) != boyut:
                    boyut = int(m.group(1))
                    continue
                break
            if r is None or r.status_code != 200:
                print(f"  OECD {akis}: alınamadı ({getattr(r, 'status_code', '-')})")
                hata += 1
                onbellek[kod] = None
                continue
            onbellek[kod] = list(csv.DictReader(io.StringIO(r.text)))
        satirlar = onbellek.get(kod)
        if not satirlar:
            continue
        sec = [s for s in satirlar if all(s.get(k) == v for k, v in suzgec.items())]
        sr = _dk_seri(ad, birim, kaynak, [(s["TIME_PERIOD"], s["OBS_VALUE"]) for s in sec])
        if sr:
            seriler.append(sr)
        else:
            print(f"  OECD {akis}: {ad} için veri bulunamadı")
            hata += 1
    yeni = {s["id"] for s in seriler}
    for k, s in onceki.items():
        if k not in yeni:
            seriler.append(s)
            print(f"  önceki değer korundu: {s['n']}")
    print(f"BIS/OECD Türkiye: {len(seriler)} seri, {hata} hata")
    return seriler


# ---------------------------------------------------------------- Ticaret Bakanlığı
TB_GRUP = "Ticaret Bakanlığı › "
TB_TABAN = "https://ticaret.gov.tr"
_TB_TUR = ["Anonim Şirket", "Limited Şirket", "Kollektif Şirket", "Komandit Şirket", "Kooperatif", "Ticari İşletme", "Şube",
           "Donatma İştiraki", "TOPLAM"]


def _tb_al(oturum, url, zaman=60):
    for _ in range(2):
        try:
            r = oturum.get(url, timeout=zaman)
            if r.status_code == 200:
                return r
            print(f"  HTTP {r.status_code}: {url[-90:]}")
            return None
        except Exception as ex:
            print(f"  {type(ex).__name__}: {url[-90:]}")
            time.sleep(3)
    return None


def _tb_linkler(html, taban):
    from urllib.parse import urljoin
    return [urljoin(taban, h.replace("&amp;", "&")) for h in re.findall(r'href="([^"]+)"', html)]


def _tb_sayi(s):
    """'1.234' -> 1234.0, '43,7' -> 43.7"""
    return float(s.replace(".", "").replace(",", "."))


def _tb_seri(kimlik, grup, ad, birim, sik, kaynak, p, onceki):
    """p: {donem: değer}. Önceki çalıştırmadaki dönemler korunur, yeni değerler üzerine yazar."""
    eski = {k: v for k, v in onceki.get(kimlik, {}).get("p", [])}
    eski.update(p)
    if not eski:
        return None
    return dict(id=kimlik, g=TB_GRUP + grup, n=ad, u=birim, f=sik, src=kaynak, p=sorted([k, v] for k, v in eski.items()))


def _tb_kimlik(on, ad):
    return on + re.sub(r"[^a-z0-9]+", "-", fold(ad).lower().replace("â", "a")).strip("-")[:70]


# ---- 1) Aylık dış ticaret (Excel)
def _tb_excel_satirlari(veri, en_az_sutun):
    from openpyxl import load_workbook
    ws = load_workbook(io.BytesIO(veri), read_only=True, data_only=True).worksheets[0]
    for row in ws.iter_rows(values_only=True):
        if (len(row) >= en_az_sutun and isinstance(row[0], (int, float)) and isinstance(row[1], (int, float))
                and 2000 <= row[0] <= 2100 and 1 <= row[1] <= 12 and all(isinstance(x, (int, float)) for x in row[2:en_az_sutun])):
            yield f"{int(row[0])}-{int(row[1]):02d}", row


def _tb_dis_ticaret(oturum, onceki):
    ana = TB_TABAN + "/istatistikler/bakanlik-istatistikleri/dis-ticaret-istatistikleri"
    r = _tb_al(oturum, ana)
    if r is None:
        return []
    sira = [l for l in _tb_linkler(r.text, ana) if re.search(r"ayi-dis-ticaret-istatistik", l)]
    gor, xlsx = set(), []
    while sira and len(gor) < 8:
        sayfa = sira.pop(0).split("#")[0]
        if sayfa in gor:
            continue
        gor.add(sayfa)
        rs = _tb_al(oturum, sayfa)
        if rs is None:
            continue
        for l in _tb_linkler(rs.text, sayfa):
            if re.search(r"\.xlsx($|\?)", l, re.I):
                xlsx.append(l)
            elif re.search(r"ayi-dis-ticaret-istatistik", l) and l.split("#")[0] not in gor:
                sira.append(l)
    from urllib.parse import unquote
    dolar = [l for l in dict.fromkeys(xlsx) if re.search(r"02_dolar", unquote(l), re.I)]
    tl = [l for l in dict.fromkeys(xlsx) if re.search(r"13_tl", unquote(l), re.I)]
    print(f"  dış ticaret: {len(gor)} sayfa, dolar dosyası {len(dolar)}, TL dosyası {len(tl)}")
    ihr, ith, hac, den, kar, tihr, tith, thac = {}, {}, {}, {}, {}, {}, {}, {}
    for l in dolar:
        rd = _tb_al(oturum, l)
        if rd is None:
            continue
        for d, row in _tb_excel_satirlari(rd.content, 7):
            if abs(row[2] - row[3] - row[5]) > 3:  # denge = ihracat - ithalat
                print(f"  dış ticaret: {d} satırı tutarsız, atlandı")
                continue
            ihr[d], ith[d], hac[d], den[d], kar[d] = row[2], row[3], row[4], row[5], round(row[6], 2)
    for l in tl:
        rd = _tb_al(oturum, l)
        if rd is None:
            continue
        for d, row in _tb_excel_satirlari(rd.content, 5):
            tihr[d], tith[d], thac[d] = row[2], row[3], row[4]
    kay = "T.C. Ticaret Bakanlığı, aylık dış ticaret istatistikleri"
    G = "Dış ticaret"
    spec = [("İhracat", "Milyon $", ihr), ("İthalat", "Milyon $", ith), ("Dış ticaret hacmi", "Milyon $", hac),
            ("Dış ticaret dengesi", "Milyon $", den), ("İhracatın ithalatı karşılama oranı", "%", kar),
            ("İhracat (TL)", "Milyon TL", tihr), ("İthalat (TL)", "Milyon TL", tith), ("Dış ticaret hacmi (TL)", "Milyon TL", thac)]
    cikti = []
    for ad, birim, p in spec:
        sr = _tb_seri(_tb_kimlik("tb-dt-", ad), G, ad, birim, "Aylık", kay, p, onceki)
        if sr and p:
            cikti.append(sr)
    return cikti


# ---- 2) Dış Ticaret Beklenti Anketi (PDF, çeyreklik)
_ANKET_SATIR = re.compile(r"^(\d{4})/Ç([1-4])\s+(-?[\d.,]+)\s+(-?[\d.,]+)\s+(-?[\d.,]+)\s+(-?[\d.,]+)\s*$")


def _tb_anket_ayristir(metin):
    """Toplu Sonuçlar PDF'inden 'Dönem Artacak Aynı kalacak Azalacak Denge' tablolarını okur. {başlık: {dönem: denge}}"""
    tablolar, buf, cur, ham, kullanilan = {}, [], None, [], set()
    for s in (x.strip() for x in metin.splitlines()):
        if not s:
            continue
        if re.match(r"^\d{1,2}\.\s+\S", s):
            buf, cur = [s], None
            ham.append(s)
        elif re.match(r"^Dönem\s+Artacak", s):
            bas = " ".join(buf)
            kullanilan.add(buf[0] if buf else "")
            bas = re.sub(r"\d{4} yılının \d\.\s*(çeyreğine\s+)+ilişkin\s*", "", bas)
            cur = bas.strip() or None
            buf = []
            if cur:
                tablolar.setdefault(cur, {})
        else:
            m = _ANKET_SATIR.match(s)
            if m and cur:
                art, ayni, azal, den = (_tb_sayi(m.group(i)) for i in (3, 4, 5, 6))
                if abs((art - azal) - den) <= 0.25:
                    tablolar[cur][f"{m.group(1)}-Ç{m.group(2)}"] = den
            elif buf and not m:
                buf.append(s)
    kayip = [h for h in ham if h not in kullanilan]
    if kayip:
        print(f"  anket: tablosu bulunamayan numaralı satırlar ({len(kayip)}): {[k[:70] for k in kayip[:12]]}")
    bos = [k for k, v in tablolar.items() if not v]
    if bos:
        print(f"  anket: satırı okunamayan tablolar: {bos}")
    return {k: v for k, v in tablolar.items() if v}


def _tb_anket(oturum, onceki):
    ana = TB_TABAN + "/istatistikler/arastirma-ve-raporlar/dis-ticaret-beklenti-anketi"
    r = _tb_al(oturum, ana)
    if r is None:
        return []
    adaylar = []
    for l in _tb_linkler(r.text, ana):
        m = re.search(r"(\d{4})-yili-(\d)-ceyrek-dis-ticaret-beklenti-anketi", l)
        if m:
            adaylar.append(((int(m.group(1)), int(m.group(2))), l))
    if not adaylar:
        print("  anket: çeyrek sayfası bulunamadı")
        return []
    (yil, ceyrek), sayfa = max(adaylar)
    rs = _tb_al(oturum, sayfa)
    if rs is None:
        return []
    from urllib.parse import unquote
    pdf = next((l for l in _tb_linkler(rs.text, sayfa) if l.lower().endswith(".pdf") and "toplu" in unquote(l).lower()), None)
    if not pdf:
        print("  anket: Toplu Sonuçlar PDF'i bulunamadı")
        return []
    rp = _tb_al(oturum, pdf, 120)
    if rp is None:
        return []
    from pypdf import PdfReader
    metin = "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(rp.content)).pages)
    tablolar = _tb_anket_ayristir(metin)
    print(f"  anket {yil}/Ç{ceyrek}: {len(tablolar)} tablo okundu")
    cikti = []
    for bas, p in tablolar.items():
        ad = "Beklenti anketi, " + re.sub(r"^\d{1,2}\.\s*", "", bas)
        ad = ad[:1].upper() + ad[1:] if ad else ad
        no = re.match(r"^(\d{1,2})\.", bas)
        sr = _tb_seri(_tb_kimlik(f"tb-anket-{no.group(1) if no else 0}-", bas), "Dış Ticaret Beklenti Anketi", ad,
                      "Denge (puan)", "Çeyreklik", "T.C. Ticaret Bakanlığı, Dış Ticaret Beklenti Anketi (PDF'ten okundu)", p, onceki)
        if sr:
            cikti.append(sr)
    return cikti


# ---- 3) MERSİS: şirket sayısı, kurulan, kapanan (PDF, çeyreklik güncelleme)
def _tb_akis_gecerli(v):
    """Kurulan/kapanan satırı: çiftler (kurulan, kapanan) ve sonda iki yıllık toplam. Toplamlar tutmalı."""
    L = len(v)
    return L >= 4 and L % 2 == 0 and sum(v[0:L - 2:2]) == v[-2] and sum(v[1:L - 2:2]) == v[-1]


def _tb_mersis_ayristir(metin):
    """-> {(mod, yıl): {tür: ...}}; mod 'stok' (aylık sayılar) veya 'akis' (kurulan, kapanan listeleri).
    Satırlar başlığa bakmadan sınıflanır: toplamı tutan çift sayılı satırlar akış, ötekiler stoktur."""
    import unicodedata
    metin = unicodedata.normalize("NFC", metin)
    basliklar, tablolar, cur = [], [], None
    for s in (x.strip() for x in metin.splitlines()):
        if re.match(r"^[A-ZÇĞİÖŞÜ][A-ZÇĞİÖŞÜ\-' ]{6,}.*\b20\d\d\b", s):
            basliklar.append(int(re.search(r"\b(20\d\d)\b", s).group(1)))
            continue
        for tur in _TB_TUR:
            if s.startswith(tur + " ") and re.match(r"^-?\d", s[len(tur):].strip()):
                sayilar = [int(x.replace(".", "")) for x in re.findall(r"-?\d[\d.]*", s[len(tur):])]
                if cur is None or tur in cur:
                    cur = {}
                    tablolar.append(cur)
                cur[tur] = sayilar
                break
    stok, akis = [], []
    for t in tablolar:
        if "TOPLAM" not in t:
            continue
        if _tb_akis_gecerli(t["TOPLAM"]):
            veri = {k: v for k, v in t.items() if _tb_akis_gecerli(v)}
            akis.append({k: (v[0:len(v) - 2:2], v[1:len(v) - 2:2]) for k, v in veri.items()})
        else:
            tur = [k for k in t if k != "TOPLAM"]
            n = min(len(t[k]) for k in tur) if tur else 0
            if n and all(abs(sum(t[k][i] for k in tur) - t["TOPLAM"][i]) <= 2 for i in range(n)):
                stok.append({k: v[:12] for k, v in t.items()})
            else:
                print("  MERSİS: bir stok tablosu satır toplamlarıyla tutmuyor, atlandı")
    yillar = sorted(set(basliklar))
    print(f"  MERSİS: {len(stok)} stok, {len(akis)} akış tablosu, başlıklardaki yıllar {yillar}")
    if not (stok and akis and len(stok) == len(akis) == len(yillar)):
        return {}
    stok.sort(key=lambda t: t["TOPLAM"][0])
    # akış tablolarının yılı: ay sayısı çok olan önce; eşitse stok farkıyla en iyi uyan sıra
    akis.sort(key=lambda t: -len(t["TOPLAM"][0]))
    if len(akis) == 2 and len(akis[0]["TOPLAM"][0]) == len(akis[1]["TOPLAM"][0]):
        def hata(sira):
            e = 0
            for st, ak in zip(stok, sira):
                tp = st["TOPLAM"]
                kur, kap = ak["TOPLAM"]
                e += sum(abs((tp[i] - tp[i - 1]) - (kur[i] - kap[i])) for i in range(1, min(len(tp), len(kur))))
            return e
        if hata(akis[::-1]) < hata(akis):
            akis.reverse()
    cikti = {}
    for y, t in zip(yillar, stok):
        cikti[("stok", y)] = t
    for y, t in zip(yillar, akis):
        cikti[("akis", y)] = t
    return cikti


def _tb_mersis(oturum, onceki):
    ana = TB_TABAN + "/istatistikler/bakanlik-istatistikleri/ic-ticaret-ve-tuketici-istatistikleri/sirket-bilgileri"
    r = _tb_al(oturum, ana)
    if r is None:
        return []
    from urllib.parse import unquote
    pdf = next((l for l in _tb_linkler(r.text, ana) if l.lower().endswith(".pdf") and "mers" in unquote(l).lower()), None)
    if not pdf:
        print("  MERSİS PDF'i bulunamadı")
        return []
    rp = _tb_al(oturum, pdf, 120)
    if rp is None:
        return []
    from pypdf import PdfReader
    metin = "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(rp.content)).pages)
    bl = _tb_mersis_ayristir(metin)
    if not bl:
        print("  MERSİS tanılama, metnin ilk satırları:")
        for x in [x for x in metin.splitlines() if x.strip()][:14]:
            print("    |", x[:110])
    print(f"  MERSİS: {len(bl)} blok okundu: {sorted(bl)}")
    stok, kur, kap = {}, {}, {}
    for (mod, yil), sat in bl.items():
        if mod == "stok":
            for t, v in sat.items():
                for i, x in enumerate(v):
                    stok.setdefault(t, {})[f"{yil}-{i + 1:02d}"] = x
        else:
            for t, (k, p) in sat.items():
                for i, (a, b) in enumerate(zip(k, p)):
                    kur.setdefault(t, {})[f"{yil}-{i + 1:02d}"] = a
                    kap.setdefault(t, {})[f"{yil}-{i + 1:02d}"] = b
    adlar = {"TOPLAM": "Toplam (tüm ticari işletmeler)"}
    cikti = []
    kay = "T.C. Ticaret Bakanlığı, MERSİS verileri (PDF'ten okundu, çeyreklik güncellenir)"
    for on, etiket, kaynak_sozluk in (("stok", "Faal ticari işletme sayısı", stok), ("kurulan", "Kurulan", kur), ("kapanan", "Kapanan", kap)):
        for t, p in kaynak_sozluk.items():
            if t == "Donatma İştiraki":
                continue
            ad = f"{etiket}: {adlar.get(t, t)}"
            sr = _tb_seri(_tb_kimlik(f"tb-mersis-{on}-", t), "Şirketler (MERSİS)", ad, "Adet", "Aylık", kay, p, onceki)
            if sr:
                cikti.append(sr)
    return cikti


# ---- 4) Esnaf ve Sanatkârlar Veri Bülteni (PDF, aylık)
def _tb_esnaf(oturum, onceki):
    ana = "http://esnafkoop.ticaret.gov.tr/yayinlar/e-bultenler"
    r = _tb_al(oturum, ana)
    if r is None:
        return []
    from urllib.parse import unquote
    pdfler = []
    for l in dict.fromkeys(_tb_linkler(r.text, ana)):
        ad = unquote(l).split("/")[-1].lower()
        if l.lower().endswith(".pdf") and "esnaf" in ad and "b\u00fclten" in ad and "kooperatif" not in ad:
            pdfler.append(l)
    print(f"  esnaf bülteni: {len(pdfler)} PDF")
    from pypdf import PdfReader
    top, isl, kad = {}, {}, {}
    for l in pdfler[:40]:
        rp = _tb_al(oturum, l, 90)
        if rp is None:
            continue
        try:
            metin = "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(rp.content)).pages[:2])
        except Exception as ex:
            print(f"  esnaf PDF okunamadı ({type(ex).__name__}): {unquote(l)[-50:]}")
            continue
        duz = " ".join(metin.split())
        dm = re.search(r"\b(" + "|".join(AYLAR) + r")\s+(20\d\d)\b", fold(duz).upper())
        sm = re.search(r"([\d.]{7,9})\s+esnaf\s+ve\s+sanatk\S+\s+ile\s+bu\s+esnaf\s+ve\s+sanatk\S+\s+ait\s+([\d.]{7,9})\s+esnaf\s+i\S+letmesi", duz, re.I)
        if not dm or not sm:
            print(f"  esnaf bülteni ayrıştırılamadı: {unquote(l)[-55:]}")
            continue
        d = f"{dm.group(2)}-{AYLAR[dm.group(1)]:02d}"
        a, b = int(sm.group(1).replace(".", "")), int(sm.group(2).replace(".", ""))
        if not (1_000_000 < a < 6_000_000 and 1_000_000 < b < 8_000_000):
            continue
        top[d], isl[d] = a, b
        km = re.search(r"kad\S+n\s+esnaf\s+ve\s+sanatk\S+\s+say\S+,?\s*([\d.]{6,9})", duz, re.I)
        if km:
            kad[d] = int(km.group(1).replace(".", ""))
    kay = "T.C. Ticaret Bakanlığı, Esnaf ve Sanatkârlar Veri Bülteni (PDF'ten okundu)"
    cikti = []
    for ad, p in (("Esnaf ve sanatkâr sayısı", top), ("Esnaf işletmesi sayısı", isl), ("Kadın esnaf ve sanatkâr sayısı", kad)):
        sr = _tb_seri(_tb_kimlik("tb-esnaf-", ad), "Esnaf", ad, "Kişi" if "sanat" in ad else "Adet", "Aylık", kay, p, onceki)
        if sr and p:
            cikti.append(sr)
    return cikti


def ticaret_modulu(args=None):
    """T.C. Ticaret Bakanlığı: aylık dış ticaret (Excel), beklenti anketi, MERSİS ve esnaf bülteni (PDF).
    Excel ve PDF kaynakları ayrı çalışır; biri başarısız olursa önceki seriler korunur. Anahtar gerekmez."""
    import requests
    oturum = requests.Session()
    oturum.headers["User-Agent"] = "makro-panel-kesif/1.0 (kamu verisi arastirmasi)"
    onceki = {}
    try:
        for s in json.loads(OUT.read_text(encoding="utf-8")).get("seriler", []):
            if s["id"].startswith("tb-"):
                onceki[s["id"]] = s
    except Exception:
        pass
    tum = []
    for ad, fn in (("dış ticaret (Excel)", _tb_dis_ticaret), ("beklenti anketi (PDF)", _tb_anket), ("MERSİS (PDF)", _tb_mersis),
                   ("esnaf bülteni (PDF)", _tb_esnaf)):
        try:
            yeni = fn(oturum, onceki)
        except Exception as ex:
            print(f"  {ad} atlandı: {type(ex).__name__}: {str(ex)[:120]}")
            yeni = []
        print(f"Ticaret {ad}: {len(yeni)} seri")
        tum += yeni
    var = {s["id"] for s in tum}
    uretilen = {re.match(r"tb-[a-z]+-", i).group(0) for i in var if re.match(r"tb-[a-z]+-", i)}
    for k, s in onceki.items():
        m = re.match(r"tb-[a-z]+-", k)
        if k not in var and not (m and m.group(0) in uretilen):
            tum.append(s)
            print(f"  önceki değer korundu: {s['n']}")
    for s in tum:
        print(f"  {s['id']}: {len(s['p'])} dönem, {s['p'][0][0]} → {s['p'][-1][0]} = {s['p'][-1][1]}")
    return tum



IMF_DIR = Path("imf")
IMF_GOSTERGE = {
    "NGDP_RPCH": ("Büyüme, IMF WEO (tahminli)", "%"),
    "PCPIPCH": ("Enflasyon, yıllık ortalama, IMF WEO (tahminli)", "%"),
    "LUR": ("İşsizlik oranı, IMF WEO (tahminli)", "%"),
    "GGXWDG_NGDP": ("Genel hükümet brüt borcu, % GSYH, IMF WEO (tahminli)", "%"),
    "GGXCNL_NGDP": ("Genel hükümet net borç verme/alma, % GSYH, IMF WEO (tahminli)", "%"),
    "BCA_NGDPD": ("Cari işlemler dengesi, % GSYH, IMF WEO (tahminli)", "%"),
}
AYLAR_TR = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]


def imf_weo_modulu():
    """imf/ klasöründeki en yeni IMF WEO CSV'sini (data.imf.org'dan indirilen tam veri tabanı ya da süzülmüş hali) okur.
    IMF yılda iki kez (Nisan, Ekim) yayımlar; yeni dosyayı klasöre yüklemek yeterlidir."""
    dosyalar = sorted(IMF_DIR.glob("*.csv"), key=lambda p: p.stat().st_mtime) if IMF_DIR.exists() else []
    if not dosyalar:
        print("IMF WEO: imf/ klasöründe CSV yok, atlandı")
        return []
    yol = dosyalar[-1]
    seri = {}
    with open(yol, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            parca = (row.get("SERIES_CODE") or "").split(".")
            if len(parca) < 2 or parca[0] not in ULKELER or parca[1] not in IMF_GOSTERGE:
                continue
            iso, ind = parca[0], parca[1]
            konu, birim = IMF_GOSTERGE[ind]
            yayin = (row.get("PUBLICATION_DATE") or "")[:7]
            try:
                etiket = f"{AYLAR_TR[int(yayin[5:7]) - 1]} {yayin[:4]}"
            except Exception:
                etiket = "son sürüm"
            gercek = (row.get("LATEST_ACTUAL_ANNUAL_DATA") or "").strip()
            src = f"IMF WEO {etiket}" + (f" (son gerçekleşen yıl {gercek}, sonrası tahmin)" if gercek else " (son yıllar tahmin)")
            p = []
            for y in range(1990, 2032):
                v = (row.get(str(y)) or "").strip()
                if v:
                    try:
                        p.append([str(y), round(float(v), 3)])
                    except ValueError:
                        pass
            if p:
                sid = f"imf-{ind}-{iso}"
                seri[sid] = dict(id=sid, g=f"Uluslararası › {konu}", n=f"{ULKELER[iso]} · {konu}", u=birim,
                                 f="Yıllık", src=src, p=p)
    print(f"IMF WEO: {yol.name} dosyasından {len(seri)} seri")
    return list(seri.values())


def _json_al(oturum, url, params=None, deneme=3, zaman=40):
    """Geçici hatalarda (zaman aşımı, 429, 5xx) bekleyip yeniden dener; 400/403/404 gibi kalıcı hatada bırakır."""
    import requests
    son = None
    for i in range(deneme):
        try:
            r = oturum.get(url, params=params, timeout=zaman)
            if r.status_code in (429, 500, 502, 503, 504):
                son = requests.exceptions.HTTPError(f"{r.status_code} geçici hata")
            else:
                r.raise_for_status()
                return r.json()
        except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
            son = e
        if i < deneme - 1:
            time.sleep(4 * 3 ** i)
    raise son


def uluslararasi_modulu(args=None):
    """Dünya Bankası WDI'dan (anahtarsız, herkese açık API) yıllık ülke kıyas serileri çeker."""
    import requests
    s = requests.Session()
    s.headers["User-Agent"] = "makro-panel (kamu verisi okuma)"
    seri, hata, art_arda = {}, [], 0
    kodlar = ";".join(ULKELER)
    for kod, konu, birim in ULKE_GOSTERGE:
        if art_arda >= 3:  # Dünya Bankası yanıt vermiyor görünüyor, boşuna beklemeyelim
            hata.append(f"{kod}: atlandı (art arda 3 gösterge yanıt vermedi)")
            continue
        g = f"Uluslararası › {konu}"
        try:
            veri = _json_al(s, f"https://api.worldbank.org/v2/country/{kodlar}/indicator/{kod}",
                            params={"format": "json", "per_page": 1000, "date": "2000:2026"})
            satirlar = veri[1] if isinstance(veri, list) and len(veri) > 1 and veri[1] else []
            for x in satirlar:
                if x.get("value") is None:
                    continue
                iso = x.get("countryiso3code") or ""
                if iso not in ULKELER:
                    continue
                sid = f"wb-{kod}-{iso}"
                e = seri.setdefault(sid, dict(id=sid, g=g, n=f"{ULKELER[iso]} · {konu}", u=birim, f="Yıllık",
                                              src="Dünya Bankası WDI", p={}))
                e["p"][str(x["date"])] = round(float(x["value"]), 3)
            art_arda = 0
        except Exception as ex:
            art_arda += 1
            hata.append(f"{kod}: {str(ex)[:120]}")
    cikti = []
    for e in seri.values():
        e["p"] = sorted([k, v] for k, v in e["p"].items())
        if e["p"]:
            cikti.append(e)
    try:
        cikti += imf_weo_modulu()
    except Exception as ex:
        print("IMF WEO dosyası okunamadı:", ex)
    try:
        cikti += eurostat_modulu(args)
    except Exception as ex:
        print("Eurostat modülü atlandı:", type(ex).__name__, str(ex)[:100])
    print(f"Uluslararası: {len(ULKE_GOSTERGE)} gösterge x {len(ULKELER)} ülke, {len(cikti)} seri, {len(hata)} hata")
    for h in hata:
        print("  hata:", h)
    return cikti


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--katalog", default=KATALOG)
    ap.add_argument("--bddk-baslangic", default="2026-01", help="BDDK verisinin başlangıç ayı (YYYY-AA)")
    ap.add_argument("--sadece", choices=["evds", "pdf", "bddk", "manuel", "icra", "tuik", "dis", "ticaret"])
    ap.add_argument("--icra-baslangic", default="2024-01", help="UYAP icra verisinin başlangıç ayı (YYYY-AA)")
    ap.add_argument("--dene", action="store_true", help="dosya yazmadan özet göster")
    ap.add_argument("--ekle", action="store_true", help="--sadece ticaret ile: yalnızca Ticaret serilerini data/veri.json'da güncelle, ötekilere dokunma")
    ap.add_argument("--bddk-tum", action="store_true", help="BDDK'nın tüm aylık (17) ve haftalık (9) sekmelerini data/bddk_tum.json'a yaz")
    ap.add_argument("--uluslararasi", action="store_true", help="Dünya Bankası ve IMF kıyas serilerini data/uluslararasi.json'a yaz")
    args = ap.parse_args()
    if args.uluslararasi and not args.bddk_tum:
        seri = uluslararasi_modulu(args)
        if seri and not args.dene:
            yol = OUT.parent / "uluslararasi.json"
            yol.parent.mkdir(exist_ok=True)
            yol.write_text(json.dumps(dict(guncelleme=date.today().isoformat(), seriler=seri), ensure_ascii=False,
                                      separators=(",", ":")), encoding="utf-8")
            print(f"{len(seri)} seri -> {yol}")
        return
    if args.bddk_tum:
        # Tam çalıştırma (GitHub Actions): BDDK tüm sekmeler + ana veri + uluslararası. Biri başarısız olursa
        # diğerleri yine yazılır, önceki dosya bozulmaz.
        OUT.parent.mkdir(exist_ok=True)
        seri = bddk_tum_modulu(args)
        if not args.dene:
            yol = OUT.parent / "bddk_tum.json"
            yol.write_text(json.dumps(dict(guncelleme=date.today().isoformat(), seriler=seri), ensure_ascii=False,
                                      separators=(",", ":")), encoding="utf-8")
            print(f"{len(seri)} seri -> {yol}")
        try:
            ulk = uluslararasi_modulu(args)
            if ulk and not args.dene:
                (OUT.parent / "uluslararasi.json").write_text(
                    json.dumps(dict(guncelleme=date.today().isoformat(), seriler=ulk), ensure_ascii=False,
                               separators=(",", ":")), encoding="utf-8")
        except Exception as ex:
            print("Uluslararası modül atlandı:", ex)
        args.bddk_tum = False  # aşağıdaki ana akış (EVDS, BDDK seçili, PDF, elle) da çalışsın
    modul = {"evds": evds_modulu, "pdf": pdf_modulu, "bddk": bddk_modulu, "icra": uyap_icra_modulu, "tuik": tuik_modulu, "dis": turkiye_dis_kaynak_modulu, "ticaret": ticaret_modulu, "manuel": manuel_modulu}
    tum = []
    for ad, fn in modul.items():
        if not args.sadece or args.sadece == ad:
            try:
                tum += fn(args)
            except Exception as ex:  # bir kaynağın hatası diğerlerini durdurmasın
                print(f"{ad} modülü atlandı: {type(ex).__name__}: {str(ex)[:120]}")
    if args.dene:
        print(f"\nToplam {len(tum)} seri (dosya yazılmadı)")
        return
    OUT.parent.mkdir(exist_ok=True)
    if args.sadece == "ticaret" and args.ekle:
        eski = json.loads(OUT.read_text(encoding="utf-8"))
        tum = [s for s in eski["seriler"] if not s["id"].startswith("tb-")] + tum
    OUT.write_text(json.dumps(dict(guncelleme=date.today().isoformat(), seriler=tum), ensure_ascii=False,
                              separators=(",", ":")), encoding="utf-8")
    print(f"\n{len(tum)} seri -> {OUT}")


if __name__ == "__main__":
    main()
