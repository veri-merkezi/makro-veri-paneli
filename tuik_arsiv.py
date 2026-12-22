"""TÜİK SDMX veri akışlarını tam geçmişiyle data/tuik/<akış>.json.gz dosyalarına yazar (tek seferlik arşiv, sonra seyrek güncelleme).
Büyük ya da yavaş akışlar yıl aralıklarına bölünerek çekilir. Kaldığı yerden devam eder (durum: data/tuik_arsiv_durum.csv).
Anahtar yalnızca TUIK_SDMX_API_KEY ortam değişkeninden okunur ve hiçbir yere yazdırılmaz."""
import collections, csv, gzip, io, json, os, sys, threading, time
from concurrent.futures import ThreadPoolExecutor
import requests
import tuik_profil as tp

KATALOG, DURUM, KLASOR = "data/tuik_katalog.csv", "data/tuik_arsiv_durum.csv", "data/tuik"
SURE = int(os.environ.get("ARSIV_SURE_DK", "50")) * 60
ISCI = int(os.environ.get("ARSIV_ISCI", "3"))
ZAMAN = int(os.environ.get("ARSIV_ZAMAN", "180"))
YENIDEN = os.environ.get("ARSIV_YENIDEN", "") == "1"      # hatalı akışları da yeniden dene
SADECE = [x for x in os.environ.get("ARSIV_AKIS", "").split(",") if x.strip()]  # belirli akışlar (deneme için)
ENFAZLA_BAYT = 90 * 1024 * 1024                           # GitHub 100 MB üstü dosyayı reddeder
SUTUN = ["id", "ad_tr", "durum", "boyutlar", "bolge_duzey", "bolge_boyut", "siklik", "seri_sayisi", "satir", "ilk_donem", "son_donem", "bayt", "parca", "sure_sn", "not"]
PENCERE = [(1900, 1999), (2000, 2009), (2010, 2014), (2015, 2017), (2018, 2019)] + [(y, y) for y in range(2020, time.gmtime().tm_year + 1)]
YAPI_DISI = tp.YAPI_DISI


def parca_cek(oturum, tok, akis_id, bas=None, son=None):
    params = {}
    if bas:
        params["startPeriod"], params["endPeriod"] = str(bas), str(son)
    t0 = time.time()
    tp.AKIS_ZAMAN = ZAMAN
    r, hata = tp.al(oturum, tok, f"data/{akis_id}/all", params=params, accept="application/vnd.sdmx.data+csv;version=2.0")
    return r, hata, time.time() - t0


def satirlari_isle(metin, boyutlar, seriler):
    """CSV metnini seriler sözlüğüne ekler: {boyut_kodlari demeti: {dönem: değer}}."""
    okuyucu = csv.DictReader(io.StringIO(metin))
    n = 0
    for x in okuyucu:
        d = x.get("TIME_PERIOD", "")
        v = x.get("OBS_VALUE", "")
        if not d:
            continue
        anahtar = tuple(x.get(b, "") for b in boyutlar)
        try:
            deger = float(v) if v not in ("", "NaN") else None
        except ValueError:
            deger = None
        seriler[anahtar][d] = deger
        n += 1
    return n


SIRA = {"il": 4, "ibbs2": 3, "ibbs1": 2, "ulke_ya_da_diger": 1, "diger": 0, "yok": 0}


def bolge_bul(sira, kodlar, liste, seriler):
    """İl ya da bölge kırılımı REF_AREA'da olmayabilir (örn. nüfusta IKAMET_YERI). Veride geçen değerleri taşıyan her boyuta bakılır, en ayrıntılı düzey seçilir."""
    en = ("yok", "")
    for j, b in enumerate(sira):
        kul = {k[j] for k in seriler}
        if len(kul) < 2 or b not in liste or liste[b] not in kodlar:
            continue
        ad = kodlar[liste[b]]
        d = tp.bolge_duzey([ad.get(k, k) for k in kul])
        if SIRA[d] > SIRA[en[0]]:
            en = (d, b)
    return en


def akis_isle(oturum, tok, a):
    s = {k: "" for k in SUTUN}
    s["id"], s["ad_tr"] = a["id"], a["ad_tr"]
    t0 = time.time()
    r, hata = tp.al(oturum, tok, f"dataflow/TR/{a['id']}/latest", params={"references": "descendants"})
    if r is None or hata:
        s["durum"], s["not"] = "yapı alınamadı", hata
        return s
    try:
        sira, liste = tp.yapi(r.content)
    except Exception:
        s["durum"] = "yapı okunamadı"
        return s
    kodlar = liste.get("_kod", {})
    s["boyutlar"] = " ".join(sira)
    seriler = collections.defaultdict(dict)
    satir, parca, eksik = 0, 0, []
    # önce tüm akışı tek istekte dene, olmazsa pencerelere böl
    r, hata, sn = parca_cek(oturum, tok, a["id"])
    if r is not None and not hata:
        satir += satirlari_isle(r.content.decode("utf-8", errors="replace"), sira, seriler)
        parca = 1
    else:
        ilk_hata = hata
        for b, e in PENCERE:
            r, hata, sn = parca_cek(oturum, tok, a["id"], b, e)
            if r is None or hata:
                if hata == "HTTP 404":   # bu dönemde veri yok
                    continue
                if b != e:               # pencereyi yıllara böl
                    for y in range(b, e + 1):
                        r2, h2, _ = parca_cek(oturum, tok, a["id"], y, y)
                        if r2 is None or h2:
                            if h2 != "HTTP 404":
                                eksik.append(str(y))
                            continue
                        satir += satirlari_isle(r2.content.decode("utf-8", errors="replace"), sira, seriler)
                        parca += 1
                else:
                    eksik.append(str(b))
                continue
            satir += satirlari_isle(r.content.decode("utf-8", errors="replace"), sira, seriler)
            parca += 1
    s["parca"], s["satir"], s["seri_sayisi"] = parca, satir, len(seriler)
    if not seriler:
        s["durum"], s["not"] = ("veri alınamadı", ilk_hata if parca == 0 and 'ilk_hata' in dir() else "") if eksik or parca == 0 else ("boş", "")
        return s
    s["bolge_duzey"], s["bolge_boyut"] = bolge_bul(sira, kodlar, liste, seriler)
    donemler = sorted({d for p in seriler.values() for d in p})
    s["ilk_donem"], s["son_donem"] = donemler[0], donemler[-1]
    freq = sorted({k[sira.index("FREQ")] for k in seriler}) if "FREQ" in sira else []
    s["siklik"] = " ".join(freq)
    # yalnızca kullanılan kodların etiketleri
    kullanilan = {}
    for j, b in enumerate(sira):
        if b in liste and liste[b] in kodlar:
            ad = kodlar[liste[b]]
            kullanilan[b] = {k: ad.get(k, "") for k in {x[j] for x in seriler}}
    veri = {"id": a["id"], "ad": a["ad_tr"], "boyutlar": sira, "kodlar": kullanilan, "donemler": donemler,
            "seriler": [{"k": list(k), "p": [p.get(d) for d in donemler]} for k, p in seriler.items()],
            "eksik": eksik}
    ham = json.dumps(veri, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    sik = gzip.compress(ham, 9)
    s["bayt"] = len(sik)
    if len(sik) > ENFAZLA_BAYT:
        s["durum"], s["not"] = "çok büyük", f"{len(sik) // 1048576} MB"
        return s
    os.makedirs(KLASOR, exist_ok=True)
    with open(f"{KLASOR}/{a['id']}.json.gz", "wb") as f:
        f.write(sik)
    s["durum"] = "eksik parça" if eksik else "tamam"
    s["not"] = ("eksik: " + ",".join(eksik[:8])) if eksik else ""
    s["sure_sn"] = round(time.time() - t0)
    return s


def yaz(akislar, durum):
    with open(DURUM, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=SUTUN)
        w.writeheader()
        for a in akislar:
            if a["id"] in durum:
                w.writerow({k: durum[a["id"]].get(k, "") for k in SUTUN})


def main():
    anahtar = os.environ.get("TUIK_SDMX_API_KEY", "").strip()
    if not anahtar:
        sys.exit("TUIK_SDMX_API_KEY bulunamadı.")
    akislar = list(csv.DictReader(open(KATALOG, encoding="utf-8")))
    if SADECE:
        akislar = [a for a in akislar if a["id"] in SADECE]
    durum = {}
    if os.path.exists(DURUM):
        for s in csv.DictReader(open(DURUM, encoding="utf-8")):
            durum[s["id"]] = s
    for a in akislar:   # bölge boyutu eksik eski satırlar: ağ kullanmadan arşiv dosyasından yeniden hesapla
        e = durum.get(a["id"])
        yol = f"{KLASOR}/{a['id']}.json.gz"
        if e and e.get("durum") in ("tamam", "eksik parça") and not e.get("bolge_boyut") and os.path.exists(yol):
            d = json.load(gzip.open(yol))
            kod = {b: {c: n for c, n in v.items()} for b, v in d["kodlar"].items()}
            sira = d["boyutlar"]
            kul = [(b, kod[b].values()) for b in sira if b in kod and len(kod[b]) > 1]
            en = ("yok", "")
            for b, adlar in kul:
                dz = tp.bolge_duzey(list(adlar))
                if SIRA[dz] > SIRA[en[0]]:
                    en = (dz, b)
            e["bolge_duzey"], e["bolge_boyut"] = en
    bitmis = {"tamam", "boş", "eksik parça", "çok büyük"} if not YENIDEN else {"tamam", "boş", "çok büyük"}
    isler = [a for a in akislar if durum.get(a["id"], {}).get("durum") not in bitmis]
    print(f"{len(akislar)} akış, {len(isler)} iş bekliyor, {ISCI} işçi, zaman aşımı {ZAMAN} sn", flush=True)
    kilit, yerel = threading.Lock(), threading.local()
    tok = [tp.token(requests.Session(), anahtar), anahtar]
    bas = time.time()
    sayac = [0]

    def is_yap(a):
        if time.time() - bas > SURE:
            return
        if not hasattr(yerel, "o"):
            yerel.o = requests.Session()
        try:
            s = akis_isle(yerel.o, tok, a)
        except Exception as ex:
            s = {k: "" for k in SUTUN}
            s.update(id=a["id"], ad_tr=a["ad_tr"], durum="beklenmeyen hata", **{"not": type(ex).__name__})
        with kilit:
            durum[a["id"]] = s
            sayac[0] += 1
            print(f"  {a['id']}: {s['durum']} seri={s['seri_sayisi']} satir={s['satir']} parca={s['parca']} bolge={s['bolge_duzey']} {s['bayt']}B {s['sure_sn']}sn {s['not']}", flush=True)
            if sayac[0] % 5 == 0:
                yaz(akislar, durum)

    with ThreadPoolExecutor(max_workers=ISCI) as ex:
        list(ex.map(is_yap, isler))
    yaz(akislar, durum)
    kalan = [a for a in akislar if durum.get(a["id"], {}).get("durum") not in bitmis]
    d = collections.Counter(durum[a["id"]]["durum"] for a in akislar if a["id"] in durum)
    toplam = sum(int(durum[a["id"]]["bayt"] or 0) for a in akislar if a["id"] in durum)
    print("Özet:", dict(d), "| arşiv boyutu:", round(toplam / 1048576, 1), "MB | kalan:", len(kalan), flush=True)


if __name__ == "__main__":
    main()
