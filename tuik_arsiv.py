"""TÜİK SDMX veri akışlarını tam geçmişiyle data/tuik/<akış>.json.gz dosyalarına yazar (tek seferlik arşiv, sonra seyrek güncelleme).
Büyük ya da yavaş akışlar yıl aralıklarına bölünerek çekilir. Kaldığı yerden devam eder (durum: data/tuik_arsiv_durum.csv).
Anahtar yalnızca TUIK_SDMX_API_KEY ortam değişkeninden okunur ve hiçbir yere yazdırılmaz."""
import collections, csv, gzip, io, json, os, sys, threading, time
from concurrent.futures import ThreadPoolExecutor
import requests
import tuik_profil as tp

KATALOG, DURUM, KLASOR = "data/tuik_katalog.csv", "data/tuik_arsiv_durum.csv", "data/tuik"
SURE = int(os.environ.get("ARSIV_SURE_DK", "48")) * 60
ISCI = int(os.environ.get("ARSIV_ISCI", "3"))
ZAMAN = int(os.environ.get("ARSIV_ZAMAN", "180"))
YENIDEN = os.environ.get("ARSIV_YENIDEN", "") == "1"
ENFAZLA_DENEME = 3   # bu kadar denemede başarısız akıştan vazgeçilir (ARSIV_YENIDEN=1 ile yeniden denenir)      # hatalı akışları da yeniden dene
SADECE = [x for x in os.environ.get("ARSIV_AKIS", "").split(",") if x.strip()]  # belirli akışlar (deneme için)
ENFAZLA_BAYT = 90 * 1024 * 1024                           # GitHub 100 MB üstü dosyayı reddeder
SUTUN = ["id", "ad_tr", "durum", "boyutlar", "bolge_duzey", "bolge_boyut", "siklik", "mod", "seri_sayisi", "satir", "ilk_donem", "son_donem", "bayt", "parca", "sure_sn", "deneme", "not"]
PENCERE = [(1900, 1999), (2000, 2009), (2010, 2014), (2015, 2017), (2018, 2019)] + [(y, y) for y in range(2020, time.gmtime().tm_year + 1)]
YAPI_DISI = tp.YAPI_DISI


AKIS_SURE = int(os.environ.get("ARSIV_AKIS_SURE", "300"))   # bir akış için toplam saniye
ENFAZLA_YANIT = 250 * 1024 * 1024                           # tek yanıt bundan büyükse pencerelere bölünür
JSON_ACCEPT = "application/vnd.sdmx.data+json;version=1.0.0"
CSV_ACCEPT = "application/vnd.sdmx.data+csv;version=2.0"
tok_kilit = threading.Lock()


class Yanit:
    def __init__(self, durum, icerik=b""):
        self.status_code, self.content = durum, icerik


def token_yenile(tok, anahtar):
    """Token alınamazsa None döner (sys.exit çağırmaz, çalışma sürsün)."""
    with tok_kilit:
        for _ in range(3):
            try:
                r = requests.post(tp.TOKEN_URL, data={"grant_type": "password", "client_id": "nsi-ws-consumer", "api_key": anahtar}, timeout=30)
                if r.status_code == 200:
                    tok[0], tok[2] = r.json()["access_token"], time.time()
                    return True
            except Exception:
                pass
            time.sleep(3)
    return False


def al(oturum, tok, yol, params=None, accept=None, toplam=ZAMAN, bitis=None):
    """GET; toplam süre sınırlı (yanıt yavaş akıyorsa da kesilir). Döner: (Yanit|None, hata metni)."""
    if time.time() - tok[2] > 120:
        token_yenile(tok, tok[1])
    son = "başarısız"
    for deneme in range(3):
        t0 = time.time()
        sinir = min(toplam, (bitis - t0) if bitis else toplam)
        if sinir < 5:
            return None, "süre doldu"
        try:
            baslik = {"Authorization": f"Bearer {tok[0]}"}
            if accept:
                baslik["Accept"] = accept
            r = oturum.get(tp.TABAN + yol, params=params, headers=baslik, timeout=(15, 240), stream=True)
            if r.status_code == 401:
                r.close()
                token_yenile(tok, tok[1])
                son = "HTTP 401"
                continue
            if r.status_code != 200:
                r.close()
                if r.status_code in (429, 500, 502, 503, 504):
                    son = f"HTTP {r.status_code}"
                    time.sleep(5)
                    continue
                return None, f"HTTP {r.status_code}"
            parcalar, n = [], 0
            for p in r.iter_content(8192):
                parcalar.append(p)
                n += len(p)
                if time.time() - t0 > sinir:
                    r.close()
                    return None, "toplam süre aşıldı"
                if n > ENFAZLA_YANIT:
                    r.close()
                    return None, "yanıt çok büyük"
            return Yanit(200, b"".join(parcalar)), ""
        except requests.exceptions.RequestException as ex:
            son = type(ex).__name__
            time.sleep(3)
    return None, son


def parca_cek(oturum, tok, akis_id, bas=None, son=None, accept=CSV_ACCEPT, bitis=None):
    params = {}
    if bas:
        params["startPeriod"], params["endPeriod"] = str(bas), str(son)
    t0 = time.time()
    r, hata = al(oturum, tok, f"data/{akis_id}/all", params=params, accept=accept, bitis=bitis)
    return r, hata, time.time() - t0


def _ad(v):
    """SDMX-JSON değer adı: düz metin ya da {'tr': .., 'en': ..} olabilir."""
    n = v.get("names") or v.get("name") or ""
    if isinstance(n, dict):
        return n.get("tr") or n.get("en") or next(iter(n.values()), "")
    return n or ""


def json_isle(metin, seriler, adlar):
    """SDMX-JSON 1.0 veri mesajını seriler sözlüğüne ekler. adlar: {boyut: {kod: ad}} güncellenir. Döner: (boyut sırası, satır sayısı)."""
    m = json.loads(metin)
    veri = m.get("data", m)
    yapi = veri["structure"]["dimensions"]
    sd = yapi.get("series", [])
    gd = yapi.get("observation", [])
    zaman = next((d for d in gd if d["id"] == "TIME_PERIOD"), gd[0] if gd else None)
    if zaman is None:
        raise ValueError("zaman boyutu yok")
    donemler = [v.get("id") for v in zaman["values"]]
    sira = [d["id"] for d in sd]
    for d in sd:
        a = adlar.setdefault(d["id"], {})
        for v in d["values"]:
            a[v["id"]] = _ad(v)
    n = 0
    for set_ in veri.get("dataSets", []):
        for anahtar, ser in set_.get("series", {}).items():
            idx = [int(i) for i in anahtar.split(":")]
            kod = tuple(sd[j]["values"][i]["id"] for j, i in enumerate(idx))
            hedef = seriler[kod]
            for t, gozlem in ser.get("observations", {}).items():
                v = gozlem[0] if gozlem else None
                try:
                    hedef[donemler[int(t)]] = float(v) if v is not None else None
                except (TypeError, ValueError):
                    hedef[donemler[int(t)]] = None
                n += 1
    return sira, n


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


def bolge_bul(sira, adlar, seriler):
    """İl ya da bölge kırılımı REF_AREA'da olmayabilir (örn. nüfusta IKAMET_YERI). Veride geçen değerleri taşıyan her boyuta bakılır, en ayrıntılı düzey seçilir."""
    en = ("yok", "")
    for j, b in enumerate(sira):
        kul = {k[j] for k in seriler}
        if len(kul) < 2:
            continue
        ad = adlar.get(b, {})
        d = tp.bolge_duzey([ad.get(k) or k for k in kul])
        if SIRA[d] > SIRA[en[0]]:
            en = (d, b)
    return en


def akis_isle(oturum, tok, a):
    s = {k: "" for k in SUTUN}
    s["id"], s["ad_tr"] = a["id"], a["ad_tr"]
    t0 = time.time()
    bitis = t0 + AKIS_SURE
    seriler = collections.defaultdict(dict)
    adlar, sira = {}, []
    satir, parca, eksik, ilk_hata = 0, 0, [], ""
    mod = "csv"   # tanı: SDMX-JSON istekleri sunucuda takılıyor, CSV hızlı (TÜFE 2 sn, 11 MB'lık T16 35 sn)

    def al_json(bas=None, son=None):
        nonlocal sira, satir, parca
        r, hata, _ = parca_cek(oturum, tok, a["id"], bas, son, JSON_ACCEPT, bitis)
        if r is None or hata:
            return False, hata
        try:
            sira_, n = json_isle(r.content.decode("utf-8", errors="replace"), seriler, adlar)
        except Exception as ex:
            return False, "json okunamadı: " + type(ex).__name__
        sira = sira or sira_
        satir += n
        parca += 1
        return True, ""

    # 1) SDMX-JSON (yapı sorgusu gerekmez, etiketler yanıtta), tüm akış tek istekte
    ok, hata = False, ""
    if mod == "json":
        ok, hata = al_json()
        if not ok:
            ilk_hata = hata
            if hata.startswith("json okunamadı") or hata in ("HTTP 406", "HTTP 400", "HTTP 415"):
                mod = "csv"
    csv_liste = {}
    if mod == "csv":
        r, h = al(oturum, tok, f"dataflow/TR/{a['id']}/latest", params={"references": "descendants"}, bitis=bitis)
        if r is None or h:
            s["durum"], s["not"] = "yapı alınamadı", h
            return s
        try:
            sira, liste = tp.yapi(r.content)
        except Exception:
            s["durum"] = "yapı okunamadı"
            return s
        kodlar = liste.get("_kod", {})
        for b in sira:
            if b in liste and liste[b] in kodlar:
                adlar[b] = dict(kodlar[liste[b]])
        csv_liste = liste
        ok, hata = False, ilk_hata
        r, hata, _ = parca_cek(oturum, tok, a["id"], accept=CSV_ACCEPT, bitis=bitis)
        if r is not None and not hata:
            satir += satirlari_isle(r.content.decode("utf-8", errors="replace"), sira, seriler)
            parca, ok = 1, True
        else:
            ilk_hata = hata

    # 2) olmadıysa yıl pencerelerine böl
    if not ok:
        def pencere(bas, son):
            if mod == "json":
                return al_json(bas, son)
            r, h, _ = parca_cek(oturum, tok, a["id"], bas, son, CSV_ACCEPT, bitis)
            if r is None or h:
                return False, h
            nonlocal satir, parca
            satir += satirlari_isle(r.content.decode("utf-8", errors="replace"), sira, seriler)
            parca += 1
            return True, ""
        for b, e in PENCERE:
            if time.time() > bitis:
                eksik.append(f"{b}+")
                break
            ok2, h = pencere(b, e)
            if ok2 or h == "HTTP 404":
                continue
            if b != e:
                for y in range(b, e + 1):
                    if time.time() > bitis:
                        eksik.append(f"{y}+")
                        break
                    ok3, h3 = pencere(y, y)
                    if not ok3 and h3 != "HTTP 404":
                        eksik.append(str(y))
            else:
                eksik.append(str(b))
    s["parca"], s["satir"], s["seri_sayisi"] = parca, satir, len(seriler)
    s["mod"] = mod
    s["boyutlar"] = " ".join(sira)
    if not seriler:
        s["durum"] = "boş" if (parca > 0 and not eksik) else "veri alınamadı"
        s["not"] = ilk_hata if s["durum"] == "veri alınamadı" else ""
        s["sure_sn"] = round(time.time() - t0)
        return s
    s["bolge_duzey"], s["bolge_boyut"] = bolge_bul(sira, adlar, seriler)
    donemler = sorted({d for p in seriler.values() for d in p})
    s["ilk_donem"], s["son_donem"] = donemler[0], donemler[-1]
    s["siklik"] = " ".join(sorted({k[sira.index("FREQ")] for k in seriler})) if "FREQ" in sira else ""
    kullanilan = {b: {k: adlar.get(b, {}).get(k, "") for k in {x[j] for x in seriler}} for j, b in enumerate(sira)}
    veri = {"id": a["id"], "ad": a["ad_tr"], "boyutlar": sira, "kodlar": kullanilan, "donemler": donemler,
            "seriler": [{"k": list(k), "p": [p.get(d) for d in donemler]} for k, p in seriler.items()], "eksik": eksik}
    sik = gzip.compress(json.dumps(veri, ensure_ascii=False, separators=(",", ":")).encode("utf-8"), 9)
    s["bayt"] = len(sik)
    s["sure_sn"] = round(time.time() - t0)
    if len(sik) > ENFAZLA_BAYT:
        s["durum"], s["not"] = "çok büyük", f"{len(sik) // 1048576} MB"
        return s
    os.makedirs(KLASOR, exist_ok=True)
    yol = f"{KLASOR}/{a['id']}.json.gz"
    with open(yol + ".gecici", "wb") as f:     # yarım dosya hiç görünmesin: önce geçici, sonra yeniden adlandır
        f.write(sik)
    os.replace(yol + ".gecici", yol)
    s["durum"] = "eksik parça" if eksik else "tamam"
    s["not"] = ("eksik: " + ",".join(eksik[:8])) if eksik else ""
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
    def bitti(a):
        e = durum.get(a["id"], {})
        return e.get("durum") in bitmis or (not YENIDEN and int(e.get("deneme") or 0) >= ENFAZLA_DENEME and e.get("durum"))
    isler = [a for a in akislar if not bitti(a)]
    isler.sort(key=lambda a: 1 if a["id"] in durum else 0)   # hiç denenmemişler önce, hatalılar sona
    print(f"{len(akislar)} akış, {len(isler)} iş bekliyor, {ISCI} işçi, zaman aşımı {ZAMAN} sn", flush=True)
    kilit, yerel = threading.Lock(), threading.local()
    tok = [None, anahtar, 0]
    if not token_yenile(tok, anahtar):
        sys.exit("Token alınamadı.")
    bas = time.time()
    sayac, basarili = [0], [0]

    def is_yap(a):
        if time.time() - bas > SURE:
            return
        if not hasattr(yerel, "o"):
            yerel.o = requests.Session()
        try:
            s = akis_isle(yerel.o, tok, a)
        except BaseException as ex:
            s = {k: "" for k in SUTUN}
            s.update(id=a["id"], ad_tr=a["ad_tr"], durum="beklenmeyen hata", **{"not": type(ex).__name__})
        with kilit:
            eski = durum.get(a["id"], {})
            s["deneme"] = int(eski.get("deneme") or 0) + 1
            if s["durum"] not in ("tamam", "boş", "eksik parça") and eski.get("durum") == "tamam" and os.path.exists(f"{KLASOR}/{a['id']}.json.gz"):
                s = dict(eski)   # önceden başarıyla alınmış arşiv dosyası varsa durum bozulmasın
            durum[a["id"]] = s
            sayac[0] += 1
            basarili[0] += 1 if s["durum"] in ("tamam", "boş", "eksik parça") else 0
            print(f"  {a['id']}: {s['durum']} seri={s['seri_sayisi']} satir={s['satir']} mod={s['mod']} parca={s['parca']} bolge={s['bolge_duzey']} {s['bayt']}B {s['sure_sn']}sn {s['not']}", flush=True)
            if sayac[0] % 5 == 0:
                yaz(akislar, durum)

    with ThreadPoolExecutor(max_workers=ISCI) as ex:
        list(ex.map(is_yap, isler))
    yaz(akislar, durum)
    kalan = [a for a in akislar if not bitti(a)]
    tamam_say = sum(1 for a in akislar if durum.get(a["id"], {}).get("durum") in ("tamam", "boş", "eksik parça"))
    ozet = {"zaman": time.strftime("%Y-%m-%d %H:%M:%S", time.gmtime()) + " UTC", "toplam": len(akislar), "kalan": len(kalan), "tamam": tamam_say,
            "bu_calismada_islenen": sayac[0], "bu_calismada_basarili": basarili[0], "vazgecilen": sum(1 for a in akislar if durum.get(a["id"]) and durum[a["id"]]["durum"] not in bitmis and bitti(a))}
    with open("data/tuik_arsiv_ozet.json", "w", encoding="utf-8") as f:
        json.dump(ozet, f, ensure_ascii=False, indent=1)
    d = collections.Counter(durum[a["id"]]["durum"] for a in akislar if a["id"] in durum)
    toplam = sum(int(durum[a["id"]]["bayt"] or 0) for a in akislar if a["id"] in durum)
    print("Özet:", dict(d), "| arşiv boyutu:", round(toplam / 1048576, 1), "MB | kalan:", len(kalan), flush=True)


if __name__ == "__main__":
    main()
