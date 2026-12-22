"""TÜİK SDMX veri akışlarının profilini çıkarır: boyutlar, sıklık, seri ve satır sayısı, bölge (il) kırılımı, yanıt süresi.
Sadece okur, panele veri eklemez. Sonuç: data/tuik_profil.csv. Kaldığı yerden devam eder (tamamlanan akışlar atlanır).
Anahtar yalnızca TUIK_SDMX_API_KEY ortam değişkeninden okunur ve hiçbir yere yazdırılmaz."""
import collections, csv, io, os, re, sys, time
import xml.etree.ElementTree as ET
import requests

TOKEN_URL = "https://giris.tuik.gov.tr/realms/web/protocol/openid-connect/token"
TABAN = "https://nsiws.tuik.gov.tr/rest/"
KATALOG, CIKTI = "data/tuik_katalog.csv", "data/tuik_profil.csv"
SURE = int(os.environ.get("PROFIL_SURE_DK", "50")) * 60   # toplam çalışma süresi
AKIS_ZAMAN = 90                                           # tek istek için saniye
BASLANGIC = os.environ.get("PROFIL_BASLANGIC", "2025")    # veri çekiminde ilk yıl: dönem sayısı ve boyutu sınırlı kalsın
SUTUN = ["id", "ad_tr", "durum", "boyutlar", "boyut_sayisi", "siklik", "bolge_kod_sayisi", "bolge_duzey", "il_kirilimi", "seri_sayisi",
         "satir", "ilk_donem", "son_donem", "bayt", "yapi_sn", "veri_sn", "not"]
YAPI_DISI = {"STRUCTURE", "STRUCTURE_ID", "ACTION", "TIME_PERIOD", "OBS_VALUE", "UNIT_MEASURE", "OBS_STATUS", "DECIMAL",
             "TIME_FORMAT", "UNIT_MULT", "CONF_STATUS", "OBS_CONF", "OBS_PRE_BREAK"}
ad = lambda e: e.tag.split("}")[-1]


def token(oturum, anahtar):
    r = oturum.post(TOKEN_URL, data={"grant_type": "password", "client_id": "nsi-ws-consumer", "api_key": anahtar}, timeout=30)
    if r.status_code != 200:
        sys.exit(f"Token alınamadı (HTTP {r.status_code}).")
    return r.json()["access_token"]


def al(oturum, tok, yol, params=None, accept=None):
    baslik = {"Authorization": f"Bearer {tok[0]}"}
    if accept:
        baslik["Accept"] = accept
    son = "başarısız"
    for i in range(2):
        try:
            r = oturum.get(TABAN + yol, params=params, headers=baslik, timeout=(20, AKIS_ZAMAN))
        except requests.exceptions.RequestException as ex:
            son = type(ex).__name__
            time.sleep(3)
            continue
        if r.status_code == 401:
            tok[0] = token(oturum, tok[1])
            baslik["Authorization"] = f"Bearer {tok[0]}"
            continue
        if r.status_code in (429, 500, 502, 503, 504):
            son = f"HTTP {r.status_code}"
            time.sleep(5)
            continue
        return r, ("" if r.status_code == 200 else f"HTTP {r.status_code}")
    return None, son


def yapi(xml):
    kok = ET.fromstring(xml)
    sira, liste = [], {}
    for e in kok.iter():
        if ad(e) == "Dimension" and e.attrib.get("id") and e.attrib["id"] != "TIME_PERIOD":
            sira.append(e.attrib["id"])
            for x in e.iter():
                if ad(x) == "Enumeration":
                    for r in x:
                        liste[e.attrib["id"]] = r.attrib.get("id")
        elif ad(e) == "Codelist" and e.attrib.get("id"):
            sozluk = {}
            for c in e:
                if ad(c) == "Code":
                    isim = {n.attrib.get("{http://www.w3.org/XML/1998/namespace}lang", "?"): (n.text or "").strip() for n in c if ad(n) == "Name"}
                    sozluk[c.attrib.get("id", "")] = isim.get("tr") or isim.get("en") or ""
            liste.setdefault("_kod", {})[e.attrib["id"]] = sozluk
    return sira, liste


def _katla(x):
    t = {"İ": "i", "I": "i", "ı": "i", "Ş": "s", "ş": "s", "Ç": "c", "ç": "c", "Ğ": "g", "ğ": "g", "Ü": "u", "ü": "u", "Ö": "o", "ö": "o"}
    return "".join(t.get(c, c) for c in x).lower()


IL_ORNEK = {"ankara", "izmir", "istanbul", "adana", "sivas", "van", "trabzon", "konya", "bursa", "antalya"}
BOLGE_ORNEK = {"istanbul", "bati marmara", "ege", "dogu marmara", "bati anadolu", "akdeniz", "orta anadolu", "bati karadeniz", "dogu karadeniz", "kuzeydogu anadolu", "ortadogu anadolu", "guneydogu anadolu"}


def bolge_duzey(adlar):
    """Bölge adlarına bakarak düzey: il (81 ile yakın), ibbs2 (26 bölge), ibbs1 (12 bölge), ulke ya da yok."""
    n = len(adlar)
    k = {_katla(a) for a in adlar}
    il_say = sum(1 for x in k if any(x == o or x.startswith(o + " ") for o in IL_ORNEK))
    bolge_say = sum(1 for x in k if any(o in x for o in BOLGE_ORNEK))
    if il_say >= 7 and n >= 70:
        return "il"
    if bolge_say >= 5 and 20 <= n <= 70:
        return "ibbs2"
    if bolge_say >= 5:
        return "ibbs1"
    if n >= 70:
        return "ulke_ya_da_diger"
    return "yok" if n <= 1 else "diger"


def profil(oturum, tok, akis, sadece_yapi=False):
    s = {k: "" for k in SUTUN}
    s["id"], s["ad_tr"] = akis["id"], akis["ad_tr"]
    t0 = time.time()
    r, hata = al(oturum, tok, f"dataflow/TR/{akis['id']}/latest", params={"references": "descendants"})
    s["yapi_sn"] = round(time.time() - t0, 1)
    if r is None or hata:
        s["durum"], s["not"] = "yapı alınamadı", hata
        return s
    try:
        sira, liste = yapi(r.content)
    except ET.ParseError:
        s["durum"], s["not"] = "yapı okunamadı", ""
        return s
    s["boyutlar"] = " ".join(sira)
    s["boyut_sayisi"] = len(sira)
    kodlar = liste.get("_kod", {})
    if "REF_AREA" in liste and liste["REF_AREA"] in kodlar:
        k = kodlar[liste["REF_AREA"]]
        s["bolge_kod_sayisi"] = len(k)
        s["bolge_duzey"] = bolge_duzey(list(k.values()))
        s["il_kirilimi"] = int(s["bolge_duzey"] == "il")
    elif "REF_AREA" not in liste:
        s["bolge_duzey"], s["il_kirilimi"] = "yok", 0
    if sadece_yapi:
        return s
    t0 = time.time()
    r, hata = al(oturum, tok, f"data/{akis['id']}/all", params={"startPeriod": BASLANGIC}, accept="application/vnd.sdmx.data+csv;version=2.0")
    s["veri_sn"] = round(time.time() - t0, 1)
    if r is None or hata:
        s["durum"], s["not"] = "veri alınamadı", hata
        return s
    s["bayt"] = len(r.content)
    satir = list(csv.DictReader(io.StringIO(r.content.decode("utf-8", errors="replace"))))
    s["satir"] = len(satir)
    if not satir:
        s["durum"] = "boş"
        return s
    sut = [c for c in satir[0] if c not in YAPI_DISI]
    seriler = {tuple(x.get(c, "") for c in sut) for x in satir}
    donemler = sorted({x.get("TIME_PERIOD", "") for x in satir if x.get("TIME_PERIOD")})
    s["seri_sayisi"] = len(seriler)
    s["ilk_donem"], s["son_donem"] = (donemler[0], donemler[-1]) if donemler else ("", "")
    s["siklik"] = " ".join(sorted({x.get("FREQ", "") for x in satir if x.get("FREQ")}))
    s["durum"] = "tamam"
    return s


def main():
    from concurrent.futures import ThreadPoolExecutor
    import threading
    anahtar = os.environ.get("TUIK_SDMX_API_KEY", "").strip()
    if not anahtar:
        sys.exit("TUIK_SDMX_API_KEY bulunamadı.")
    isci = int(os.environ.get("PROFIL_ISCI", "6"))
    akislar = list(csv.DictReader(open(KATALOG, encoding="utf-8")))
    biten = {}
    if os.path.exists(CIKTI):
        for s in csv.DictReader(open(CIKTI, encoding="utf-8")):
            biten[s["id"]] = s
    # tamamlanmış ama bölge düzeyi yazılmamış eski satırlarda yalnızca yapı yeniden okunur; veri tekrar çekilmez
    isler = []
    for a in akislar:
        eski = biten.get(a["id"])
        if eski and eski.get("durum") in ("tamam", "boş"):
            if not eski.get("bolge_duzey"):
                isler.append((a, True))
        else:
            isler.append((a, False))
    print(f"{len(akislar)} akış, {len(isler)} iş bekliyor, {isci} paralel işçi")
    yerel, kilit = threading.local(), threading.Lock()
    tok = [token(requests.Session(), anahtar), anahtar]
    bas = time.time()
    yeni = [0]

    def is_yap(is_):
        a, sadece_yapi = is_
        if time.time() - bas > SURE:
            return
        if not hasattr(yerel, "o"):
            yerel.o = requests.Session()
        s = profil(yerel.o, tok, a, sadece_yapi)
        with kilit:
            if sadece_yapi:
                eski = dict(biten[a["id"]])
                for k in ("boyutlar", "boyut_sayisi", "bolge_kod_sayisi", "bolge_duzey", "il_kirilimi"):
                    eski[k] = s[k]
                biten[a["id"]] = eski
            else:
                biten[a["id"]] = s
            yeni[0] += 1
            print(f"  {a['id']}: {biten[a['id']]['durum']} seri={biten[a['id']]['seri_sayisi']} satir={biten[a['id']]['satir']} bolge={biten[a['id']]['bolge_duzey']} {biten[a['id']]['veri_sn']}sn {biten[a['id']]['not']}", flush=True)
            if yeni[0] % 10 == 0:
                yaz(akislar, biten)

    with ThreadPoolExecutor(max_workers=isci) as ex:
        list(ex.map(is_yap, isler))
    yaz(akislar, biten)
    if time.time() - bas > SURE:
        print("Süre doldu, kalanlar sonraki çalışmada işlenecek.")
    d = [biten[a["id"]]["durum"] for a in akislar if a["id"] in biten]
    bd = collections.Counter(biten[a["id"]].get("bolge_duzey", "") for a in akislar if a["id"] in biten)
    print("Özet:", {k: d.count(k) for k in sorted(set(d))}, "| bölge düzeyleri:", dict(bd))


def yaz(akislar, biten):
    with open(CIKTI, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=SUTUN)
        w.writeheader()
        for a in akislar:
            if a["id"] in biten:
                w.writerow({k: biten[a["id"]].get(k, "") for k in SUTUN})


if __name__ == "__main__":
    main()
