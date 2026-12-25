"""Eurostat 'Living conditions and welfare (livcon)' ve 'Income and living conditions (ilc)' altındaki veri setlerini listeler.
1) İçindekiler ağacından (TOC) ilc ve livcon dallarını çıkarır -> data/eurostat_ilc_katalog.csv
2) Her veri seti için Türkiye (TR) ve AB 27 verisi var mı, boyutlar neler -> data/eurostat_ilc_ornek.txt
Anahtar gerekmez."""
import csv, json, sys, time, concurrent.futures as cf
import requests

TOC = "https://ec.europa.eu/eurostat/api/dissemination/catalogue/toc/txt?lang=en"
TABAN = "https://ec.europa.eu/eurostat/api/dissemination/statistics/1.0/data/"
BITIS = time.time() + 11 * 60
UA = {"User-Agent": "makro-panel (kamu verisi okuma)"}


def toc_oku():
    r = requests.get(TOC, headers=UA, timeout=90)
    r.raise_for_status()
    satirlar = r.content.decode("utf-8-sig").splitlines()
    print("TOC satır sayısı:", len(satirlar))
    print("başlık:", satirlar[0][:300])
    s = []
    for ln in satirlar[1:]:
        p = ln.split("\t")
        if len(p) < 3:
            continue
        ham = p[0].strip('"')
        derinlik = (len(ham) - len(ham.lstrip())) // 4
        s.append(dict(d=derinlik, baslik=ham.strip(), kod=p[1].strip('"').strip(), tur=p[2].strip('"').strip(),
                      guncelleme=p[3].strip('"') if len(p) > 3 else "", bas=p[-2].strip('"') if len(p) > 6 else "", bit=p[-1].strip('"') if len(p) > 6 else ""))
    return s


def dal(s, kok_kod):
    cikti, i = [], next((n for n, x in enumerate(s) if x["kod"].lower() == kok_kod), None)
    if i is None:
        print("dal bulunamadı:", kok_kod)
        return cikti
    d0 = s[i]["d"]
    for x in s[i:]:
        if x is not s[i] and x["d"] <= d0:
            break
        cikti.append(x)
    return cikti


def sorgu(kod):
    params = [("format", "JSON"), ("lang", "EN"), ("lastTimePeriod", "1"), ("geo", "TR"), ("geo", "EU27_2020")]
    for _ in range(2):
        if time.time() > BITIS:
            return kod, None, "süre doldu"
        try:
            r = requests.get(TABAN + kod, params=params, headers=UA, timeout=60)
        except requests.exceptions.RequestException as ex:
            son = type(ex).__name__
            time.sleep(2)
            continue
        if r.status_code == 200:
            return kod, r.json(), ""
        return kod, None, f"HTTP {r.status_code}"
    return kod, None, son


def ozet(kod, js):
    ids, boyut = js.get("id", []), js.get("size", [])
    deger = js.get("value", {})
    if isinstance(deger, list):
        deger = {str(i): v for i, v in enumerate(deger) if v is not None}
    geo_idx = js["dimension"]["geo"]["category"]["index"]
    if isinstance(geo_idx, list):
        geo_idx = {k: n for n, k in enumerate(geo_idx)}
    gi = ids.index("geo")
    adim, say = [], 1
    for n in reversed(boyut):
        adim.insert(0, say)
        say *= n
    sayac = {}
    for k in deger:
        g = (int(k) // adim[gi]) % boyut[gi]
        ad = next((a for a, n in geo_idx.items() if n == g), "?")
        sayac[ad] = sayac.get(ad, 0) + 1
    dim = []
    for i, n in zip(ids, boyut):
        if i in ("geo", "time", "freq"):
            continue
        kat = js["dimension"][i]["category"]
        kodlar = list(kat.get("index", {}))[:6]
        dim.append(f"{i}({n}): {','.join(kodlar)}")
    return sayac, dim, js.get("updated", "")


def main():
    s = toc_oku()
    dallar = []
    for kok in ("livcon", "ilc"):
        dallar += dal(s, kok)
    gor, liste = set(), []
    for x in dallar:
        if x["kod"] not in gor:
            gor.add(x["kod"])
            liste.append(x)
    with open("data/eurostat_ilc_katalog.csv", "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["derinlik", "kod", "tur", "baslik", "guncelleme", "baslangic", "bitis"])
        for x in liste:
            w.writerow([x["d"], x["kod"], x["tur"], x["baslik"], x["guncelleme"], x["bas"], x["bit"]])
    veri = [x for x in liste if x["tur"].lower() in ("dataset", "table")]
    print("dal öğesi:", len(liste), "| veri seti/tablo:", len(veri))
    ornek = []
    with cf.ThreadPoolExecutor(6) as ex:
        for kod, js, hata in ex.map(sorgu, [x["kod"] for x in veri]):
            ad = next(x["baslik"] for x in veri if x["kod"] == kod)
            if js is None:
                ornek.append(f"=== {kod} | {ad}\n  HATA {hata}")
                continue
            try:
                sayac, dim, gun = ozet(kod, js)
                ornek.append(f"=== {kod} | {ad}\n  gözlem (geo): {sayac} | güncelleme: {gun}\n  boyutlar: " + " | ".join(dim))
            except Exception as e:
                ornek.append(f"=== {kod} | {ad}\n  AYRIŞTIRMA {type(e).__name__} {str(e)[:80]}")
    open("data/eurostat_ilc_ornek.txt", "w", encoding="utf-8").write("\n".join(ornek) + "\n")
    print("yazıldı:", len(ornek), "veri seti")


main()
