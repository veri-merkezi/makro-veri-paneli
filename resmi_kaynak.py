"""Borç saati için panelde serisi olmayan resmi belgeleri arar.
Kamu sitelerinin çoğu JavaScript ile açıldığı için sayfaları görünmez bir tarayıcıda açar, metni ve eklerini
data/resmi/ altına yazar. Yalnızca okuma yapar, göstergeleri değiştirmez."""
import io, re, time
from pathlib import Path
from urllib.parse import unquote
from playwright.sync_api import sync_playwright

BITIS = time.time() + 840
KLASOR = Path("data/resmi")
OZET = []
SGK = "https://www.sgk.gov.tr/Istatistik/Aylik/42919466-593f-4600-937d-1f95c9e252e6"
T = "https://veriportali.tuik.gov.tr/tr/"
EK = r"\.(pdf|xlsx?|docx?)(\?|$)|download"
# (ad, sayfa, izlenecek bağlantıda aranacak söz, en çok bağlantı)
SAYFALAR = [
    ("tuik_dis_ticaret", T + "press/58241", r"$^", 0),
    ("tuik_yoksulluk", T + "search?q=yoksulluk", r"yoksulluk.*2025|2025.*yoksulluk", 1),
    ("tuik_gelir", T + "search?q=gelir%20da%C4%9F%C4%B1l%C4%B1m%C4%B1", r"gelir da[ğg][ıi]l[ıi]m[ıi].*2025", 1),
    ("tuik_saglik", T + "search?q=sa%C4%9Fl%C4%B1k%20harcamalar%C4%B1", r"sa[ğg]l[ıi]k harcama.*2025", 1),
    ("hmb_ana", "https://www.hmb.gov.tr/", r"bor[cç] stok|kamu finansman[ıi] istat|bor[cç] y[öo]netimi rapor", 5),
    ("hmb_istatistik", "https://www.hmb.gov.tr/kamu-finansmani-istatistikleri", r"bor[cç] stok|merkezi y[öo]netim bor[cç]", 5),
    ("hmb_duyuru", "https://www.hmb.gov.tr/duyurular", r"bor[cç] stok", 3),
    ("kmyd", "https://kmyd.hmb.gov.tr/", r"kas[ıi]m.*b[üu]t[cç]e ger[cç]ekle", 2),
    ("muhasebat", "https://muhasebat.hmb.gov.tr/", r"kas[ıi]m ay[ıi] merkezi y[öo]netim|merkezi y[öo]netim b[üu]t[cç]e istat|fonksiyonel", 5),
    ("gib", "https://www.gib.gov.tr/", r"istatistik|m[üu]kellef say", 3),
    ("tcmb_faiz", "https://www.tcmb.gov.tr/wps/wcm/connect/TR/TCMB+TR/Main+Menu/Temel+Faaliyetler/Para+Politikasi/Merkez+Bankasi+Faiz+Oranlari/1+Hafta+Repo", r"$^", 0),
    ("aile", "https://www.aile.gov.tr/eyhgm/istatistikler/", r"engelli.*(istatistik|b[üu]lten)|(istatistik|b[üu]lten).*engelli", 3),
    ("narkotik", "https://www.narkotik.pol.tr/", r"uyu[şs]turucu raporu|rapor.*202[56]", 3),
]


def yaz(s):
    print(s, flush=True)
    OZET.append(s)


def kaydet(ad, icerik):
    (KLASOR / f"{ad}.txt").write_text(icerik[:900_000], encoding="utf-8")


def belge(v):
    if v[:4] == b"%PDF":
        from pypdf import PdfReader
        return "\n".join(f"--- s{i}\n{s.extract_text()}" for i, s in enumerate(PdfReader(io.BytesIO(v)).pages[:140], 1))
    if v[:2] == b"PK" or v[:4] == b"\xd0\xcf\x11\xe0":
        import pandas as pd
        return "\n".join(f"--- {a}\n{t.to_csv(index=False, header=False, sep='|')}"
                         for a, t in pd.read_excel(io.BytesIO(v), sheet_name=None, header=None).items())
    raise ValueError("tanınmayan dosya")


def ac(s, url):
    s.goto(url, timeout=45_000, wait_until="domcontentloaded")
    try:
        s.wait_for_load_state("networkidle", timeout=12_000)
    except Exception:
        pass
    s.wait_for_timeout(1500)
    return (s.inner_text("body"),
            s.eval_on_selector_all("a[href]", "e=>e.map(a=>[a.href,(a.innerText||a.title||'').replace(/\\s+/g,' ').trim()])"))


def ek_al(baglam, ad, b, m):
    r = baglam.request.get(b, timeout=60_000)
    if not r.ok:
        raise ValueError(f"HTTP {r.status}")
    v = r.body()
    kaydet(ad, b + "\n" + belge(v))
    yaz(f"    + {ad} dosya {len(v)} | {m[:80]} | {b[:180]}")


def gez(baglam, s, ad, url, aranan, en_cok, derin=1):
    metin, bag = ac(s, url)
    kaydet(ad, f"{s.url}\n{metin}\n\n=== BAĞLANTILAR ===\n" + "\n".join(f"{m} | {b}" for b, m in bag))
    yaz(f"[TAMAM] {ad}: {len(metin)} karakter, {len(bag)} bağlantı {s.url}")
    n, gorulen = 0, {url}
    for b, m in bag:
        if n >= en_cok or time.time() > BITIS or b in gorulen or not b.startswith("http"):
            continue
        if not re.search(aranan, m + " " + unquote(b), re.I):
            continue
        gorulen.add(b)
        n += 1
        try:
            if re.search(EK, b, re.I):
                ek_al(baglam, f"{ad}_{n}", b, m)
            elif derin:
                gez(baglam, s, f"{ad}_{n}", b, aranan + "|" + EK, 3, derin - 1)
        except Exception as ex:
            yaz(f"    - {ad}_{n} {type(ex).__name__} {str(ex)[:90]} | {m[:60]} | {b[:150]}")


def sgk(s):
    for baslik, ad in (("Mali İstatistikler", "sgk_mali"), ("Sigortalı İstatistikleri", "sgk_sigortali")):
        try:
            ac(s, SGK)
            s.get_by_text(baslik, exact=True).last.click()
            s.wait_for_timeout(2500)
            yillar = s.eval_on_selector_all("#year option", "e=>e.map(o=>o.value)")
            yaz(f"[SGK] {baslik}: yıllar {yillar[:6]}")
            s.select_option("#year", max(y for y in yillar if y.isdigit()))
            s.wait_for_timeout(1500)
            aylar = [a for a in s.eval_on_selector_all("#month option", "e=>e.map(o=>o.value)") if a.isdigit()]
            yaz(f"[SGK] aylar {aylar}")
            s.select_option("#month", max(aylar, key=int))
            s.wait_for_timeout(800)
            with s.expect_download(timeout=60_000) as d:
                s.click("#btnDownload")
            yol = d.value.path()
            v = Path(yol).read_bytes()
            if v[:2] == b"PK" and d.value.suggested_filename.lower().endswith(".zip"):
                import zipfile
                z = zipfile.ZipFile(io.BytesIO(v))
                icerik = "\n".join(f"##### {i}\n{belge(z.read(i))}" for i in z.namelist() if re.search(r"\.(xlsx?|pdf)$", i, re.I))
            else:
                icerik = belge(v)
            kaydet(ad, d.value.suggested_filename + "\n" + icerik)
            yaz(f"    + {ad} {len(v)} {d.value.suggested_filename}")
        except Exception as ex:
            yaz(f"[HATA] {ad}: {type(ex).__name__} {str(ex)[:200]}")
            try:
                kaydet(ad + "_sayfa", s.content())
            except Exception:
                pass


def main():
    KLASOR.mkdir(parents=True, exist_ok=True)
    for eski in KLASOR.glob("*.txt"):
        eski.unlink()
    with sync_playwright() as p:
        t = p.chromium.launch()
        baglam = t.new_context(locale="tr-TR", accept_downloads=True)
        s = baglam.new_page()
        sgk(s)
        for ad, url, aranan, en_cok in SAYFALAR:
            if time.time() > BITIS:
                yaz(f"[SÜRE] {ad} atlandı")
                continue
            try:
                gez(baglam, s, ad, url, aranan, en_cok)
            except Exception as ex:
                yaz(f"[HATA] {ad}: {type(ex).__name__} {str(ex)[:160]}")
        t.close()
    (KLASOR / "ozet.txt").write_text("\n".join(OZET), encoding="utf-8")


if __name__ == "__main__":
    main()
