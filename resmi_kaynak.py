"""Borç saati için panelde serisi olmayan resmi belgeleri arar.
Kamu sayfalarını ve eklerini okur, metne çevirip data/resmi/ altına yazar. Yalnızca okuma yapar, göstergeleri değiştirmez."""
import io, re, time
from pathlib import Path
from urllib.parse import urljoin, unquote
import requests

BITIS = time.time() + 900
KLASOR = Path("data/resmi")
UA = {"User-Agent": "Mozilla/5.0 (makro-veri-paneli; kamu verisi okuma)", "Accept-Language": "tr"}
OZET = []
S = requests.Session()
S.headers.update(UA)

# (ad, sayfa, eklerde aranacak söz, en çok ek)
SAYFALAR = [
    ("hmb_borc", "https://www.hmb.gov.tr/kamu-finansmani-istatistikleri", r"bor[cç].*stok|stok.*bor[cç]", 6),
    ("hmb_duyuru", "https://www.hmb.gov.tr/duyurular", r"bor[cç].*stok|2026.*kas[ıi]m", 5),
    ("hmb_haber", "https://www.hmb.gov.tr/haberler", r"bor[cç].*stok", 4),
    ("kmyd", "https://kmyd.hmb.gov.tr/duyuru/2026-kasim-merkezi-yonetim-butce-gerceklesmeleri", r"rapor|b[üu]lten", 3),
    ("muhasebat", "https://muhasebat.hmb.gov.tr/merkezi-yonetim-butce-istatistikleri", r"fonksiyonel|kas[ıi]m|2026", 8),
    ("muhasebat_ana", "https://muhasebat.hmb.gov.tr/", r"fonksiyonel|kas[ıi]m ay[ıi] merkezi", 4),
    ("sgk_aylik", "https://www.sgk.gov.tr/Istatistik/Aylik/42919466-593f-4600-937d-1f95c9e252e6", r"mali|2026|b[üu]lten", 8),
    ("sgk_ana", "https://www.sgk.gov.tr/istatistik/index/6863b1e8-c384-4f46-90c6-511dac2376d2", r"mali|ayl[ıi]k", 5),
    ("sbb_kamu", "https://www.sbb.gov.tr/kamu-sektoru-istihdam-sayilari-2026-3-ceyrek/", r"istihdam", 4),
    ("tuik_dis_ticaret", "https://veriportali.tuik.gov.tr/tr/press/58241", r"[üu]lke|fas[ıi]l", 4),
    ("tuik_gsyh2", "https://veriportali.tuik.gov.tr/tr/press/58211", r"cari", 2),
    ("tuik_yoksulluk", "https://veriportali.tuik.gov.tr/tr/search?q=yoksulluk", r"yoksulluk.*2025", 2),
    ("tuik_saglik", "https://veriportali.tuik.gov.tr/tr/search?q=sa%C4%9Fl%C4%B1k%20harcamalar%C4%B1", r"harcama.*2025", 2),
    ("tuik_gelir", "https://veriportali.tuik.gov.tr/tr/search?q=gelir%20da%C4%9F%C4%B1l%C4%B1m%C4%B1", r"gelir da[ğg].*2025", 2),
    ("gib", "https://www.gib.gov.tr/vergi-istatistikleri", r"m[üu]kellef", 3),
    ("aile", "https://www.aile.gov.tr/istatistikler/", r"engelli", 3),
    ("bkm", "https://bkm.com.tr/raporlar-ve-yayinlar/donemsel-bilgiler/", r"kart say", 2),
    ("narkotik", "https://www.narkotik.pol.tr/turkiye-uyusturucu-raporlari", r"2025|2026", 2),
]


def yaz(s):
    print(s, flush=True)
    OZET.append(s)


def al(url, zaman=40):
    for _ in range(2):
        if time.time() > BITIS:
            return None, "süre doldu"
        try:
            r = S.get(url, timeout=zaman)
            return (r, "") if r.status_code == 200 else (None, f"HTTP {r.status_code}")
        except requests.RequestException as ex:
            son = type(ex).__name__
            time.sleep(2)
    return None, son


def duz(html):
    html = re.sub(r"(?is)<(script|style)\b.*?</\1>", " ", html)
    html = re.sub(r"(?i)</(p|tr|li|h\d|div)>|<br[^>]*>", "\n", html)
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", re.sub(r"<[^>]+>", " | ", html)))


def metin(r):
    v, tur = r.content, r.headers.get("content-type", "")
    if v[:4] == b"%PDF":
        from pypdf import PdfReader
        return "pdf", "\n".join(f"--- s{i}\n{s.extract_text()}" for i, s in enumerate(PdfReader(io.BytesIO(v)).pages[:140], 1))
    if v[:2] == b"PK" or v[:4] == b"\xd0\xcf\x11\xe0":
        import pandas as pd
        return "xls", "\n".join(f"--- {ad}\n{t.to_csv(index=False, header=False, sep='|')}"
                                for ad, t in pd.read_excel(io.BytesIO(v), sheet_name=None, header=None).items())
    return "html", r.text if "html" in tur or "json" in tur else ""


def kaydet(ad, icerik):
    (KLASOR / f"{ad}.txt").write_text(icerik[:900_000], encoding="utf-8")


def main():
    KLASOR.mkdir(parents=True, exist_ok=True)
    for ad, url, aranan, en_cok in SAYFALAR:
        r, hata = al(url)
        if r is None:
            yaz(f"[YOK] {ad}: {hata} {url}")
            continue
        try:
            tur, ham = metin(r)
        except Exception as ex:
            yaz(f"[HATA] {ad}: {type(ex).__name__} {ex}")
            continue
        kaydet(ad, duz(ham) + "\n\n=== HAM ===\n" + ham[:250_000] if tur == "html" else ham)
        baglar = [(urljoin(r.url, b), " ".join(re.sub(r"<[^>]+>", " ", m).split()))
                  for b, m in re.findall(r'(?is)<a\b[^>]*href=["\']([^"\'#]+)["\'][^>]*>(.*?)</a>', ham)]
        yaz(f"[TAMAM] {ad}: {len(r.content)} bayt, {len(baglar)} bağlantı {r.url}")
        alinan, gorulen = 0, set()
        for b, m in baglar:
            if alinan >= en_cok or b in gorulen or not b.startswith("http"):
                continue
            if not re.search(aranan, unquote(b) + " " + m, re.I):
                continue
            gorulen.add(b)
            e, hata = al(b)
            if e is None:
                yaz(f"    - {m[:80]} | {hata} | {b[:150]}")
                continue
            alinan += 1
            try:
                t, i = metin(e)
                kaydet(f"{ad}_{alinan}", b + "\n" + (duz(i) if t == "html" else i))
                yaz(f"    + {ad}_{alinan} {t} {len(e.content)} | {m[:80]} | {b[:170]}")
            except Exception as ex:
                yaz(f"    - okunamadı {type(ex).__name__} {str(ex)[:80]} | {b[:150]}")
    (KLASOR / "ozet.txt").write_text("\n".join(OZET), encoding="utf-8")


if __name__ == "__main__":
    main()
