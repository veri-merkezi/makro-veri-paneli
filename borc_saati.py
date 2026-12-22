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


def yil_ici(p, carpan=1):
    """Aylık akım serisi -> yıl içi toplam ve son 12 ayın saniyelik hızı."""
    son = p[-1][0]
    ytd = [v for k, v in p if k[:4] == son[:4]]
    if len(p) < 12 or len(ytd) != int(son[5:7]):
        raise ValueError(f"eksik ay var ({son})")
    donem = son[:4] if len(ytd) == 12 else son
    return dict(v=sum(ytd) * carpan, s=sum(v for _, v in p[-12:]) * carpan / 365 / GUN, a=1,
                b=zaman(sonraki_gun(son)), p=f"{donem} sonuna kadar, yıl içi", d="Son 12 ay toplamı / 365", t="Resmi")


def stok(p, carpan=1):
    """Stok serisi -> son değer ve bir yıl öncesine (yoksa en eski gözleme) göre saniyelik hız."""
    son, v = p[-1]
    bit = sonraki_gun(son)
    es = min(p[:-1], key=lambda x: abs((bit - sonraki_gun(x[0])).days - 365))
    gun = (bit - sonraki_gun(es[0])).days
    if gun < 90:
        raise ValueError("hız için yeterli geçmiş yok")
    return dict(v=v * carpan, s=(v - es[1]) * carpan / gun / GUN, a=0, b=zaman(bit), p=son,
                d=f"{es[0]} - {son} ortalama artışı", t="Resmi")


def sabit(p, carpan=1):
    return dict(v=p[-1][1] * carpan, s=0, a=0, b=0, p=p[-1][0], t="Resmi")


# ---------------------------------------------------------------- EVDS: ada göre seri bulma
# hedef: (sayaç adı, veri grubu ya da grup adında aranacak söz, seri adları, çarpan, dönüşüm, doğrulama)
# doğrulama: (dönem, açıklanmış değer) ya da (en az, en çok) aralığı; ham birimle değil, çarpılmış değerle
EVDS_HEDEF = [
    ("Gelir vergisi (yıl içi)", "bie_kbmgel", ["gelir vergisi"], 1e3, yil_ici, ("2026-01", 338285e6)),
    ("ÖTV (yıl içi)", "bie_kbmgel", ["ozel tuketim vergisi"], 1e3, yil_ici, ("2026-01", 172091e6)),
    ("Gümrük vergileri (yıl içi)", "bie_kbmgel", ["gumruk vergileri", "gumruk vergisi"], 1e3, yil_ici, (1e9, 1e11)),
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
                    yaz(ad, dict(cevir(p, carpan), k=f"TCMB EVDS {kod}", x=""))
                    print(f"  {ad}: {kod} ({evds_ad})")
                    break
            else:
                print(f"  UYARI {ad}: doğrulanan seri yok, taban değeri kaldı. Adaylar: {adaylar}")
        except (Exception, SystemExit) as ex:
            print(f"  UYARI {ad}: {type(ex).__name__}: {str(ex)[:140]}")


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
    evds_ekle(yaz)

    # kişi başı sayaçlar ana sayaçtan türetilir
    nufus = kayit["Türkiye nüfusu"]["v"]
    for ad, ana, bolen in (("Kişi başı merkezi yönetim borcu", "Merkezi yönetim brüt borç stoku", nufus),
                           ("Kişi başı vergi geliri (yıl içi)", "Vergi gelirleri (yıl içi)", nufus),
                           ("Kişi başı bireysel borç", "Tüketici kredileri + bireysel kartlar", nufus),
                           ("Kart kullanıcısı başı borç", "Bireysel kredi kartı borcu", 28.5e6)):
        m = kayit[ana]
        kayit[ad].update(v=m["v"] / bolen, s=m["s"] / bolen, b=m["b"], p=m["p"])
    if "M2 para arzı" in guncel:
        yil = date.today().year
        kayit["Bu yıl M2'ye eklenen TL"].update(v=0, s=kayit["M2 para arzı"]["s"], b=zaman(date(yil, 1, 1)), p=str(yil),
                                                k=kayit["M2 para arzı"]["k"], t="Hesaplandı", x="")
    OUT.write_text(json.dumps(dict(guncelleme=date.today().isoformat(), seriler=list(kayit.values())),
                              ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(f"Borç saati: {len(kayit)} gösterge, {len(guncel)} tanesi otomatik güncellendi -> {OUT}")


if __name__ == "__main__":
    main()
