"""Arşiv çalışmasından sonra zincirin sürüp sürmeyeceğine karar verir. GITHUB_OUTPUT'a devam=1/0 yazar. Sebebi ekrana basar."""
import json, os, sys
ENFAZLA_ZINCIR = 14
ASGARI_ILERLEME = 3   # çalışmada bu kadar akış başarılı olmadıysa sunucu sorunlu sayılır, zincir kesilir
zincir = int(os.environ.get("ZINCIR", "0") or 0)
tam_liste = not os.environ.get("AKIS", "").strip()
try:
    o = json.load(open("data/tuik_arsiv_ozet.json", encoding="utf-8"))
except Exception as ex:
    devam, neden = 0, f"özet okunamadı ({type(ex).__name__})"
else:
    if not tam_liste:
        devam, neden = 0, "belirli akışlarla çalıştırıldı, zincir yok"
    elif o["kalan"] == 0:
        devam, neden = 0, "tüm akışlar işlendi: tamamlandı"
    elif zincir + 1 >= ENFAZLA_ZINCIR:
        devam, neden = 0, f"zincir üst sınırına ulaşıldı ({ENFAZLA_ZINCIR})"
    elif o["bu_calismada_basarili"] < ASGARI_ILERLEME:
        devam, neden = 0, f"bu çalışmada yalnızca {o['bu_calismada_basarili']} akış başarılı, zincir kesildi"
    else:
        devam, neden = 1, f"{o['kalan']} akış kaldı, sonraki çalışma başlatılacak"
print(f"Zincir {zincir}: {neden}")
with open(os.environ.get("GITHUB_OUTPUT", os.devnull), "a") as f:
    f.write(f"devam={devam}\nsonraki={zincir + 1}\n")
