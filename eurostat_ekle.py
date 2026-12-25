"""Eurostat serilerini (AB-SILC dahil) yenileyip data/uluslararasi.json içindeki 'eu-' serilerinin yerine yazar. Diğer serilere dokunmaz."""
import json
from pathlib import Path
import veri_cek

yol = Path("data/uluslararasi.json")
d = json.loads(yol.read_text(encoding="utf-8"))
yeni = veri_cek.eurostat_modulu(None)
kalan = [s for s in d["seriler"] if not s["id"].startswith("eu-")]
tekil = {}
for s in yeni:
    tekil[s["id"]] = s
yeni = list(tekil.values())
d["seriler"] = kalan + yeni
yol.write_text(json.dumps(d, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
print(f"eu- serileri: {len(yeni)}; toplam: {len(d['seriler'])}")
