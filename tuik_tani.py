"""TÜİK SDMX erişim tanısı: ilk bayt süresi, durum kodu, başlıklar ve yanıt başı; farklı biçim ve eşzamanlılıkla. Anahtar yazdırılmaz."""
import os, sys, time, threading, json
import requests
import tuik_profil as tp

anahtar = os.environ.get("TUIK_SDMX_API_KEY", "").strip()
if not anahtar:
    sys.exit("anahtar yok")
cikti = []
def yaz(*a):
    m = " ".join(str(x) for x in a)
    print(m, flush=True)
    cikti.append(m)

t0 = time.time()
r = requests.post(tp.TOKEN_URL, data={"grant_type": "password", "client_id": "nsi-ws-consumer", "api_key": anahtar}, timeout=60)
yaz("token:", r.status_code, round(time.time() - t0, 1), "sn")
tok = r.json()["access_token"]
H = {"Authorization": f"Bearer {tok}"}
GIZLI = ("authorization", "set-cookie", "cookie")

def dene(ad, yol, accept=None, params=None, okuma=120, ilk=600):
    h = dict(H)
    if accept:
        h["Accept"] = accept
    t = time.time()
    try:
        r = requests.get(tp.TABAN + yol, headers=h, params=params, timeout=(15, okuma), stream=True)
        ilkbayt = time.time() - t
        govde = b""
        n = 0
        for p in r.iter_content(65536):
            n += len(p)
            if len(govde) < 300:
                govde += p
            if time.time() - t > ilk:
                break
        bas = {k: v for k, v in r.headers.items() if k.lower() not in GIZLI}
        yaz(f"[{ad}] HTTP {r.status_code} ilk_bayt={ilkbayt:.1f}sn toplam={time.time() - t:.1f}sn bayt={n} tip={bas.get('Content-Type')} sunucu={bas.get('Server')} retry={bas.get('Retry-After')} ratelimit={[ (k,v) for k,v in bas.items() if 'rate' in k.lower() or 'limit' in k.lower()]}")
        if r.status_code != 200:
            yaz("   gövde:", govde[:300].decode("utf-8", "replace").replace("\n", " "))
    except Exception as ex:
        yaz(f"[{ad}] HATA {type(ex).__name__} {time.time() - t:.1f}sn")

CSV, JS = "application/vnd.sdmx.data+csv;version=2.0", "application/vnd.sdmx.data+json;version=1.0.0"
yaz("--- tek istek, sırayla ---")
dene("yapı TUFE", "dataflow/TR/DF_TUFE_SDMX_2003/latest")
dene("yapı TUFE desc", "dataflow/TR/DF_TUFE_SDMX_2003/latest", params={"references": "descendants"})
dene("TUFE csv", "data/DF_TUFE_SDMX_2003/all", CSV)
dene("TUFE json", "data/DF_TUFE_SDMX_2003/all", JS)
dene("TUFE varsayılan (SDMX-ML)", "data/DF_TUFE_SDMX_2003/all")
dene("TUFE csv sadece 2025", "data/DF_TUFE_SDMX_2003/all", CSV, {"startPeriod": "2025"})
dene("T30 csv", "data/DF_ADNKS_T30/all", CSV)
dene("T30 json", "data/DF_ADNKS_T30/all", JS)
dene("T16 csv", "data/DF_ADNKS_T16/all", CSV)
dene("T16 json", "data/DF_ADNKS_T16/all", JS)
yaz("--- 3 eşzamanlı ---")
ts = [threading.Thread(target=dene, args=(f"eşz{i} T30 csv", "data/DF_ADNKS_T30/all", CSV)) for i in range(3)]
[t.start() for t in ts]; [t.join() for t in ts]
yaz("--- 6 eşzamanlı ---")
ts = [threading.Thread(target=dene, args=(f"eşz{i} TUFE csv", "data/DF_TUFE_SDMX_2003/all", CSV)) for i in range(6)]
[t.start() for t in ts]; [t.join() for t in ts]
os.makedirs("data", exist_ok=True)
open("data/tuik_tani.txt", "w", encoding="utf-8").write(time.strftime("%Y-%m-%d %H:%M:%S UTC", time.gmtime()) + "\n" + "\n".join(cikti) + "\n")
