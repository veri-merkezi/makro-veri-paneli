import json,re,collections,os
V=json.load(open('data/veri.json'));B=json.load(open('data/bddk_tum.json'))
X=json.load(open('excel_baseline.json'))
TR=str.maketrans('İıÇçĞğÖöŞşÜü','IiCcGgOoSsUu')
def norm(n):
    n=re.sub(r'\([^)]*\)','',n); n=n.translate(TR).lower(); return re.sub(r'[^a-z0-9]+',' ',n).strip()
def fam(g):
    return 'isg' if g in('İşgücü, İstihdam ve İşsizlik','İstihdam, İşgücü ve İşsizlik','İşgücü ve işsizlik') else g
def freq(p):
    k=p[0][0]
    return 'Haftalık' if re.fullmatch(r'\d{4}-\d\d-\d\d',k) else 'Aylık' if re.fullmatch(r'\d{4}-\d\d',k) else 'Çeyreklik' if '-Ç' in k else 'Yıllık'
SCALE={'evds-33','evds-34','evds-41','evds-42'}      # EVDS bin $ -> milyon $
DROP={'evds-127','evds-128','evds-129','evds-130','evds-131'}  # tanımı Excel'den farklı; BDDK'dan alınıyor
out=[];evn=[]
for s in V['seriler']:
    if s['id'].startswith('bddk-'): continue          # seçili BDDK serileri aşağıda bddk_tum'dan yeniden kuruluyor
    if s['id'] in DROP: continue
    p=s['p']
    if s['id'] in SCALE: p=[[k,round(v/1000,3)] for k,v in p]
    u=s['u'] or next((x['u'] for x in X if norm(x['n'])==norm(s['n']) and x['u']),'')
    out.append(dict(id=s['id'],g=fam(s['g']) if fam(s['g'])=='isg' else s['g'],n=s['n'],u=u,f=freq(p),src=s['src'],p=p))
for o in out:
    if o['g']=='isg':o['g']='İşgücü ve işsizlik'
# --- haftalık BDDK (Excel ile birebir doğrulanmış kodlar)
M={s['id']:s for s in B['seriler']}
HAF=[('4.0.1','Mevduatlar'),('1.0.1','Krediler'),('1.0.2','Tüketici kredileri ve kredi kartları'),('1.0.11','KOBİ kredileri'),
     ('2.0.1','Takipteki krediler'),('2.0.9','Takipteki tüketici kredileri ve kredi kartları'),('2.0.4','Takipteki KOBİ kredileri')]
for kod,ad in HAF:
    s=M[f'bddkh-{kod}-TOPLAM']; out.append(dict(id=f'bddkh-{kod}',g='Para, Kredi, Borç',n=ad,u='Milyon TL',f='Haftalık',src='BDDK Haftalık Bülten',p=s['p']))
# --- aylık BDDK seçili (Kar Zarar faiz gelirleri + takipteki kalemler)
for s in V['seriler']:
    if s['id'].startswith('bddk-') and s['f']=='Aylık': out.append(dict(id=s['id'],g='Banka ve Finans',n=s['n'],u=s['u'],f='Aylık',src=s['src'],p=s['p']))
# --- Excel'de olup EVDS/BDDK'da karşılığı olmayanlar
keys=collections.defaultdict(list)
for o in out: keys[(fam(o['g']) if o['g']!='İşgücü ve işsizlik' else 'isg',o['f'])].append(norm(o['n']))
BANK_DROP={norm(n) for _,n in HAF}|{'mevduatlar','krediler','tuketici kredileri','kobi kredileri','takipteki krediler'}
kept=[];dropped=[]
for x in X:
    g=fam(x['g']); xf=x['f']; nb=norm(re.sub(r' \((yıllık|çeyreklik)\)$','',x['n']))
    cand=keys.get(('isg' if g=='isg' else g,xf),[])
    hit=any(nb==c or (len(nb)>8 and (nb.startswith(c) or c.startswith(nb))) for c in cand)
    if x['g']=='Para, Kredi, Borç' and (nb in BANK_DROP or nb.startswith('takipteki')): hit=True
    (dropped if hit else kept).append(x)
for x in kept:
    out.append(dict(id=f"excel-{len(out)}",g='İşgücü ve işsizlik' if fam(x['g'])=='isg' else x['g'],n=x['n'],u=x['u'],f=x['f'],src='Excel (elle girilmiş)',p=x['p']))
print('toplam',len(out),'| Excel elenen',len(dropped),'korunan',len(kept))
print('KORUNAN Excel serileri:');[print(' ',x['g'][:18],'|',x['n'][:55],'|',x['f']) for x in kept]

# --- türetilmiş seriler: EVDS ihracat/ithalat ve bütçe kalemlerinden (Excel'in gerisinde kalıyordu)
def by(n,f): return next(o for o in out if o['n']==n and o['f']==f)
def cmp(new,old):
    m=dict(old['p']);d=[(k,round(v,1),m[k]) for k,v in new if k in m and abs(v-m[k])>max(1,abs(m[k])*0.01)]
    print('  uyuşmayan',len(d),'/',sum(1 for k,_ in new if k in m),d[:3])
ih,it=by('İhracat (Aylık)','Aylık'),by('İthalat (Aylık)','Aylık'); mi=dict(ih['p']);mt=dict(it['p'])
bal=[(k,round(mi[k]-mt[k],1)) for k,_ in ih['p'] if k in mt]
cum=[];y=None;c=0
for k,v in bal:
    if k[:4]!=y:y=k[:4];c=0
    c+=v;cum.append((k,round(c,1)))
ann=[(k,round(sum(v for kk,v in bal if kk<=k and kk>(str(int(k[:4])-1)+k[4:])),1)) for k,_ in bal]
ann=[a for a in ann if a[0]>=bal[11][0]]
ex={x['n']:x for x in X if x['n'].startswith('Dış ticaret dengesi')}
for nm,new in [('Dış ticaret dengesi (Aylık)',bal),('Dış ticaret dengesi (Birikimli)',cum),('Dış ticaret dengesi (Yıllıklandırılmış)',ann)]:
    print(nm);cmp(new,ex[nm])
    out=[o for o in out if o['n']!=nm]
    out.append(dict(id='tur-'+nm,g='Dış Ticaret',n=nm,u='Milyon $',f='Aylık',src='Hesap: TCMB EVDS ihracat − ithalat',p=new))
gel,har,hf=by('Gelirler','Aylık'),by('Harcamalar','Aylık'),by('Faiz Hariç Harcama','Aylık')
mg=dict(gel['p'])
for nm,h in [('Bütçe Dengesi',har),('Faiz Dışı Bütçe Dengesi',hf)]:
    mh=dict(h['p']);new=[(k,round(mg[k]-mh[k],1)) for k in mg if k in mh]
    print(nm);cmp(new,next(x for x in X if x['n']==nm))
    out=[o for o in out if o['n']!=nm]
    out.append(dict(id='tur-'+nm,g='Merkezi Yönetim Bütçesi',n=nm,u='Bin TL',f='Aylık',src='Hesap: Hazine ve Maliye Bak. (EVDS) gelir − harcama',p=new))
# --- TÜİK arşivinden TÜFE ana harcama grupları (DF_TUFE_SDMX_TT03): aylık ve yıllık değişim, 13 grup + genel
import gzip
def tufe_gruplari():
    yol='data/tuik/DF_TUFE_SDMX_TT03.json.gz'
    if not os.path.exists(yol): print('TT03 arşivi yok, atlandı'); return []
    d=json.load(gzip.open(yol,'rt',encoding='utf-8'));b=d['boyutlar'];ix={n:i for i,n in enumerate(b)};don=d['donemler']
    ad=d['kodlar']['COICOP_2018'];sonuc={}
    for s in d['seriler']:
        k=s['k']
        if k[ix['FREQ']]!='M' or k[ix['INDICATOR']]!='F_TFE' or k[ix['DEGISIM']] not in('2','4'):continue
        gk=k[ix['COICOP_2018']];tur='yıllık' if k[ix['DEGISIM']]=='4' else 'aylık'
        m=sonuc.setdefault((gk,tur),{})
        for dn,v in zip(don,s['p']):
            if v is not None and dn not in m:m[dn]=v
    cikti=[]
    for (gk,tur),m in sorted(sonuc.items()):
        if not m:continue
        isim='TÜFE (genel)' if gk=='0' else ad.get(gk,gk)
        cikti.append(dict(id=f'tuikf-tufe-{gk}-{tur}',g='Enflasyon ve Fiyat',n=f'TÜFE harcama grubu · {isim} · {tur} değişim',u='%',f='Aylık',
            src='TÜİK (TÜFE ana harcama grupları, 2025=100)',p=sorted([[k2,round(v,4)] for k2,v in m.items()])))
    return cikti
tg=tufe_gruplari();out+=tg;print('TÜFE harcama grupları:',len(tg),'seri')
# --- Sanayi üretimi yıllık değişim: EVDS mevsim ve takvim etkilerinden arındırılmış genel endeksten hesaplanır
sa=next((o for o in out if o['id']=='evds-65'),None)
if sa:
    ms=dict(sa['p']);yoy=[]
    for k,v in sa['p']:
        onc=str(int(k[:4])-1)+k[4:]
        if onc in ms and ms[onc]:yoy.append([k,round((v/ms[onc]-1)*100,2)])
    out.append(dict(id='hesap-sanayi-yillik',g='Sanayi ve Üretim',n='Sanayi üretim endeksi yıllık değişim (Mevsim ve Takvim Etkilerinden Arındırılmış endeksten hesaplanan)',u='%',f='Aylık',
        src='Hesap: TCMB EVDS (TÜİK) sanayi üretim endeksi',p=yoy));print('sanayi yıllık:',len(yoy),yoy[-1])
UN={'Milyon Dolar $':'Milyon $','Milyon  $':'Milyon $','Bin Kişi':'Bin kişi'}
for o in out:o['u']=UN.get(o['u'],o['u'])
json.dump(dict(guncelleme=V['guncelleme'],seriler=out),open('data/veri_panel.json','w'),ensure_ascii=False,separators=(',',':'))
print(os.path.getsize('data/veri_panel.json')//1024,'KB')
