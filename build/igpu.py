"""Matches benchmark chips to iGPUs and works out median stream counts. Run via build.py, which sets DATA."""
import json,collections as C
IG={'HD 630':'i3-7100 i5-7500T i7-7700','UHD 630':'i3-8100 i3-8100T i5-8400 i5-8500 i5-8500T i5-8600K i5-8600T i7-8700 i7-8700K i7-8700T i7-8750H i3-9100T i5-9500 i5-9500T i7-9700 i9-9980HK i3-10100T i5-10400 i5-10400T i5-10500 i5-10500T i7-10700T i9-10900','UHD 750':'i5-11600K','UHD 770':'i5-12500 i5-12600K i5-12600T i7-12700 i7-12700T i9-12900 i5-13500 i5-13600K i5-14500 i5-14500T i5-14600K i7-14700T','Iris Xe (80 EU)':'i5-12500H i5-12600H','Iris Xe (96 EU)':'i7-12700H i7-12800H i9-12900HK i9-13900H','Intel Graphics (3 Xe)':'Ultra 5 235','Arc (7 Xe)':'Ultra 5 125H','Arc 140T (8 Xe)':'Ultra 7 255H','UHD (24 EU)':'Intel N100|Intel N150','UHD (32 EU)':'i3-N305'}
d=json.load(open(DATA,encoding='utf-8'))['concurrencyResults'];S={};IB={};ONE={}
for g,c in IG.items():
  c=c.split('|') if '|' in c or c.startswith('Ultra') else c.split()
  assert all(any(r['cpu_raw']==x for r in d) for x in c),g
  i5=[x for x in c if x.startswith(('i5-','Ultra 5'))];use=i5 or c;v=[];k=[]
  for t in('h264_1080p','hevc_8bit','h264_4k'):
    q=sorted(r['max_concurrency'] for r in d if r['cpu_raw'] in use and r['test_name']==t);v.append(q[(len(q)-1)//2]);k.append(q)
  S[g]=tuple(v);KK=k
  # testers per test, case-insensitive (the same person can submit as 'sylvester' and 'Sylvester')
  # a result with no submitter id counts as its own tester
  ONE[g]=[len({(r['submitter_id'] or f"#{r['id']}").lower() for r in d if r['cpu_raw'] in use and r['test_name']==t}) for t in('h264_1080p','hevc_8bit','h264_4k')]
  IB[g]=f"Median of {len(k[0])} / {len(k[1])} / {len(k[2])} tests. {'i5 / Ultra 5 chips' if i5 else 'No i5 tested, so'}{':' if i5 else ''} {', '.join(x.replace('Intel ','') for x in use)}"
  RAW=globals().setdefault('RAW',{});RAW[g]=k
