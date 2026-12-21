"""Builds homelab-mini-pcs.xlsx, build/table.html and build/table-dark.html (render.py turns the HTML into the PNGs).

Usage: python build/build.py [output folder]   (default: repo root)
"""
import sys,os,html
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,GradientFill,Alignment,Border,Side
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formatting.rule import CellIsRule
HERE=os.path.dirname(os.path.abspath(__file__))
ROOT=os.path.dirname(HERE)
DATA=os.path.join(ROOT,'data','quicksync-benchmarks-2026-12-02.json')
out=sys.argv[1] if len(sys.argv)>1 else ROOT
STH='https://www.servethehome.com/'
# name, year, cpu, cores+boost, ddr, ram max, igpu, streams[(n,suffix)x3], network, net tier, storage, drives tier, idle, idle hi, idle source
G,Y,O,N='good','mid','low','none'
e='*';p='+';pe='+*'

exec(open(os.path.join(HERE,'igpu.py'),encoding='utf-8').read())
NT='No test'
c7=('i5-7500T','4C / 4T, 3.3 GHz');c8=('i5-8500T','6C / 6T, 3.5 GHz');c9=('i5-9500T','6C / 6T, 3.7 GHz');c10=('i5-10500T','6C / 12T, 3.8 GHz');c11=('i5-11500T','6C / 12T, 3.9 GHz');c12=('i5-12500T','6C / 12T (6P), 4.4 GHz');c13=('i5-13500T','14C / 20T (6P + 8E), 4.6 GHz');c14=('i5-14500T','14C / 20T (6P + 8E), 4.8 GHz')
A4,B4,A5=('DDR4','32 GB'),('DDR4','64 GB'),('DDR5','64 GB');MIX='DDR4 or DDR5 §';D45=(MIX,'64 GB')
n1=('1 GbE',O);n25=('1 GbE\n2.5 GbE option',Y);np=('1 GbE\nPCIe x8 (riser)',G);np25=('1 GbE, 2.5 option\nPCIe x8 (riser)',G)
d2=('1× M.2\n+ 2.5"',Y);d2p=('1× M.2\n+ 2.5" or PCIe',Y);d3=('2× M.2\n+ 2.5"',G);d3p=('2× M.2\n+ 2.5" or PCIe',G);dd=('2× M.2, or\n1× M.2 + 2.5"',Y);d3q=('2× M.2\n+ 2.5" or PCIe†',G);m2=('2× M.2',Y);m3=('3× M.2',G)
AV={'HD 630':'No AV1','UHD 630':'No AV1','Intel Graphics (3 Xe)':'AV1 decode + encode','Arc (7 Xe)':'AV1 decode + encode','Arc 140T (8 Xe)':'AV1 decode + encode'}
av=lambda g:AV.get(g,'AV1 decode')
KEY=lambda g:'UHD (24 EU)' if g=='Intel Graphics (24 EU)' else g
MK=['Lenovo M710q / M910q', 'HP EliteDesk 800 G3 Mini', 'Dell OptiPlex 7050 Micro', 'Lenovo M720q / M920q', 'HP EliteDesk 800 G5 Mini', 'Dell OptiPlex 3070 / 7070 Micro', 'Lenovo M70q Gen 2', 'Lenovo M90q Gen 2', 'Dell OptiPlex 7090 Micro', 'HP Pro Mini 400 G9', 'HP Elite Mini 600 G9', 'HP Elite Mini 800 G9', 'Dell OptiPlex 7010 Micro', 'Dell OptiPlex 7010 Micro Plus', 'Dell OptiPlex 7020 Micro / Micro Plus', 'Lenovo M70q Gen 5', 'Lenovo M90q Gen 5', 'Minisforum MS-01 (i5)', 'Minisforum MS-01 (i9)', 'ASUS NUC 14 Pro (tall)', 'ASUS NUC 15 Pro']
MKN=lambda nm:'\n'.join(l+' ‡' if l in MK else l for l in nm.split('\n'))
def R(gen,nm,yr,cpu,ram,ig,net,sto,idle=NT,hi=None,src='',who=''):return (MKN(nm),yr,*cpu,*ram,ig,[(n,('+' if n==10 else '')+('*' if ONE[KEY(ig)][i]==1 else '')) for i,n in enumerate(S[KEY(ig)])],*net,*sto,idle,hi,src,who,gen)
h,x='UHD 630','UHD 770'
P=STH
office=[
R(7,'Lenovo M710q / M910q\nHP EliteDesk 800 G3 Mini\nDell OptiPlex 7050 Micro','2017',c7,A4,'HD 630',n1,d2,'12 W',12,'https://sheley.org/mini-pc-idle-power/ (quoting ServeTheHome)','HP 800 G3'),
R(8,'Lenovo M720q / M920q','2018',c8,A4,h,np,d2p,'12–15 W',15,P+'lenovo-thinkcentre-m920-and-m920q-tiny-guide-and-review/3/','Lenovo M920q'),
R(8,'HP EliteDesk 800 G4 Mini','2018',c8,A4,h,n1,dd,'11–12 W',12,P+'hp-elitedesk-800-g4-mini-tinyminimicro-guide-review/3/','HP 800 G4'),
R(8,'Dell OptiPlex 3060 / 7060 Micro','2018',c8,A4,h,n1,d2),
R(9,'HP EliteDesk 800 G5 Mini','2019',c9,B4,h,n1,dd),
R(9,'Dell OptiPlex 3070 / 7070 Micro','2019',c9,A4,h,n1,d2,'13 W',13,P+'dell-optiplex-7070-micro-project-tinyminimicro-guide-and-review/3/','Dell 7070'),
R(10,'Lenovo M70q / M80q Gen 1\nDell OptiPlex 3080 Micro','2020',c10,B4,h,n1,d2,'11 W',11,P+'lenovo-thinkcentre-m80q-tiny-1l-pc-review/4/','Lenovo M80q'),
R(10,'Lenovo M90q Gen 1','2020',c10,B4,h,np,d3p,'11 W',11,P+'lenovo-thinkcentre-m90q-tiny-review-10-cores-in-a-1l-pc/4/','Lenovo M90q'),
R(10,'HP EliteDesk 800 G6 Mini','2020',c10,B4,h,n25,dd,'11–12 W',12,P+'hp-elitedesk-800-g6-mini-35w-1l-pc-review/3/','HP 800 G6'),
R(10,'Dell OptiPlex 7080 Micro','2020',c10,B4,h,n1,dd,'11 W',11,P+'dell-optiplex-7080-micro-review-the-evolution/3/','Dell 7080'),
R(11,'Lenovo M70q Gen 2','2021',c11,B4,'UHD 750',n1,d2),
R(11,'Lenovo M90q Gen 2','2021',c11,B4,'UHD 750',np,d3p,'12–14 W',14,P+'lenovo-thinkcentre-m90q-tiny-gen2-tinyminimicro-review-intel/4/','Lenovo M90q Gen 2'),
R(11,'HP EliteDesk 800 G8 Mini','2021',c11,B4,'UHD 750',n25,d3),
R(11,'Dell OptiPlex 7090 Micro','2021',c11,B4,'UHD 750',n1,dd,'12–14 W',14,'https://sheley.org/mini-pc-idle-power/ (quoting ServeTheHome)','Dell 7090 with a 10th gen CPU'),
R(12,'Lenovo M70q Gen 3','2022',c12,B4,x,n25,d2),
R(12,'HP Pro Mini 400 G9','2022',c12,D45,x,n25,d2,'5–8 W',8,'https://www.notebookcheck.net/HP-Pro-Mini-400-G9-Mini-PC-review-Compact-workstation-impresses-with-good-efficiency-thanks-to-Intel-Core-i5-14500T.869070.0.html (Windows 11, idle minimum to average)','HP 400 G9 (i5-14500T)'),
R(12,'HP Elite Mini 600 G9','2022',c12,D45,x,n25,d3,'4–5.5 W',5.5,P+'hp-elite-mini-600-g9-review-an-updated-hp-returns-to-project-tinyminimicro-intel/3/','HP 600 G9 (i7-12700T)'),
R(12,'Lenovo M80q Gen 3\nHP Elite Mini 800 G9','2022',c12,A5,x,n25,d3,'4–7 W',7,P+'hp-elite-mini-800-g9-review-hp-project-tinyminimicro-intel/3/','HP 800 G9'),
R(12,'Lenovo M90q Gen 3','2022',c12,A5,x,np25,d3p),
R(13,'Lenovo M70q Gen 4','2023',c13,B4,x,n25,d2),
R(13,'Dell OptiPlex 7010 Micro','2023',c13,B4,x,n1,d2),
R(13,'Lenovo M90q Gen 4','2023',c13,A5,x,np25,d3p),
R(13,'Dell OptiPlex 7010 Micro Plus','2023',c13,A5,x,n1,m2),
R(14,'Lenovo M70q Gen 5','2024',c14,A5,x,n25,m2),
R(14,'Lenovo M90q Gen 5','2024',c14,A5,x,np25,m2),
R(14,'Dell OptiPlex 7020 Micro / Micro Plus','2024',c14,A5,x,n1,m2),
R('U2','Lenovo M90q Gen 6','2025',('Ultra 5 235T','14C / 14T (6P + 8E), 5.0 GHz'),A5,'Intel Graphics (3 Xe)',np25,m3),
]
L=('DDR5','16 GB');Z=('DDR5','96 GB');Z64=('DDR5','64 GB');ms=('2× 10G SFP+\n2× 2.5 GbE, PCIe',G)
cons=[
R('N100','Beelink EQ12','2023',('N100','4C / 4T (4E), 3.4 GHz'),L,'UHD (24 EU)',('2× 2.5 GbE',Y),d2,'12–14 W',14,'https://www.cnx-software.com/2023/05/16/beelink-eq12-review-intel-processor-n100-mini-pc-windows-11-truenas-pfsense-ubuntu/','Beelink EQ12'),
R('N150','Beelink EQ14','2024',('N150','4C / 4T (4E), 3.6 GHz'),('DDR4','16 GB'),'Intel Graphics (24 EU)',('2× 1 or 2.5 GbE\n(check revision)',Y),m2,'7–10 W',10,'https://minipc.guru/mini-pc/beelink-eq14 (quoting Notebookcheck)','Beelink EQ14'),
R('N305','CWWK / Topton N305 router','2023',('i3-N305','8C / 8T (8E), 3.8 GHz'),L,'UHD (32 EU)',('4× 2.5 GbE',Y),('1× M.2\n+ slow M.2 add-on',Y),'9–11 W',11,P+'almost-a-decade-in-the-making-our-fanless-intel-i3-n305-2-5gbe-firewall-review/4/','CWWK / Topton N305'),
R(12,'Minisforum MS-01 (i5)','2024',('i5-12600H','12C / 16T (4P + 8E), 4.5 GHz'),Z64,'Iris Xe (80 EU)',ms,m3,'13 W',13,'https://scottstuff.net/posts/2025/01/08/minisforum-ms01-power/ (one owner, Ubuntu, no add-in card)','MS-01 (i5)'),
R(13,'Minisforum MS-01 (i9)','2024',('i9-13900H','14C / 20T (6P + 8E), 5.4 GHz'),Z,'Iris Xe (96 EU)',ms,m3,'14 W',14,'https://scottstuff.net/posts/2025/01/08/minisforum-ms01-power/ (same owner and setup as the i5)','MS-01 (i9)'),
R('U1','ASUS NUC 14 Pro (tall)','2024',('Ultra 5 125H','14C / 18T (4P + 8E + 2LP), 4.5 GHz'),Z,'Arc (7 Xe)',('2.5 GbE',Y),d3,'8–9 W',9,P+'asus-nuc-14-pro-review-intel-core/4/','NUC 14 Pro'),
R('U2','ASUS NUC 15 Pro','2025',('Ultra 7 255H','16C / 16T (6P + 8E + 2LP), 5.1 GHz'),Z,'Arc 140T (8 Xe)',('2.5 GbE',Y),m2,'Under 8 W',8,'https://www.computerbase.de/artikel/pc-systeme/asus-nuc-15-pro-test.93178/ (Windows 11, 4K display)','NUC 15 Pro (Ultra 7 255H)'),
]
C={G:'C6E9CF',Y:'FFF0B8',O:'FAD4C0',N:'ECEFF1','DDR4':'E4DAF5','DDR5':'CFE3FA'}
TH=[(9,6),(5,3),(4,2)]  # (green>=, yellow>=)
st=lambda i,n:G if n>=TH[i][0] else Y if n>=TH[i][1] else O
it=lambda h:N if h is None else G if h<=12 else Y if h<=20 else O
PICKS=[('Cheap starter','HP EliteDesk 800 G4 Mini'),('Cheap with a PCIe slot','Lenovo M720q / M920q'),('All-rounder','HP Elite Mini 800 G9 or Lenovo M90q Gen 3'),('Low-power router','CWWK / Topton N305')]
UNC='''the M90q Gen 2 PCIe 3.0 x8 slot, and the PCIe card taking the 2.5-inch bay on the M90q Gen 2 to Gen 4 (Lenovo states this only for Gen 1). AV1 support on N-series and Core Ultra, and EU / Xe core counts, are from third-party sources.'''
NOTES=['QSV streams: the lower median, by iGPU, of how many simultaneous same-resolution transcodes keep an average speed of 1.0x or faster, from i5 and Ultra 5 chips where tested. Not a 4K-to-1080p Plex or Jellyfin limit. 10+ means the test stopped at 10. The H.264 tests decode on the CPU and encode with Quick Sync, so CPU speed affects them too; the HEVC test uses Quick Sync for both.',
'* All results come from one tester, so treat it as a rough guide. The Ultra 5 235T figures come from the 65 W Ultra 5 235, which has the same iGPU.',
'Models share a row when RAM, networking and storage match. CPU shown is a typical choice and other chips were sold. C / T = cores / threads; P, E and LP = performance, efficient and low-power cores; GHz = max boost. RAM is the official maximum. Risers, drive brackets and 2.5 GbE options are often sold separately.',
'‡ Sold with more than one CPU generation. The row shows one typical chip, and another generation can have a different iGPU and stream count: Lenovo M710q / M910q, HP 800 G3 and Dell 7050 (6th–7th gen); Lenovo M720q / M920q, HP 800 G5 and Dell 3070 / 7070 (8th–9th); Lenovo M70q / M90q Gen 2 and Dell 7090 (10th–11th); HP 600 G9 and Dell 7010 Micro / Micro Plus (12th–13th); HP 400 G9 and 800 G9 (12th–14th); Dell 7020 Micro (12th or 14th; Micro Plus 14th only); Lenovo M70q / M90q Gen 5 (13th–14th); Minisforum MS-01 (12th–13th); ASUS NUC 14 Pro (Core Ultra or Core 3 100U); ASUS NUC 15 Pro (Core Ultra or non-Ultra Intel Core chips).',
'§ Sold with DDR4 or DDR5 depending on the configuration, so check the unit before buying RAM. HP 400 G9: either type, 2 SO-DIMMs, up to 64 GB. HP 600 G9: DDR4 versions have 1 SO-DIMM, a 16 GB maximum and no 2.5-inch drive.',
'Idle power was measured at the wall by reviewers (one owner for both MS-01 rows) on one model in the row, sometimes with a different CPU. "No test" means no reliable measurement was found.',
'Not from official spec sheets: '+UNC]
LEG=[('Strong',G),('Middle',Y),('Limited',O),('No data',N),('DDR4','DDR4'),('DDR5','DDR5'),('DDR4 or DDR5',MIX)]
# ---- xlsx
wb=Workbook();ws=wb.active;ws.title='Mini PCs'
F=lambda **k:Font(name='Arial',**k)
fill=lambda c:PatternFill('solid',start_color=c,end_color=c)
FL=lambda k:GradientFill(degree=45,stop=(C['DDR4'],C['DDR5'])) if k==MIX else fill(C[k])
thin=Side(style='thin',color='D5DADF');B=Border(left=thin,right=thin,top=thin,bottom=thin)
ctr=Alignment(horizontal='center',vertical='center',wrap_text=True);lft=Alignment(horizontal='left',vertical='center',wrap_text=True,indent=1)
ws['A1']='Homelab mini PCs';ws['A1'].font=F(size=18,bold=True);ws.row_dimensions[1].height=44;ws['A1'].alignment=Alignment(vertical='center')
ws.merge_cells('B1:J1');ws['B1']=CellRichText(*[p for k,(a,c) in enumerate(PICKS) for p in (TextBlock(InlineFont(rFont='Arial',sz=10,b=True),('' if k==0 else '\n' if k==2 else '     ')+'Best for '+a[0].lower()+a[1:]+': '),TextBlock(InlineFont(rFont='Arial',sz=10),c))]);ws['B1'].alignment=Alignment(wrap_text=True,vertical='center')
heads=['Mini PC','CPU','RAM','iGPU','Typical QSV streams (by iGPU)',None,None,'Network / PCIe','Storage','Idle power']
sub=[None]*4+['1080p H.264','1080p HEVC 8-bit','4K H.264']+[None]*3
for c in range(1,11):
  for r,v in((3,heads[c-1]),(4,sub[c-1])):
    x=ws.cell(r,c,v);x.font=F(size=11 if r==3 else 9,bold=True,color='FFFFFF');x.fill=fill('263645');x.alignment=ctr;x.border=B
ws.merge_cells('E3:G3')
for c in 'ABCDHIJ':ws.merge_cells(f'{c}3:{c}4')
ws.row_dimensions[3].height=20;ws.row_dimensions[4].height=28
import re
def two(a,b):
  big=InlineFont(rFont='Arial',sz=11,b=True);mark=InlineFont(rFont='Arial',sz=8,color='5B6770')
  parts=[TextBlock(mark if p in('‡','§') else big,p) for p in re.split(r'([‡§])',a+'\n') if p]
  return CellRichText(*parts,TextBlock(InlineFont(rFont='Arial',sz=9,color='5B6770'),b))
r=5
for d in office+cons:
  nm,yr,cpu,core,ddr,mx,ig,s,net,nt,sto,dt,idle,hi,src,who,gen=d
  vals=[two(nm,yr),two(cpu,core),two(ddr,mx),two(ig,av(ig))]+[x[0] for x in s]+[net,sto,idle]
  for c,v in enumerate(vals,1):
    x=ws.cell(r,c,v);x.font=F(size=10,bold=c in(5,6,7));x.alignment=lft if c<3 else ctr;x.border=B
  for i,(n,suf) in enumerate(s): ws.cell(r,5+i).number_format='0"%s"'%suf if suf else '0'
  ws.cell(r,3).fill=FL(ddr);ws.cell(r,8).fill=fill(C[nt]);ws.cell(r,9).fill=fill(C[dt]);ws.cell(r,10).fill=fill(C[it(hi)])
  ws.row_dimensions[r].height=33 if nm.count('\n')==0 else 20+14.5*(nm.count('\n')+1)
  if r>5 and gen!=prev:
    for c in range(1,11):ws.cell(r,c).border=Border(left=thin,right=thin,bottom=thin,top=Side(style='medium',color='263645'))
  prev=gen;r+=1
last=r-1
for i,c in enumerate('EFG'):
  g,y=TH[i];R=f'{c}5:{c}{last}'
  ws.conditional_formatting.add(R,CellIsRule(operator='greaterThanOrEqual',formula=[str(g)],fill=PatternFill(bgColor=C[G]),stopIfTrue=True))
  ws.conditional_formatting.add(R,CellIsRule(operator='greaterThanOrEqual',formula=[str(y)],fill=PatternFill(bgColor=C[Y]),stopIfTrue=True))
  ws.conditional_formatting.add(R,CellIsRule(operator='lessThan',formula=[str(y)],fill=PatternFill(bgColor=C[O])))
for c,w in zip('ABCDEFGHIJ',(38,31,11,25,11,11,11,21,18,12)):ws.column_dimensions[c].width=w
for i,(t,k) in enumerate(LEG):
  x=ws.cell(2,5+i,t);x.fill=FL(k);x.font=F(size=9);x.alignment=ctr;x.border=B
ws.row_dimensions[2].height=18
r+=1
for n in NOTES:
  ws.merge_cells(f'A{r}:J{r}');ws.cell(r,1,n).font=F(size=9,color='5B6770');ws.cell(r,1).alignment=Alignment(wrap_text=True,vertical='center');ws.row_dimensions[r].height=14*(len(n)//150+1)+8;r+=1
ws.merge_cells(f'A{r}:J{r}');ws.cell(r,1,'Made by DragonDrew · Stream data: quicksync.ktz.me, 2 Dec 2026 · Specs checked December 2026. Corrections welcome.').font=F(size=9,bold=True,color='263645');ws.row_dimensions[r].height=20;r+=1
ws.freeze_panes='B5';ws.auto_filter.ref=f'A4:J{last}';ws.sheet_view.showGridLines=False
ws.page_setup.orientation='landscape';ws.page_setup.fitToHeight=1;ws.page_setup.fitToWidth=1;ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.print_area=f'A1:K{r-1}'
w2=wb.create_sheet('Sources');w2.sheet_view.showGridLines=False
rows=[('Idle power, by model tested',''),*[(d[15],d[14]) for d in office+cons if d[14]],('',''),('Typical QSV streams, by iGPU (1080p H.264 / 1080p HEVC 8-bit / 4K H.264)',''),*[(g,' / '.join(f"{n}{'+' if n==10 else ''}" for n in S[g])+'. '+IB[g]) for g in S],('Iris Xe','H chips only. Low-power U and P chips are left out because they are not comparable to the MS-01.'),('Lower median','Where the middle falls between two results, the lower one is used.'),('Pass rule','The benchmark passes a stream count when the average speed across all streams is 1.0x or faster, so a single stream can run slightly slower than real time. Streams that fail are left out of the average.'),('H.264 tests','The 1080p and 4K H.264 tests decode the video on the CPU and encode it with Quick Sync, so a faster CPU scores higher with the same iGPU. The HEVC test uses Quick Sync for both. Plex and Jellyfin normally decode H.264 on the iGPU too.'),('One tester','* marks a figure where every result comes from one tester (submitter names are compared ignoring case). Repeat runs by the same person count once.'),('Matching','Chips were matched to iGPUs from general knowledge. i5-12400, i5-14400 and i3-14100 (UHD 730) are left out, as is an i7-12700KF result from a separate graphics card. The 32 EU figures use the i3-N305 only, because the one N250 result (4-core) is from the same tester and does not match the N305 row.'),('',''),
('Colour rules',''),('1080p H.264 streams','Green 9 or more, yellow 6–8, orange under 6'),('1080p HEVC streams','Green 5 or more, yellow 3–4, orange under 3'),('4K H.264 streams','Green 4 or more, yellow 2–3, orange under 2'),('Network / PCIe','Green: PCIe slot or 10 GbE. Yellow: 2.5 GbE fitted or optional. Orange: 1 GbE only'),('Storage','Green: 3 or more drives fit. Yellow: 2 drives'),('Idle power','By upper figure. Green up to 12 W, yellow 13–20 W, orange over 20 W'),('',''),
('Other sources',''),('QSV streams','https://quicksync.ktz.me/ (data updated 2 Dec 2026). The exact snapshot used, and the scripts that compute the medians, are in the GitHub repo: https://github.com/DragonDrew/homelab-mini-pcs (data/quicksync-benchmarks-2026-12-02.json)'),('Lenovo specs','https://psref.lenovo.com/'),('HP 800 G9 specs','https://h20195.www2.hp.com/v2/GetPDF.aspx/c08017769.pdf'),('Used HP, Dell and Lenovo specs','https://computingforgeeks.com/best-used-tiny-pc-homelab/'),('Dell 7020 Micro storage','https://drivesolutions.com/upgrade/model/view/id/651957/'),('Dell 7020 networking','https://www.storagereview.com/review/dell-optiplex-micro-plus-7020-review (the closely related Micro Plus)'),('HP 800 G8 specs','https://h20195.www2.hp.com/v2/GetPDF.aspx/c07048012.pdf'),('HP Pro Mini 400 G9 specs','https://www.rackfinity.com/content/ProMini400G9.pdf'),('HP 600 G9 specs','https://h20195.www2.hp.com/v2/getpdf.aspx/c08017710.pdf'),('Dell 7010 Micro specs','https://www.dell.com/support/manuals/en-us/optiplex-7010-micro/optiplex-micro-7010-owners-manual/storage'),('Dell 7090 Micro specs','https://www.servethehome.com/dell-optiplex-7090-micro-review/2/'),('HP 800 G4 specs','https://h20195.www2.hp.com/v2/getpdf.aspx/c06040430.pdf'),('HP 800 G5 specs','https://www.rackfinity.com/content/800G5-QuickSpecs.pdf'),('HP 800 G6 specs','https://cdn.competec.ch/documents2/7/3/0/181726037/181726037.pdf'),('Dell 3060 specs','https://static.bhphoto.com/lit_files/514691.pdf'),('Dell 7060 specs','https://dl.dell.com/topicspdf/optiplex-7060-desktop_specifications3_en-us.pdf'),('Dell 3070 specs','https://dl.dell.com/topics/pdf/optiplex-3070-desktop_owners-manual5_en-us.pdf'),('Dell 7070 specs','https://dl.dell.com/content/manual51595716-dell-optiplex-7070-micro-setup-and-specifications.pdf'),('Dell 3080 specs','https://static.bhphoto.com/lit_files/676698.pdf'),('Dell 7050 specs','https://www.dell.com/support/manuals/en-us/optiplex-7050-micro/'),('MS-01 specs','https://store.minisforum.com/products/minisforum-ms-01'),('NUC 14 Pro specs','https://www.asus.com/us/displays-desktops/nucs/nuc-mini-pcs/asus-nuc-14-pro/techspec/'),('AV1 support','https://www.intel.com/content/www/us/en/docs/onevpl/developer-reference-media-intel-hardware/1-1/overview.html'),('Dell release years','https://www.hardware-corner.net/guides/optiplex-models-by-year/'),('NUC 15 Pro specs','https://www.asus.com/displays-desktops/nucs/nuc-mini-pcs/asus-nuc-15-pro/techspec/'),('',''),
('Worth knowing',''),('RAM type','HP Pro Mini 400 G9 and Elite Mini 600 G9 were sold with DDR4 or DDR5 (HP QuickSpecs and HP spec pages; Kingston lists both). The 600 G9 DDR4 version has 1 SO-DIMM, 16 GB max and no 2.5" drive. Dell OptiPlex 7010 Micro is DDR4 and 7010 Micro Plus is DDR5 (Dell manuals). 11th gen rows are DDR4 only. Every other row was checked as one type only.'),('Not confirmed',UNC),('HP 800 G4, G5, G6 storage','HP QuickSpecs say the 2.5" drive cannot be selected together with a second M.2 drive. Some owners fit both unofficially.'),('Dell 7080 Micro storage','The board has two M.2 SSD slots and a SATA connector, but Dell does not list all three drives together as a supported configuration. Some owners run all three.'),('ASUS NUC 15 Pro','The Tall version takes an optional ASUS module that adds a second 2.5 GbE port or an extra M.2 2280 SSD.'),('Dell 7060 Micro idle','ServeTheHome measured just over 18 W idle with a 65 W CPU. Its 9–12 W figure for 35 W chips is an estimate, so the row says No test.'),('AV1','Decode on UHD 750, UHD 770 and Iris Xe is from Intel documentation. N-series decode, and encode on Core Ultra, are from third-party sources.'),('Release years','Dell: hardware-corner.net and Wikipedia. HP: Wikipedia, hardware-corner.net and ServeTheHome. Lenovo: Wikipedia, ServeTheHome and Lenovo. ASUS: press release and launch coverage. Minisforum: TechPowerUp. Checked separately by the author: Lenovo M70q Gen 3 (February 2022), Lenovo M80q Gen 3 (2022), Lenovo M70q Gen 4 (2023), HP Pro Mini 400 G9 and Elite Mini 600 / 800 G9 (mid 2022), Lenovo M90q Gen 4 (July 2023), Lenovo M90q Gen 5 (mid 2024).'),('235T streams','Measured on the 65 W Ultra 5 235, which has the same 3 Xe-core iGPU.'),('M720q idle','One six-core M720q tested at 27 W, well above the M920q in the same chassis.'),('M90q Gen 1 idle','Measured with a ten-core i9.'),('NUC 14 Pro idle','Measured with a Core Ultra 7 165H.'),('MS-01 idle','One owner measured 13.2 W (i5) and 14.4 W (i9) on Ubuntu with no add-in card and no power tuning, using a managed PDU. With a Mellanox ConnectX-5 card fitted the same machines drew 32.1 W and 27.1 W. ServeTheHome measured 25–29 W on its i9 review unit.'),('MS-01 RAM','Intel lists 64 GB for the i5-12600H and 96 GB for the i9-13900H, so the i5 row shows 64 GB. Minisforum quotes 96 GB for the MS-01.'),('HP 400 G9 idle','Notebookcheck idle minimum to average, measured with an i5-14500T on Windows 11. Its idle maximum was 13.3 W.'),('M90q Gen 2 idle','ServeTheHome measured around 12–14 W with an 11th gen CPU.'),('NUC 14 Pro CPUs','Also sold with a Core 3 100U (ASUS spec page), which has a different, older iGPU from the Core Ultra chips.'),('Mixed generations','Sold with more than one CPU generation. The row shows one typical chip, and another generation can have a different iGPU and stream count: Lenovo M710q / M910q, HP 800 G3 and Dell 7050 (6th–7th gen); Lenovo M720q / M920q, HP 800 G5 and Dell 3070 / 7070 (8th–9th); Lenovo M70q / M90q Gen 2 and Dell 7090 (10th–11th); HP 600 G9 and Dell 7010 Micro / Micro Plus (12th–13th); HP 400 G9 and 800 G9 (12th–14th); Dell 7020 Micro (12th or 14th; Micro Plus 14th only); Lenovo M70q / M90q Gen 5 (13th–14th); Minisforum MS-01 (12th–13th); ASUS NUC 14 Pro (Core Ultra or Core 3 100U); ASUS NUC 15 Pro (Core Ultra or non-Ultra Intel Core chips). Sources: Lenovo PSREF, HP QuickSpecs, Dell manuals and hardware-corner.net, TechPowerUp (MS-01) and Notebookcheck (NUC 15 Pro).')]
for i,(a,b) in enumerate(rows,1):
  h=a and not b;w2.cell(i,1,a).font=F(size=12 if h else 10,bold=bool(h));w2.cell(i,2,b).font=F(size=10)
  for c in(1,2):w2.cell(i,c).alignment=Alignment(wrap_text=True,vertical='top')
w2.column_dimensions['A'].width=32;w2.column_dimensions['B'].width=110
wb.save(out+'/homelab-mini-pcs.xlsx')


E=lambda s:html.escape(s).replace('\n','<br>')
# Page colours. Cell fills reuse the spreadsheet colours in light mode; dark mode uses muted versions with light text.
LIGHT=dict(fill=C,bg='fff',text='1c2730',th='263645',td='F7F9FA',muted='55626c',best='F0F3F5',bar='263645',span='3b4852',by='263645',sep='263645')
DARK=dict(fill={G:'1E4D34',Y:'4F4418',O:'5A2F1E',N:'252D35','DDR4':'372C52','DDR5':'1E3A5A'},bg='0F1419',text='E6EBEF',th='26384A',td='182028',muted='9AA8B3',best='182028',bar='6B8FB3',span='B8C3CC',by='9FBFDF',sep='4A6680')
def page(T,name):
  K=T['fill']
  bg=lambda k:f"background:linear-gradient(135deg,#{K['DDR4']} 50%,#{K['DDR5']} 50%)" if k==MIX else f'background:#{K[k]}'
  prev=[None]
  def tr(d):
    nm,yr,cpu,core,ddr,mx,ig,s,net,nt,sto,dt,idle,hi,src,who,gen=d
    t=lambda a,b:'<b>'+E(a).replace('‡','<span class=fn>‡</span>').replace('§','<span class=fn>§</span>')+f'</b><small>{E(b)}</small>'
    q=''.join(f'<td class="n" style="background:#{K[st(i,n)]}">{n}<sup>{x}</sup></td>' for i,(n,x) in enumerate(s))
    sep=' class=sep' if prev[0] not in(None,gen) else '';prev[0]=gen
    return f'<tr{sep}><td class=l>{t(nm,yr)}</td><td class=l>{t(cpu,core)}</td><td style="{bg(ddr)}">{t(ddr,mx)}</td><td class=ig>{E(ig)}<small>{av(ig)}</small></td>{q}<td style="background:#{K[nt]}">{E(net)}</td><td style="background:#{K[dt]}">{E(sto)}</td><td style="background:#{K[it(hi)]}">{E(idle)}</td></tr>'
  offrows=''.join(map(tr,office));prev[0]=None;consrows=''.join(map(tr,cons))
  leg=''.join(f'<i style="{bg(k)}">{t}</i>' for t,k in LEG)
  open(os.path.join(HERE,name),'w',encoding='utf-8').write(f'''<!DOCTYPE html><meta charset=utf-8><style>
*{{box-sizing:border-box}}body{{margin:0;padding:32px 36px;width:1540px;background:#{T['bg']};font:15px/1.3 Arial;color:#{T['text']}}}
header{{display:flex;justify-content:space-between;align-items:center;margin-bottom:16px}}h1{{margin:0;font-size:32px}}i{{font-style:normal;font-size:13px;padding:5px 12px;border-radius:4px;margin-left:6px}}
table{{width:100%;border-collapse:separate;border-spacing:2px}}th{{background:#{T['th']};color:#fff;padding:8px 6px;font-size:15px}}th.s{{font-size:12px;padding:5px;width:76px}}
td{{text-align:center;padding:6px 8px;background:#{T['td']};height:49px}}td.l{{text-align:left;padding-left:12px;white-space:nowrap}}b{{display:block;font-size:16px}}small{{font-size:13px;color:#{T['muted']}}}
.ig small{{display:block}}.best{{display:flex;gap:10px;margin:0 0 16px}}.best div{{flex:1;background:#{T['best']};border-left:5px solid #{T['bar']};padding:9px 14px}}.best b{{font-size:15px}}.best span{{font-size:14px;color:#{T['span']}}}.by{{margin-top:10px;color:#{T['by']};font-weight:bold}}.sep td{{border-top:3px solid #{T['sep']}}}
.n{{font-size:19px;font-weight:bold}}sup{{font-size:13px;vertical-align:3px;line-height:0}}.fn{{font-size:11px;font-weight:normal;color:#{T['muted']};vertical-align:4px}}.g td{{height:auto;text-align:left;background:#{T['bg']};font-weight:bold;font-size:17px;padding:14px 2px 4px}}p{{margin:5px 0;font-size:13.5px;color:#{T['muted']}}}footer{{margin-top:14px}}</style>
<header><h1>Homelab mini PCs</h1><div>{leg}</div></header><div class=best>{''.join(f'<div><b>Best for: {E(a)}</b><span>{E(c)}</span></div>' for a,c in PICKS)}</div><table><tr><th rowspan=2>Mini PC<th rowspan=2>CPU<th rowspan=2>RAM<th rowspan=2>iGPU<th colspan=3>Typical QSV streams (by iGPU)<th rowspan=2>Network / PCIe<th rowspan=2>Storage<th rowspan=2>Idle power</tr><tr><th class=s>1080p H.264<th class=s>1080p HEVC 8-bit<th class=s>4K H.264</tr>
<tr class=g><td colspan=10>Office minis, mostly bought used</td></tr>{offrows}<tr class=g><td colspan=10>Consumer and enthusiast minis</td></tr>{consrows}</table>
<footer>{''.join(f'<p>{E(n)}</p>' for n in NOTES)}<p class=by>Made by DragonDrew · Stream data: quicksync.ktz.me, 2 Dec 2026 · Specs checked December 2026. Corrections welcome.</p></footer>''')
page(LIGHT,'table.html');page(DARK,'table-dark.html')
