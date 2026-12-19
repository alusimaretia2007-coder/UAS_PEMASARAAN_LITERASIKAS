import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker
from openpyxl import load_workbook
import numpy as np
plt.rcParams["font.family"]="DejaVu Sans"; plt.rcParams["font.size"]=9
wb = load_workbook("workbook/UAS_Pemasaran_Workbook.xlsx", data_only=True)
C1="#1F3864"; C2="#C55A11"; C3="#7F7F7F"
# 1 sektor
ws=wb["Sektor"]; rows=[(ws.cell(r,1).value,ws.cell(r,2).value,ws.cell(r,3).value) for r in range(4,13)]
rows.sort(key=lambda x:-(x[1]-x[2]))
fig,ax=plt.subplots(figsize=(7.2,3.6)); x=np.arange(len(rows)); w=0.38
ax.bar(x-w/2,[r[1] for r in rows],w,label="Indeks literasi",color=C1); ax.bar(x+w/2,[r[2] for r in rows],w,label="Indeks inklusi",color=C2)
ax.set_xticks(x); ax.set_xticklabels([r[0] for r in rows],rotation=30,ha="right"); ax.set_ylabel("Indeks (%)")
ax.set_title("Literasi vs inklusi keuangan per sektor, Indonesia (urut selisih literasi-inklusi)",fontsize=9.5,loc="left")
ax.legend(frameon=False); ax.spines[["top","right"]].set_visible(False)
fig.text(0.01,0.005,"Sumber: OJK & BPS, SNLIK 2025 via Bisnis.com dan Kontan (2025). Metode Keberlanjutan. Status: observasi sekunder.",fontsize=7,color=C3)
plt.tight_layout(rect=(0,0.03,1,1)); plt.savefig("visual/f1_sektor.png",dpi=200); plt.close()
# 2 segmen
ws=wb["Segmen"]; names=["S1 Mahasiswa &\nbelum bekerja","S2 Pekerja muda\npenghasilan reguler","S3 Usaha mikro/\nfreelancer muda"]
s1=[ws.cell(12,c).value for c in (4,5,6)]; s2=[ws.cell(13,c).value for c in (4,5,6)]
fig,ax=plt.subplots(figsize=(7.2,3.3)); x=np.arange(3)
ax.bar(x-w/2,s1,w,label="Bobot set 1",color=C1); ax.bar(x+w/2,s2,w,label="Bobot set 2 (sensitivitas)",color=C2)
for i,(a,b) in enumerate(zip(s1,s2)): ax.text(i-w/2,a+0.8,f"{a:.0f}",ha="center"); ax.text(i+w/2,b+0.8,f"{b:.0f}",ha="center")
ax.set_xticks(x); ax.set_xticklabels(names); ax.set_ylim(0,90); ax.set_ylabel("Skor tertimbang (0-100)")
ax.set_title("Skor daya tarik segmen: peringkat berubah menurut bobot",fontsize=9.5,loc="left"); ax.legend(frameon=False,loc="lower right"); ax.spines[["top","right"]].set_visible(False)
fig.text(0.01,0.005,"Sumber: penilaian analitis penyusun (sheet Segmen). Status: asumsi/interpretasi, bukan data.",fontsize=7,color=C3)
plt.tight_layout(rect=(0,0.03,1,1)); plt.savefig("visual/f2_segmen.png",dpi=200); plt.close()
# 3 skenario
ws=wb["Skenario"]; mau=[ws.cell(8,c).value for c in (4,5,6)]; paid=[ws.cell(9,c).value for c in (4,5,6)]
fig,axs=plt.subplots(1,2,figsize=(7.2,3.2))
for ax,v,t,col in ((axs[0],mau,"MAU bulan ke-12 (orang)",C1),(axs[1],paid,"Pelanggan berbayar bulan ke-12 (orang)",C2)):
    ax.bar(["Rendah","Dasar","Tinggi"],v,color=col)
    for i,a in enumerate(v): ax.text(i,a*1.02,f"{a:,.0f}",ha="center",fontsize=8)
    ax.set_title(t,fontsize=9,loc="left"); ax.spines[["top","right"]].set_visible(False)
fig.text(0.01,0.005,"Sumber: simulasi penyusun (sheet Skenario); parameter = asumsi kecuali A01-A02. Bukan prakiraan.",fontsize=7,color=C3)
plt.tight_layout(rect=(0,0.04,1,1)); plt.savefig("visual/f3_skenario.png",dpi=200); plt.close()
# 4 BEP / profit vs paid users (dasar)
wa=wb["Asumsi"]
price=29000; var=3000; infra=300; conv=0.03
def profit(paid,fixed): mau=paid/conv; return paid*(price-var)-mau*infra-fixed
paid=np.linspace(0,30000,200)
fig,ax=plt.subplots(figsize=(7.2,3.4))
ax.plot(paid,[profit(p,150e6)/1e6 for p in paid],color=C1,label="Biaya tetap Rp150 juta/bln")
ax.plot(paid,[profit(p,60e6)/1e6 for p in paid],color=C2,label="Opsi lean Rp60 juta/bln")
ax.axhline(0,color="black",lw=0.8)
for lab,p,col in (("Rendah",wb["Skenario"].cell(9,4).value,C3),("Dasar",wb["Skenario"].cell(9,5).value,C3),("Tinggi",wb["Skenario"].cell(9,6).value,C3)):
    ax.axvline(p,color=col,ls=":",lw=0.8); ax.text(p,ax.get_ylim()[1]*0.85 if False else 150,lab,rotation=90,fontsize=7,va="top",ha="right")
ax.set_xlabel("Pelanggan berbayar (orang)"); ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v,p:f"{v:,.0f}".replace(",","."))); ax.set_ylabel("Laba/rugi bulanan (Rp juta)")
ax.set_title("Titik impas: laba/rugi vs jumlah pelanggan berbayar",fontsize=9.5,loc="left"); ax.legend(frameon=False,loc="upper left"); ax.spines[["top","right"]].set_visible(False)
fig.text(0.01,0.005,"Sumber: simulasi penyusun (sheet Ekonomi). Harga Rp29.000; biaya variabel Rp3.000; infrastruktur Rp300/MAU; konversi 3%.\nGaris titik menandai jumlah pelanggan berbayar skenario R/D/T; kurva memakai konversi 3% sehingga hanya ilustratif.",fontsize=6.8,color=C3)
plt.tight_layout(rect=(0,0.07,1,1)); plt.savefig("visual/f4_bep.png",dpi=200); plt.close()
# 5 kapasitas
ws=wb["Operasi"]; u1=[ws.cell(7,c).value*100 for c in (4,5,6)]; u2=[ws.cell(8,c).value*100 for c in (4,5,6)]
fig,ax=plt.subplots(figsize=(7.2,3.3)); x=np.arange(3)
ax.bar(x-w/2,u1,w,label="Puncak normal",color=C1); ax.bar(x+w/2,u2,w,label="Lonjakan kampanye (x3)",color=C2)
ax.axhline(100,color="red",lw=1,ls="--"); ax.text(2.45,102,"kapasitas desain",color="red",fontsize=7,ha="right")
for i,(a,b) in enumerate(zip(u1,u2)): ax.text(i-w/2,a+4,f"{a:.0f}%",ha="center",fontsize=8); ax.text(i+w/2,b+4,f"{b:.0f}%",ha="center",fontsize=8)
ax.set_xticks(x); ax.set_xticklabels(["Rendah","Dasar","Tinggi"]); ax.set_ylabel("Utilisasi sesi (%)")
ax.set_title("Permintaan vs kapasitas sesi (konseptual)",fontsize=9.5,loc="left"); ax.legend(frameon=False,loc="upper left"); ax.spines[["top","right"]].set_visible(False)
fig.text(0.01,0.005,"Sumber: simulasi penyusun (sheet Operasi). Kapasitas 2.500 sesi = target desain, belum diuji.",fontsize=7,color=C3)
plt.tight_layout(rect=(0,0.03,1,1)); plt.savefig("visual/f5_kapasitas.png",dpi=200); plt.close()
print("ok")
