from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

F = "Arial"
H = Font(name=F, bold=True, color="FFFFFF", size=10)
HF = PatternFill("solid", start_color="1F3864")
B = Font(name=F, size=10)
BB = Font(name=F, size=10, bold=True)
IN = Font(name=F, size=10, color="0000FF")
GR = Font(name=F, size=10, color="008000")
TT = Font(name=F, size=14, bold=True)
YL = PatternFill("solid", start_color="FFFF99")
thin = Side(style="thin", color="BBBBBB")
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
WR = Alignment(wrap_text=True, vertical="top")

wb = Workbook()

def hdr(ws, row, cols):
    for i, c in enumerate(cols, 1):
        x = ws.cell(row=row, column=i, value=c)
        x.font = H; x.fill = HF; x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BD

def put(ws, r, c, v, font=B, fmt=None, wrap=True, fill=None):
    x = ws.cell(row=r, column=c, value=v)
    x.font = font; x.border = BD
    if wrap: x.alignment = WR
    if fmt: x.number_format = fmt
    if fill: x.fill = fill
    return x

def widths(ws, w):
    for i, v in enumerate(w, 1):
        ws.column_dimensions[get_column_letter(i)].width = v

# ---------------- README ----------------
ws = wb.active; ws.title = "README"
ws["A1"] = "Workbook UAS Pengantar Pemasaran (21S2103) - Layanan Digital Pendamping Literasi Keuangan Pekerja Muda Indonesia"; ws["A1"].font = TT
rows = [
 ("Tema", "Layanan digital pendamping literasi dan pencatatan keuangan untuk pekerja muda berpenghasilan reguler di Indonesia (nama kerja: LiterasiKas)."),
 ("Jalur utama", "A - Jasa/layanan digital (7P). Tidak ada produk manufaktur."),
 ("Sifat file", "REKONSTRUKSI ANALITIS dari data sekunder publik. Bukan akses ke akun platform atau data internal. Tidak ada data primer."),
 ("Tanggal akses sumber", "18 Desember 2026"),
 ("Kode warna", "Biru = input/asumsi yang bisa diubah; Hitam = rumus; Hijau = tautan antar-sheet; Kuning = asumsi kunci."),
 ("Status data", "Observasi sekunder | Proksi | Estimasi | Asumsi | Simulasi (lihat kolom Status di tiap sheet)."),
 ("Sheet", "Asumsi (semua parameter skenario) > Skenario (permintaan) > Ekonomi (CLV, CAC, BEP, sensitivitas) > Operasi (kapasitas) > Eksperimen (simulasi A/B) > Segmen (STP) > Indikator, Sektor, KPI, Sumber, Dashboard."),
 ("Cara mengubah skenario", "Ubah hanya sel biru di sheet Asumsi (kolom Rendah/Dasar/Tinggi). Semua sheet lain menghitung ulang otomatis."),
 ("Batas interpretasi", "Angka skenario BUKAN prediksi. Parameter berstatus Asumsi tidak memiliki sumber empiris langsung dan harus divalidasi setelah tugas ini."),
 ("Catatan penggunaan AI", "Draf model dan kode dibantu AI (Claude). Mahasiswa wajib memeriksa rumus, membaca sumber asli, dan mencatat penggunaan AI sesuai ketentuan UAS."),
]
for i, (a, b) in enumerate(rows, 3):
    put(ws, i, 1, a, BB); put(ws, i, 2, b)
widths(ws, [24, 120])

# ---------------- Asumsi ----------------
wa = wb.create_sheet("Asumsi")
wa["A1"] = "Asumsi dan parameter skenario"; wa["A1"].font = TT
hdr(wa, 3, ["ID", "Parameter", "Satuan", "Rendah", "Dasar", "Tinggi", "Status data", "Sumber / dasar"])
P = [
 ("A01","Populasi proksi: pengguna QRIS akhir 2025","juta orang",59.53,59.53,59.53,"Observasi sekunder (proksi)","Bank Indonesia via GoodStats (2026). Proksi konsumen aktif pembayaran digital; definisi 'pengguna' mengikuti sumber."),
 ("A02","Pangsa Gen Z + Milenial dalam pengguna internet","proporsi",0.5071,0.5071,0.5071,"Observasi sekunder","APJII 2025 via Bloomberg Technoz: Gen Z 25,54% + Milenial 25,17%. Batas usia generasi berbeda antar media."),
 ("A03","Pangsa pekerja berpenghasilan reguler di Gen Z+Milenial","proporsi",0.25,0.35,0.45,"Asumsi","Data tidak tersedia pada sumber yang dikaji. Rentang diuji sebagai sensitivitas."),
 ("A04","Penetrasi unduhan 12 bulan dari pasar terlayani (SAM)","proporsi",0.003,0.006,0.012,"Asumsi","Tidak ada benchmark terverifikasi; diuji sebagai rentang."),
 ("A05","Tingkat aktivasi (unduhan menjadi pengguna aktif)","proporsi",0.35,0.45,0.55,"Asumsi","Tidak ada benchmark terverifikasi."),
 ("A06","Churn bulanan pengguna aktif","proporsi/bulan",0.12,0.08,0.05,"Asumsi","Skenario rendah = churn lebih tinggi."),
 ("A07","Konversi pengguna aktif ke berbayar","proporsi",0.015,0.03,0.05,"Asumsi","Tidak ada benchmark terverifikasi."),
 ("A08","Churn bulanan pelanggan berbayar","proporsi/bulan",0.10,0.06,0.04,"Asumsi","Tidak ada benchmark terverifikasi."),
 ("A09","Harga langganan premium","Rp/bulan",29000,29000,29000,"Asumsi","WTP tidak tersedia dari sumber; diuji pada tabel sensitivitas Rp19.000-45.000."),
 ("A10","Biaya variabel per pelanggan berbayar (gateway + dukungan)","Rp/bulan",3000,3000,3000,"Asumsi","Perkiraan desain; harus diganti kuotasi vendor."),
 ("A11","Biaya infrastruktur per MAU","Rp/bulan",300,300,300,"Asumsi","Perkiraan desain; harus diganti kuotasi penyedia cloud."),
 ("A12","Biaya tetap bulanan (tim kecil, kepatuhan, perangkat)","Rp/bulan",150000000,150000000,150000000,"Asumsi","Perkiraan desain tim 5 orang; bukan data gaji nyata."),
 ("A13","Biaya per unduhan (blended)","Rp/unduhan",12000,8000,5000,"Asumsi","Campuran owned/earned/paid; tidak ada benchmark terverifikasi."),
 ("A14","Rasio DAU terhadap MAU","proporsi",0.2,0.3,0.4,"Asumsi","Perkiraan desain."),
 ("A15","Konkurensi puncak (jam sibuk) sebagai pangsa DAU","proporsi",0.10,0.10,0.10,"Asumsi","Perkiraan desain."),
 ("A16","Kapasitas sesi konkuren sistem (desain konseptual)","sesi",2500,2500,2500,"Asumsi","Target desain konseptual, belum diuji beban."),
 ("A17","Tiket dukungan per MAU per bulan","proporsi",0.05,0.03,0.02,"Asumsi","Perkiraan desain."),
 ("A18","Kapasitas satu agen dukungan","tiket/bulan",550,550,550,"Asumsi","25 tiket/hari x 22 hari kerja (perkiraan)."),
 ("A19","Jumlah agen dukungan tersedia","orang",2,2,2,"Asumsi","Perkiraan desain tim."),
 ("A20","Pengali lonjakan trafik saat kampanye","kali",3,3,3,"Asumsi","Skenario stres konseptual."),
 ("A21","Biaya tetap bulanan - opsi lean (MVP kemitraan)","Rp/bulan",60000000,60000000,60000000,"Asumsi","Opsi pengurangan biaya untuk fase validasi."),
]
for i, p in enumerate(P, 4):
    put(wa, i, 1, p[0]); put(wa, i, 2, p[1]); put(wa, i, 3, p[2])
    isobs = p[6].startswith("Observasi")
    for j in range(3):
        v = p[3+j]
        fmt = "#,##0" if (isinstance(v, int) and v > 100) else ("0.00" if v >= 1 and not isinstance(v, int) else ("0.0%" if v < 1 else "#,##0"))
        if p[0] in ("A01",): fmt = "0.00"
        if p[0] in ("A20","A19"): fmt = "0"
        put(wa, i, 4+j, v, IN, fmt, fill=(YL if p[6]=="Asumsi" else None))
    put(wa, i, 7, p[6]); put(wa, i, 8, p[7])
widths(wa, [7, 52, 14, 14, 14, 14, 26, 80])
wa.freeze_panes = "A4"
AR = {p[0]: 4+i for i, p in enumerate(P)}   # id -> row
def A(id_, col):  # col 'D','E','F'
    return f"Asumsi!${col}${AR[id_]}"

# ---------------- Skenario ----------------
wsn = wb.create_sheet("Skenario")
wsn["A1"] = "Skenario permintaan 12 bulan (rendah / dasar / tinggi) - SIMULASI"; wsn["A1"].font = TT
hdr(wsn, 3, ["Variabel", "Rumus", "Satuan", "Rendah", "Dasar", "Tinggi", "Status"])
cols = ["D","E","F"]
lines = [
 ("Pangsa target dari pengguna QRIS", "A02 x A03", "proporsi", lambda c: f"={A('A02',c)}*{A('A03',c)}", "0.0%", "Estimasi"),
 ("Pasar terlayani (SAM)", "A01 x 1.000.000 x pangsa", "orang", lambda c: f"={A('A01',c)}*1000000*{{p}}", "#,##0", "Estimasi"),
 ("Unduhan 12 bulan", "SAM x A04", "unduhan", lambda c: f"={{sam}}*{A('A04',c)}", "#,##0", "Simulasi"),
 ("Pengguna teraktivasi (kumulatif)", "Unduhan x A05", "orang", lambda c: f"={{dl}}*{A('A05',c)}", "#,##0", "Simulasi"),
 ("MAU bulan ke-12", "Aktivasi/12 x (1-(1-c)^12)/c", "orang", lambda c: f"={{act}}/12*(1-(1-{A('A06',c)})^12)/{A('A06',c)}", "#,##0", "Simulasi"),
 ("Pelanggan berbayar bulan ke-12", "MAU x A07", "orang", lambda c: f"={{mau}}*{A('A07',c)}", "#,##0", "Simulasi"),
 ("Pendapatan bulanan bulan ke-12", "Berbayar x A09", "Rp/bulan", lambda c: f"={{paid}}*{A('A09',c)}", "#,##0", "Simulasi"),
]
r0 = 4
for k, (nm, fm, un, fn, fmt, st) in enumerate(lines):
    r = r0 + k
    put(wsn, r, 1, nm); put(wsn, r, 2, fm); put(wsn, r, 3, un); put(wsn, r, 7, st)
    for j, c in enumerate(cols):
        col = "DEF"[j]
        f = fn(c)
        f = f.replace("{p}", f"{col}{r0}").replace("{sam}", f"{col}{r0+1}").replace("{dl}", f"{col}{r0+2}").replace("{act}", f"{col}{r0+3}").replace("{mau}", f"{col}{r0+4}").replace("{paid}", f"{col}{r0+5}")
        put(wsn, r, 4+j, f, GR if k in (0,1) else B, fmt)
put(wsn, 12, 1, "Catatan: MAU dihitung dengan akuisisi merata selama 12 bulan dan churn tetap; jumlah ini simulasi, bukan prakiraan presisi. Skenario rendah memakai churn lebih tinggi.", B, wrap=True)
wsn.merge_cells("A12:G12"); wsn.row_dimensions[12].height = 30
widths(wsn, [38, 34, 12, 16, 16, 16, 12])

# ---------------- Ekonomi ----------------
we = wb.create_sheet("Ekonomi")
we["A1"] = "Ekonomi unit dan titik impas (BEP) - SIMULASI"; we["A1"].font = TT
hdr(we, 3, ["Metrik", "Rumus", "Satuan", "Rendah", "Dasar", "Tinggi", "Status"])
E = [
 ("Kontribusi per pelanggan berbayar", "Harga - A10 - A11/A07", "Rp/bulan", lambda c,s: f"={A('A09',c)}-{A('A10',c)}-{A('A11',c)}/{A('A07',c)}", "#,##0"),
 ("Laba/rugi bulan ke-12 (biaya tetap A12)", "Berbayar x (Harga-A10) - MAU x A11 - A12", "Rp/bulan", lambda c,s: f"={s}!{{col}}9*({A('A09',c)}-{A('A10',c)})-{s}!{{col}}8*{A('A11',c)}-{A('A12',c)}", "#,##0;(#,##0);-"),
 ("BEP pelanggan berbayar (biaya tetap A12)", "A12 / kontribusi", "orang", lambda c,s: f"=IF({{col}}4>0,{A('A12',c)}/{{col}}4,\"n/a\")", "#,##0"),
 ("BEP MAU yang dibutuhkan", "BEP berbayar / A07", "orang", lambda c,s: f"=IF(ISNUMBER({{col}}6),{{col}}6/{A('A07',c)},\"n/a\")", "#,##0"),
 ("Rasio MAU bulan-12 terhadap BEP MAU", "MAU12 / BEP MAU", "rasio", lambda c,s: f"=IF(ISNUMBER({{col}}7),{s}!{{col}}8/{{col}}7,\"n/a\")", "0.00"),
 ("Laba/rugi bulan ke-12 (opsi lean A21)", "Berbayar x (Harga-A10) - MAU x A11 - A21", "Rp/bulan", lambda c,s: f"={s}!{{col}}9*({A('A09',c)}-{A('A10',c)})-{s}!{{col}}8*{A('A11',c)}-{A('A21',c)}", "#,##0;(#,##0);-"),
 ("CLV (kontribusi / churn berbayar)", "Kontribusi / A08", "Rp", lambda c,s: f"={{col}}4/{A('A08',c)}", "#,##0"),
 ("CAC per pelanggan berbayar", "A13 / (A05 x A07)", "Rp", lambda c,s: f"={A('A13',c)}/({A('A05',c)}*{A('A07',c)})", "#,##0"),
 ("Rasio CLV / CAC", "CLV / CAC", "rasio", lambda c,s: f"={{col}}10/{{col}}11", "0.00"),
]
# rows start at 4 -> contribution row4, profit row5, BEP paid row6, BEP MAU row7, ratio row8, lean row9, CLV row10, CAC row11, ratio row12
for k, (nm, fm, un, fn, fmt) in enumerate(E):
    r = 4 + k
    put(we, r, 1, nm); put(we, r, 2, fm); put(we, r, 3, un); put(we, r, 7, "Simulasi")
    for j, c in enumerate(cols):
        col = "DEF"[j]
        f = fn(c, "Skenario").replace("{col}", col)
        put(we, r, 4+j, f, B, fmt)
# fix refs: profit row uses Skenario rows: paid row 9, MAU row 8 (r0=4 -> pangsa4, SAM5, dl6, act7, mau8, paid9, rev10)
put(we, 14, 1, "Catatan: infrastruktur per MAU dialokasikan ke pelanggan berbayar melalui A11/A07. Ambang CLV/CAC > 1 dipakai hanya sebagai batas minimum asumsi; ambang yang lebih ketat harus bersumber.", B)
we.merge_cells("A14:G14"); we.row_dimensions[14].height = 30
# sensitivity BEP
we["A16"] = "Sensitivitas BEP pelanggan berbayar (skenario Dasar; biaya tetap A12) - harga (baris) x konversi berbayar (kolom)"; we["A16"].font = BB
convs = [0.02, 0.03, 0.04, 0.05, 0.06]
prices = [19000, 24000, 29000, 34000, 39000, 45000]
put(we, 17, 1, "Harga (Rp/bulan) \\ Konversi", BB)
for j, cv in enumerate(convs):
    put(we, 17, 2+j, cv, IN, "0.0%")
for i, pr in enumerate(prices):
    r = 18 + i
    put(we, r, 1, pr, IN, "#,##0")
    for j in range(len(convs)):
        cl = get_column_letter(2+j)
        f = f"=IF($A{r}-{A('A10','E')}-{A('A11','E')}/{cl}$17>0,{A('A12','E')}/($A{r}-{A('A10','E')}-{A('A11','E')}/{cl}$17),\"n/a\")"
        put(we, r, 2+j, f, B, "#,##0")
put(we, 24, 1, "n/a = kontribusi per pelanggan berbayar <= 0 (BEP tidak tercapai pada kombinasi tersebut). Isi tabel = jumlah pelanggan berbayar yang dibutuhkan.", B)
we.merge_cells("A24:G24"); we.row_dimensions[24].height = 30
widths(we, [44, 40, 12, 16, 16, 16, 12])

# ---------------- Operasi ----------------
wo = wb.create_sheet("Operasi")
wo["A1"] = "Integrasi pemasaran-operasi jasa digital: permintaan vs kapasitas - SIMULASI KONSEPTUAL"; wo["A1"].font = TT
hdr(wo, 3, ["Metrik", "Rumus", "Satuan", "Rendah", "Dasar", "Tinggi", "Status"])
O = [
 ("MAU bulan ke-12", "dari sheet Skenario", "orang", lambda c,col: f"=Skenario!{col}8", "#,##0"),
 ("DAU", "MAU x A14", "orang", lambda c,col: f"={col}4*{A('A14',c)}", "#,##0"),
 ("Konkurensi puncak normal", "DAU x A15", "sesi", lambda c,col: f"={col}5*{A('A15',c)}", "#,##0"),
 ("Utilisasi kapasitas sesi (normal)", "Konkurensi / A16", "proporsi", lambda c,col: f"={col}6/{A('A16',c)}", "0.0%"),
 ("Utilisasi saat lonjakan kampanye", "Konkurensi x A20 / A16", "proporsi", lambda c,col: f"={col}6*{A('A20',c)}/{A('A16',c)}", "0.0%"),
 ("Tiket dukungan per bulan", "MAU x A17", "tiket", lambda c,col: f"={col}4*{A('A17',c)}", "#,##0"),
 ("Agen dibutuhkan", "Tiket / A18", "orang", lambda c,col: f"={col}9/{A('A18',c)}", "0.0"),
 ("Selisih agen (dibutuhkan - tersedia)", "Agen dibutuhkan - A19", "orang", lambda c,col: f"={col}10-{A('A19',c)}", "0.0;(0.0);0.0"),
 ("Status kapasitas sesi (lonjakan)", "Aturan: >100% = melebihi", "teks", lambda c,col: f"=IF({col}8>1,\"Melebihi kapasitas - perlu pembatasan beban/antrean\",IF({col}8>0.7,\"Mendekati batas - pantau\",\"Aman pada asumsi\"))", "@"),
 ("Status dukungan pelanggan", "Aturan: selisih > 0 = kurang", "teks", lambda c,col: f"=IF({col}11>0,\"Kekurangan agen\",\"Memadai pada asumsi\")", "@"),
]
for k, (nm, fm, un, fn, fmt) in enumerate(O):
    r = 4 + k
    put(wo, r, 1, nm); put(wo, r, 2, fm); put(wo, r, 3, un); put(wo, r, 7, "Simulasi")
    for j, c in enumerate(cols):
        col = "DEF"[j]
        put(wo, r, 4+j, fn(c, col), GR if k == 0 else B, fmt)
put(wo, 15, 1, "Catatan: kapasitas 2.500 sesi dan 2 agen adalah target desain konseptual, bukan performa yang diobservasi. Tidak ada janji uptime atau kecepatan.", B)
wo.merge_cells("A15:G15"); wo.row_dimensions[15].height = 30
widths(wo, [40, 30, 12, 34, 34, 34, 12])

# ---------------- Eksperimen ----------------
wx = wb.create_sheet("Eksperimen")
wx["A1"] = "Eksperimen analitis: simulasi dua variasi pesan (A/B) - BUKAN hasil respons nyata"; wx["A1"].font = TT
hdr(wx, 3, ["Parameter / hasil", "Nilai", "Satuan", "Status", "Catatan"])
X = [
 ("Hipotesis H1", "Variasi B (pesan risiko cicilan/impulsif) memiliki CTR lebih tinggi daripada A (pesan anggaran bulanan)", "teks", "Hipotesis", "Proposisi untuk diuji kelak; bukan hasil."),
 ("CTR dasar variasi A (p1)", 0.015, "proporsi", "Asumsi", "Tidak memakai benchmark; parameter simulasi."),
 ("Kenaikan relatif B terhadap A", 0.20, "proporsi", "Asumsi", "Ukuran efek hipotetis."),
 ("CTR variasi B (p2)", "=B5*(1+B6)", "proporsi", "Simulasi", "p2 = p1 x (1 + kenaikan)"),
 ("Tingkat signifikansi (alfa, dua sisi)", 0.05, "proporsi", "Asumsi", ""),
 ("Daya uji (power) target", 0.80, "proporsi", "Asumsi", ""),
 ("z alfa/2", "=NORMSINV(1-B8/2)", "z", "Estimasi", ""),
 ("z beta", "=NORMSINV(B9)", "z", "Estimasi", ""),
 ("Ukuran sampel per kelompok (tayangan)", "=ROUNDUP((B10+B11)^2*(B5*(1-B5)+B7*(1-B7))/(B7-B5)^2,0)", "tayangan/kelompok", "Estimasi", "Rumus dua proporsi (pendekatan normal)."),
 ("Tayangan per kelompok yang diasumsikan tersedia", 10000, "tayangan", "Asumsi", "Contoh anggaran kecil."),
 ("Daya uji pada tayangan tersebut", "=NORMSDIST(ABS(B7-B5)/SQRT((B5*(1-B5)+B7*(1-B7))/B13)-B10)", "proporsi", "Estimasi", "Pendekatan satu sisi pada ekor tepat."),
 ("Ekspektasi klik A pada tayangan tersebut", "=B13*B5", "klik", "Simulasi", "Nilai harapan, bukan respons nyata."),
 ("Ekspektasi klik B pada tayangan tersebut", "=B13*B7", "klik", "Simulasi", "Nilai harapan, bukan respons nyata."),
]
for i, x in enumerate(X, 4):
    put(wx, i, 1, x[0])
    isin = not (isinstance(x[1], str) and x[1].startswith("=")) and not isinstance(x[1], str)
    fmt = "0.0%" if x[2] == "proporsi" else ("#,##0" if x[2] in ("tayangan/kelompok","tayangan","klik") else "0.0000")
    put(wx, i, 2, x[1], IN if isin else B, fmt)
    put(wx, i, 3, x[2]); put(wx, i, 4, x[3]); put(wx, i, 5, x[4])
put(wx, 18, 1, "Interpretasi: dengan 10.000 tayangan per kelompok, daya uji jauh di bawah 80%, sehingga selisih kecil tidak dapat dibedakan dari kebetulan. Tidak ada variasi yang boleh disebut pemenang empiris. Metrik utama: CTR = klik / tayangan x 100%.", B)
wx.merge_cells("A18:E18"); wx.row_dimensions[18].height = 45
widths(wx, [50, 30, 18, 14, 50])

# ---------------- Segmen ----------------
wg = wb.create_sheet("Segmen")
wg["A1"] = "Penilaian daya tarik segmen (STP) - penilaian analitis, bukan data"; wg["A1"].font = TT
hdr(wg, 3, ["Kriteria", "Bobot set 1", "Bobot set 2 (sensitivitas)", "S1 Mahasiswa & belum bekerja 18-25", "S2 Pekerja muda penghasilan reguler 22-35", "S3 Pelaku usaha mikro/freelancer muda", "Dasar penilaian"])
cr = [
 ("Intensitas kebutuhan", 25, 35, 4, 3, 4, "SNLIK 2025: literasi kelompok tidak/belum bekerja 49,36% vs pegawai/profesional 85,80%; namun usia 18-25 literasi 73,22% (campuran bukti)."),
 ("Kemampuan membayar", 20, 10, 2, 4, 3, "Penghasilan reguler mendukung langganan; data WTP tidak tersedia (penilaian analitis)."),
 ("Skala/proksi ukuran", 15, 15, 4, 4, 3, "Penetrasi internet Gen Z 87,80%, Milenial 89,12% (APJII 2025); porsi pekerja reguler adalah asumsi."),
 ("Kesiapan akses digital", 15, 15, 5, 5, 4, "Penetrasi internet tinggi pada generasi muda; QRIS luas."),
 ("Tekanan persaingan alternatif (skor tinggi = tekanan rendah)", 10, 10, 3, 2, 3, "Interpretasi: banyak alternatif gratis untuk pencatatan; bukti langsung terbatas."),
 ("Risiko regulasi/kepatuhan (skor tinggi = risiko rendah)", 15, 15, 3, 4, 2, "Interpretasi: segmen usaha menuntut pemisahan keuangan usaha; risiko lebih kompleks."),
]
for i, c in enumerate(cr, 4):
    put(wg, i, 1, c[0])
    put(wg, i, 2, c[1], IN, "0"); put(wg, i, 3, c[2], IN, "0")
    for j in range(3): put(wg, i, 4+j, c[3+j], IN, "0")
    put(wg, i, 7, c[6])
n = 3 + len(cr)  # last row = 9
put(wg, n+1, 1, "Total bobot", BB); put(wg, n+1, 2, f"=SUM(B4:B{n})", BB, "0"); put(wg, n+1, 3, f"=SUM(C4:C{n})", BB, "0")
put(wg, n+3, 1, "Skor tertimbang set 1 (0-100)", BB)
put(wg, n+4, 1, "Skor tertimbang set 2 (0-100)", BB)
put(wg, n+5, 1, "Peringkat set 1", BB); put(wg, n+6, 1, "Peringkat set 2", BB)
for j in range(3):
    cl = get_column_letter(4+j)
    put(wg, n+3, 4+j, f"=SUMPRODUCT($B$4:$B${n},{cl}4:{cl}{n})/SUM($B$4:$B${n})/5*100", B, "0.0")
    put(wg, n+4, 4+j, f"=SUMPRODUCT($C$4:$C${n},{cl}4:{cl}{n})/SUM($C$4:$C${n})/5*100", B, "0.0")
    put(wg, n+5, 4+j, f"=RANK({cl}{n+3},$D${n+3}:$F${n+3})", B, "0")
    put(wg, n+6, 4+j, f"=RANK({cl}{n+4},$D${n+4}:$F${n+4})", B, "0")
put(wg, n+8, 1, "Skala 1-5 (5 = paling menarik). Peringkat sensitif terhadap bobot: S2 unggul pada set 1, S1 unggul pada set 2. Keputusan memilih S2 berkeyakinan sedang-rendah; kemampuan membayar dan risiko kepatuhan menjadi alasan penentu.", B)
wg.merge_cells(f"A{n+8}:G{n+8}"); wg.row_dimensions[n+8].height = 40
widths(wg, [44, 12, 16, 22, 22, 22, 70])

# ---------------- Indikator ----------------
wi = wb.create_sheet("Indikator")
wi["A1"] = "Profil pasar: indikator, definisi, status (observasi sekunder / proksi)"; wi["A1"].font = TT
hdr(wi, 3, ["ID", "Indikator", "Definisi operasional", "Satuan", "Periode", "Nilai", "Sumber (ringkas)", "Status data", "Alasan pemilihan", "Keterbatasan"])
I = [
 ("I1","Pengguna internet Indonesia","Individu pengguna internet menurut survei APJII","juta orang","2025",229.43,"APJII 2025 via Bisnis.com (Untari, 2025)","Observasi sekunder","Ukuran basis digital","Survei sampel (8.700 responden); batas metode APJII; dikutip via media"),
 ("I2","Penetrasi internet","Pengguna internet / populasi","%","2025",80.66,"APJII 2025 via detikInet (Haryanto, 2025)","Observasi sekunder","Jangkauan akses","Populasi 284,4 juta menurut APJII; pertumbuhan pengguna hanya 1,16%"),
 ("I3","Penetrasi internet Gen Z","Pengguna internet Gen Z / populasi Gen Z","%","2025",87.80,"APJII 2025 via Bloomberg Technoz","Observasi sekunder","Kesiapan segmen muda","Batas usia generasi berbeda antar media"),
 ("I4","Penetrasi internet Milenial","Idem untuk Milenial","%","2025",89.12,"APJII 2025 via Bloomberg Technoz","Observasi sekunder","Kesiapan segmen muda","Idem"),
 ("I5","Indeks literasi keuangan nasional","Indeks SNLIK (pengetahuan, keterampilan, keyakinan, sikap, perilaku); metode Keberlanjutan","%","Survei 2025 (data awal 2025)",66.46,"OJK & BPS (2025)","Observasi sekunder","Ukuran kapabilitas","Metode Cakupan DNKI memberi angka berbeda (66,64); jangan dicampur"),
 ("I6","Indeks inklusi keuangan nasional","Indeks SNLIK berbasis penggunaan produk; metode Keberlanjutan","%","Survei 2025",80.51,"OJK & BPS (2025)","Observasi sekunder","Ukuran akses/penggunaan","Metode DNKI = 92,74; beda definisi"),
 ("I7","Indeks literasi usia 18-25","Idem, kelompok umur","%","Survei 2025",73.22,"OJK & BPS (2025)","Observasi sekunder","Segmentasi usia","Tidak memisahkan pelajar/pekerja"),
 ("I8","Indeks literasi usia 26-35","Idem","%","Survei 2025",74.04,"OJK & BPS (2025)","Observasi sekunder","Segmentasi usia","Idem"),
 ("I9","Indeks literasi kelompok pegawai/profesional","Idem, kelompok pekerjaan","%","Survei 2025",85.80,"OJK & BPS (2025)","Observasi sekunder","Segmentasi pekerjaan","Kategori luas"),
 ("I10","Indeks literasi kelompok tidak/belum bekerja","Idem","%","Survei 2025",49.36,"OJK & BPS (2025)","Observasi sekunder / proksi mahasiswa","Segmentasi pekerjaan","Bukan khusus mahasiswa"),
 ("I11","Pengguna QRIS","Jumlah pengguna QRIS menurut BI (definisi sumber)","juta orang","Akhir 2025",59.53,"BI via GoodStats (2026)","Observasi sekunder (proksi)","Proksi konsumen pembayaran digital","Dikutip via agregator; definisi pengguna perlu dicek ke BI"),
 ("I12","Pertumbuhan volume transaksi QRIS","Volume transaksi QRIS tahunan (yoy)","%","Triwulan IV 2025",139.99,"BI via Bisnis.com (2026)","Observasi sekunder","Momentum pembayaran digital","Berbeda antar rilis; periode berbeda tidak dibandingkan langsung"),
]
for i, x in enumerate(I, 4):
    for j, v in enumerate(x, 1):
        put(wi, i, j, v, IN if j == 6 else B, ("0.00" if j == 6 else None))
widths(wi, [6, 30, 40, 12, 18, 10, 34, 24, 24, 44])
wi.freeze_panes = "A4"

# ---------------- Sektor ----------------
wt = wb.create_sheet("Sektor")
wt["A1"] = "Literasi vs inklusi keuangan menurut sektor (SNLIK 2025, metode Keberlanjutan)"; wt["A1"].font = TT
hdr(wt, 3, ["Sektor", "Indeks literasi (%)", "Indeks inklusi (%)", "Selisih literasi-inklusi (poin)", "Status", "Sumber"])
S = [("Perbankan",65.50,70.65),("Pasar modal",17.78,1.34),("Perasuransian",45.45,28.50),("Lembaga pembiayaan",46.66,12.38),("Dana pensiun",27.79,5.37),("Pergadaian",54.74,8.23),("Lembaga keuangan mikro",9.80,1.20),("Fintech lending",24.90,4.40),("LJK lainnya",42.77,14.71)]
for i, s in enumerate(S, 4):
    put(wt, i, 1, s[0]); put(wt, i, 2, s[1], IN, "0.00"); put(wt, i, 3, s[2], IN, "0.00")
    put(wt, i, 4, f"=B{i}-C{i}", B, "0.00"); put(wt, i, 5, "Observasi sekunder"); put(wt, i, 6, "OJK via Bisnis.com (2025) dan Kontan (2025); dua media konsisten")
put(wt, 14, 1, "Catatan: literasi dan inklusi diukur dengan definisi berbeda; selisih adalah deskriptif, bukan ukuran kausal.", B)
wt.merge_cells("A14:F14")
widths(wt, [28, 18, 18, 24, 20, 60])

# ---------------- KPI ----------------
wk = wb.create_sheet("KPI")
wk["A1"] = "Kerangka KPI pemasaran dan operasi - definisi, rumus, denominator"; wk["A1"].font = TT
hdr(wk, 3, ["Tahap funnel / kategori", "KPI", "Rumus", "Pembilang", "Penyebut", "Satuan", "Periode", "Sumber data (rencana)", "Batas interpretasi", "Ambang pemicu (asumsi, belum diuji)"])
K = [
 ("Awareness","Reach","Akun unik yang melihat konten","Akun unik terpapar","-","akun","mingguan","Platform media (owned/paid)","Reach bukan awareness","-"),
 ("Interest","CTR","Klik / tayangan x 100%","Klik","Tayangan","%","mingguan","Platform iklan/konten","Klik bukan pembelian","CTR turun >30% dari baseline 4 minggu: periksa pesan"),
 ("Evaluation","Rasio kunjungan ke daftar","Pendaftaran / kunjungan halaman x 100%","Pendaftaran","Pengunjung unik halaman","%","mingguan","Analitik web","Pengunjung terdefinisi per sesi unik","Turun >30%: periksa halaman/harga"),
 ("Action","Aktivasi","Pengguna menyelesaikan onboarding / pendaftar x 100%","Pengguna selesai onboarding","Pendaftar","%","kohort bulanan","Analitik produk","Definisi 'selesai onboarding' harus tetap","<A05 dasar (45%): tinjau onboarding"),
 ("Retention","Retensi hari ke-30","Pengguna aktif hari 30 / pengguna kohort awal x 100%","Aktif di hari 30","Ukuran kohort","%","kohort bulanan","Analitik produk","Kohort dan periode harus dinyatakan","Turun di bawah skenario dasar: tinjau nilai modul"),
 ("Retention","Churn bulanan berbayar","Pelanggan berbayar berhenti dalam bulan / pelanggan berbayar awal bulan x 100%","Berhenti","Berbayar awal bulan","%","bulanan","Sistem langganan","Dihitung per kohort","> A08 dasar (6%): tinjau harga/nilai"),
 ("Revenue","Konversi aktif ke berbayar","Pelanggan berbayar baru / pengguna aktif dalam periode x 100%","Berbayar baru","Pengguna aktif periode","%","bulanan","Sistem langganan","Jangan campur dengan CTR","< A07 rendah (1,5%): tahan akuisisi berbayar"),
 ("Revenue","CLV","Kontribusi per pelanggan berbayar / churn berbayar","Rp kontribusi","Churn","Rp","triwulanan","Model Ekonomi","Model sederhana, horizon tak terbatas","CLV/CAC < 1: hentikan akuisisi berbayar"),
 ("Operasi","Uptime","(menit total - menit gangguan) / menit total x 100%","Menit tersedia","Menit total","%","bulanan","Pemantauan sistem","Target konseptual; tidak ada janji","< 99,5%: tinjau insiden (ambang asumsi)"),
 ("Operasi","Waktu respons p95","Persentil ke-95 waktu respons halaman","-","-","detik","harian","Pemantauan sistem","Bukan rata-rata","> 2 detik: tinjau kapasitas (ambang asumsi)"),
 ("Operasi","Kegagalan pembayaran","Transaksi gagal / percobaan transaksi x 100%","Gagal","Percobaan","%","mingguan","Gateway","Pisahkan penyebab teknis vs saldo","> 5%: periksa gateway (ambang asumsi)"),
 ("Operasi","Beban dukungan","Tiket / agen / hari kerja","Tiket","Agen x hari kerja","tiket/agen/hari","mingguan","Helpdesk","Tiket ganda perlu dibersihkan","> 25: tambah agen atau otomasi"),
 ("Operasi","Utilisasi sesi puncak","Sesi konkuren puncak / kapasitas desain x 100%","Sesi puncak","Kapasitas desain","%","harian","Pemantauan sistem","Kapasitas desain belum diuji","> 70%: aktifkan pembatasan beban"),
]
for i, x in enumerate(K, 4):
    for j, v in enumerate(x, 1): put(wk, i, j, v)
widths(wk, [18, 24, 44, 22, 22, 12, 12, 24, 30, 36])
wk.freeze_panes = "A4"

# ---------------- Sumber ----------------
wr = wb.create_sheet("Sumber")
wr["A1"] = "Log sumber sekunder (diakses 18 Desember 2026)"; wr["A1"].font = TT
hdr(wr, 3, ["No", "Penulis/penerbit dan judul", "Tahun / akses", "Data atau temuan yang digunakan", "Keterbatasan / catatan verifikasi", "Jenis", "Tingkat verifikasi oleh penyusun draf"])
SRC = [
 ("OJK & BPS. Siaran pers SNLIK 2025 (SP 69/OJK/GKPB/V/2025)","2025 / 18-12-2026","Indeks literasi 66,46%, inklusi 80,51%; angka per umur, pekerjaan, pendidikan","Dua metode (Keberlanjutan, DNKI); n = 10.800; data Jan-Feb 2025","Resmi","Halaman rilis dibaca"),
 ("OJK. Survei Nasional Literasi dan Inklusi Keuangan 2025 (halaman publikasi)","2026 / 18-12-2026","Konteks metodologi dan penggunaan survei (RPJMN 2025-2029)","Buku lengkap belum dibaca; hanya halaman ringkasan","Resmi","Halaman dibaca"),
 ("Bisnis.com. Hasil SNLIK 2025: Literasi dan Inklusi Keuangan Nonbank Masih Tertinggal dari Perbankan","2025 / 18-12-2026","Tabel literasi dan inklusi per sektor","Media mengutip OJK; cek silang dengan Kontan konsisten","Berita kredibel","Cuplikan dibaca"),
 ("Kontan. Hasil SNLIK 2025: tingkat literasi inklusi perbankan tertinggi di sektor jasa keuangan","2025 / 18-12-2026","Verifikasi silang angka sektor","Idem","Berita kredibel","Cuplikan dibaca"),
 ("Bisnis.com (Untari). Data APJII: Pengguna Internet di Indonesia Tembus 229,43 Juta Orang pada 2025","2025 / 18-12-2026","Pengguna internet 2025 dan 2024","Laporan APJII asli belum diakses","Berita kredibel","Cuplikan dibaca"),
 ("detikInet (Haryanto). Survei APJII: Pengguna Internet Indonesia 2025 Tembus 229 Juta Jiwa","2025 / 18-12-2026","Penetrasi 80,66%; populasi 284,4 juta; pertumbuhan 1,16%","Idem","Berita kredibel","Cuplikan dibaca"),
 ("Bloomberg Technoz. Survei APJII: Pengguna Internet Indonesia 2025 Ada 229 Juta Orang","2025 / 18-12-2026","Pangsa dan penetrasi per generasi","Batas usia generasi berbeda antar media; satu media memberi urutan pangsa berbeda (perlu cek APJII asli)","Berita kredibel","Cuplikan dibaca"),
 ("Kontan. BI mencatat nilai transaksi QRIS (volume 2025, merchant 43,06 juta Jan 2026)","2026 / 18-12-2026","Volume QRIS 2025 dan merchant","Angka volume 2025 beragam antar rilis (13,66 vs 15,51 miliar); periode berbeda","Berita kredibel","Cuplikan dibaca"),
 ("GoodStats. QRIS tumbuh pesat sepanjang 2025, jumlah pengguna tembus 59 juta orang","2026 / 18-12-2026","Pengguna QRIS 59,53 juta; pertumbuhan 139,99%","Agregator mengutip BI; cek ke laporan BI asli","Agregator data","Cuplikan dibaca"),
 ("Bisnis.com. BI catat transaksi digital tumbuh 39,21% di kuartal IV/2025","2026 / 18-12-2026","Pertumbuhan QRIS 139,99% yoy (Q4 2025)","Mengutip BI","Berita kredibel","Cuplikan dibaca"),
 ("OJK. POJK Nomor 22 Tahun 2023 tentang Pelindungan Konsumen dan Masyarakat di Sektor Jasa Keuangan","2023 / 18-12-2026","Berlaku 22 Des 2023; kerangka perlindungan konsumen","Teks lengkap tidak ditelaah pasal per pasal; konsultasi hukum diperlukan","Regulasi","Halaman abstrak dibaca"),
 ("Damayanti, Putri, Aliya Putri, & Maulanda. Digital financial services usage and its effect on financial literacy (BMEE 24(2))","2026","Pengetahuan prediktor terkuat (b=0,296); penggunaan layanan efek lemah (b=0,105; p=0,051)","Cross-sectional; n=200 dilaporkan, namun teks menyebut 120 jawaban valid (inkonsistensi); Jawa-Sumatra-Kalimantan","Jurnal peer-review","Teks penuh dibaca"),
 ("Yahya, Yahya, & Afrizal. The Dark Side of The Moon (OMEE 16(2))","2025","Literasi berasosiasi negatif dengan keputusan pinjaman daring dan pembelian impulsif (n=334)","Cross-sectional, self-report; efek OLD ke IB tidak signifikan","Jurnal peer-review","Teks penuh dibaca"),
 ("Lidiana, Arsuni, & Madrianah. Fintech and financial literacy on millennials' financial behaviour (JOBBE 8(1))","2024","Fintech dan literasi berasosiasi positif dengan perilaku keuangan; sikap memediasi","Hanya abstrak dibaca","Jurnal peer-review","Abstrak dibaca"),
 ("Nurmaningsih & Rachmawati. Digital literacy, security, risk, and usability in digital banking adoption (JPAK 14(2))","2026","Literasi digital, keamanan, risiko, kegunaan dalam adopsi perbankan digital","Cuplikan teks dibaca; wilayah Yogyakarta","Jurnal peer-review","Cuplikan dibaca"),
 ("Muat, Mahdzan, Sukor, Fachrurrozi, & Sari. Financial inclusion, literacy and digital payment adoption in Indonesian millennials' well-being (IJBM 43(9))","2025","Konteks literatur kesejahteraan keuangan milenial Indonesia","Hanya metadata dari daftar pustaka Damayanti et al.; WAJIB dibaca asli","Jurnal peer-review","Metadata saja"),
 ("Setiawan, Effendi, Santoso, Dewi, & Sapulette. Digital financial literacy, current behavior of saving and spending and its future foresight (EINT 31(4))","2022","Literasi keuangan digital dan perilaku menabung/belanja","Hanya metadata; WAJIB dibaca asli","Jurnal peer-review","Metadata saja"),
 ("Budiharseno & Kim. Perceived privacy risks and trust dynamics: Rethinking mobile payment adoption in Indonesia (GBFR 28(6))","2023","Risiko privasi dan kepercayaan dalam adopsi pembayaran seluler","Hanya metadata; WAJIB dibaca asli","Jurnal peer-review","Metadata saja"),
 ("Davis. Perceived usefulness, perceived ease of use, and user acceptance of information technology (MIS Quarterly 13(3))","1989","Kerangka TAM (seminal)","Hanya metadata; relevansi dijelaskan di laporan","Jurnal peer-review (seminal)","Metadata saja"),
 ("Venkatesh, Morris, Davis, & Davis. User acceptance of information technology: Toward a unified view (MIS Quarterly 27(3))","2003","Kerangka UTAUT (seminal)","Hanya metadata","Jurnal peer-review (seminal)","Metadata saja"),
 ("Lemon & Verhoef. Understanding customer experience throughout the customer journey (Journal of Marketing 80(6))","2016","Konsep customer journey dan touch point (seminal)","Abstrak dan cuplikan dibaca","Jurnal peer-review (seminal)","Abstrak dibaca"),
 ("Lusardi & Mitchell. The economic importance of financial literacy: Theory and evidence (JEL 52(1))","2014","Pentingnya literasi keuangan (seminal)","Hanya metadata","Jurnal peer-review (seminal)","Metadata saja"),
 ("Fernandes, Lynch, & Netemeyer. Financial literacy, financial education, and downstream financial behaviors (Management Science 60(8))","2014","Dasar argumen: edukasi saja belum tentu mengubah perilaku","Hanya metadata; isi temuan harus diverifikasi dari artikel asli","Jurnal peer-review (seminal)","Metadata saja"),
 ("Iyer, Blut, Xiao, & Grewal. Impulse buying: A meta-analytic review (JAMS 48(3))","2020","Konteks pembelian impulsif","Hanya metadata","Jurnal peer-review","Metadata saja"),
]
for i, s in enumerate(SRC, 4):
    put(wr, i, 1, i-3)
    for j, v in enumerate(s, 2): put(wr, i, j, v)
widths(wr, [5, 62, 18, 52, 56, 22, 24])
wr.freeze_panes = "A4"

# ---------------- Dashboard ----------------
wd = wb.create_sheet("Dashboard", 1)
wd["A1"] = "Dashboard ringkas (rekonstruksi analitis dari sumber publik; bukan data akun platform)"; wd["A1"].font = TT
hdr(wd, 3, ["Output kunci", "Rendah", "Dasar", "Tinggi", "Satuan", "Status", "Catatan interpretasi"])
D = [
 ("MAU bulan-12","=Skenario!D8","=Skenario!E8","=Skenario!F8","orang","Simulasi","Bergantung asumsi A03-A07"),
 ("Pelanggan berbayar bulan-12","=Skenario!D9","=Skenario!E9","=Skenario!F9","orang","Simulasi",""),
 ("Pendapatan bulanan bulan-12","=Skenario!D10","=Skenario!E10","=Skenario!F10","Rp/bulan","Simulasi",""),
 ("Laba/rugi bulan-12 (biaya tetap penuh)","=Ekonomi!D5","=Ekonomi!E5","=Ekonomi!F5","Rp/bulan","Simulasi","Negatif = di bawah titik impas"),
 ("Laba/rugi bulan-12 (opsi lean)","=Ekonomi!D9","=Ekonomi!E9","=Ekonomi!F9","Rp/bulan","Simulasi","Opsi pengurangan biaya tetap"),
 ("CLV/CAC","=Ekonomi!D12","=Ekonomi!E12","=Ekonomi!F12","rasio","Simulasi","Hanya skenario tinggi melampaui 1"),
 ("Utilisasi sesi normal","=Operasi!D7","=Operasi!E7","=Operasi!F7","proporsi","Simulasi",""),
 ("Utilisasi sesi saat lonjakan","=Operasi!D8","=Operasi!E8","=Operasi!F8","proporsi","Simulasi",">100% = melebihi kapasitas desain"),
 ("Agen dukungan dibutuhkan","=Operasi!D10","=Operasi!E10","=Operasi!F10","orang","Simulasi","Tersedia 2 (asumsi)"),
]
for i, d in enumerate(D, 4):
    for j, v in enumerate(d, 1):
        fmt = None
        if j in (2,3,4):
            fmt = "0.0%" if "Utilisasi" in d[0] else ("0.00" if d[4] == "rasio" or "dibutuhkan" in d[0] else "#,##0;(#,##0);-")
        put(wd, i, j, v, GR if j in (2,3,4) else B, fmt)
widths(wd, [42, 18, 18, 18, 12, 12, 40])
# charts
ch1 = BarChart(); ch1.type = "col"; ch1.title = "Literasi vs inklusi per sektor (%) - SNLIK 2025"
ch1.add_data(Reference(wt, min_col=2, max_col=3, min_row=3, max_row=12), titles_from_data=True)
ch1.set_categories(Reference(wt, min_col=1, min_row=4, max_row=12))
ch1.y_axis.title = "Indeks (%)"; ch1.height = 9; ch1.width = 20
ch1.roundedCorners = False; ch1.legend.overlay = False; ch1.title.overlay = False
ch1.x_axis.delete = False; ch1.y_axis.delete = False; ch1.y_axis.title.overlay = False
wd.add_chart(ch1, "A15")
ch2 = BarChart(); ch2.type = "col"; ch2.title = "Pelanggan berbayar bulan ke-12 (orang) - simulasi"
ch2.add_data(Reference(wd, min_col=2, max_col=4, min_row=5, max_row=5), from_rows=True, titles_from_data=False)
ch2.set_categories(Reference(wd, min_col=2, max_col=4, min_row=3, max_row=3))
ch2.legend = None; ch2.height = 9; ch2.width = 14; ch2.roundedCorners = False; ch2.title.overlay = False
ch2.x_axis.delete = False; ch2.y_axis.delete = False
wd.add_chart(ch2, "A35")
ch3 = BarChart(); ch3.type = "col"; ch3.title = "Utilisasi sesi saat lonjakan (proporsi) - simulasi"
ch3.add_data(Reference(wd, min_col=2, max_col=4, min_row=11, max_row=11), from_rows=True, titles_from_data=False)
ch3.set_categories(Reference(wd, min_col=2, max_col=4, min_row=3, max_row=3))
ch3.legend = None; ch3.height = 9; ch3.width = 14; ch3.roundedCorners = False; ch3.title.overlay = False
ch3.x_axis.delete = False; ch3.y_axis.delete = False
wd.add_chart(ch3, "F35")

wb.save("/home/claude/uas/workbook/UAS_Pemasaran_Workbook.xlsx")
print("saved")
