import os, json, re
from datetime import datetime
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, filters, ContextTypes
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io

# ── CONFIG ──────────────────────────────────────────────────────────────
TOKEN      = os.environ.get("BOT_TOKEN", "ISI_TOKEN_BOT_KAMU_DI_SINI")
ADMIN_IDS  = [int(x) for x in os.environ.get("ADMIN_IDS", "0").split(",") if x.strip().isdigit()]
DATA_FILE  = "data_pelanggan.json"
BULAN_AKTIF = os.environ.get("BULAN_AKTIF", "MEI 2026")

# ── DATA PELANGGAN DEFAULT ────────────────────────────────────────────────
DEFAULT_PELANGGAN = [
    {"no":1,"nama":"MASFUFAH","alamat":"Kludan RT 02 RW 02","paket":"20 Mbps","tagihan":230000,"no_wa":"+628777382 5195","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":2,"nama":"MUHAMMAD RAFLI","alamat":"Kludan RT 01 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285942884093","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":3,"nama":"SITI KLUDAN","alamat":"Kludan RT 02 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285931501671","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":4,"nama":"SULAIMAN","alamat":"Kludan RT 05 RW 01","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285236250624","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":5,"nama":"NIHAYAH","alamat":"Kludan RT 03 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281232356241","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":6,"nama":"ROSI","alamat":"Kludan RT 03 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285645540739","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":7,"nama":"MAHFIRO","alamat":"Kludan RT 03 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285706170296","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":8,"nama":"SITI AMANAH","alamat":"Kludan RT 03 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6282143678648","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":9,"nama":"NABILA","alamat":"Kludan RT 03 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6281907167604","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":10,"nama":"IWAN ACHMAD","alamat":"Kludan RT 02 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6289616740197","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":11,"nama":"MAMA LINTANG","alamat":"Kludan RT 02 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281333721922","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":12,"nama":"ZUMROTUS","alamat":"Kludan RT 02 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6282197546451","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":13,"nama":"MOHAMMAD WARDI","alamat":"Kludan RT 02 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+628563541688","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":14,"nama":"SIGIT","alamat":"Kludan RT 05 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281359232211","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":15,"nama":"MUHAMMAD MUKOROBIN","alamat":"Kludan RT 02 RW 02","paket":"30 Mbps","tagihan":265000,"no_wa":"+62815585658582","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":16,"nama":"ANAS","alamat":"Kludan RT 01 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6289508367665","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":17,"nama":"ZUHRO","alamat":"Kludan RT 01 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281231318399","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":18,"nama":"RISDA","alamat":"Kludan RT 02 RW 03","paket":"30 Mbps","tagihan":265000,"no_wa":"+6288805094900","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":19,"nama":"MS EWA *","alamat":"Candi Pari","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285749962063","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":20,"nama":"MAISAROH","alamat":"Kludan RT 02 RW 03","paket":"20 Mbps","tagihan":230000,"no_wa":"+6282123187822","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":21,"nama":"YAYASAN FIRWANI","alamat":"Kludan RT 02 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281615962242","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":22,"nama":"AFAN","alamat":"Kludan RT 05 RW 01","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281234589012","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":23,"nama":"SAIFUDIN ZUHRI","alamat":"Kludan RT 04 RW 01","paket":"5 Mbps","tagihan":135000,"no_wa":"+6283144477800","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":24,"nama":"ANGGI FIKRI","alamat":"Kludan RT 01 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6281555408316","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":25,"nama":"LAILATUL MUFIDA","alamat":"Kludan RT 01 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6287853490663","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":26,"nama":"AAM","alamat":"Kludan RT 01 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281333240583","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":27,"nama":"HARI YODO YUWONO","alamat":"Kludan RT 04 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6282139935864","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":28,"nama":"JONI","alamat":"Kludan RT 01 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6289699929713","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":29,"nama":"ASKUR","alamat":"Kludan RT 02 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+628819565401","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":30,"nama":"MUSTAFAT TOHURI","alamat":"Kludan RT 02 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285101240137","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":31,"nama":"IKMALUL","alamat":"Kludan RT 04 RW 01","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285730944525","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":32,"nama":"TOKO MADURA","alamat":"Kludan RT 05 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281995849346","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":33,"nama":"SOLICHAN","alamat":"Kludan RT 02 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285746355767","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":34,"nama":"YULI SOTO","alamat":"Kludan RT 01 RW 03","paket":"5 Mbps","tagihan":135000,"no_wa":"+6281358444496","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":35,"nama":"IBU SUTATIK","alamat":"Kludan RT 01 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6288213536414","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":36,"nama":"YUNUS RIKHA","alamat":"Kludan RT 01 RW 03","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285646055776","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":37,"nama":"KOS FIRWANI 1","alamat":"Kludan RT 05 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281223081714","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":38,"nama":"NADIA","alamat":"Kludan RT 04 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285706183062","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":39,"nama":"RIZKY PERMATA E4/25","alamat":"PERMATA","paket":"30 Mbps","tagihan":265000,"no_wa":"+6282235571714","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":40,"nama":"NENENG","alamat":"Kludan RT 02 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6282229396092","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":41,"nama":"SODIK","alamat":"Kludan RT 02 RW 01","paket":"5 Mbps","tagihan":135000,"no_wa":"+6283849208885","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":42,"nama":"ARI/NURUL","alamat":"Kludan RT 01 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6287758137648","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":43,"nama":"AYU DEWI","alamat":"Kludan RT 02 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285850471336","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":44,"nama":"SITI MAHNUNAH","alamat":"Kludan RT 02 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281216288470","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":45,"nama":"ANI LUTFIYAH","alamat":"Kludan RT 02 RW 03","paket":"20 Mbps","tagihan":230000,"no_wa":"+6281230859417","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":46,"nama":"SARI ZUHRI","alamat":"Kludan RT 02 RW 03","paket":"5 Mbps","tagihan":135000,"no_wa":"+6282228321369","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":47,"nama":"KOS FIRWANI 2","alamat":"Kludan RT 05 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281231318399","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":48,"nama":"ILHAM","alamat":"Kludan RT 01 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+628815073971","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":49,"nama":"JALAL","alamat":"Kludan RT 01 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6281331109313","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":50,"nama":"ASTUTIK","alamat":"Kludan RT 02 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6288998960280","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":51,"nama":"IKA TRI BUDIANTI/PERMATA","alamat":"PERMATA","paket":"15 Mbps","tagihan":170000,"no_wa":"+6282194437776","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":52,"nama":"BELLA","alamat":"Kludan RT 02 RW 03","paket":"5 Mbps","tagihan":135000,"no_wa":"+628810261 27902","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":53,"nama":"MEISYA","alamat":"PERMATA","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281291114824","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":54,"nama":"YAYUK SRI RAHAYU*","alamat":"Boro RT 05 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6282233093446","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":55,"nama":"RAYHAN PERMATA*","alamat":"PERMATA","paket":"30 Mbps","tagihan":265000,"no_wa":"+6282230569880","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":56,"nama":"PUPUT","alamat":"Kludan RT 03 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285746371392","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":57,"nama":"JULIPAH","alamat":"Kludan RT 03 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285608424637","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":58,"nama":"MUHAMMAD TEGUH WAHYUDIN","alamat":"Kludan RT 04 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6282338292431","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":59,"nama":"ANIN","alamat":"Kludan RT 02 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285809073690","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":60,"nama":"SURYA INDAH CELL","alamat":"Kludan RT 02 RW 03","paket":"20 Mbps","tagihan":230000,"no_wa":"+6281266666687","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":61,"nama":"KAHAMIM","alamat":"Kludan RT 01 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6282143724500","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":62,"nama":"M. SUYITNO","alamat":"Kludan RT 01 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281284717692","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":63,"nama":"MANSUR CANDI PARI*","alamat":"Candi Pari","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285755607479","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":64,"nama":"HISYAM","alamat":"Kludan RT 04 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6283856343539","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":65,"nama":"ISMAN","alamat":"Kludan RT 02 RW 03","paket":"3 Mbps","tagihan":100000,"no_wa":"+6285655325887","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":66,"nama":"AINI","alamat":"Kludan RT 03 RW 01","paket":"5 Mbps","tagihan":135000,"no_wa":"+62881026809754","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":67,"nama":"DIBA","alamat":"Kludan RT 03 RW 01","paket":"5 Mbps","tagihan":135000,"no_wa":"+62881036600046","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":68,"nama":"ROISUL MAHFUD","alamat":"Kludan RT 04 RW 03","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285648935617","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":69,"nama":"ABDUL HALIM","alamat":"Kludan RT 02 RW 03","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281331333456","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":70,"nama":"ACHMAD SUTIKNO","alamat":"Kludan RT 02 RW 03","paket":"20 Mbps","tagihan":230000,"no_wa":"+6289699702798","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":71,"nama":"SUHARTONO","alamat":"Kludan RT 05 RW 01","paket":"5 Mbps","tagihan":135000,"no_wa":"+6288991922165","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":72,"nama":"ZAKARIA","alamat":"Kludan RT 01 RW 02","paket":"15 Mbps","tagihan":170000,"no_wa":"+6282337784456","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":73,"nama":"TITIK","alamat":"Kludan RT 05 RW 01","paket":"15 Mbps","tagihan":170000,"no_wa":"+6281330260724","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":74,"nama":"FAJAR RIVANI CANDIPARI*","alamat":"Candi Pari","paket":"15 Mbps","tagihan":170000,"no_wa":"+6285853764837","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":75,"nama":"LELI RISKA A CANDIPARI*","alamat":"Candi Pari","paket":"5 Mbps","tagihan":135000,"no_wa":"+6285755463602","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":76,"nama":"RIDWAN CANDIPARI*","alamat":"Candi Pari","paket":"5 Mbps","tagihan":135000,"no_wa":"+6283831534864","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":77,"nama":"CAK IR","alamat":"Kludan RT 03 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6287872313639","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":78,"nama":"FAISAL","alamat":"Kludan RT 04 RW 01","paket":"15 Mbps","tagihan":170000,"no_wa":"+628816966548","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":79,"nama":"KASIMAN","alamat":"Kludan RT 04 RW 03","paket":"20 Mbps","tagihan":230000,"no_wa":"+6285607220944","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
    {"no":80,"nama":"ADITIA NUGROHO","alamat":"Kludan RT 01 RW 02","paket":"5 Mbps","tagihan":135000,"no_wa":"+6281915816420","tgl_bayar":"","jam_bayar":"","status":"BELUM"},
]

HARI_ID = ["Senin","Selasa","Rabu","Kamis","Jumat","Sabtu","Minggu"]
BULAN_ID = ["","Januari","Februari","Maret","April","Mei","Juni",
            "Juli","Agustus","September","Oktober","November","Desember"]

# ── HELPERS ─────────────────────────────────────────────────────────────
def load_data():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    # first run — copy default
    save_data(DEFAULT_PELANGGAN)
    return DEFAULT_PELANGGAN[:]

def save_data(data):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def rupiah(n):
    return f"Rp{n:,.0f}".replace(",",".")

def now_str():
    now = datetime.now()
    hari  = HARI_ID[now.weekday()]
    tgl   = now.day
    bln   = BULAN_ID[now.month]
    thn   = now.year
    jam   = now.strftime("%H:%M")
    return hari, f"{tgl} {bln} {thn}", jam

def find_pelanggan(query, data):
    q = query.strip()
    # by number
    if q.isdigit():
        no = int(q)
        for p in data:
            if p["no"] == no:
                return p
    # by partial name
    q_up = q.upper()
    for p in data:
        if q_up in p["nama"].upper():
            return p
    return None

def is_admin(user_id):
    return not ADMIN_IDS or user_id in ADMIN_IDS

# ── EXCEL EXPORT ─────────────────────────────────────────────────────────
def buat_excel(data):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rekap Pembayaran"

    # Colors
    merah    = PatternFill("solid", fgColor="CC0000")
    biru     = PatternFill("solid", fgColor="1A3FA3")
    hijau    = PatternFill("solid", fgColor="22C55E")
    kuning   = PatternFill("solid", fgColor="FEF08A")
    abu      = PatternFill("solid", fgColor="F1F5F9")
    putih    = PatternFill("solid", fgColor="FFFFFF")

    bold_white  = Font(bold=True, color="FFFFFF", size=11)
    bold_black  = Font(bold=True, color="000000", size=10)
    bold_red    = Font(bold=True, color="CC0000", size=10)
    bold_green  = Font(bold=True, color="15803D", size=10)
    normal      = Font(size=10)

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── Header judul ──
    ws.merge_cells("A1:J1")
    ws["A1"] = "📡 INTIMEDIA TANGGULANGIN — REKAP PEMBAYARAN"
    ws["A1"].font = Font(bold=True, color="FFFFFF", size=14)
    ws["A1"].fill = merah
    ws["A1"].alignment = center

    ws.merge_cells("A2:J2")
    ws["A2"] = f"Periode: {BULAN_AKTIF}   |   Dicetak: {datetime.now().strftime('%d %B %Y %H:%M')}"
    ws["A2"].font = Font(bold=True, color="FFFFFF", size=10)
    ws["A2"].fill = biru
    ws["A2"].alignment = center

    # ── Subheader kolom ──
    headers = ["No","Nama Pelanggan","Alamat","Paket","Tagihan","No WA","Tgl Bayar","Jam Bayar","Status","Ket"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col, value=h)
        cell.font = bold_white
        cell.fill = biru
        cell.alignment = center
        cell.border = border

    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 22

    # ── Data rows ──
    lunas_count = 0
    total_terkumpul = 0

    for i, p in enumerate(data, 4):
        is_lunas = p["status"] == "LUNAS"
        if is_lunas:
            lunas_count += 1
            total_terkumpul += p["tagihan"]

        row_fill = hijau if is_lunas else putih
        if i % 2 == 0 and not is_lunas:
            row_fill = abu

        vals = [
            p["no"], p["nama"], p["alamat"], p["paket"],
            p["tagihan"], p.get("no_wa",""),
            p.get("tgl_bayar",""), p.get("jam_bayar",""),
            "✅ LUNAS" if is_lunas else "❌ BELUM",
            ""
        ]
        for col, val in enumerate(vals, 1):
            cell = ws.cell(row=i, column=col, value=val)
            cell.fill = row_fill
            cell.border = border
            cell.alignment = center if col in [1,4,5,7,8,9] else left
            cell.font = bold_green if is_lunas else normal
            if col == 5:  # Tagihan
                cell.number_format = '#,##0'
        ws.row_dimensions[i].height = 18

    # ── Summary bawah ──
    summary_row = len(data) + 5
    ws.merge_cells(f"A{summary_row}:C{summary_row}")
    ws[f"A{summary_row}"] = f"✅ Sudah Bayar: {lunas_count} pelanggan"
    ws[f"A{summary_row}"].font = bold_black
    ws[f"A{summary_row}"].fill = PatternFill("solid", fgColor="DCFCE7")
    ws[f"A{summary_row}"].alignment = center

    ws.merge_cells(f"D{summary_row}:F{summary_row}")
    ws[f"D{summary_row}"] = f"❌ Belum Bayar: {len(data)-lunas_count} pelanggan"
    ws[f"D{summary_row}"].font = bold_red
    ws[f"D{summary_row}"].fill = PatternFill("solid", fgColor="FEE2E2")
    ws[f"D{summary_row}"].alignment = center

    ws.merge_cells(f"G{summary_row}:J{summary_row}")
    ws[f"G{summary_row}"] = f"💰 Total Terkumpul: {rupiah(total_terkumpul)}"
    ws[f"G{summary_row}"].font = Font(bold=True, color="15803D", size=11)
    ws[f"G{summary_row}"].fill = PatternFill("solid", fgColor="DCFCE7")
    ws[f"G{summary_row}"].alignment = center

    # Column widths
    widths = [5, 24, 22, 10, 12, 18, 18, 10, 12, 6]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ── HANDLERS ─────────────────────────────────────────────────────────────
async def start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    msg = (
        "👋 *Halo! Bot INTIMEDIA Tanggulangin siap!*\n\n"
        "📋 *Cara pakai:*\n"
        "`01 lunas` — tandai no.1 sudah bayar\n"
        "`user 01 lunas` — sama seperti di atas\n"
        "`cek 01` — cek status pelanggan no.1\n"
        "`cek nihayah` — cari by nama\n"
        "`rekap` — lihat semua status\n"
        "`belum` — daftar yang belum bayar\n"
        "`export` — download file Excel rekap\n"
        "`reset` — reset semua ke belum bayar\n\n"
        f"📅 Periode aktif: *{BULAN_AKTIF}*"
    )
    await update.message.reply_text(msg, parse_mode="Markdown")

async def handle_message(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.message.reply_text("⛔ Maaf, kamu tidak punya akses.")
        return

    text = update.message.text.strip().lower()
    data = load_data()

    # ── EXPORT ──
    if text == "export":
        buf = buat_excel(data)
        fname = f"INTIMEDIA_{BULAN_AKTIF.replace(' ','_')}.xlsx"
        await update.message.reply_document(
            document=buf, filename=fname,
            caption=f"📊 Rekap pembayaran *{BULAN_AKTIF}*",
            parse_mode="Markdown"
        )
        return

    # ── REKAP ──
    if text == "rekap":
        lunas   = [p for p in data if p["status"] == "LUNAS"]
        belum   = [p for p in data if p["status"] == "BELUM"]
        total   = sum(p["tagihan"] for p in lunas)
        msg = (
            f"📊 *REKAP {BULAN_AKTIF}*\n"
            f"━━━━━━━━━━━━━━━━\n"
            f"✅ Lunas  : *{len(lunas)}/{len(data)}* pelanggan\n"
            f"❌ Belum  : *{len(belum)}* pelanggan\n"
            f"💰 Terkumpul: *{rupiah(total)}*\n\n"
        )
        if belum:
            msg += "❌ *Belum bayar:*\n"
            for p in belum[:20]:
                msg += f"  `{str(p['no']).zfill(2)}` {p['nama']}\n"
            if len(belum) > 20:
                msg += f"  _...dan {len(belum)-20} lainnya_\n"
        await update.message.reply_text(msg, parse_mode="Markdown")
        return

    # ── BELUM ──
    if text == "belum":
        belum = [p for p in data if p["status"] == "BELUM"]
        if not belum:
            await update.message.reply_text("🎉 *Semua pelanggan sudah bayar!*", parse_mode="Markdown")
            return
        msg = f"❌ *Belum bayar ({len(belum)} orang) — {BULAN_AKTIF}:*\n━━━━━━━━━━━━━━━━\n"
        for p in belum:
            msg += f"`{str(p['no']).zfill(2)}` {p['nama']} — {rupiah(p['tagihan'])}\n"
        await update.message.reply_text(msg, parse_mode="Markdown")
        return

    # ── RESET ──
    if text == "reset":
        ctx.user_data["awaiting_reset"] = True
        await update.message.reply_text(
            "⚠️ *RESET semua data ke BELUM BAYAR?*\n"
            "Ketik `ya reset` untuk konfirmasi.",
            parse_mode="Markdown"
        )
        return

    if text == "ya reset":
        for p in data:
            p["status"] = "BELUM"
            p["tgl_bayar"] = ""
            p["jam_bayar"] = ""
        save_data(data)
        await update.message.reply_text(f"✅ Semua data direset ke BELUM BAYAR untuk *{BULAN_AKTIF}*.", parse_mode="Markdown")
        return

    # ── CEK PELANGGAN ──
    cek_match = re.match(r"^cek\s+(.+)$", text)
    if cek_match:
        query = cek_match.group(1).strip()
        p = find_pelanggan(query, data)
        if not p:
            await update.message.reply_text(f"❌ Pelanggan *{query}* tidak ditemukan.", parse_mode="Markdown")
            return
        status = "✅ LUNAS" if p["status"] == "LUNAS" else "❌ BELUM BAYAR"
        tgl = f"\n📅 Bayar: {p['tgl_bayar']} {p.get('jam_bayar','')}" if p["status"] == "LUNAS" else ""
        msg = (
            f"👤 *No.{p['no']} — {p['nama']}*\n"
            f"📍 {p['alamat']}\n"
            f"📶 {p['paket']} | {rupiah(p['tagihan'])}\n"
            f"📱 {p.get('no_wa','-')}\n"
            f"Status: {status}{tgl}"
        )
        await update.message.reply_text(msg, parse_mode="Markdown")
        return

    # ── TANDAI LUNAS ──
    # Format: "01 lunas" / "user 01 lunas" / "1 lunas" / "nihayah lunas"
    lunas_match = re.match(r"^(?:user\s+)?(.+?)\s+lunas$", text)
    if lunas_match:
        query = lunas_match.group(1).strip()
        p = find_pelanggan(query, data)
        if not p:
            await update.message.reply_text(f"❌ Pelanggan *{query}* tidak ditemukan.", parse_mode="Markdown")
            return
        if p["status"] == "LUNAS":
            await update.message.reply_text(
                f"ℹ️ *{p['nama']}* sudah tercatat LUNAS pada {p['tgl_bayar']} {p.get('jam_bayar','')}.",
                parse_mode="Markdown"
            )
            return

        hari, tgl, jam = now_str()
        p["status"]    = "LUNAS"
        p["tgl_bayar"] = f"{hari}, {tgl}"
        p["jam_bayar"] = jam
        save_data(data)

        lunas_count = sum(1 for x in data if x["status"] == "LUNAS")
        msg = (
            f"✅ *PEMBAYARAN TERCATAT!*\n"
            f"━━━━━━━━━━━━━━━━━━\n"
            f"👤 *No.{p['no']} — {p['nama']}*\n"
            f"📍 {p['alamat']}\n"
            f"📶 Paket : {p['paket']}\n"
            f"💰 Tagihan: *{rupiah(p['tagihan'])}*\n"
            f"📅 Hari  : {hari}\n"
            f"🗓 Tanggal: {tgl}\n"
            f"🕐 Jam   : {jam}\n"
            f"━━━━━━━━━━━━━━━━━━\n"
            f"📊 Progress: *{lunas_count}/{len(data)}* pelanggan lunas\n"
            f"💵 Terkumpul: *{rupiah(sum(x['tagihan'] for x in data if x['status']=='LUNAS'))}*"
        )
        await update.message.reply_text(msg, parse_mode="Markdown")
        return

    # ── BATAL LUNAS ──
    batal_match = re.match(r"^(?:user\s+)?(.+?)\s+batal$", text)
    if batal_match:
        query = batal_match.group(1).strip()
        p = find_pelanggan(query, data)
        if not p:
            await update.message.reply_text(f"❌ Pelanggan *{query}* tidak ditemukan.", parse_mode="Markdown")
            return
        p["status"] = "BELUM"
        p["tgl_bayar"] = ""
        p["jam_bayar"] = ""
        save_data(data)
        await update.message.reply_text(f"↩️ *{p['nama']}* dikembalikan ke BELUM BAYAR.", parse_mode="Markdown")
        return

    # ── DEFAULT ──
    await update.message.reply_text(
        "❓ Perintah tidak dikenal. Ketik /start untuk bantuan.",
        parse_mode="Markdown"
    )

async def export_cmd(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return
    data = load_data()
    buf = buat_excel(data)
    fname = f"INTIMEDIA_{BULAN_AKTIF.replace(' ','_')}.xlsx"
    await update.message.reply_document(
        document=buf, filename=fname,
        caption=f"📊 Rekap pembayaran *{BULAN_AKTIF}*",
        parse_mode="Markdown"
    )

async def rekap_cmd(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    update.message.text = "rekap"
    await handle_message(update, ctx)

# ── MAIN ─────────────────────────────────────────────────────────────────
def main():
    app = ApplicationBuilder().token(TOKEN).build()
    app.add_handler(CommandHandler("start",  start))
    app.add_handler(CommandHandler("export", export_cmd))
    app.add_handler(CommandHandler("rekap",  rekap_cmd))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))
    print("🤖 Bot INTIMEDIA berjalan...")
    app.run_polling()

if __name__ == "__main__":
    main()
