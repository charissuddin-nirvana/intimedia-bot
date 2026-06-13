# 🤖 Bot Telegram INTIMEDIA Tanggulangin

## CARA DEPLOY KE RENDER.COM (GRATIS)

### STEP 1 — Buat Bot di Telegram
1. Buka Telegram → cari **@BotFather**
2. Ketik `/newbot`
3. Isi nama bot: `INTIMEDIA Tanggulangin`
4. Isi username bot: `intimedia_tagihan_bot` (harus unik)
5. **Salin TOKEN** yang diberikan (contoh: `7123456789:AAFxxxxxx`)

### STEP 2 — Cari Telegram ID Kamu
1. Buka Telegram → cari **@userinfobot**
2. Ketik `/start`
3. **Salin angka ID** kamu (contoh: `123456789`)

### STEP 3 — Upload ke GitHub
1. Buat akun di github.com (gratis)
2. Buat repository baru → nama: `intimedia-bot`
3. Upload semua file ini (bot.py, requirements.txt, Procfile, render.yaml, runtime.txt)

### STEP 4 — Deploy ke Render.com
1. Buka render.com → daftar gratis
2. Klik **New** → **Web Service** → **Connect GitHub**
3. Pilih repository `intimedia-bot`
4. Isi pengaturan:
   - **Name**: intimedia-bot
   - **Environment**: Python
   - **Build Command**: `pip install -r requirements.txt`
   - **Start Command**: `python bot.py`
5. Klik **Environment Variables** → tambahkan:
   - `BOT_TOKEN` → isi token dari BotFather
   - `ADMIN_IDS` → isi ID Telegram kamu
   - `BULAN_AKTIF` → `MEI 2026`
6. Klik **Create Web Service** → tunggu deploy selesai ✅

---

## CARA PAKAI BOT

| Perintah | Fungsi |
|---|---|
| `01 lunas` | Tandai no.1 sudah bayar (otomatis catat hari/tgl/jam) |
| `user 01 lunas` | Sama seperti di atas |
| `nihayah lunas` | Tandai by nama |
| `cek 01` | Cek status pelanggan no.1 |
| `cek nihayah` | Cek by nama |
| `rekap` | Lihat ringkasan semua status + total terkumpul |
| `belum` | Daftar semua yang belum bayar |
| `01 batal` | Batalkan pembayaran no.1 |
| `export` | Download file Excel rekap pembayaran |
| `reset` → `ya reset` | Reset semua ke belum bayar (bulan baru) |
| `/start` | Tampilkan menu bantuan |

## CONTOH PERCAKAPAN
```
Kamu : 05 lunas
Bot  : ✅ PEMBAYARAN TERCATAT!
       👤 No.5 — NIHAYAH
       📍 Kludan RT 03 RW 02
       📶 Paket : 15 Mbps
       💰 Tagihan: Rp170.000
       📅 Hari  : Sabtu
       🗓 Tanggal: 13 Juni 2026
       🕐 Jam   : 14:32
       📊 Progress: 12/80 pelanggan lunas
       💵 Terkumpul: Rp1.980.000

Kamu : rekap
Bot  : 📊 REKAP MEI 2026
       ✅ Lunas  : 12/80 pelanggan
       ❌ Belum  : 68 pelanggan
       💰 Terkumpul: Rp1.980.000

Kamu : export
Bot  : [kirim file INTIMEDIA_MEI_2026.xlsx]
```
