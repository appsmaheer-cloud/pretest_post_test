# Panduan 5 Menit: Menghubungkan Web App Kuis DSP V2 ke Google Sheets & QR Code PPT

Anda **tidak perlu bayar server/hosting apa pun**! Semuanya bisa langsung jalan gratis 100% memakai **Google Sheets + Google Apps Script**.

---

## Langkah 1: Buat Google Sheet Baru
1. Buka [sheets.new](https://sheets.new) di browser.
2. Beri nama spreadsheet, misalnya: **`Rekap Pre-Test & Post-Test Training DSP V2`**.

## Langkah 2: Pasang Script & Web App di Google Apps Script
1. Di menu atas Google Sheets, klik **Extensions (Ekstensi) → Apps Script**.
2. Hapus isi bawaan di file `Code.gs`, lalu copy-paste seluruh isi file `google-apps-script/Code.gs`.
3. Di panel kiri Apps Script, klik ikon **`+` (Add a file) → HTML**, beri nama tepat: **`Index`** (huruf besar `I`, tanpa `.html` karena otomatis jadi `Index.html`).
4. Hapus isi bawaan `Index.html`, lalu copy-paste seluruh isi file `quiz-dsp-v2/index.html`.
5. Klik ikon **Save (Simpan)** (Ctrl+S).

## Langkah 3: Deploy Jadi Web App (Dapat URL Resmi)
1. Klik tombol biru **Deploy → New deployment** di kanan atas.
2. Klik ikon gir di sebelah *Select type* → pilih **Web app**.
3. Isi:
   - **Description:** `Kuis DSP V2 DJPK`
   - **Execute as:** `Me` (akun Google Anda)
   - **Who has access:** **`Anyone`** *(penting agar semua peserta bisa scan QR tanpa login Google)*
4. Klik **Deploy** → klik **Authorize access** → pilih akun Google Anda → jika muncul *Google hasn't verified this app*, klik **Advanced → Go to ... (unsafe) → Allow**.
5. Salin **Web app URL** yang muncul (bentuknya `https://script.google.com/macros/s/AKfycb.../exec`).

## Langkah 4: Tes & Update QR Code di PPT!
URL Anda otomatis mendukung dua mode sekaligus:
- **Link Pre-Test:** `https://script.google.com/macros/s/AKfycb.../exec?mode=pretest`
- **Link Post-Test:** `https://script.google.com/macros/s/AKfycb.../exec?mode=posttest`

Untuk otomatis memperbarui QR Code di dalam file PPT **`Materi_Training_DSP_V2_Lengkap_QR.pptx`**, jalankan 1 perintah ini di PowerShell pada folder `Ver2`:

```powershell
node ppt-builder/build-ppt.js "https://script.google.com/macros/s/PASTE_URL_ANDA_DI_SINI/exec"
```

Selesai! File `Materi_Training_DSP_V2_Lengkap_QR.pptx` otomatis diperbarui dengan QR Code Pre-Test dan Post-Test yang langsung mengarah ke Google Sheet Anda.

---

## Tab Otomatis di Google Sheets
Begitu peserta pertama mengirim jawaban, Google Sheet Anda akan otomatis memiliki 3 tab:
1. **`Pre-Test`** — Timestamp, Nama, NIP/Email, Unit Kerja, Nilai (0–100), Benar, Total, Durasi, dan detail Q1–Q10.
2. **`Post-Test`** — Sama seperti Pre-Test.
3. **`Rekap_Nilai`** — Otomatis membandingkan Nilai Pre-Test vs Post-Test per peserta, menghitung kenaikan (`+/-`), dan status **LULUS (≥70)**.
