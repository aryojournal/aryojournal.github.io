# Aryo Journal — paket website statis

Website personal journal + semi-portfolio dengan HTML statis. Setiap halaman utama menyimpan HTML, CSS, dan JavaScript-nya sendiri. Google Sheets dipakai sebagai database melalui Google Apps Script.

## Isi paket

- `index.html` — Home, tulisan terbaru, dan form newsletter.
- `artikel.html` — daftar artikel, pencarian, filter kategori, dan pagination.
- `detail.html` — detail tulisan, daftar isi otomatis, pembaca, like, share, komentar, dan artikel populer.
- `about.html` — profil dan pengalaman berdasarkan CV yang diberikan.
- `contact.html` — kontak dan form pesan.
- `tanya.html` — Curhat Anonymous / Tanya Aryo dengan tampilan pertanyaan dan balasan berupa bubble, bukan tampilan live chat.
- `admin.html` — dashboard admin, editor rich text, upload thumbnail, moderasi pertanyaan/komentar, subscriber, dan pesan.
- `backend/Code.gs` — Google Apps Script API.
- `cloudflare/worker.js` — metadata Open Graph dinamis untuk tautan artikel yang dibagikan.
- `assets/cv/` — CV PDF untuk diunduh.
- `assets/images/` — logo, placeholder thumbnail, dan gambar OG default.

Tidak ada artikel dummy di spreadsheet atau halaman. Daftar artikel akan menampilkan empty state sampai artikel pertama diterbitkan dari admin.

## 1. Hubungkan Google Sheets

1. Buat satu Google Spreadsheet baru, misalnya `Aryo Journal Database`.
2. Dari spreadsheet itu, buka **Extensions → Apps Script**.
3. Hapus kode awal, kemudian salin seluruh isi `backend/Code.gs` ke `Code.gs`.
4. Di bagian paling atas `Code.gs`, ubah:
   - `SETUP_ADMIN_PASSWORD` menjadi password admin kuat minimal 16 karakter.
   - `ADMIN_EMAIL` ke email yang menerima notifikasi pesan masuk.
   - `SITE_URL` ke domain website publik yang sebenarnya, tanpa garis miring di akhir.
5. Simpan proyek. Pilih fungsi `setup`, lalu klik **Run** dan selesaikan otorisasi Google. Fungsi ini membuat sheet dan folder media di Google Drive.
6. Setelah `setup()` berhasil, ganti nilai `SETUP_ADMIN_PASSWORD` di source menjadi string placeholder lain. Hash password yang tersimpan tidak berubah. Untuk mengganti password di kemudian hari, isi nilai baru lalu jalankan fungsi `resetAdminPassword()`.
7. Pilih **Deploy → New deployment → Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone**
8. Deploy, salin URL Web App yang berakhiran `/exec`.

Sheet yang dibuat otomatis: `Articles`, `Comments`, `ArticleLikes`, `Subscribers`, `NewsletterDeliveries`, `Questions`, `QuestionLikes`, dan `ContactMessages`.

## 2. Hubungkan API melalui Cloudflare Worker

Browser tidak diarahkan langsung ke Google Apps Script. Semua request frontend melewati Worker pada path `/api`, sehingga response POST mempunyai header CORS yang konsisten dan request tidak bergantung pada perilaku redirect Apps Script.

1. Deploy folder `cloudflare/` sebagai Cloudflare Worker menggunakan Wrangler atau dashboard Cloudflare Workers.
2. Atur variable `ARYO_API_URL` pada Worker dengan URL Google Apps Script Web App yang berakhiran `/exec`.
3. Tambahkan dua route Worker pada domain website:
   - `domain-kamu/api*` untuk proxy backend.
   - `domain-kamu/share/*` untuk metadata Open Graph artikel.
4. Di setiap file HTML, ganti `PASTE_ARYO_JOURNAL_WORKER_API_URL` dengan URL Worker API publik, misalnya `https://journal.domainkamu.com/api`. URL ini boleh sama-origin dengan website.
5. Simpan dan deploy ulang file website.

Worker meneruskan GET/POST ke Apps Script dan menambahkan header CORS. Endpoint publik tetap memvalidasi payload, rate limit, dan token admin pada Apps Script. Route `/share/{slug}` mengambil metadata artikel untuk crawler sosial.

## 3. Aktifkan font Prasetya Sans

CSS sudah diarahkan ke file web font lokal. Untuk menggunakan font yang tersedia di ZIP sumber yang kamu unggah:

1. Buka ZIP sumber `Aryo Journal.zip`.
2. Salin `Prasetya-Sans/PrasetyaSans-Regular.woff2`.
3. Letakkan file itu ke `assets/fonts/PrasetyaSans-Regular.woff2` pada paket ini.

Selama file tersebut belum disalin, browser memakai fallback sans-serif. Font binary tidak diduplikasi dalam paket hasil ini.

## 4. Atur tautan produk dan Facebook

URL produk tidak tersedia di folder sumber, jadi tautan sengaja tidak ditebak. Di masing-masing file HTML, cari:

```js
const PRODUCT_LINKS = { studio: "", ruangUji: "", myAnjem: "" };
```

Isi dengan URL sebenarnya:

- `studio` → Prasetya Studio
- `ruangUji` → Ruang Uji
- `myAnjem` → MyANJEM

Tautan Facebook saat ini ditampilkan sebagai belum dikonfigurasi. Setelah memiliki URL profil/page, isi `SOCIAL_LINKS.facebook` pada script setiap halaman.

Instagram menggunakan alamat yang tercantum pada website lama (`instagram.com/aryo.journal`). Email, WhatsApp, dan LinkedIn diambil dari CV yang diberikan.

## 5. Jalankan secara lokal

Jangan membuka halaman langsung dengan `file://`, karena browser membatasi request jaringan. Jalankan folder website melalui server lokal, misalnya:

```bash
python -m http.server 5500
```

Lalu buka `http://localhost:5500/index.html`.

## 6. Dashboard admin

Buka `admin.html`. Login menggunakan password yang diset melalui `SETUP_ADMIN_PASSWORD` pada Apps Script. Tidak ada registrasi admin publik. Token admin disimpan di `sessionStorage` dan berlaku maksimal 6 jam.

Editor artikel mendukung bold, italic, underline, H2/H3, quote, daftar bullet/numbered, tautan, dan garis pemisah. H2/H3 pada isi artikel otomatis dibaca sebagai daftar isi ketika artikel dibuka. Field EN disediakan untuk judul, ringkasan, dan isi artikel versi bahasa Inggris; bila belum diisi, artikel akan memakai konten Indonesia sebagai fallback.

Thumbnail JPG/PNG/WebP maksimal 2 MB diunggah ke folder Drive `Aryo Journal — Article Media`. File diatur `Anyone with the link / Viewer` agar bisa tampil pada website publik. Gunakan hanya gambar yang memang boleh dipublikasikan.

Komentar dan pertanyaan publik masuk sebagai `PENDING`; admin harus menyetujui atau membalas sebelum tampil. Ini membantu mengurangi spam dan menjaga kualitas ruang diskusi.

## 7. Newsletter email

Pembaca dapat mendaftar melalui form newsletter. Subscriber aktif disimpan di sheet `Subscribers`. Saat menyimpan artikel dengan status `PUBLISHED`, centang **Kirim newsletter ke subscriber** untuk mengirim email melalui `MailApp`.

Pengiriman dibatasi oleh kuota email harian akun Google Apps Script dan maksimal 100 penerima per proses. Periksa kuota akun Google sebelum mengirim ke daftar yang besar. Tautan berhenti berlangganan dibuat per subscriber.

## 8. Open Graph untuk share artikel

HTML statis tidak bisa menyediakan nilai OG berbeda untuk setiap `?slug=` kepada crawler sosial yang tidak menjalankan JavaScript. Karena itu, tombol share mengarah ke `/share/{slug}` dan `cloudflare/worker.js` menyediakan OG meta server-side.

Worker harus sudah memiliki variable `ARYO_API_URL` dan route `domain-kamu/share/*` seperti langkah 2. URL `/share/{slug}` menyajikan judul, deskripsi, thumbnail, canonical URL, Open Graph, serta Twitter Card, lalu mengarahkan pembaca ke `detail.html?slug=...`. Uji URL tersebut pada Facebook Sharing Debugger atau LinkedIn Post Inspector setelah domain aktif.

## 9. Pembaca unik dan refresh

Saat detail artikel dibuka, frontend memakai visitor ID pada browser dan backend menyimpan deduplikasi cache per artikel selama 30 menit. Refresh berulang pada artikel yang sama dalam jendela 30 menit tidak menambah view. Kunjungan baru setelah jendela deduplikasi berakhir dapat dihitung lagi. Cache Apps Script bersifat sementara, jadi angka views merupakan metrik praktis, bukan sistem analitik audit-grade.

## 10. Catatan sebelum production

- Ganti `API_URL` frontend dengan URL Worker `/api`, atur `ARYO_API_URL` di Worker ke URL Apps Script `/exec`, lalu isi `SITE_URL`, tautan produk, dan tautan Facebook.
- Verifikasi izin Apps Script dan Drive.
- Batasi editor/admin hanya kepada pemilik akun Google yang mengelola proyek.
- Uji formulir newsletter, komentar, Tanya Aryo, upload thumbnail, dan email pada deployment percobaan terlebih dahulu.
- Email newsletter dikirim dalam batch maksimal 100 penerima per proses. Status penerima per artikel dicatat pada `NewsletterDeliveries`, sehingga batch berikutnya dapat melanjutkan tanpa mengirim ulang ke subscriber yang sudah menerima. Centang opsi newsletter lalu simpan ulang artikel untuk melanjutkan batch yang masih tertunda.
- Google Apps Script memiliki batas waktu eksekusi, kuota email, dan batas ukuran request. Untuk skala publik besar, pindahkan API dan email delivery ke backend terkelola dengan autentikasi, logging, dan rate limiting yang lebih kuat.
- PDF CV yang dipublikasikan dapat diunduh oleh siapa saja. Pastikan nomor telepon dan email di dalamnya memang ingin ditampilkan secara publik.

## Batas integrasi yang perlu diketahui

Paket ini sudah berisi frontend, Apps Script, skema database, admin UI, dan worker OG. Namun, ia belum dapat dianggap terhubung sebelum pemilik membuat Spreadsheet, mengotorisasi Apps Script, mengisi URL deployment, mengatur password admin, mengatur `API_URL` frontend, dan mengonfigurasi route/domain Worker. Tidak ada kredensial atau deployment Google yang dibuat secara otomatis dari sini.
