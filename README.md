# IG Link Logger (Excel)

![platform](docs/Panel.png)


Userscript [Tampermonkey](https://www.tampermonkey.net/) yang **menggulir postingan Instagram secara otomatis**, membaca **tanggal postingan**, lalu **mencatat link** (dan menyimpan **foto**) postingan yang masuk dalam rentang tanggal pilihan Anda. Hasil link dapat disimpan ke file **Excel (.xlsx)** dengan kolom *No*, *Tanggal Postingan*, dan *Link*. Data juga bisa di-**backup** dan di-**import** kembali, dan foto yang sudah pernah diunduh tidak diunduh ulang.

Cocok, misalnya, untuk merekap postingan lowongan kerja, pengumuman, atau konten lain dari satu akun/halaman dalam periode tertentu.

---

## Daftar Isi

- [Fitur](#fitur)
- [Cara Kerja Singkat](#cara-kerja-singkat)
- [Bahan / Persyaratan](#bahan--persyaratan)
- [Instalasi](#instalasi)
- [Penggunaan](#penggunaan)
- [Pengaturan di Panel](#pengaturan-di-panel)
- [Format Tanggal yang Dikenali](#format-tanggal-yang-dikenali)
- [Hasil Keluaran](#hasil-keluaran)
- [Backup, Import, dan Riwayat Foto](#backup-import-dan-riwayat-foto)
- [Kapan Program Berhenti Sendiri](#kapan-program-berhenti-sendiri)
- [Pengaturan Chrome yang Disarankan](#pengaturan-chrome-yang-disarankan)
- [Pemecahan Masalah](#pemecahan-masalah)
- [Keterbatasan](#keterbatasan)
- [Privasi & Keamanan](#privasi--keamanan)
- [Catatan Penggunaan](#catatan-penggunaan)
- [Riwayat Versi](#riwayat-versi)
- [Lisensi](#lisensi)

---

## Fitur

**Pencatatan**
- Klik otomatis tombol **Next** (panah kanan) untuk berpindah antar postingan.
- Membaca tanggal postingan dengan benar, termasuk format `January 21, 2023`, `April 25`, dan `6 days ago`.
- Filter **rentang tanggal** (tanggal mulai dan akhir, keduanya ikut dihitung).
- Menyalin link postingan (`https://www.instagram.com/p/<kode>/`) ke daftar hasil, tanpa duplikat.
- Tombol **Start**, **Stop**, dan **Lanjut**; Lanjut meneruskan tanpa menghapus data yang sudah ada.
- **Jeda gulir** dapat diatur sampai serendah 0,1 detik (ditambah sedikit variasi acak).

**Excel dan foto**
- Ekspor ke **.xlsx** asli (tanpa library eksternal): tanggal tersimpan sebagai tanggal Excel (`dd/mm/yyyy`) dan link bisa diklik.
- **Simpan foto postingan** otomatis, dengan nama file berupa tanggal postingan (`dd-mm-yyyy.jpg`).
- Excel **tidak terunduh otomatis**: Anda yang menentukan kapan menyimpan lewat tombol **Excel**.

**Backup dan riwayat foto**
- **Backup** data tercatat dan riwayat foto ke file `.json`.
- **Import** dari backup `.json`, atau dari `.xlsx` / `.csv` buatan script ini. Data digabung tanpa duplikat.
- **Riwayat foto:** foto yang sudah pernah diunduh dilewati, termasuk setelah **Start** baru.
- **Backup otomatis** sebelum **Start** (bila masih ada data lama) dan sebelum **Reset**.

**Ketahanan**
- Tidak salah mengklik tombol Next milik carousel foto.
- Sabar menunggu tombol Next muncul saat Instagram sedang memuat postingan baru.
- **Auto muat dari grid:** bila Next macet, daftar berulang, atau popup tertutup sendiri, program menutup popup, **menyapu grid profil baris demi baris**, lalu membuka thumbnail paling atas yang belum dicek. Tidak ada baris yang terlompati.
- **Sabar menunggu Instagram memuat grid:** terus men-scroll dan menunggu sampai sekitar 45 detik (hingga 2 menit bila indikator loading masih terlihat) sebelum menyimpulkan akhir profil.
- **Coba ulang otomatis:** bila gagal menutup/membuka postingan dari grid, program mencoba lagi sampai 3 kali, jadi tidak perlu sering menekan **Lanjut**.
- Postingan yang **disematkan (pinned)** dikenali dan tidak dihitung sebagai "lewat rentang".
- Mendeteksi urutan postingan yang berulang atau mundur; dengan Auto muat dari grid aktif, program langsung melompat ke postingan yang belum dicek.
- Data, riwayat foto, dan pengaturan tersimpan di penyimpanan Tampermonkey, jadi tidak hilang saat halaman di-reload.
- Panel dapat digeser dan di-minimize, dilengkapi kotak log dan tombol **Tes** untuk diagnosa cepat.

---

## Cara Kerja Singkat

```
Buka postingan (popup) ──► baca tanggal ──► masuk rentang? ──► catat link (+ simpan foto)
        ▲                                         │ tidak
        │                                         ▼
        └──────────── klik Next ◄──────── lewati / hitung "lewat rentang"

Next macet / daftar berulang / popup tertutup
        ──► tutup popup ► sapu grid baris demi baris ► buka thumbnail teratas yang belum dicek ► lanjut
                                     │ grid habis
                                     ▼
                  scroll ke bawah & tunggu Instagram memuat baris baru (maks. ±45 dtk, 2 mnt bila loading)
```

Penyapuan grid dimulai dari posisi postingan pertama yang Anda buka saat **Start**. Postingan di atasnya (lebih baru) tidak ikut dibuka.

Tanggal dibaca dari atribut `datetime` pada elemen tanggal postingan (paling akurat). Bila atribut itu tidak ada, teks tanggal yang tampil dibaca dan diterjemahkan sendiri.

---

## Bahan / Persyaratan

| Kebutuhan | Keterangan |
|---|---|
| Browser | **Google Chrome** (browser yang dipakai selama pengembangan). Browser berbasis Chromium lain kemungkinan bisa, tetapi belum dicoba |
| Ekstensi | **Tampermonkey** v5.x (versi lain mungkin bekerja) |
| Akun | Akun Instagram yang sudah **login** di browser yang sama |
| Library | **Tidak ada**. Pembuatan file `.xlsx` ditulis langsung di dalam script |
| Koneksi | Akses ke `instagram.com` dan CDN gambar Instagram (`cdninstagram.com`, `fbcdn.net`) untuk fitur simpan foto |
| Izin Tampermonkey | `GM_getValue`, `GM_setValue`, `GM_xmlhttpRequest` (cadangan unduh foto) |

---

## Instalasi

### Cara 1: Manual (disarankan)

1. Pasang ekstensi **Tampermonkey** dari Chrome Web Store.
2. Pastikan Tampermonkey boleh menjalankan userscript: buka `chrome://extensions`, klik **Details** pada Tampermonkey, lalu aktifkan **Allow User Scripts** (pada versi Chrome tertentu bernama *Developer mode* di pojok kanan atas halaman ekstensi).
3. Klik ikon Tampermonkey, pilih **Create a new script**.
4. Hapus seluruh isi editor, lalu **tempel** seluruh isi file [`ig_link_logger.user.js`](Code/ig_link_logger.user.js).
5. Simpan dengan **Ctrl+S**.
6. Buka (atau **reload**) halaman Instagram. Panel **IG Link Logger** akan muncul di kiri bawah layar.

### Cara 2: Satu klik dari GitHub

Setelah file diunggah ke repositori Anda, buka versi *raw*-nya di browser. Tampermonkey akan menawarkan instalasi otomatis:

```
https://raw.githubusercontent.com/denta-ah/IGLinkLogger/main/Code/ig_link_logger.user.js
```


### Memperbarui versi

Ganti seluruh isi script di Tampermonkey dengan versi terbaru (Ctrl+A, tempel, Ctrl+S), lalu reload Instagram. Judul panel menampilkan nomor versi yang sedang aktif.

> **Jangan hapus script lama** sebelum memasang yang baru, karena data tersimpannya ikut terhapus.

**Dari v1.8 ke v1.9:** bila script lama ditimpa, data tercatat tetap ada. v1.8 belum punya riwayat foto, jadi v1.9 membuatnya dari daftar yang masih tersimpan: bila opsi *Simpan foto postingan* aktif, fotonya dianggap sudah diunduh.

Bila v1.9 dibuat sebagai **script baru**, data tidak otomatis pindah. Simpan dulu lewat tombol **Excel** di v1.8, nonaktifkan v1.8, lalu **Import** file tersebut di v1.9. Aktifkan hanya satu versi.

---

## Penggunaan

1. **Buka halaman profil** akun yang ingin direkap (atau halaman hashtag), lalu **klik sebuah postingan** hingga tampil sebagai popup. Mulailah dari postingan terbaru yang ingin dicek.
2. Atur panel:
   - **Tanggal mulai** dan **Tanggal akhir**.
   - **Jeda gulir** (misalnya 1 detik).
   - Aktifkan atau matikan **Simpan foto postingan** dan **Auto muat dari grid**.
3. Klik **🔍 Tes** (disarankan). Pastikan log menampilkan kode postingan, tanggal terbaca, dan `next: ketemu`.
4. Klik **▶ Start**. Program akan membaca tanggal, mencatat yang masuk rentang, lalu menggulir ke postingan berikutnya.
5. Pantau kolom **Tercatat | Dicek | Foto** dan kotak log.
6. Setelah selesai (atau kapan saja), klik **💾 Excel** untuk menyimpan hasil.

Selama program berjalan, **biarkan tab Instagram terlihat di layar**. Chrome memperlambat tab yang tertutup jendela lain.

### Tombol

| Tombol | Fungsi |
|---|---|
| **▶ Start** | Mulai dari postingan yang sedang terbuka. Daftar lama diganti (dengan konfirmasi dan backup otomatis). Riwayat foto tetap |
| **■ Stop** | Menghentikan proses. Data tetap tersimpan |
| **⏭ Lanjut** | Meneruskan dari postingan yang sedang terbuka tanpa menghapus data |
| **💾 Excel** | Menyimpan hasil ke file `.xlsx` |
| **📤 Backup** | Menyimpan data tercatat dan riwayat foto ke file `.json` |
| **📥 Import** | Menggabungkan data dari file `.json`, `.xlsx`, atau `.csv` buatan script ini |
| **🔍 Tes** | Mengecek deteksi kode postingan, tanggal, tombol Next, dan foto, tanpa menggulir |
| **🗑 Reset** | Menghapus data tercatat (dengan backup otomatis), lalu menanyakan apakah riwayat foto ikut dihapus |
| **–** / **+** (di judul panel) | Menyembunyikan atau menampilkan isi panel. Judul panel bisa digeser |

---

## Pengaturan di Panel

| Pengaturan | Bawaan | Keterangan |
|---|---|---|
| Tanggal mulai / akhir | 30 hari terakhir | Rentang tanggal yang dicatat (batas awal dan akhir ikut dihitung) |
| Jeda gulir (detik) | 4 | Minimal 0,1. Program menambah variasi acak sekitar 0 sampai 30% |
| Tunggu tombol Next (detik) | 2 | Lama menunggu tombol Next muncul atau URL berpindah sebelum dianggap macet. Minimal 0,5 |
| Stop jika lewat rentang | 3 | Berhenti setelah N postingan berturut-turut lebih lama dari tanggal mulai. **0 = nonaktif** |
| Simpan foto postingan | Aktif | Mengunduh foto postingan yang dicatat dan belum ada di riwayat foto |
| Auto muat dari grid | Aktif | Menyapu grid profil baris demi baris dan membuka postingan yang belum dicek saat Next macet, daftar berulang, atau popup tertutup. **Sangat disarankan aktif** agar tidak ada postingan terlewat |

> **Tips:** postingan yang disematkan (pinned) sudah dikenali otomatis dan tidak dihitung sebagai "lewat rentang". Nilai bawaan 3 tetap disarankan sebagai pengaman bila ikon pin tidak terdeteksi. Untuk halaman yang urutannya **tidak kronologis** (misalnya hashtag atau explore), set ke **0**.

---

## Format Tanggal yang Dikenali

Tanggal normalnya dibaca dari atribut `datetime`, sehingga akurat sampai hari. Bila tidak tersedia, teks berikut dikenali (Inggris dan Indonesia):

| Tampilan di Instagram | Dibaca sebagai |
|---|---|
| `January 21, 2023` / `21 Januari 2023` | Tanggal penuh |
| `April 25` / `25 April` | Tanggal itu di tahun berjalan (atau tahun lalu bila hasilnya di masa depan) |
| `6 days ago` / `6 hari yang lalu` | Hari ini dikurangi 6 hari |
| `3 hours ago` / `3 jam yang lalu` | Hari ini (atau kemarin bila melewati tengah malam) |
| `yesterday` / `kemarin` | Kemarin |
| `2 weeks ago`, `1 month ago`, `1 year ago` | **Perkiraan** (dikurangi 7 hari, 1 bulan, 1 tahun) |

---

## Hasil Keluaran

### File Excel

Nama file: `instagram_links_YYYYMMDD_HHMM.xlsx`, sheet **Links**.

| No | Tanggal Postingan | Link |
|---|---|---|
| 1 | 04/11/2026 | https://www.instagram.com/p/xxxxxxxxxxx/ |
| 2 | 21/10/2026 | https://www.instagram.com/p/yyyyyyyyyyy/ |

- Kolom tanggal berisi tanggal Excel sungguhan, jadi bisa diurutkan dan difilter.
- Kolom link berupa hyperlink yang bisa diklik.
- Bila pembuatan `.xlsx` gagal karena suatu hal, program otomatis menyimpan **CSV** sebagai cadangan.

### Foto

- Disimpan ke folder **Downloads** dengan nama `dd-mm-yyyy.jpg` (garis miring tidak boleh dipakai pada nama file, jadi dipakai tanda `-`).
- Beberapa postingan pada tanggal yang sama diberi akhiran: `04-11-2026.jpg`, `04-11-2026_2.jpg`, `04-11-2026_3.jpg`, dan seterusnya.
- Yang diambil adalah foto utama dengan resolusi terbesar yang tersedia. Pada postingan carousel, hanya **foto pertama** yang disimpan.
- Postingan video atau reel tidak punya foto, jadi dilewati dan dicatat di log.
- Foto yang sudah ada di riwayat tidak diunduh lagi.

### File backup

Nama file: `ig_backup_YYYYMMDD_HHMM.json` (backup manual) atau `ig_backup_otomatis_YYYYMMDD_HHMM.json` (sebelum Start / Reset). Disimpan ke folder **Downloads**.

---

## Backup, Import, dan Riwayat Foto

### Apa yang disimpan

| Data | Di Excel | Di backup `.json` |
|---|---|---|
| Link dan tanggal postingan | Ya | Ya |
| Riwayat foto | Tidak | Ya |
| Pengaturan panel | Tidak | Tidak |

Gunakan **backup `.json`** sebagai cadangan utama.

### Memulihkan data

1. Klik **📥 Import**, lalu pilih file.
2. Untuk file `.xlsx` atau `.csv`, jawab pertanyaan apakah fotonya sudah pernah diunduh: **OK** = sudah, **Batal** = belum.
3. Untuk meneruskan pencatatan, buka sebuah postingan lalu klik **⏭ Lanjut** (bukan Start).

Data hasil import digabung dengan data yang ada. Postingan yang sudah tercatat dilewati.

### Riwayat foto

Riwayat disimpan di Tampermonkey. Script **tidak memeriksa folder Downloads**, jadi foto yang Anda hapus dari komputer tetap dianggap sudah diunduh.

Untuk mengunduh ulang: klik **🗑 Reset**, pilih **OK**, lalu pada pertanyaan *"Hapus juga riwayat foto?"* pilih **OK**, kemudian **Start**. Ini menghapus **seluruh** riwayat. Jangan import backup lama sebelum selesai, karena riwayatnya akan ikut kembali.

---

## Kapan Program Berhenti Sendiri

| Pesan status | Penyebab |
|---|---|
| `Selesai: sudah melewati rentang tanggal.` | Sudah N postingan berturut-turut lebih lama dari tanggal mulai |
| `Selesai: semua postingan di grid sudah dicek (akhir profil).` | Seluruh grid sudah disapu dan Instagram tidak memuat baris baru lagi walau sudah ditunggu |
| `Selesai: tidak ada postingan baru lagi dari grid.` | Tiga kali berturut-turut membuka dari grid tanpa menemukan postingan baru |
| `Selesai: tombol next tidak muncul / tidak ada postingan berikutnya.` | Tombol Next tidak ada atau tidak berpindah, dan **Auto muat dari grid dimatikan** |
| `Berhenti: urutan postingan berulang ...` | Urutan kembali ke postingan lama berulang kali (Auto muat dari grid mati) |
| `Berhenti: tanggal gagal terbaca 5x berturut-turut.` | Tanggal 5 postingan beruntun tidak terbaca |
| `Berhenti: 90 detik tanpa postingan baru yang dicek.` | Tidak ada kemajuan selama 90 detik (dengan Auto muat dari grid aktif, program mencoba lanjut dari grid dulu) |
| `Berhenti: gagal menutup/membuka postingan dari grid 3x...` | Tiga kali percobaan menutup popup atau membuka postingan dari grid gagal |
| `Halaman bukan postingan lagi (modal tertutup?).` | Popup tertutup dan Auto muat dari grid mati, atau Anda berpindah halaman |

Saat berhenti, data **tidak hilang**. Klik **💾 Excel** untuk menyimpannya, atau buka postingan lalu klik **⏭ Lanjut**.

---

## Pengaturan Chrome yang Disarankan

Untuk fitur **simpan foto**, atur di `chrome://settings/downloads`:

- Matikan **Tanyakan lokasi penyimpanan sebelum mengunduh**. Bila tidak, dialog simpan muncul untuk setiap foto.
- Saat Chrome menampilkan *"Situs ini ingin mengunduh beberapa file"*, pilih **Izinkan**. Bila diblokir, unduhan berikutnya tidak berjalan.

Saat Tampermonkey meminta izin koneksi ke `cdninstagram.com` (hanya terjadi bila unduhan biasa diblokir browser), pilih **Always allow**.

---

## Pemecahan Masalah

**Panel tidak muncul**
- **Reload** tab Instagram setelah memasang atau mengubah script. Userscript hanya aktif saat halaman dimuat.
- Bila reload dilakukan saat berada di alamat `/p/...`, Instagram menampilkan halaman postingan penuh tanpa tombol panah. Reload dari halaman profil, lalu klik postingan.
- Pastikan **Allow User Scripts** aktif (lihat [Instalasi](#instalasi), langkah 2) dan script dalam keadaan *Enabled*.
- Buka Console (`F12`): bila berhasil, muncul `[IG Link Logger] v1.9 aktif`. Bila muncul banner merah *"IG Link Logger error"*, catat pesannya dan laporkan.

**Tombol 🔍 Tes menunjukkan `next: TIDAK ketemu`**
- Pastikan postingan dibuka sebagai popup dari grid profil (bukan halaman postingan penuh).
- Struktur halaman Instagram bisa berubah. Laporkan isi log agar selector dapat disesuaikan.

**Tanggal tidak terbaca**
- Jalankan **Tes** dan lihat baris `tanggal:`. Bila tertulis `TIDAK terbaca`, laporkan tampilan tanggal di postingan tersebut.

**Foto tidak terunduh**
- Periksa izin unduhan ganda dan dialog simpan di Chrome (lihat bagian pengaturan di atas).
- Lihat log: baris `✗ foto gagal ...` menampilkan alasannya (misalnya izin `@connect` ditolak atau timeout).

**Foto dilewati padahal filenya tidak ada**
- Fotonya masih tercatat di riwayat. Lihat [Riwayat foto](#riwayat-foto).

**Import gagal**
- Hanya file buatan script ini yang dikenali. Gunakan file `.xlsx` asli (belum disimpan ulang oleh Excel) atau backup `.json`.

**Log terasa lambat walau jeda gulir kecil**
- Wajar. Selain jeda, program menunggu postingan berikutnya, tanggal, dan foto dimuat.

**Jumlah "Dicek" tidak bertambah**
- Lihat log. Baris `⟳ ke-N dari M sudah dicek` menunjukkan program sedang melewati postingan yang sudah pernah dicek (misalnya setelah Anda mundur manual lalu menekan Lanjut). Program akan terus maju sampai menemukan postingan baru.

**Ada postingan yang terlewat / program berhenti dengan pesan "akhir profil" padahal belum habis**
- Pastikan memakai versi **1.8** atau lebih baru (cek judul panel). Versi sebelumnya bisa melompati baris grid dan terlalu cepat menyimpulkan akhir profil saat Instagram lambat memuat.
- Pastikan **Auto muat dari grid** aktif dan postingan dibuka dari **grid profil** (bukan dari link langsung).
- Bila masih terjadi, klik **🔍 Tes** di dekat bagian yang terlewat dan kirim isi log (baris `grid: N thumbnail termuat` membantu diagnosa).

**Status "Menunggu Instagram memuat postingan…" lama sekali**
- Ini normal saat koneksi atau Instagram lambat. Program menunggu sampai sekitar 45 detik (2 menit bila ikon loading terlihat) sebelum menyimpulkan akhir profil.

**Proses terasa macet pada status "Jeda..."**
- Biarkan jendela Instagram terlihat penuh. Chrome memperlambat timer pada tab yang tertutup jendela lain atau di latar belakang.

**Instagram menampilkan pembatasan (misalnya "coba lagi nanti")**
- Naikkan **Jeda gulir**, hentikan beberapa saat, lalu lanjutkan.

---

## Keterbatasan

- Bergantung pada struktur halaman Instagram saat ini. Bila Instagram mengubah tampilannya, sebagian fungsi mungkin perlu disesuaikan.
- Pada postingan carousel hanya foto pertama yang disimpan. Video dan reel tidak diunduh.
- Perkiraan tanggal dari teks relatif (`weeks/months ago`) hanya dipakai bila atribut `datetime` tidak tersedia.
- Fitur *Stop jika lewat rentang* mengandalkan urutan postingan yang kronologis (terbaru ke terlama).
- Tab harus tetap aktif dan terlihat selama program berjalan.
- Penyapuan grid hanya bekerja di halaman yang punya grid thumbnail (profil). Pada halaman tanpa grid, program bergantung pada tombol Next saja.
- Deteksi postingan yang disematkan (pinned) mengandalkan ikon pin pada thumbnail grid.
- Daftar postingan yang sudah dicek (`Dicek`) hanya disimpan selama halaman terbuka. Hasil tercatat (link dan tanggal) serta riwayat foto tetap tersimpan setelah reload.
- Riwayat foto ditandai setelah gambar berhasil diambil. Script tidak bisa memastikan file benar-benar tersimpan, misalnya bila Chrome memblokir unduhan beberapa file.
- Foto yang tidak ditemukan tidak dicari ulang saat **Lanjut**. Gunakan **Start** untuk mencobanya lagi.

---

## Privasi & Keamanan

- Script berjalan **sepenuhnya di browser Anda**. Tidak ada data yang dikirim ke server pihak ketiga.
- Satu-satunya koneksi tambahan adalah pengunduhan gambar dari CDN Instagram (untuk fitur simpan foto).
- Data (daftar link, tanggal, riwayat foto, dan pengaturan) disimpan lokal di penyimpanan Tampermonkey.
- File backup tidak dienkripsi. Isinya daftar link, tanggal, dan riwayat foto.
- Script tidak membaca atau menyimpan kata sandi maupun cookie akun Anda.

---

## Catatan Penggunaan

- Gunakan dengan wajar dan untuk keperluan pribadi. Pengaksesan otomatis dapat bertentangan dengan **Ketentuan Layanan Instagram**, dan Instagram dapat membatasi akun yang dianggap terlalu agresif. Gunakan jeda yang aman (disarankan minimal 1 sampai 3 detik) dan risikonya ditanggung pengguna.
- Hormati hak cipta dan privasi pemilik konten. Foto dan link yang dikumpulkan tetap milik pemilik akunnya.
- Proyek ini tidak berafiliasi dengan, didukung, atau disponsori oleh Instagram atau Meta.

---

## Riwayat Versi

| Versi | Perubahan |
|---|---|
| **1.9** | Tombol Backup dan Import (`.json`, `.xlsx`, `.csv`). Riwayat foto agar tidak mengunduh ulang. Backup otomatis sebelum Start dan Reset |
| **1.8** | Grid disapu baris demi baris sehingga tidak ada postingan terlewat. Lebih sabar menunggu Instagram memuat grid (±45 detik, 2 menit bila loading). Coba ulang otomatis 3x saat gagal membuka dari grid. Popup tertutup atau 90 detik tanpa kemajuan kini dilanjutkan dari grid. Postingan pinned dikenali. Tombol Tes menampilkan jumlah thumbnail grid |
| **1.7** | Excel tidak lagi tersimpan otomatis (hanya lewat tombol). Waktu tunggu tombol Next dipersingkat dan bisa diatur |
| **1.6** | Auto muat dari grid: menutup popup, scroll grid, dan membuka postingan baru saat Next macet atau daftar berulang |
| **1.5** | Pelacakan urutan postingan: membedakan "mengejar posisi lama" dari daftar yang berulang atau mundur |
| **1.4** | Tidak lagi mengklik tombol carousel, sabar menunggu tombol Next, melewati cepat postingan yang sudah dicek, dan ada pengaman 90 detik |
| **1.3** | Fitur simpan foto postingan dengan nama file tanggal postingan |
| **1.2** | Jeda gulir bisa di bawah 1 detik (minimal 0,1 detik) |
| **1.1** | Tanpa library eksternal (pembuat `.xlsx` bawaan), panel tanpa `innerHTML`, tombol Tes, banner error |
| **1.0** | Versi awal: gulir otomatis, filter tanggal, ekspor Excel |


---

## Lisensi

Hak cipta © 2026 Denta Arvihaknata.
