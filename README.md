# Dashboard Kepegawaian — Direktorat Belmawa

Dashboard pemantauan demografi pegawai: golongan, jenis pegawai, kedudukan, piramida usia, masa kerja, jenis & kelas jabatan, lama menjabat, pendidikan, unit organisasi, proyeksi pensiun, dan proyeksi kenaikan pangkat. Sumber datanya file Excel **Daftar Nominatif** dari aplikasi kepegawaian.

> **Repo ini tidak berisi data pegawai.** Isinya hanya kode tampilan. Data tersimpan di Google Spreadsheet privat milik pengelola dan hanya bisa diakses lewat login aplikasi + kode OTP email.

## Arsitektur

```
Browser (GitHub Pages: index.html, app.js)  ──POST {fn,args}──▶  Apps Script (doPost)  ──▶  Spreadsheet privat
        │                                                              │
        └─ file Excel dibaca DI BROWSER, hanya kolom terpetakan dikirim ─┘
```

| Folder / file | Isi |
|---|---|
| `index.html`, `app.js`, `styles.css` | Frontend (GitHub Pages) |
| `config.js` | **Satu-satunya yang diubah:** URL Web App Apps Script |
| `apps-script/` | Kode backend untuk ditempel ke proyek Apps Script |

## Pemasangan

### A. Backend (Apps Script)
1. Buka script.google.com, buat **New project** dengan akun kantor pemilik data.
2. Tempel `apps-script/Code.gs` ke `Code.gs`. File `Index`, `Styles`, dan `App` (HTML) opsional; hanya dipakai kalau ingin aplikasi juga bisa dibuka langsung dari URL Apps Script.
3. Jalankan fungsi **`setup`** sekali, lalu lihat **Execution log** untuk mengambil username `admin` dan password sementaranya.
4. Klik **Deploy → New deployment → Web app**, lalu atur:
   - Execute as: **Me**
   - Who has access: **Anyone** (wajib agar GitHub Pages bisa memanggil backend; keamanan dijaga oleh login aplikasi + OTP)
5. Salin URL yang berakhiran `/exec`.

> Setiap kali `Code.gs` diubah, buka **Deploy → Manage deployments → Edit → Version: New version → Deploy**. URL-nya tetap sama.

### B. Frontend (GitHub Pages)
1. Edit `config.js` dan isi `window.KEPEG_API` dengan URL `/exec` dari langkah A.5.
2. Buka **Settings → Pages**, pilih **Source: Deploy from a branch**, lalu **Branch: main / (root)**.
3. Aplikasi bisa diakses di `https://bmnbelmawa.github.io/dashboard-kepegawaian/`.

## Keamanan

| Lapisan | Penerapan |
|---|---|
| Tanpa data di repo | Hanya kode. `.gitignore` menolak `*.xlsx`, `*.xls`, `*.csv`, `*.json` |
| File Excel tidak diunggah | Dibaca di browser; hanya kolom yang dipetakan yang dikirim |
| Minimisasi data | Database hanya menyimpan 18 kolom yang diperlukan |
| Login berlapis | Password (HMAC-SHA256 + salt + pepper rahasia) **+ OTP email wajib**. ADMIN dapat menonaktifkan OTP sementara (1–24 jam) dari Pengaturan; otomatis aktif kembali dan tercatat di log audit |
| Anti tebak | Kunci akun 15 menit setelah 5x salah; jeda login global setelah 100 kegagalan per 10 menit |
| Sesi | Token acak hanya di memori halaman (tanpa cookie/localStorage); habis bila 30 menit tidak aktif |
| Hak akses dicek di server | ADMIN / PENGELOLA (NIP disamarkan) / PIMPINAN (agregat saja, kelompok < 3 orang disembunyikan) |
| API terbatas | `doPost` hanya menerima fungsi dalam daftar putih (`API_FUNCS`) |
| Browser | Content-Security-Policy ketat, `no-referrer`, Chart.js dengan Subresource Integrity, semua teks dirender lewat `textContent` |
| Audit | Login, kegagalan, impor, akses daftar pegawai, dan perubahan pengguna/pengaturan dicatat |

**Wajib dijaga pemilik:** jangan bagikan Spreadsheet database maupun proyek Apps Script ke siapa pun, aktifkan verifikasi 2 langkah di akun Google pemilik, dan nonaktifkan akun aplikasi pegawai yang pindah atau berhenti.

## Peta Jabatan
Tab **Peta Jabatan** membandingkan kebutuhan (K) menurut Kepmen Diktisaintek Nomor 181/M/KEP/2026 (Lampiran F.2, Direktorat Pembelajaran dan Kemahasiswaan) dengan kondisi eksisting (B), yaitu pegawai di data terakhir yang jabatannya sesuai. Tab ini menampilkan grafik per jabatan dan per kelas, status kurang/terpenuhi/lebih, nama pegawai per jabatan (ADMIN/PENGELOLA), dan daftar pegawai yang jabatannya di luar peta. Data K disimpan di `PETA_UNITS` pada `apps-script/Code.gs`. Kebutuhan dapat diperbarui sesuai persetujuan instansi pembina/KemenPANRB lewat kartu **Pembaruan formasi** (ADMIN), disimpan di sheet `FORMASI_UPDATE`. Data awalnya adalah persetujuan MenPANRB B/5676/M.SM.01.00/2026 untuk JF Analis Kebijakan: Ahli Madya 3, Ahli Muda 6, Ahli Pertama 7. Pilihan "K sesuai SK" menampilkan angka SK tanpa pembaruan.

- **Pemutakhiran peta jabatan**: ADMIN dan PENGELOLA dapat menambah/mengubah/menghapus pembaruan formasi, serta mengelola *landasan perubahan* per surat dasar (ubah nomor/tanggal/instansi/perihal untuk semua jabatan sekaligus, atau hapus satu landasan beserta perubahannya). Semua tercatat di log audit.

## Beban Kerja

Tab **Beban Kerja** menganalisis beban kerja setiap penanggung jawab (PJ) substansi berdasarkan sebaran program/kegiatan (rincian output, target, pagu, PJ) yang diimpor dari Excel ke basis data privat. Anggota PJ diambil dari Tim Kerja (tersinkron dengan Daftar Nominatif); pegawai efektif tidak termasuk tugas belajar meninggalkan tugas dan BKO. Indeks beban = bobot × (pagu per pegawai ÷ rata-rata) + bobot × (skor kegiatan per pegawai ÷ rata-rata); skor = bobot kompleksitas × jumlah kegiatan. Tersedia ringkasan per PJ, grafik, rekomendasi, daftar kegiatan yang dapat diedit, ABK opsional (Σ jam kerja ÷ jam kerja efektif). Jam kerja efektif dihitung dari kalender: (hari Senin–Jumat − libur nasional & cuti bersama SKB 3 Menteri pada hari kerja − pengurang lain) × 7,5 jam × (100% − waktu luang 30%); tahun 2026 = 240 hari × 7,5 × 70% = 1.260 jam; dapat diganti manual, ekspor Excel dan PDF. Subbagian Tata Usaha dianalisis terpisah sebagai dukungan manajemen. Jam kerja tiap kegiatan dapat dirinci per tahapan (norma waktu × volume) dan diisi otomatis dengan penaksir berdasarkan jenis kegiatan (bantuan pemerintah, bimtek/pembinaan, ajang, layanan administrasi, regulasi, layanan dukungan manajemen); tab ABK menampilkan analisis Subbagian Tata Usaha per fungsi (tahapan dipetakan ke Perencanaan, Keuangan, Kepegawaian & Tata Laksana, BMN & Rumah Tangga, Kearsipan & Persuratan; tersedia templat tugas rutin di luar RO), kebutuhan pegawai, proporsi ideal vs eksisting, dan alokasi ideal dengan jumlah pegawai saat ini.

Menu tambahan di Beban Kerja: **Resume** (rumusan hasil analisis otomatis, salin/cetak PDF), **ABK vs Peta Jabatan** (per jabatan: formasi K, eksisting B, alokasi ideal ABK, dan kesimpulan prioritas/beban tinggi/kurang formasi/kandidat redistribusi), dan **Per Jenis Jabatan** (fungsional, pelaksana, struktural, alih daya: ringkasan, komposisi per unit, daftar jabatan).

**Penataan Tim** (Beban Kerja): rekomendasi otomatis dari ABK dan susunan tim kerja — pemecahan PJ yang melampaui rentang kendali (usulan PJ baru), pengisian ketua tim lowong atau pembentukan tim kerja baru, penggabungan PJ kecil berbeban rendah, PJ fungsi di Subbagian Tata Usaha, pemerataan pegawai pelaksana antar-PJ, dan susunan usulan; kandidat bersifat indikatif dan disembunyikan untuk peran Pimpinan. Ambang rentang kendali di konstanta `BKP` (App.html).

## Struktur menu Layanan Kepegawaian

Menu **Layanan Kepegawaian** (ADMIN & PENGELOLA) memiliki submenu: *Data pegawai* — Daftar Nominatif, Tugas Belajar, Impor Data (khusus ADMIN); *Layanan* — KGB, Kenaikan Pangkat, Satyalancana, Pensiun, Usulan & Status, Ulang Tahun. Panel lama Kelengkapan Data, Jabatan & Kelas, Data Pribadi, dan Status Kedudukan digabung ke Daftar Nominatif (filter kelengkapan/jabatan/kedudukan dan kolom Kelengkapan data).

## Daftar Nominatif (basis data utama)

Submenu **Daftar Nominatif** (ADMIN & PENGELOLA) menampilkan seluruh pegawai ASN dari data impor yang digabung dengan hasil pemutakhiran (nilai hasil pemutakhiran diberi tanda titik biru). Filter status, kedudukan, jenis jabatan, golongan, dan tindak lanjut (KGB, KP, Satyalancana, pensiun, tugas belajar, usulan aktif, data belum lengkap); kolom dapat dipilih per kelompok. Klik pegawai untuk membuka **kartu pegawai**: semua bagian data dengan tombol *Mutakhirkan* per bagian, *Usulkan* KGB/KP/Satyalancana/pensiun, pengaturan tugas belajar, tinjau konflik data impor, dan riwayat usulan. Semua tab memakai data yang sama, sehingga pemutakhiran di satu tab langsung berlaku di tab lain.

**Cetak nominatif per kelompok** (Daftar Nominatif): PDF atau Excel, dikelompokkan per status kepegawaian (PNS, PPPK, alih daya), per jenis jabatan (struktural, fungsional, pelaksana), atau kombinasi keduanya; dengan rekapitulasi L/P dan pilihan urutan.

## Tugas Belajar

Tab **Tugas Belajar** (ADMIN & PENGELOLA) untuk pemantauan dan pemutakhiran pegawai tugas belajar dengan dua kategori — *meninggalkan tugas* dan *tidak meninggalkan tugas* — beserta jenjang, program studi, perguruan tinggi, dalam/luar negeri, sumber biaya, jangka waktu, dan SK. Ringkasan per kategori, pengingat masa tubel berakhir ≤ 3 bulan / sudah lewat, tombol *Aktif kembali* (riwayat tetap tercatat), ekspor Excel dan cetak PDF.

## Tim Kerja

Tab **Tim Kerja** menampilkan penempatan pegawai pada tim kerja sesuai nota dinas Direktur. Datanya **hanya** tersimpan di spreadsheet basis data (lembar `TIM_KERJA`, `TIM_KERJA_META`, arsip di `TIM_KERJA_ARSIP`) — tidak di repositori ini — dan hanya tampil setelah login. ADMIN dan PENGELOLA dapat menambah/mengubah/menghapus anggota, mengubah dasar nota dinas, serta mengganti seluruh susunan lewat *Ekspor Excel → ubah → Impor susunan baru* (susunan lama otomatis diarsipkan). PIMPINAN dapat melihat tanpa NIP. Nama, jabatan, golongan, dan kelas anggota **selalu mengikuti data nominatif** (dicocokkan lewat NIP, atau lewat nama bila NIP di nota dinas berbeda); pegawai yang sudah purna tugas tidak dihitung, dan pegawai nominatif yang belum ditempatkan ditampilkan tersendiri. Tampilan *Bagan hierarki* (Direktur › tim › ketua › PJ/fungsi › anggota, unduh PNG/SVG, tanpa NIP). Tampilan *Grafik & rasio sebaran* memuat jumlah pegawai per tim (komposisi PNS/PPPK/alih daya dan porsi), rasio status per tim (100%), sebaran per sub-tim, serta tabel rasio (porsi, % PNS, rasio PNS : PPPK : alih daya, beban per sub-tim, tugas belajar).

## Layanan Kepegawaian
Tab **Layanan Kepegawaian** (ADMIN/PENGELOLA) berisi:
- **Status kedudukan**: Aktif, Purna Tugas (dengan TMT; sejak TMT tidak dihitung di Dashboard, Peta Jabatan, Layanan, dan Tim Kerja), BKO di tempat lain (unit/instansi dan nomor SK), atau Tugas Belajar dengan kategori *meninggalkan tugas* / *tidak meninggalkan tugas*, jangka waktu (mulai–selesai), dan nomor SK tugas belajar. Pengingat untuk tugas belajar yang berakhir ≤ 3 bulan atau sudah lewat.
- **Jabatan & kelas**: nama jabatan (pilihan dari peta jabatan), kelas jabatan, TMT jabatan, dan nomor SK. Kelas yang sama dengan peta tidak disimpan agar tetap mengikuti peta; kelas berbeda ditandai. Hasilnya langsung dipakai di Dashboard dan Peta Jabatan.
- **Kelengkapan data**: daftar periksa per pegawai; klik label (Kedudukan, Jabatan, Pendidikan, Golongan, KGB, Satyalancana) untuk membuka form bagian tersebut saja — penyimpanan parsial, bagian lain tidak tersentuh.
- **Peringatan data impor berubah**: saat menyimpan, data impor saat itu dicatat sebagai pembanding. Bila impor berikutnya memuat nilai berbeda, pegawai ditandai; admin dapat *mengembalikan ke data impor* atau *tetap memakai hasil pemutakhiran*. Jumlahnya ditampilkan setelah impor.
- **Ulang tahun**: pegawai (termasuk non-ASN) yang berulang tahun hari ini, 7 hari ke depan, atau pada bulan tertentu; unduhan Excel tanpa tahun lahir.
- **Pensiun**: TMT pensiun ≤ 12/24 bulan/5 tahun, usulan Pensiun BUP, penanda pegawai yang masih aktif melewati TMT pensiun.
- **Pemutakhiran profil**: pendidikan terakhir, golongan & TMT golongan, TMT KGB terakhir, nomor SK, dan Satyalancana yang sudah diterima. Data disimpan di sheet `PROFIL_LAYANAN` per NIP, diutamakan atas data impor, dan tetap ada setelah impor ulang. Riwayat perubahan dicatat di `RIWAYAT_PROFIL`.
- **KGB**: jatuh tempo 2 tahun sejak TMT KGB terakhir (diperkirakan dari TMT CPNS bila kosong).
- **KP**: nominatif periode 1 April / 1 Oktober.
- **Satyalancana Karya Satya** X/XX/XXX tahun.
- **Usulan & status** (`USULAN_LAYANAN`): Diajukan → Diproses → Selesai/Ditolak.
- **Ekspor nominatif (Excel/PDF)**: data impor + hasil pemutakhiran, pilihan cakupan (semua ASN / panel & filter aktif / yang sudah dimutakhirkan), kelompok kolom, dan urutan. PDF A4 mendatar menandai nilai hasil pemutakhiran dengan *; Excel memuat kolom *Sumber data* dan lembar *Keterangan*.
- Unduh nominatif Excel per panel. Setiap unduhan tercatat di log audit.

- **Data pribadi**: tanggal lahir, alamat, nomor HP, status pernikahan, dan jumlah anak — dari file impor (bila ada kolomnya) atau pemutakhiran. Hanya terlihat oleh ADMIN dan PENGELOLA, tidak pernah oleh PIMPINAN; nomor HP ikut disamarkan untuk PENGELOLA bila penyamaran NIP aktif.

## Cetak laporan
Tombol **PDF** dan **Word** di dashboard menyusun laporan sesuai filter aktif: ringkasan, grafik, dan tabel angka. Peran ADMIN dan PENGELOLA bisa menambahkan daftar nama pensiun dan proyeksi KP. Laporan dibuat di browser, tidak disimpan di server, diberi tanda **RAHASIA**, dan setiap cetak tercatat di log audit (`CETAK_LAPORAN`).

## Format impor
Kolom Daftar Nominatif terdeteksi otomatis, baik format Daftar Nominatif lama maupun format "Data Pegawai Kemendiktisaintek" (nama_pegawai, nip, nama_golongan, nama_jabatan, jenis_jabatan, kelas_jabatan, nama_unor, nama_satker, eselon_1, tgl_lahir, jenis_kelamin, pendidikan, gelar). Format **Database Pegawai Dit. Belmawa** (54 kolom) juga didukung: kolom TMT dibaca sebagai TMT golongan, ESELON dipakai untuk jenjang struktural, dan BUP dari file diutamakan. Kolom nomor HP, alamat, status pernikahan, dan jumlah anak ikut diimpor bila ada. Kolom data pribadi lain (NIK, email, email dinas, nomor darurat, tempat lahir, agama, NPWP, rekening) tetap selalu diblokir dan tidak pernah dikirim ke server. Tanggal lahir, TMT CPNS, dan jenis kelamin diturunkan dari NIP 18 digit. Tambahkan kolom **Pendidikan Terakhir** dan **TMT Golongan** saat ekspor untuk mengaktifkan grafik pendidikan dan proyeksi kenaikan pangkat.
