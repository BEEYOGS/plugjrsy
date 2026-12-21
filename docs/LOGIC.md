# LOGIC.md — Decision Engine Specification: in.torma Jersey Studio v3.0

Dokumen ini adalah cetak biru aturan **IF–THEN (`JIKA → MAKA`)** yang deterministik untuk meningkatkan macro CorelDRAW **in.torma Jersey Studio** dari `v2.0` menuju `v3.0`. Seluruh logika disusun agar aman dipakai pada berbagai model pola jahit sublimasi, tetap kompatibel dengan template `v2.0`, dan siap langsung diimplementasikan oleh developer VBA maupun AI coding agent.

---

## 0. Audit Celah `v2.0` → Target `v3.0`

Berdasarkan audit langsung pada `inTorma_JerseyStudio_v2.bas` (1.102 baris) dan template nyata **Oblong O-Neck Set-In** (referensi rasio panel `input_file_0.png`: badan depan `52,0 × 72,8 cm`, badan belakang `51,9 × 72,8 cm`, lebar total 1 set `157,1 × 72,8 cm`), terdapat 7 celah arsitektur yang wajib diselesaikan di `v3.0`:

| # | Celah di `v2.0` | Dampak Nyata di Produksi | Solusi Arsitektur `v3.0` |
| :--- | :--- | :--- | :--- |
| 1 | Grading men-scale **seluruh grup master** dengan `±2 cm` total | Pada layout 3 kolom `[Depan \| Belakang \| Lengan+Kerah]`, tiap panel dada hanya berubah sekitar `±0,67 cm` per size (`3XL` meleset hingga `~4,0 cm`) | **Grading per-panel** berdasarkan tag `PANEL_*` |
| 2 | Kerah & label ukuran ikut membesar vertikal dan horizontal | Tinggi rib kerah melar tidak wajar; label size leher menjadi terlalu kecil di `XS` atau terlalu besar di `3XL` | Aturan sumbu terkunci (`LOCK_H`, `LOCK_ALL`) per tipe panel |
| 3 | Penanda mikro (`KANAN L`, `KIRI L`, `(L)`, huruf `L` merah di sudut) tidak terpisah dari `TAG_SIZE` | Penanda potong masih tertulis `L` meski pola sudah berubah ke `XL` atau `2XL` | `TAG_MARKER_SIZE` dengan penggantian token presisi |
| 4 | Menghapus hanya 1 objek teks `TAG_*` saat kosong | Jika nama/nomor memakai layer shadow/outline terpisah, objek bayangan tertinggal di punggung | Kontainer pasangan `GRP_NAPUNG` / `GRP_NOPUNG` |
| 5 | `InStr` tanpa prioritas panjang & tanpa cek tipe `cdrTextShape` | Tag baru seperti `TAG_NAMA_LENGAN` rawan tertukar dengan `TAG_NAMA`; objek yang ter-`Ctrl+Q` gagal tanpa peringatan | **Longest-Match-First** + validasi `PF-05` di pre-flight |
| 6 | Baris CSV tidak valid dilewati diam-diam (`GoTo NextLine`) | Operator tidak sadar ada pemain hilang dari cetakan | Laporan reject berisi nomor baris dan alasan gagal |
| 7 | Susunan `Shelf Next-Fit` + 1 set terkunci melebihi roll `155 cm` pada `XL`–`2XL+` | Pada set `[F+B+SL]`, `L` = `148,0 cm`, tetapi `XL` = `153,5 cm` (lewat batas `153 cm` setelah margin) | **Lepas panel + Skyline Bottom-Left** + kontrol `ROT_90` sadar arah serat |

---

## 1. Hierarki Prioritas Aturan (Conflict Resolution)

Jika dua aturan saling bertabrakan dalam satu baris order, mesin **wajib** memutuskan menggunakan urutan prioritas tertinggi (1) ke terendah (8):

1. **Keselamatan File & Batas Roll** — Master asli tidak pernah dimodifikasi; dimensi panel `< 5 cm` diblokir; panel melebihi `rollWidth - 2×gap` tidak pernah diprint keluar batas.
2. **Override Eksplisit per Baris CSV** — Nilai kolom `OVERRIDE_W`, `OVERRIDE_H`, `MODE_TEKS`, atau sentinel `"-" / "NONE" / "KEEP"` menang atas pengaturan global.
3. **Kunci Geometri Panel (`LOCK_ALL`, `LOCK_H`)** — `PANEL_LABEL_SIZE` dan tinggi `PANEL_KERAH` / `PANEL_RIB_MANSET` tidak boleh diubah oleh grading badan.
4. **Kepatuhan Arah Serat Kain (`ROT_90` Policy)** — Aturan default tidak memutar badan `90°`, kecuali operator secara sadar mengaktifkan mode override hemat ekstrem.
5. **Ketersediaan Tag & Fallback Kompatibilitas** — Jika `MODE_TEKS` meminta `NOMOR_KECIL` tetapi kolom kosong, berlaku fallback ke `NOMOR`; jika sentinel `"-"`, teks dihapus.
6. **Validasi Tipe Objek CorelDRAW** — `TAG_*` non-teks (sudah jadi kurva) langsung ditolak di pre-flight atau dilewati dengan flag warning eksplisit (bukan gagal diam-diam).
7. **Auto-Fit & Aspect Ratio Guard** — Nama panjang mengecil proporsional dulu, lalu kompresi lebar terkendali (`tinggi >= 68%`) agar tetap terbaca.
8. **Urutan Layout & Estetika Operator** — Pengurutan size/tinggi, label potong bawah pola, dan penamaan layer output.

---

## 2. Kontrak Tag, Panel & Kompatibilitas Mundur (`v2.0` → `v3.0`)

### A. Tag Panel Pola Jahit (Opsional untuk `v2.0`, Wajib untuk Multi-Panel `v3.0`)

| Nama Tag | Objek yang Ditandai | Perilaku Grading Default | Default `ROT_90` |
| :--- | :--- | :--- | :--- |
| `PANEL_DEPAN` | Badan depan (set-in / raglan / singlet) | `W += d × stepW`, `H += d × stepH` | Tidak |
| `PANEL_BELAKANG` | Badan belakang | `W += d × stepW`, `H += d × stepH` | Tidak |
| `PANEL_LENGAN_KIRI` | Lengan kiri terpisah | `W += d × stepLenganW`, `H += d × stepLenganH` | Opsional |
| `PANEL_LENGAN_KANAN` | Lengan kanan terpisah | `W += d × stepLenganW`, `H += d × stepLenganH` | Opsional |
| `PANEL_LENGAN_SET` | Sepasang lengan kanan-kiri digabung (seperti template `input_file_0.png`) | Skala proporsional per lengan; `H` total mengikuti `2 × stepLenganH` | Opsional |
| `PANEL_KERAH` | Strip rib / bis leher O-neck atau V-neck | `W += d × stepKerahW`, **`H` tetap** | Ya |
| `PANEL_KERAH_POLO` | Daun kerah lipat polo / wangki | `W += d × stepKerahW`, **`H` tetap** | Ya |
| `PANEL_PLACKET` | Lidah kancing polo / wangki | **`W` tetap**, **`H` tetap** (atau `stepH = 0,2 cm` opsional) | Ya |
| `PANEL_RIB_MANSET` | Rib ujung lengan panjang | `W += d × 0,5 cm`, **`H` tetap** | Ya |
| `PANEL_LABEL_SIZE` | Strip bis leher / label size putih (berisi `(L)`) | **`W` tetap**, **`H` tetap** (`LOCK_ALL`) | Ya |
| `PANEL_SAMPING_KIRI` / `PANEL_SAMPING_KANAN` | Panel mesh / sambungan samping | `W += d × stepSampingW`, `H += d × stepH` | Tidak |
| `PANEL_CELANA_DEPAN` / `PANEL_CELANA_BELAKANG` | Pola celana setelan | Track grading celana terpisah dari atasan | Tidak |
| `PANEL_SAKU` | Saku / aksesoris kecil | `LOCK_ALL` | Ya |

### B. Tag Teks Dinamis & Kontainer Pasangan

Urutan pencocokan wajib **Longest-Match-First** (token penuh dipisahkan `_`, spasi, atau `-`) agar tidak terjadi salah deteksi prefix:

1. `TAG_NOMOR_CELANA` — Nomor kecil di celana setelan.
2. `TAG_NOMOR_KECIL_KIRI` / `TAG_NOMOR_KECIL_KANAN` — Nomor lengan/dada sisi spesifik.
3. `TAG_NOMOR_KECIL` — Nomor dada/lengan/celana umum.
4. `TAG_NOMOR` — Nomor punggung besar (`nopung`).
5. `TAG_NAMA_DEPAN` — Nama depan / nama tim variabel.
6. `TAG_NAMA_LENGAN` — Teks nama / inisial di lengan.
7. `TAG_NAMA` — Nama punggung (`napung`).
8. `TAG_MARKER_SIZE` — Teks penanda jahit/potong (mis. `KANAN L`, `KIRI L`, `(L)`, huruf `L` merah sudut pola).
9. `TAG_SIZE` — Teks label ukuran polos (mis. `L`).
10. `TAG_LOGO_STATIS` — Logo sponsor / apparel; tidak diubah isinya, boleh dikunci proporsinya.

**Kontainer Pasangan (Shadow / Double-Stroke Safe):**
- `GRP_NAPUNG` — Bungkus `TAG_NAMA` beserta bayangan/outline terpisah. **JIKA** teks nama dikosongkan, **MAKA** hapus seluruh `GRP_NAPUNG`.
- `GRP_NOPUNG` — Bungkus `TAG_NOMOR` beserta bayangan/outline terpisah.
- `GRP_NOKCL` — Bungkus `TAG_NOMOR_KECIL` beserta bayangannya.
- `GRP_NAMA_DEPAN` — Bungkus `TAG_NAMA_DEPAN` beserta bayangannya.

**Aturan Kompatibilitas Mundur (`v2.0`):**
- **JIKA** di dalam seleksi master **tidak** ditemukan satu pun `PANEL_*`, **MAKA** masuk ke **Fallback Mode `v2.0`** (skala seluruh grup master), **dengan** memunculkan peringatan `PF-11` apabila rasio `lebar master / tinggi master > 1,35` (indikasi kuat template berisi banyak panel berdampingan yang berisiko meleset jika tidak dipisah `PANEL_*`).

---

## 3. Matriks Pre-Flight Inspection (`CekKesiapanMaster`)

| Kode | Kondisi (`JIKA`) | Level | Aksi (`MAKA`) |
| :--- | :--- | :--- | :--- |
| `PF-01` | `ActiveDocument Is Nothing` | `BLOCK` | Hentikan proses; minta operator membuka dokumen `.cdr`. |
| `PF-02` | `ActiveSelectionRange.Count = 0` | `BLOCK` | Hentikan proses; minta operator menyeleksi grup master. |
| `PF-03` | Unit dokumen bukan `cdrCentimeter` | `AUTO-FIX` | Simpan unit lama, ubah sementara ke `cdrCentimeter`, kembalikan di `Cleanup`. |
| `PF-04` | Objek terpilih > 1 dan belum digrup | `WARN` | Konfirmasi buat salinan grup sementara tanpa merusak objek asli. |
| `PF-05` | Ada objek bertag `TAG_*` tetapi `Type <> cdrTextShape` (sudah jadi Curve / Bitmap) | `BLOCK` | Tampilkan nama objek & pesan bahwa teks harus hidup (belum `Ctrl+Q`). |
| `PF-06` | Ada `TAG_*` bertipe `cdrParagraphText` | `WARN` | Sarankan `Ctrl+F8` (convert ke Artistic Text) atau lanjut dengan auto-fit terbatas. |
| `PF-07` | Teks berada di dalam `Text on Path` atau `Envelope` | `WARN` | Nonaktifkan resize tinggi liar; gunakan penyesuaian ukuran font proporsional agar kurva tidak rusak. |
| `PF-08` | Ada teks `TAG_*` di dalam `PowerClip` | `INFO` | Masuk rekursif ke `PowerClip.Shapes`; pastikan batas aman clipping tidak memotong ujung huruf. |
| `PF-09` | Font yang dipakai pada `TAG_*` tidak terpasang di Windows | `WARN` | Peringatkan agar nama tidak meleset lebar akibat substitusi font CorelDRAW. |
| `PF-10` | Terdapat kombinasi `PANEL_DEPAN` + `PANEL_BELAKANG` + `PANEL_LENGAN_*`, tetapi jumlah tag `TAG_NOMOR_KECIL` > 2 atau ada tag duplikat tanpa suffix | `INFO` | Tampilkan peta ringkas jumlah setiap tag agar operator bisa verifikasi sebelum batch. |
| `PF-11` | Tidak ada `PANEL_*` terdeteksi dan rasio `W / H > 1,35` | `WARN` | Peringatkan: *"Template terdeteksi multi-panel berdampingan. Beri tag `PANEL_*` agar step ±2 cm akurat per badan."* |
| `PF-12` | Ukuran hasil grading menghasilkan `W < 5 cm` atau `H < 5 cm` | `BLOCK` | Hentikan batch; tampilkan size penyebab & base size yang bertabrakan. |
| `PF-13` | Selisih `stepW` badan vs `stepW` lengan atau kerah melebihi toleransi jahit (`> 1,5 cm/step` untuk kerah) | `WARN` | Beri catatan potensi selisih sambungan kerung di meja jahit; operator tetap boleh lanjut. |
| `PF-14` | Ukuran `stepW` / `rollWidth` berformat koma Indonesia (mis. `155,5`) | `AUTO-FIX` | Normalisasi lewat `ParseDoubleSafe` sesuai pemisah desimal OS Windows. |

---

## 4. Mesin Aturan Variasi Order (`JIKA → MAKA` Kustomisasi)

### A. Sentinel Nilai Khusus pada CSV / Input Cepat
Parser wajib membedakan **empat** maksud berbeda pada kolom `NAMA`, `NOMOR`, `NOMOR_KECIL`, dan `NAMA_DEPAN`:

| Isi Sel | Makna Logis | Aksi pada Objek `TAG_*` / `GRP_*` |
| :--- | :--- | :--- |
| Kosong (`""`) | Ikuti aturan default / fallback | Mengikuti matriks Bagian 4B di bawah |
| `"-"` atau `"NONE"` atau `"NO"` atau `"KOSONG"` | Sengaja dihilangkan khusus baris ini | Hapus objek `TAG_*` (atau seluruh `GRP_*` pasangannya) |
| `"KEEP"` atau `"*"` | Pertahankan teks contoh di master | Jangan diubah isinya, tetap ikut grading ukuran |
| Teks lain (mis. `"BUDI"`, `"10"`) | Nilai kustom pemain | Ganti isi teks + jalankan Auto-Fit + Center Anchor |

### B. Matriks 14 Skenario Pesanan (Campuran dalam 1 Batch Diizinkan)

| # | Kondisi Order (`JIKA`) | `TAG_NAMA` | `TAG_NOMOR` | `TAG_NOMOR_KECIL` | `TAG_NAMA_DEPAN` | `TAG_SIZE` / `MARKER` |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| 1 | `MODE_TEKS = POLOS` (beda ukuran saja) | Hapus | Hapus | Hapus | Pertahankan jika `"KEEP"`, else hapus | **Update** ke size target |
| 2 | `MODE_TEKS = POLOS_KEEP` (desain identik, hanya beda size) | Pertahankan | Pertahankan | Pertahankan | Pertahankan | **Update** ke size target |
| 3 | Hanya Nopung (`NAMA` kosong, `NOMOR` = `"10"`, `NOKCL` kosong) | Hapus `GRP_NAPUNG` | `"10"` | Fallback `"10"` (jika tag ada) | Hapus / sesuai sel | **Update** |
| 4 | Hanya Nopung besar (`NAMA` kosong, `NOMOR` = `"10"`, `NOKCL` = `"-"`) | Hapus | `"10"` | Hapus `GRP_NOKCL` | Hapus | **Update** |
| 5 | Hanya Napung (`NAMA` = `"BUDI"`, `NOMOR` kosong, `NOKCL` kosong) | `"BUDI"` | Hapus `GRP_NOPUNG` | Hapus `GRP_NOKCL` | Hapus / sesuai sel | **Update** |
| 6 | Full Custom standar (`NAMA` = `"BUDI"`, `NOMOR` = `"10"`, `NOKCL` kosong) | `"BUDI"` | `"10"` | Fallback `"10"` | Hapus / sesuai sel | **Update** |
| 7 | Full Custom beda nomor kecil (`NOMOR` = `"10"`, `NOKCL` = `"1"`) | `"BUDI"` | `"10"` | `"1"` | Sesuai sel | **Update** |
| 8 | Nomor Kecil saja (`NAMA` kosong, `NOMOR` kosong, `NOKCL` = `"7"`) | Hapus | Hapus | `"7"` | Hapus | **Update** |
| 9 | Nomor `"0"` atau `"00"` | Sesuai sel | `"0"` / `"00"` (simpan sebagai String, **bukan** angka agar nol depan tidak hilang!) | `"0"` / `"00"` | Sesuai sel | **Update** |
| 10 | Full Custom + `NAMA_DEPAN` terisi | `"BUDI"` | `"10"` | Fallback `"10"` | Isi `NAMA_DEPAN` | **Update** |
| 11 | `MODE_TEKS = AUTO` (default) & 1 baris tidak punya nama & nomor | Hapus | Hapus | Hapus | Hapus | **Update** |
| 12 | `QTY > 1` dengan `NOMOR` unik kosong (mis. baju panitia polos) | Sesuai sel | Sesuai sel | Sesuai sel | Sesuai sel | **Update** × `QTY` |
| 13 | `QTY > 1` atau ≥ 2 baris memakai `NOMOR` yang sama dalam 1 tim | Lanjut setelah dialog `WARN` (*"Nomor #10 muncul 2 kali — tim panitia/komunitas atau salah ketik?"*) | Tetap terisi | Tetap terisi | Sesuai sel | **Update** |
| 14 | Kolom `VARIAN` terisi (mis. `KIPER`, `PANJANG`) | **Pilih master** `MASTER_<VARIAN>_<BASE>` jika tersedia; **JIKA** tidak ada, hentikan baris & laporkan di reject log | Sama | Sama | Sama | **Update** |

**Aturan Penting Posisi Kosong:**
- **JIKA** `MODE_TEKS` = Hanya Napung (`NOMOR` dihapus), **MAKA** opsi opsional `geser_napung_ke_tengah = False` (default tetap di posisi bahu agar proporsional seperti jersey asli; operator bisa centang jika ingin digeser sedikit ke bawah).
- **JIKA** `NAMA` kosong dan `NOMOR` = `"10"` (hanya nopung), **MAKA** posisi `TAG_NOMOR` tetap di koordinat master (tidak otomatis dibesarkan paksa agar tidak melewati garis pola).

### C. Aturan `OVERRIDE_SIZE` / Ukuran Campuran per Pemain
- **JIKA** kolom `SIZE` berisi format standar (`L`, `2XL`, `XXL`) → normalisasi (`XXL → 2XL`), grading penuh.
- **JIKA** kolom `SIZE` berisi kode kombinasi (contoh: `L+3P` artinya lebar `L`, tinggi badan `+3 cm`) → parse `base = L`, `extraH = +3 cm`.
- **JIKA** kolom `OVERRIDE_W` dan/atau `OVERRIDE_H` terisi angka (contoh: `54` / `78`) → timpa dimensi target `PANEL_DEPAN` dan `PANEL_BELAKANG`; `PANEL_LENGAN` & `PANEL_KERAH` tetap mengikuti `SIZE` dasar kecuali dikustomisasi.

---

## 5. Mesin Grading Multi-Model Pola Jahit

### A. Pemisahan Jalur Dewasa vs Anak (Wajib Terpisah)
**DILARANG** mencampur delta ukuran anak dan dewasa secara linear dalam 1 skala.
- **Jalur Dewasa (`ADULT`):** `XXS(-4), XS(-3), S(-2), M(-1), L(0), XL(+1), 2XL(+2), 3XL(+3), 4XL(+4), 5XL(+5), 6XL(+6)`
- **Jalur Anak (`KIDS`):** `K2(-3), K4(-2), K6(-1), K8(0), K10(+1), K12(+2)` — atau alias `ANAK_S`, `ANAK_M`, `ANAK_L`, `ANAK_XL`.
- **JIKA** 1 order berisi pemain dewasa **dan** anak sekaligus:
  - **JIKA** tersedia `MASTER_ANAK_<BASE>`, pakai master anak untuk baris `K*`.
  - **JIKA** hanya tersedia master dewasa `MASTER_L`, terapkan tabel dimensi anak eksplisit (default `K8 = 38 × 52 cm`, `stepW = 2 cm`, `stepH = 3 cm`) sambil memberi `WARN` agar operator memeriksa ulang proporsi kerung leher & logo dada.

### B. Tabel Grading per Model Jersey (Base `L` Dewasa)

| Model Jersey | Badan Depan/Belakang | Lengan | Kerah / Placket | Panel Tambahan | Catatan Penting |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **1. Oblong O-Neck Set-In** (template `input_file_0.png`) | `W ± 2,0`, `H ± 2,0` | `W ± 1,5`, `H ± 1,0` | `PANEL_KERAH`: `W ± 1,0`, **`H` tetap** | `PANEL_LABEL_SIZE`: **`LOCK_ALL`** | Update `KANAN L`/`KIRI L` & `(L)` |
| **2. Oblong V-Neck / Kerah Silang** | `W ± 2,0`, `H ± 2,0` | `W ± 1,5`, `H ± 1,0` | `W ± 1,0`, **`H` tetap** | Tambah catatan overlap jahit V | Jangan ubah sudut lancip V via non-uniform stretch ekstrem |
| **3. Raglan (Pendek / Panjang)** | `W ± 2,0`, `H ± 2,0` | Pendek: `W ± 1,5, H ± 1,0`; Panjang: `W ± 1,5, H ± 2,0` | `W ± 1,0`, **`H` tetap** | — | Pertahankan kemiringan sambungan bahu saat membagi skala |
| **4. Set-In + Panel Samping** | `W ± 1,5`, `H ± 2,0` | `W ± 1,5`, `H ± 1,0` | `W ± 1,0`, **`H` tetap** | `PANEL_SAMPING_*`: `W ± 0,25` (total lingkar tetap `±2,0`!), `H ± 2,0` | Cegah badan melebar ganda |
| **5. Polo / Wangki** | `W ± 2,0`, `H ± 2,0` | `W ± 1,5`, `H ± 1,0` | `PANEL_KERAH_POLO`: `W ± 1,0, H tetap`; `PANEL_PLACKET`: **`LOCK_ALL`** | `PANEL_RIB_MANSET`: `W ± 0,5, H tetap` | Tinggi belahan kancing tetap |
| **6. Singlet / Basket** | `W ± 2,0`, `H ± 2,0` | Tidak ada (skip tanpa error) | Rib lingkar leher/ketiak `LOCK_H` | — | Persempit batas `maxNamePct` ke `58%` agar tidak memotong kerung ketiak |
| **7. Lengan Panjang + Manset** | `W ± 2,0`, `H ± 2,0` | `W ± 1,5`, **`H ± 2,0`** | `PANEL_KERAH`: `W ± 1,0, H tetap` | `PANEL_RIB_MANSET`: `W ± 0,5, H tetap` | Beri opsi batas tinggi lengan maksimal |
| **8. Setelan Atasan + Celana** | Atasan ikut model 1–7 | Atasan ikut model 1–7 | Atasan ikut model 1–7 | `PANEL_CELANA_*`: `W ± 1,5`, `H ± 1,5` (terpisah dari atasan) | Sinkronkan `TAG_NOMOR_CELANA` ke `NOMOR_KECIL` / `NOMOR` |

### C. Tabel Dimensi Terverifikasi — Oblong O-Neck Set-In (Base `L`)

Rumus keliling bukaan kerah O-neck (aproksimasi elips Ramanujan dengan bukaan dasar `L`: lebar `18 cm`, turun depan `9 cm`, turun belakang `2,5 cm`; kenaikan `+0,5 cm` lebar, `+0,25 cm` turun depan, `+0,1 cm` turun belakang per size):

| Size | Delta | Badan `W × H` (cm) | Lengan `W × H` (cm) | Kerah Rib (`88%+2 cm`) | Kerah Bis (`100%+2 cm`) | Label Size | Lebar `F+B+SL (0°)` | Lebar `F+B+SL (90°)` |
| :--- | ---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| `XXS` | `-4` | `44,0 × 64,0` | `36,0 × 21,0` | — | — | `24,0 × 3,5` | `126,0 cm` | `111,0 cm` |
| `XS` | `-3` | `46,0 × 66,0` | `37,5 × 22,0` | `40,5 cm` | `45,7 cm` | `24,0 × 3,5` | `131,5 cm` | `116,0 cm` |
| `S` | `-2` | `48,0 × 68,0` | `39,0 × 23,0` | `41,7 cm` | `47,1 cm` | `24,0 × 3,5` | `137,0 cm` | `121,0 cm` |
| `M` | `-1` | `50,0 × 70,0` | `40,5 × 24,0` | `42,9 cm` | `48,5 cm` | `24,0 × 3,5` | `142,5 cm` | `126,0 cm` |
| `L` | `0` | `52,0 × 72,0` | `42,0 × 25,0` | `44,1 cm` | `49,8 cm` | `24,0 × 3,5` | `148,0 cm` | `131,0 cm` |
| `XL` | `+1` | `54,0 × 74,0` | `43,5 × 26,0` | `45,3 cm` | `51,2 cm` | `24,0 × 3,5` | **`153,5 cm` (>153!)** | **`136,0 cm` (aman)** |
| `2XL` | `+2` | `56,0 × 76,0` | `45,0 × 27,0` | `46,5 cm` | `52,5 cm` | `24,0 × 3,5` | **`159,0 cm` (>153!)** | **`141,0 cm` (aman)** |
| `3XL` | `+3` | `58,0 × 78,0` | `46,5 × 28,0` | `47,7 cm` | `53,9 cm` | `24,0 × 3,5` | **`164,5 cm` (>153!)** | **`146,0 cm` (aman)** |
| `4XL` | `+4` | `60,0 × 80,0` | `48,0 × 29,0` | — | — | `24,0 × 3,5` | **`170,0 cm` (>153!)** | **`151,0 cm` (aman)** |
| `5XL` | `+5` | `62,0 × 82,0` | `49,5 × 30,0` | — | — | `24,0 × 3,5` | **`175,5 cm` (>153!)** | **`156,0 cm` (>153!)** |
| `6XL` | `+6` | `64,0 × 84,0` | `51,0 × 31,0` | — | — | `24,0 × 3,5` | **`181,0 cm` (>153!)** | **`161,0 cm` (>153!)** |

*Catatan:* Ambang `153,0 cm` berasal dari lebar roll efektif `155 cm` dikurangi margin kiri `1 cm` dan kanan `1 cm`. Untuk model `input_file_0.png` dengan `KANAN` + `KIRI` ditumpuk vertikal (`~52,5 × 25,7 cm`), 1 baris `F + B + Lengan` sudah tembus `153 cm` sejak ukuran `L`, sehingga lepas panel wajib menjadi mode utama produksi.

---

## 6. Aturan Tipografi, Auto-Fit & Penanda Pola

1. **Algoritma Auto-Fit Nama 3 Tingkat (`TAG_NAMA`, default `maxNamePct = 65%` dari `PANEL_BELAKANG.W`):**
   - **JIKA** `rawW <= maxW` → **TETAP** (pertahankan ukuran font asli, hanya center anchor horizontal ke `origCX`).
   - **JIKA** `rawW > maxW` dan `ratio = maxW / rawW >= 0,68` → **`PROPORTIONAL_SCALE`** (`W = maxW`, `H = origH × ratio`).
   - **JIKA** `ratio < 0,68` (nama sangat panjang, mis. `24` karakter) → **`CONDENSED_HYBRID`** (`W = maxW`, `H = origH × 0,68`, aktifkan warning di log agar operator bisa menyingkat nama jika rasio horizontal `< 0,40`).
   - *Contoh terverifikasi (Base `L`, `maxW = 33,8 cm`, tinggi awal `7,0 cm`):*
     - `"PEMULA"` (`22,0 cm`) → `22,0 × 7,0 cm` (`TETAP`)
     - `"MUHAMMAD RIZKY"` (`49,0 cm`) → `33,8 × 4,8 cm` (`ratio = 0,69`, `PROPORTIONAL_SCALE`)
     - `"M. ABDURRAHMAN AL-FARIZI"` (`78,0 cm`) → `33,8 × 4,8 cm` (`ratio = 0,43`, `CONDENSED_HYBRID`)
2. **Aturan Nomor Punggung (`TAG_NOMOR`, default `maxNumPct = 58%` dari `PANEL_BELAKANG.W`):**
   - Simpan selalu sebagai teks (`String`) agar `"00"`, `"01"`, `"07"` tidak berubah menjadi `"0"`, `"1"`, `"7"`.
   - **JIKA** digit berubah dari 2 digit (`"10"`) ke 1 digit (`"1"`), tetap kunci tinggi font (`origH`), hanya pusatkan ke `origCX, origCY`.
   - **JIKA** 3 digit (`"100"`) melebihi `maxNumW`, kecilkan proporsional sampai muat `maxNumW`.
   - Untuk nomor dada/lengan (`TAG_NOMOR_KECIL`), batas default `0,45 × maxNumW`.
3. **Aturan Penggantian `TAG_MARKER_SIZE`:**
   - Ganti **hanya token ukuran terakhir atau di dalam kurung** menggunakan regex/token batas kata — contoh:
     - `"KANAN L"` → `"KANAN XL"` (kata `"KANAN"` utuh)
     - `"KIRI L"` → `"KIRI XL"`
     - `"(L)"` → `"(XL)"`
     - `"L"` → `"XL"`
   - Jangan pernah memakai `Replace(txt, "L", targetSize)` mentah karena akan merusak kata `"XL"`, `"LENGAN"`, atau `"BELAKANG"`.
4. **Aturan `ScaleWithObject` Outline:**
   - **JIKA** objek berada di dalam `PANEL_*` → set `Outline.ScaleWithObject = True` sebelum resize.
   - **JIKA** objek adalah `ROLL_GUIDE_FRAME` atau teks info operator → `Width` tetap `0,05 cm`, tidak ikut grading.
5. **Aturan Label Info Operator:**
   - Label kecil (mis. `XL | #10 | BUDI (54×74cm)`) ditempel di luar kontur kain (di bawah `BottomY - 0,75 cm`, atau di dalam sudut kosong seam allowance jika operator memilih mode hemat ruang) agar **tidak** menambah tinggi bounding box secara sia-sia saat nesting `180°`.

---

## 7. Mesin Nesting Roll Sublimasi & Arah Serat

### A. 3 Mode Penyusunan
1. **`MODE_URUT_SIZE`** — Urut `XXS → 6XL` (lalu nomor punggung naik) per jenis panel atau per pemain. Paling cepat untuk sortir potong & packing.
2. **`MODE_HEMAT_BAHAN`** — Seluruh panel dilepas ke antrean persegi panjang lalu disusun dengan algoritma **Skyline Bottom-Left** (urut tinggi menurun).
3. **`MODE_SET_RINGKAS`** — Grup 1 pemain dikunci berdampingan **hanya jika** `lebar set <= rollWidth - 2×gap`. **JIKA** ada 1 ukuran saja yang melewati batas roll, sistem otomatis memecah set tersebut ke mode lepas panel (bukan membiarkan keluar batas kertas).

### B. Kebijakan Rotasi (`ROT_0` / `ROT_180` / `ROT_90`)
- **`ROT_180` (aman semua panel polos/bernomor):** Pola tetap searah serat lusi/pakan kain. Boleh diaktifkan untuk menghemat ruang bahu-ketemu-bawah.
- **`ROT_90` (sangat hemat, tetapi mengubah arah serat & lintasan printhead):**
  - Default `PANEL_DEPAN`, `PANEL_BELAKANG`, `PANEL_SAMPING_*`, `PANEL_CELANA_*` = **`False`** (menjaga keseragaman warna & daya melar kain).
  - Default `PANEL_KERAH`, `PANEL_KERAH_POLO`, `PANEL_LABEL_SIZE`, `PANEL_RIB_MANSET` = **`True`**.
  - `PANEL_LENGAN_*` = **Tanya / Toggle** (mengaktifkan `ROT_90` pada lengan menurunkan kebutuhan roll drastis saat `XL`–`4XL`).
  - Opsi `"Mode Irit Ekstrem"` mengizinkan `ROT_90` pada seluruh panel dengan `WARN` tegas ke operator.

### C. Perbandingan Uji Simulasi Nyata (`roll = 155 cm`, `gap = 1,0 cm`)

Hasil pengujian komputasi pada Base `L` (`52 × 72 cm`, lengan `42 × 25 cm`, kerah `46 × 6 cm`, label `24 × 3,5 cm`):

| Skenario Order | Total Luas Bersih | Locked-Set Shelf | Loose FFDH (0°) | Skyline BL (0°) | Skyline BL (Kerah/Lbl 90°) | Skyline BL (Semua 90°) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| 10 pcs (`2S, 3M, 3L, 1XL, 1 2XL`) | `9,71 m²` | Overflow `5/10` set! | `8,04 m` (`78,0%`) | `8,15 m` (`76,9%`) | `7,88 m` (`79,5%`) | **`7,12 m` (`88,1%`)** |
| 12 pcs (semua `L`) | `11,95 m²` | Overflow `12/12` set! | `10,18 m` (`75,7%`) | `9,14 m` (`84,4%`) | `8,77 m` (`87,9%`) | **`8,45 m` (`91,3%`)** |
| 5 pcs jumbo (`2×2XL, 2×3XL, 1×4XL`) | `5,96 m²` | Overflow `5/5` set! | `5,23 m` (`73,5%`) | `5,17 m` (`74,3%`) | `5,08 m` (`75,6%`) | **`4,41 m` (`87,1%`)** |

*Temuan penting:* Mode **Locked-Set** memicu overflow keluar batas roll `155 cm` pada mayoritas ukuran jika pola `[F+B+SL]` dijejerkan mendatar. **Skyline Bottom-Left** bebas overflow dan konsisten unggul; opsi **Split Batch per Panjang Maksimal** (mis. potong tiap `5 m` atau `10 m` ke page baru CorelDRAW) disarankan agar file RIP/export TIFF/PDF tetap ringan.

### D. Kandidat Rata Kanan & Planner 1 Ukuran (v3.1)

- **Kandidat rata kanan ("mentok kanan")**: saat menempatkan panel, Skyline tidak hanya mencoba tepi kiri setiap segmen, tetapi juga posisi rata kanan segmen (`segmen.X1 - lebar panel`). Kandidat dengan `topY` terendah tetap dipilih, jadi ruang sisa di ujung kanan roll ikut terpakai tanpa mengubah aturan rotasi/serat. Berlaku di engine VBA (`PackSkylineBL`) dan mirror JS-nya.
- **Planner 1 ukuran**: input cepat `SIZE:QTY` (contoh `M:10`) menghitung panel per pcs, kebutuhan meter untuk qty tersebut, dan kapasitas maksimum pcs pada panjang roll tersedia. Kapasitas dicari dengan binary search terhadap hasil packing yang sama, bukan perkiraan luas. Di VBA, sumber data mode 3 (`LoadOrdersFromSizeQty_V3`) sudah menerima format ini; bridge kini bisa mengirimkannya langsung tanpa file CSV.

---

## 8. Aturan Parsing CSV `v3.0`, Karakter Khusus & Keamanan Rollback

### A. Header & Sinonim yang Diterima
- **Wajib:** `SIZE` (sinonim: `UKURAN`, `SZ`)
- **Standar `v2.0` (tetap didukung):** `NAMA` (`NAPUNG`, `NAMA_PUNGGUNG`), `NOMOR` (`NOPUNG`, `NO_PUNGGUNG`), `NOMOR_KECIL` (`NOKCL`, `NO_DADA`, `NO_KECIL`), `NAMA_DEPAN`, `QTY` (`JUMLAH`)
- **Ekstensi `v3.0` (opsional):** `VARIAN` (`TIPE`, `MODEL`), `MODE_TEKS` (`POLOS`, `POLOS_KEEP`, `AUTO`, `NOPUNG_ONLY`, `NAPUNG_ONLY`, `FULL`), `OVERRIDE_W`, `OVERRIDE_H`, `CATATAN`

### B. Penanganan Anomali Data CSV
- **JIKA** ada UTF-8 BOM (`0xEF 0xBB 0xBF`) → strip otomatis dari baris pertama.
- **JIKA** delimiter `;`, `,`, atau `Tab` → auto-deteksi dari baris header terbanyak.
- **JIKA** ada spasi ganda/ujung (`"  budI  "`) → rapikan `Trim`, hapus spasi ganda, uppercase untuk teks nama.
- **JIKA** nilai `SIZE` tidak dikenal → **jangan** buang diam-diam; catat ke `rejectLog` (nomor baris + isi mentah) dan tampilkan ringkasan di akhir proses (kecuali 0 baris valid → `BLOCK`).
- **JIKA** `QTY` kosong / `< 1` → default `1`; jika `> 200` → minta konfirmasi atau clamp di `200` agar CorelDRAW tidak hang.
- **JIKA** nama memuat apostrof/titik/tanda hubung (`O'NEIL`, `M. RIZKY`, `AL-FARIZI`) → pertahankan pada teks jersey, tetapi bersihkan karakter ilegal pada `Shape.Name` di Object Manager.

### C. Keamanan Transaksi CorelDRAW (`Undo` & Rollback)
- Seluruh proses dibungkus `BeginCommandGroup` → **1× `Ctrl + Z`** mengembalikan dokumen seperti semula.
- Blok `Cleanup` **selalu** dijalankan lewat `ErrHandler` maupun `Exit Sub` normal untuk memulihkan `doc.Unit`, `doc.ReferencePoint`, `Optimization = False`, `EventsEnabled = True`, dan `ActiveWindow.Refresh`.
- Hapus grup sementara `masterOrig` bila dibuat dari multi-seleksi; output selalu berada di layer baru `inTorma_Output_YYYYMMDD_HHMMSS` (atau multi-page bila split batch aktif).
- Setiap error runtime mencatat `Err.Number`, `Err.Description`, dan indeks item terakhir yang sedang diproses agar mudah dilacak.

---

## 9. Pseudocode Pipeline Inti (`AutoJerseyStudio v3.0`)

```text
FUNCTION RunAutoJerseyStudioV3():
    1. Snapshot state CorelDRAW (Unit, ReferencePoint, ActiveLayer, Optimization, Events)
    2. Jalankan PreFlightInspector(ActiveSelectionRange):
         - Kumpulkan daftar PANEL_*, TAG_*, GRP_*, varian master
         - JIKA ada status BLOCK -> tampilkan daftar error -> ABORT & RestoreState
         - JIKA ada status WARN  -> tampilkan ringkasan + konfirmasi lanjut
    3. Tentukan ModeTemplate:
         - MULTI_PANEL jika ditemukan >= 1 PANEL_*
         - FALLBACK_WHOLE_GROUP jika tidak ada PANEL_*
    4. Baca sumber order (CSV / Inline / Size-Qty):
         - Normalisasi header, sentinel ("-", "KEEP", ""), size (ADULT vs KIDS)
         - Kumpulkan validItems[] dan rejectLog[]
         - JIKA validItems kosong -> tampilkan rejectLog -> ABORT
         - Cek duplikat nomor punggung -> WARN jika terdeteksi
    5. Untuk setiap item dalam validItems:
         - Pilih master sesuai item.VARIAN (default master terpilih)
         - Hitung targetW/targetH per PANEL_* berdasarkan track ADULT/KIDS & OVERRIDE_*
         - Duplikat master ke outLayer/workingArea (master asli tidak disentuh)
         - Aktifkan ScaleWithObject = True untuk outline vektor di dalam panel
         - Terapkan grading per-panel & validasi tidak ada W/H < 5 cm
         - Jalankan ApplyTextRules(MODE_TEKS, sentinel, Fallback NOMOR->NOKCL, Auto-Fit 3 tingkat)
         - Jalankan UpdateMarkerSize(TAG_MARKER_SIZE & TAG_SIZE)
         - Jika opsi label operator aktif: simpan info sebagai teks metadata terpisah
         - Dorong panel (atau set) ke antrean nesting sesuai mode layout
    6. Jalankan NestingEngine(mode, rollWidth, gap, rotPolicy):
         - Pisahkan ke beberapa halaman jika opsi split panjang batch aktif
         - Tolak / tandai EXCEEDS_ROLL jika ada panel > rollWidth - 2*gap
         - Gambar ROLL_GUIDE_FRAME & ROLL_SUMMARY_TEXT (total pcs, panjang cm/m, % efisiensi, count reject)
    7. Tutup CommandGroup, pulihkan state CorelDRAW, tampilkan laporan akhir & isi rejectLog
```

---

## 10. Checklist 25 Skenario Uji (`Test Cases`) Sebelum Rilis `v3.0`

| ID | Skenario Uji | Ekspektasi Lulus |
| :--- | :--- | :--- |
| `TC-01` | Template `input_file_0.png` (base `L`), order `S, M, L, XL, 2XL` | Badan berubah tepat `±2,0 cm/size` (bukan `±0,67 cm`) |
| `TC-02` | `PANEL_KERAH` digrading dari `S` ke `3XL` | Panjang berubah `+1,0 cm/size`, **tinggi tetap persis** |
| `TC-03` | `PANEL_LABEL_SIZE` berisi `(L)` digrading ke `XS` dan `3XL` | Dimensi fisik strip tetap, teks berubah `(XS)` dan `(3XL)` |
| `TC-04` | Marker `KANAN L` dan `KIRI L` digrading ke `XL` | Menjadi `KANAN XL` dan `KIRI XL` tanpa merusak huruf `L` di kata lain |
| `TC-05` | Order `POLOS` (beda ukuran saja) | Semua `GRP_NAPUNG`, `GRP_NOPUNG`, `GRP_NOKCL` terhapus, `TAG_SIZE` berubah |
| `TC-06` | Order `POLOS_KEEP` | Teks contoh tetap ada, hanya ukuran dan `TAG_SIZE` berubah |
| `TC-07` | Order hanya nopung (`NAMA` kosong, `NOMOR="10"`, `NOKCL` kosong) | `GRP_NAPUNG` terhapus (termasuk bayangan), `TAG_NOMOR="10"`, `TAG_NOMOR_KECIL="10"` |
| `TC-08` | Order hanya nopung besar (`NOKCL="-"`) | `GRP_NAPUNG` dan `GRP_NOKCL` terhapus, `TAG_NOMOR="10"` |
| `TC-09` | Order hanya napung (`NAMA="BUDI"`, `NOMOR` kosong) | `GRP_NOPUNG` & `GRP_NOKCL` terhapus, `TAG_NAMA="BUDI"` |
| `TC-10` | Order campuran 1 CSV: polos + nopung saja + napung saja + full custom | Setiap baju mematuhi aturan barisnya masing-masing |
| `TC-11` | Nomor dengan nol depan (`"00"`, `"07"`) | Tercetak `"00"` dan `"07"`, bukan `"0"` / `"7"` |
| `TC-12` | Nomor 1 digit (`"1"`) vs 3 digit (`"100"`) | `"1"` tetap tinggi normal di tengah; `"100"` mengecil rapi sesuai `maxNumW` |
| `TC-13` | Nama 24 karakter (`"M. ABDURRAHMAN AL-FARIZI"`) | Terpicu `CONDENSED_HYBRID`, tinggi minimal `68%`, terpusat di punggung |
| `TC-14` | Nama berkarakter khusus (`"O'NEIL"`, `"AL-FARIZI"`) | Teks tercetak utuh; nama objek di Object Manager aman |
| `TC-15` | `TAG_NAMA` tidak sengaja sudah di-`Ctrl+Q` (Curve) | `PF-05` memblokir proses dan menyebut objek bermasalah |
| `TC-16` | `TAG_NAMA` bertipe Paragraph Text | `PF-06` memperingatkan sebelum proses |
| `TC-17` | `TAG_NOMOR` berada di dalam nested Group + PowerClip | Terdeteksi dan terganti akurat |
| `TC-18` | Duplikat nomor `"10"` pada 2 pemain berbeda | Peringatan duplikat muncul sebelum generate |
| `TC-19` | CSV UTF-8 BOM, delimiter `;`, ada 1 baris size typo (`"XXXLX"`) | Baris valid terproses, baris salah muncul di `rejectLog` (tidak hilang diam-diam) |
| `TC-20` | Angka input memakai koma regional Windows ID (`155,5` dan `1,5`) | Terbaca sebagai `155.5` dan `1.5` |
| `TC-21` | Order `10 pcs` (`2S..1 2XL`) di roll `155 cm`, `gap=1 cm`, `ROT_90` lengan ON | Tidak ada panel keluar dari `ROLL_GUIDE_FRAME`; efisiensi dihitung akurat (`<= 100%`) |
| `TC-22` | Order `XL`–`4XL` dengan `MODE_SET_RINGKAS` | Sistem otomatis memecah set yang melebihi `153 cm` ke lepas panel |
| `TC-23` | Baris memakai `OVERRIDE_W=54, OVERRIDE_H=78` (tubuh tinggi) | Badan depan/belakang akurat `54×78 cm` walau label size `L` |
| `TC-24` | Order campuran Dewasa (`L`) + Anak (`K8`) | Jalur delta tidak tercampur; `WARN` muncul jika master anak tidak tersedia |
| `TC-25` | Tekan `Ctrl+Z` 1 kali setelah batch selesai | Seluruh output & layer baru hilang bersih; master asli dan unit dokumen utuh |

---

## 11. Roadmap Implementasi Bertahap (`v2.0` → `v3.0`)

- **Fase P0 — Stabilitas & Keamanan (Wajib Lebih Dulu):** Longest-Match tag parser, `PF-05` blokir non-teks, `rejectLog` CSV, sentinel `"-" / "KEEP"`, dukungan `GRP_NAPUNG / GRP_NOPUNG`, dan `TAG_MARKER_SIZE`.
- **Fase P1 — Multi-Panel & Smart Nesting:** Parser `PANEL_*`, per-panel grading (O-neck, V-neck, raglan, samping, polo, singlet, lengan panjang, celana), pemisahan jalur Dewasa/Anak, dan engine `Skyline Bottom-Left` dengan kebijakan `ROT_90` sadar arah serat.
- **Fase P2 — Ergonomi Produksi:** Multi-varian master dalam 1 dokumen (`VARIAN`), `OVERRIDE_W/H`, split batch per panjang meter RIP, ekspor ringkasan CSV/TXT laporan produksi, dan sinkronisasi penuh dengan simulator web `in.torma Jersey Studio`.
