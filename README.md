# in.torma Jersey Studio v3.1 (FINAL)

Otomasi grading pola jahit multi-panel, auto-fit nama/nomor punggung, validasi CSV ramah Excel Indonesia (`;`), dan nesting roll Skyline Bottom-Left untuk **CorelDRAW** — lengkap dengan **Local Desktop COM Bridge** dan **Web Portal Next.js (Vercel-ready)**.

## Struktur Repositori

```text
plugjrsy/
├── src/
│   ├── vba/
│   │   └── inTorma_JerseyStudio_v3.bas      # Macro CorelDRAW VBA v3.1 (12 Entry Point + Bridge)
│   ├── desktop-bridge/
│   │   ├── inTorma_Bridge.ps1               # HTTP Server lokal 127.0.0.1:47890 -> CorelDRAW COM
│   │   ├── Install_Macro.ps1                # Installer helper file .bas
│   │   └── Start_inTorma_Studio.bat         # Launcher 1-klik Desktop Bridge + UI
│   └── docker-ui/                           # UI lokal v3.1 (design system in.torma + font Geist offline)
├── web/                                     # Portal Next.js 16 App Router (Deploy ke Vercel)
│   ├── app/                                 # Landing unduh/tutorial, /tutorial, /studio
│   ├── components/                          # Design system in.torma (header, footer, studio)
│   └── public/
│       ├── brand/                           # Logo & ikon resmi in.torma
│       └── downloads/
│           ├── inTorma-JerseyStudio-v3.1-Plugin.zip
│           └── template_order_jersey_v3.csv
├── scripts/
│   ├── validate_vba.py                      # Validator struktural VBA (ASCII, CRLF, block balance)
│   └── build_plugin_zip.py                  # Build ulang paket plugin (nama file unduhan tetap)
├── samples/
│   └── template_order_jersey_v3.csv         # Contoh order CSV delimiter titik koma (;)
├── docs/
│   ├── LOGIC.md                             # Dokumentasi aturan grading, nesting & tag
│   └── README_INSTALL.txt                   # Panduan instalasi pengguna
└── .github/workflows/validate.yml           # CI otomatis VBA validator + Next.js build
```

## Yang Baru di v3.1 FINAL

- **Core Pipeline Refactor**: `ExecutePipelineCore()` digunakan bersama oleh GUI interaktif (`AutoJerseyStudio`) dan 6 endpoint Desktop Bridge (`BridgeRunFromConfig`, `BridgeApplyTag`, `BridgePreFlight`, `BridgeExportCSV`, `BridgeAutoSusun`, `BridgeUndo`).
- **3 Strategi Nesting Lengkap**: `Skyline Bottom-Left`, `Urut Size`, dan `Set Ringkas` (1 set jersey utuh per baris dengan fallback otomatis jika melebihi lebar roll).
- **Split Batch RIP**: `PackWithBatchSplit()` otomatis membagi halaman panduan potong berdasarkan batas meter panjang roll.
- **Undo Aman**: `UndoLastCommandGroup()` & `BridgeUndo()` membatalkan 1 kali eksekusi penuh dalam satu CommandGroup.
- **Perbaikan Bug Bridge**: Fix interpolasi PowerShell `${macroName}:` di `inTorma_Bridge.ps1` + launcher `Start_inTorma_Studio.bat`.
- **Engine v3.1+**: Skyline kini mencoba kandidat **rata kanan** tiap segmen roll (bukan hanya tepi kiri) di VBA & mirror JS; planner **1 ukuran berapa banyak** menghitung panel/pcs, kebutuhan meter, dan kapasitas pcs per panjang roll lewat binary search ke simulasi packing.
- **Web Portal Lengkap (`web/`)**: Landing unduh + tutorial instalasi, halaman `/studio` dengan validator CSV, simulator grading & nesting SVG real-time, cheat sheet `TAG_*`/`PANEL_*` dengan tombol salin, dan unduhan langsung plugin v3.1. Desain mengikuti design system in.torma (Geist, zinc + aksen jingga, mode terang/gelap).

## Build Ulang Paket Plugin

```bash
python scripts/build_plugin_zip.py
```

Menghasilkan ulang `web/public/downloads/inTorma-JerseyStudio-v3.1-Plugin.zip` dari sumber repo. Nama file tidak berubah karena sudah dipakai di tutorial.

## Validasi Lokal

```bash
python scripts/validate_vba.py src/vba/inTorma_JerseyStudio_v3.bas
```

## Deploy ke Vercel

1. Hubungkan repositori `BEEYOGS/plugjrsy` ke Vercel.
2. Pada pengaturan project Vercel:
   - **Root Directory**: `web`
   - **Framework Preset**: `Next.js`
   - **Build Command**: `npm run build`
   - **Install Command**: `npm install`
3. Deploy — portal aktif beserta unduhan `/downloads/inTorma-JerseyStudio-v3.1-Plugin.zip` dan `/downloads/template_order_jersey_v3.csv`.
