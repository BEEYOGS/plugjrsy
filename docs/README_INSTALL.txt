in.torma Jersey Studio v3.1 - Panduan Instalasi Cepat
======================================================

Isi Paket Standalone:
- src/vba/inTorma_JerseyStudio_v3.bas        : Macro CorelDRAW v3.1 (12 Entry Point + Bridge)
- src/desktop-bridge/inTorma_Bridge.ps1      : Server HTTP lokal COM Bridge (127.0.0.1:47890)
- src/desktop-bridge/Install_Macro.ps1       : Auto-copy file .bas ke folder GMS / Desktop
- src/desktop-bridge/Start_inTorma_Studio.bat: Launcher 1-klik UI lokal + CorelDRAW Bridge
- src/docker-ui/                             : UI lokal v3.1 (design system in.torma, font Geist offline)
- samples/template_order_jersey_v3.csv       : Template CSV order ramah Excel Indonesia (;)
- docs/LOGIC.md                              : Dokumentasi logika grading, nesting & tag

CARA 1: PAKAI MACRO CORELDRAW LANGSUNG (OFFLINE)
1. Buka CorelDRAW -> tekan Alt + F11 (VBA Editor).
2. Klik kanan "GlobalMacros" -> Import File -> pilih src/vba/inTorma_JerseyStudio_v3.bas.
3. Tekan Ctrl + S, lalu tutup VBA Editor.
4. Untuk tombol cepat: Tools -> Options -> Customization -> Commands -> Macros ->
   tarik "inTormaJerseyStudio.AutoJerseyStudio" (dan macro lain) ke toolbar.
5. Seleksi grup MASTER jersey di canvas, lalu jalankan AutoJerseyStudio.

CARA 2: PAKAI UI LOKAL + BRIDGE (RECOMMENDED)
1. Pastikan macro v3.1 sudah di-import ke GlobalMacros (Cara 1).
2. Klik 2x Start_inTorma_Studio.bat (di root paket ini atau src/desktop-bridge/).
3. Browser akan terbuka ke http://127.0.0.1:47890 dan terhubung langsung ke CorelDRAW.
4. Pilih file CSV atau input inline -> klik Pre-Flight -> klik Jalankan ke CorelDRAW.

Entry Point Macro:
- AutoJerseyStudio        : Pipeline lengkap 6-step (Grading + Tag + Auto-Fit + Nesting + Batch Split)
- CekKesiapanMaster       : Pre-Flight Inspector (PF-01 s/d PF-14)
- PasangTagKeObjekTerpilih: Helper nama TAG_* & PANEL_*
- BuatTemplateCSV         : Generate template_order_jersey_v3.csv (;)
- AutoSusunSaja           : Susun ulang pola jadi dengan Skyline Bottom-Left
- UndoLastCommandGroup    : Undo 1 langkah CommandGroup terakhir

Catatan:
- Simpan semua objek TAG_* sebagai Artistic Text hidup (bukan Convert to Curves / Ctrl+Q).
- Gunakan delimiter titik koma (;) agar terbuka rapi di Microsoft Excel region Indonesia.
- Untuk deploy web playground ke Vercel: set Root Directory repo GitHub ke folder `web`.
