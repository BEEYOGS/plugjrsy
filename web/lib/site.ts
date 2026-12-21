export const VERSION_LABEL = "v3.1 FINAL";
export const PLUGIN_ZIP = "/downloads/inTorma-JerseyStudio-v3.1-Plugin.zip";
export const CSV_TEMPLATE = "/downloads/template_order_jersey_v3.csv";
export const BRIDGE_URL = "http://127.0.0.1:47890";
export const BRIDGE_PORT = "47890";
export const GITHUB_REPO = "https://github.com/BEEYOGS/plugjrsy";

export const MACROS = [
  {
    name: "AutoJerseyStudio",
    role: "Pipeline lengkap 6 langkah: grading, tag, auto-fit, nesting, batch split.",
  },
  {
    name: "CekKesiapanMaster",
    role: "Pre-Flight Inspector PF-01 s/d PF-14 sebelum eksekusi.",
  },
  {
    name: "PasangTagKeObjekTerpilih",
    role: "Helper pemasangan nama TAG_* dan PANEL_* ke objek terpilih.",
  },
  {
    name: "BuatTemplateCSV",
    role: "Generate template order CSV ramah Excel Indonesia (;).",
  },
  {
    name: "AutoSusunSaja",
    role: "Susun ulang pola jadi dengan Skyline Bottom-Left.",
  },
  {
    name: "UndoLastCommandGroup",
    role: "Undo 1 CommandGroup terakhir dari seluruh eksekusi.",
  },
] as const;

export const FAQ_ITEMS = [
  {
    q: "Apa yang dibutuhkan untuk menjalankan plugin?",
    a: "Windows, CorelDRAW dengan dukungan VBA (GlobalMacros), dan browser modern untuk UI lokal. Untuk bridge COM, PowerShell sudah tersedia bawaan Windows.",
  },
  {
    q: "Port 47890 sedang dipakai aplikasi lain, bagaimana?",
    a: "Bridge dijalankan dengan parameter Port. Tutup aplikasi yang memakai port tersebut, atau jalankan inTorma_Bridge.ps1 -Port 47891 lalu set window.INTORMA_BRIDGE_URL sesuai port baru sebelum UI dimuat.",
  },
  {
    q: "Apakah plugin bisa jalan tanpa internet?",
    a: "Bisa. Macro VBA, UI lokal, dan bridge berjalan sepenuhnya offline di komputer Anda. Internet hanya dibutuhkan saat mengunduh paket dari situs ini.",
  },
  {
    q: "Format CSV seperti apa yang diterima?",
    a: "Delimiter titik koma (;) agar rapi di Excel region Indonesia. Kolom contoh: SIZE;NAMA;NOMOR;NOMOR_KECIL;NAMA_DEPAN;QTY;MODE_TEKS. Unduh template resmi di halaman ini.",
  },
  {
    q: "Mengapa objek TAG_* harus Artistic Text?",
    a: "Macro membaca teks hidup untuk mengganti nama, nomor, dan ukuran. Objek yang sudah Convert to Curves tidak bisa dibaca sebagai teks sehingga deteksi TAG gagal.",
  },
  {
    q: "Bagaimana cara membatalkan eksekusi?",
    a: "Gunakan tombol Undo di UI atau Ctrl + Z sekali di CorelDRAW. Seluruh eksekusi dibungkus satu CommandGroup sehingga batal sekaligus.",
  },
] as const;
