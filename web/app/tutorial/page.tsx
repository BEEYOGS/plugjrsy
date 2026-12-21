import Link from "next/link";
import type { Metadata } from "next";
import {
  AlertTriangle,
  ArrowUpRight,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FolderTree,
  MonitorCheck,
  PlugZap,
  Terminal,
} from "lucide-react";
import { BRIDGE_URL, CSV_TEMPLATE, MACROS, PLUGIN_ZIP, VERSION_LABEL } from "@/lib/site";

export const metadata: Metadata = {
  title: "Tutorial Instalasi",
  description:
    "Panduan instalasi plugin in.torma Jersey Studio v3.1: import macro VBA, jalankan bridge lokal 127.0.0.1:47890, dan siapkan CSV order.",
};

const PRASYARAT = [
  "Windows 10/11 (bridge memakai PowerShell bawaan).",
  "CorelDRAW dengan dukungan VBA / GlobalMacros aktif.",
  "Browser modern (Edge atau Chrome) untuk UI lokal.",
  "Paket plugin v3.1 yang sudah diekstrak ke folder tetap.",
];

const TROUBLESHOOTING = [
  {
    problem: "Port 47890 sudah dipakai aplikasi lain",
    solution:
      "Tutup aplikasi tersebut, atau jalankan bridge dengan port lain: powershell -File inTorma_Bridge.ps1 -Port 47891 lalu set window.INTORMA_BRIDGE_URL = 'http://127.0.0.1:47891' sebelum UI dimuat.",
  },
  {
    problem: "Status UI tetap SIMULATOR",
    solution:
      "Pastikan Start_inTorma_Studio.bat berjalan tanpa error, CorelDRAW terbuka, dan macro v3.1 sudah di-import ke GlobalMacros. UI akan menampilkan LIVE COM saat bridge terhubung.",
  },
  {
    problem: "Macro tidak ditemukan / NO_COREL",
    solution:
      "Buka CorelDRAW dan file master dulu, lalu jalankan ulang bridge. Nama macro di GlobalMacros harus inTormaJerseyStudio (sesuai file .bas).",
  },
  {
    problem: "TAG tidak terdeteksi saat pre-flight",
    solution:
      "Objek TAG_* wajib Artistic Text hidup, bukan hasil Convert to Curves (Ctrl+Q). Periksa juga grup master sudah terseleksi.",
  },
  {
    problem: "CSV terbaca 0 baris",
    solution:
      "Gunakan delimiter titik koma (;) atau TAB. Buka template resmi, isi dari Excel, lalu simpan sebagai CSV. Baris yang gagal tampil sebagai REJECT beserta alasannya.",
  },
];

function StepList({ steps }: { steps: string[] }) {
  return (
    <ol className="mt-5 space-y-3">
      {steps.map((step, i) => (
        <li
          key={step}
          className="flex items-start gap-3 text-sm leading-relaxed text-[var(--text-secondary)]"
        >
          <span className="inline-flex size-6 shrink-0 items-center justify-center rounded-md bg-[var(--text-primary)] font-mono text-xs font-semibold text-[var(--bg)]">
            {i + 1}
          </span>
          <span>{step}</span>
        </li>
      ))}
    </ol>
  );
}

export default function TutorialPage() {
  return (
    <main className="flex-1">
      <section className="border-b border-[var(--border)]">
        <div className="shell py-10 md:py-14">
          <p className="eyebrow">Tutorial</p>
          <h1 className="display-2 mt-3 max-w-3xl">
            Pasang plugin, jalankan bridge, mulai produksi.
          </h1>
          <p className="lede mt-4 max-w-2xl">
            Panduan ini mengikuti isi paket {VERSION_LABEL}: macro VBA, server bridge
            lokal, UI webview, dan template CSV. Semua langkah dikerjakan di komputer
            Windows Anda sendiri.
          </p>
          <div className="mt-6 flex flex-wrap items-center gap-2">
            <a href={PLUGIN_ZIP} download className="btn btn-primary">
              <Download className="size-4" />
              Unduh plugin
            </a>
            <a href={CSV_TEMPLATE} download className="btn btn-outline">
              <FileSpreadsheet className="size-4" />
              Template CSV
            </a>
            <a
              href={BRIDGE_URL}
              target="_blank"
              rel="noopener noreferrer"
              className="btn btn-ghost"
            >
              <PlugZap className="size-4" />
              {BRIDGE_URL}
            </a>
          </div>
        </div>
      </section>

      <section className="border-b border-[var(--border)] bg-[var(--bg-subtle)]">
        <div className="shell py-10 md:py-12">
          <div className="grid gap-6 lg:grid-cols-12">
            <div className="lg:col-span-4">
              <div className="flex items-center gap-2">
                <MonitorCheck className="size-4 text-[var(--accent)]" />
                <h2 className="font-display text-lg font-semibold tracking-[-0.02em]">
                  Prasyarat
                </h2>
              </div>
              <p className="mt-2 text-xs leading-relaxed text-[var(--text-muted)]">
                Pastikan semuanya tersedia sebelum mengekstrak paket.
              </p>
            </div>
            <ul className="grid gap-2 sm:grid-cols-2 lg:col-span-8">
              {PRASYARAT.map((item) => (
                <li
                  key={item}
                  className="flex items-start gap-2.5 rounded-md border border-[var(--border)] bg-[var(--surface)] px-3.5 py-3 text-sm text-[var(--text-secondary)]"
                >
                  <CheckCircle2 className="mt-0.5 size-4 shrink-0 text-[var(--success)]" />
                  {item}
                </li>
              ))}
            </ul>
          </div>
        </div>
      </section>

      <section className="border-b border-[var(--border)]">
        <div className="shell py-10 md:py-14">
          <div className="grid gap-6 lg:grid-cols-12">
            <article className="card p-5 md:p-6 lg:col-span-6">
              <div className="flex items-center justify-between gap-2 border-b border-[var(--border)] pb-3">
                <div className="flex items-center gap-2">
                  <span className="icon-chip size-8">
                    <Terminal className="size-4" />
                  </span>
                  <h2 className="font-display text-lg font-semibold">Cara 1 · Macro langsung</h2>
                </div>
                <span className="chip" data-active="true">
                  Offline
                </span>
              </div>
              <p className="mt-4 text-sm leading-relaxed text-[var(--text-secondary)]">
                Cara paling sederhana: hanya CorelDRAW + file <code>.bas</code>. Cocok
                bila Anda mau menjalankan pipeline lewat toolbar macro.
              </p>
              <StepList
                steps={[
                  "Ekstrak paket, lalu buka CorelDRAW dan tekan Alt + F11 (VBA Editor).",
                  "Klik kanan GlobalMacros → Import File → pilih src/vba/inTorma_JerseyStudio_v3.bas.",
                  "Tekan Ctrl + S untuk menyimpan, lalu tutup VBA Editor.",
                  "Opsional: tarik macro ke toolbar lewat Tools → Options → Customization → Commands → Macros.",
                  "Seleksi grup MASTER jersey di kanvas, lalu jalankan AutoJerseyStudio.",
                ]}
              />
              <div className="mt-5 rounded-md border border-[var(--border)] bg-[var(--bg)] p-3 font-mono text-[11px] leading-relaxed text-[var(--text-muted)]">
                <p>Alt + F11 → Import File</p>
                <p className="text-[var(--text-primary)]">src/vba/inTorma_JerseyStudio_v3.bas</p>
                <p>Ctrl + S → AutoJerseyStudio</p>
              </div>
            </article>

            <article className="card p-5 md:p-6 lg:col-span-6">
              <div className="flex items-center justify-between gap-2 border-b border-[var(--border)] pb-3">
                <div className="flex items-center gap-2">
                  <span className="icon-chip size-8">
                    <PlugZap className="size-4" />
                  </span>
                  <h2 className="font-display text-lg font-semibold">Cara 2 · UI + bridge</h2>
                </div>
                <span className="chip" data-active="true">
                  Direkomendasikan
                </span>
              </div>
              <p className="mt-4 text-sm leading-relaxed text-[var(--text-secondary)]">
                UI lokal menampilkan preview nesting, validasi CSV, dan tombol aksi
                yang langsung dieksekusi di CorelDRAW lewat COM.
              </p>
              <StepList
                steps={[
                  "Pastikan macro v3.1 sudah terpasang (Cara 1).",
                  "Klik dua kali Start_inTorma_Studio.bat di folder hasil ekstrak.",
                  `Browser terbuka ke ${BRIDGE_URL} dan bridge aktif.`,
                  "Pilih CSV, cek metrik, jalankan Pre-Flight, lalu klik Generate Batch.",
                  "Gunakan Undo di UI atau Ctrl + Z sekali di CorelDRAW untuk membatalkan grup.",
                ]}
              />
              <div className="mt-5 flex items-start gap-2 rounded-md border border-[var(--border)] bg-[var(--bg)] p-3 text-xs leading-relaxed text-[var(--text-secondary)]">
                <AlertTriangle className="mt-0.5 size-3.5 shrink-0 text-[var(--warning)]" />
                Jendela UI dibuka dalam mode app (Edge/Chrome frameless). Bridge hanya
                mendengarkan di localhost, jadi tidak terbuka ke jaringan.
              </div>
            </article>
          </div>
        </div>
      </section>

      <section className="border-b border-[var(--border)] bg-[var(--bg-subtle)]">
        <div className="shell py-10 md:py-14">
          <div className="grid gap-8 lg:grid-cols-12">
            <div className="lg:col-span-5">
              <div className="flex items-center gap-2">
                <FolderTree className="size-4 text-[var(--accent)]" />
                <h2 className="display-3">Struktur paket</h2>
              </div>
              <p className="mt-3 text-sm leading-relaxed text-[var(--text-secondary)]">
                Semua path di tutorial ini relatif terhadap folder hasil ekstrak.
              </p>
              <div className="card mt-5 p-4 font-mono text-[11px] leading-relaxed text-[var(--text-muted)]">
                <p className="text-[var(--text-primary)]">inTorma-JerseyStudio-v3.1/</p>
                <p>├─ Start_inTorma_Studio.bat</p>
                <p>├─ README_INSTALL.txt</p>
                <p>├─ docs/LOGIC.md</p>
                <p>├─ samples/template_order_jersey_v3.csv</p>
                <p>└─ src/</p>
                <p className="pl-3">├─ vba/inTorma_JerseyStudio_v3.bas</p>
                <p className="pl-3">├─ desktop-bridge/</p>
                <p className="pl-3">│&nbsp;&nbsp;├─ Start_inTorma_Studio.bat</p>
                <p className="pl-3">│&nbsp;&nbsp;├─ Install_Macro.ps1</p>
                <p className="pl-3">│&nbsp;&nbsp;└─ inTorma_Bridge.ps1</p>
                <p className="pl-3">└─ docker-ui/</p>
                <p className="pl-6">├─ index.html</p>
                <p className="pl-6">├─ styles.css</p>
                <p className="pl-6">├─ engine.js</p>
                <p className="pl-6">└─ bridge.js</p>
              </div>
            </div>

            <div className="lg:col-span-7">
              <h2 className="display-3">Entry point macro</h2>
              <p className="mt-3 text-sm leading-relaxed text-[var(--text-secondary)]">
                Enam macro utama yang bisa dipanggil dari toolbar, UI bridge, atau VBA
                Editor.
              </p>
              <div className="card mt-5 overflow-hidden">
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="border-b border-[var(--border)] bg-[var(--bg-subtle)] font-mono text-[10px] uppercase tracking-[0.12em] text-[var(--text-muted)]">
                      <th className="px-4 py-3 font-medium">Macro</th>
                      <th className="px-4 py-3 font-medium">Fungsi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[var(--border)]">
                    {MACROS.map((macro) => (
                      <tr key={macro.name}>
                        <td className="whitespace-nowrap px-4 py-3 font-mono text-xs font-semibold text-[var(--text-primary)]">
                          {macro.name}
                        </td>
                        <td className="px-4 py-3 text-xs leading-relaxed text-[var(--text-secondary)]">
                          {macro.role}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>
      </section>

      <section className="border-b border-[var(--border)]">
        <div className="shell py-10 md:py-14">
          <p className="eyebrow">Format data</p>
          <h2 className="display-2 mt-3 max-w-2xl">CSV yang rapi di Excel Indonesia.</h2>
          <div className="mt-8 grid gap-4 lg:grid-cols-2">
            <div className="card p-5">
              <h3 className="font-display text-base font-semibold">Kolom template v3</h3>
              <div className="mt-3 overflow-x-auto rounded-md border border-[var(--border)] bg-[var(--bg)] p-3 font-mono text-[11px] text-[var(--text-secondary)]">
                SIZE;NAMA;NOMOR;NOMOR_KECIL;NAMA_DEPAN;QTY;MODE_TEKS
              </div>
              <ul className="mt-4 space-y-2 text-sm text-[var(--text-secondary)]">
                <li>
                  <code className="text-[var(--text-primary)]">MODE_TEKS</code>: FULL,
                  NOPUNG_ONLY, NAPUNG_ONLY, atau POLOS.
                </li>
                <li>
                  <code className="text-[var(--text-primary)]">QTY</code> menentukan
                  jumlah potong per baris order.
                </li>
                <li>Baris kosong atau tidak valid ditandai REJECT, tidak menggagalkan batch.</li>
              </ul>
            </div>
            <div className="card p-5">
              <h3 className="font-display text-base font-semibold">Contoh isi</h3>
              <pre className="mt-3 overflow-x-auto rounded-md border border-[var(--border)] bg-[var(--bg)] p-3 font-mono text-[11px] leading-relaxed text-[var(--text-secondary)]">
{`SIZE;NAMA;NOMOR;NOMOR_KECIL;NAMA_DEPAN;QTY;MODE_TEKS
S;DIMAS;7;7;;1;FULL
M;ANDI;10;1;;1;FULL
L;MUHAMMAD RIZKY;99;99;;1;FULL
XL;;07;-;;1;NOPUNG_ONLY
2XL;HENDRA;-;-;;1;NAPUNG_ONLY
L;-;-;-;;2;POLOS`}
              </pre>
              <a href={CSV_TEMPLATE} download className="btn btn-outline btn-sm mt-4">
                <FileSpreadsheet className="size-3.5" />
                Unduh template resmi
              </a>
            </div>
          </div>
        </div>
      </section>

      <section>
        <div className="shell py-10 md:py-14">
          <p className="eyebrow">Troubleshooting</p>
          <h2 className="display-2 mt-3 max-w-2xl">Kalau ada yang tidak jalan.</h2>
          <div className="mt-8 grid gap-3 md:grid-cols-2">
            {TROUBLESHOOTING.map((item) => (
              <details
                key={item.problem}
                className="group rounded-[var(--radius-lg)] border border-[var(--border)] bg-[var(--surface)]"
              >
                <summary className="flex cursor-pointer list-none items-center justify-between gap-4 px-5 py-4 text-sm font-medium [&::-webkit-details-marker]:hidden">
                  {item.problem}
                  <span className="text-[var(--text-muted)] transition-transform group-open:rotate-45">
                    +
                  </span>
                </summary>
                <p className="px-5 pb-5 text-sm leading-relaxed text-[var(--text-secondary)]">
                  {item.solution}
                </p>
              </details>
            ))}
          </div>

          <div className="mt-10 flex flex-col items-start justify-between gap-4 rounded-[var(--radius-xl)] border border-[var(--border)] bg-[var(--surface)] p-6 sm:flex-row sm:items-center">
            <div>
              <h3 className="font-display text-lg font-semibold">Masih butuh bantuan?</h3>
              <p className="mt-1 text-sm text-[var(--text-secondary)]">
                Kirim detail error dan screenshot ke{" "}
                <a href="mailto:lucky77ag@gmail.com" className="link-underline font-medium text-[var(--text-primary)]">
                  lucky77ag@gmail.com
                </a>
                .
              </p>
            </div>
            <Link href="/studio" className="btn btn-primary shrink-0">
              Coba di studio web
              <ArrowUpRight className="size-4" />
            </Link>
          </div>
        </div>
      </section>
    </main>
  );
}
