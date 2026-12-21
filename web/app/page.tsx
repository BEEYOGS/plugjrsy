import Link from "next/link";
import {
  ArrowRight,
  ArrowUpRight,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Github,
  Layers,
  PlugZap,
  Ruler,
  Scissors,
  ShieldCheck,
  Terminal,
  Type,
  Undo2,
} from "lucide-react";
import {
  BRIDGE_URL,
  CSV_TEMPLATE,
  FAQ_ITEMS,
  GITHUB_REPO,
  PLUGIN_ZIP,
  VERSION_LABEL,
} from "@/lib/site";

const STATS = [
  { value: "12", label: "Entry point macro" },
  { value: "8", label: "Preset pola jahit" },
  { value: "3", label: "Strategi nesting" },
  { value: "14", label: "Pre-flight check" },
];

const FEATURES = [
  {
    icon: Layers,
    title: "Grading multi-panel",
    body: "Delapan preset pola (O-Neck, V-Neck, Raglan, Polo, Singlet, lengan panjang, setelan) dengan 14 ukuran master dewasa & anak.",
  },
  {
    icon: Type,
    title: "Auto-fit nama & nomor",
    body: "Nama, nomor punggung, dan nomor kecil menyesuaikan ruang panel secara otomatis, lengkap dengan fallback mode teks.",
  },
  {
    icon: Ruler,
    title: "Nesting roll Skyline",
    body: "Tiga strategi susun (Bottom-Left, urut size, set ringkas) plus kebijakan rotasi 90° yang menghormati arah serat.",
  },
  {
    icon: FileSpreadsheet,
    title: "CSV ramah Excel Indonesia",
    body: "Delimiter titik koma, deteksi otomatis pemisah, validasi baris, dan penanda reject sebelum masuk produksi.",
  },
  {
    icon: Scissors,
    title: "Split batch RIP",
    body: "Batch otomatis dipotong per batas meter panjang roll, jadi setiap halaman panduan potong tetap pas.",
  },
  {
    icon: ShieldCheck,
    title: "Pre-flight PF-01..14",
    body: "Periksa kelengkapan master, TAG hidup, kurva PowerClip, dan rasio panel sebelum satu perintah pun dijalankan.",
  },
  {
    icon: PlugZap,
    title: "Bridge COM lokal",
    body: `UI webview terhubung langsung ke CorelDRAW lewat server lokal ${BRIDGE_URL} tanpa build C#.`,
  },
  {
    icon: Undo2,
    title: "Undo satu CommandGroup",
    body: "Seluruh eksekusi dibungkus satu grup sehingga Ctrl + Z sekali membatalkan semuanya dengan aman.",
  },
];

const MACRO_STEPS = [
  "Buka CorelDRAW, tekan Alt + F11 untuk membuka VBA Editor.",
  "Klik kanan GlobalMacros → Import File → pilih src/vba/inTorma_JerseyStudio_v3.bas.",
  "Simpan dengan Ctrl + S, tutup editor, lalu jalankan AutoJerseyStudio dari seleksi master.",
];

const BRIDGE_STEPS = [
  "Pastikan macro v3.1 sudah terpasang di GlobalMacros.",
  "Klik dua kali Start_inTorma_Studio.bat di folder hasil ekstrak.",
  `Browser terbuka ke ${BRIDGE_URL} dan bridge aktif terhubung ke CorelDRAW.`,
];

function ReleaseCard() {
  const files = [
    "src/vba/inTorma_JerseyStudio_v3.bas",
    "src/desktop-bridge/inTorma_Bridge.ps1",
    "src/docker-ui/ (UI lokal)",
    "samples/template_order_jersey_v3.csv",
  ];
  return (
    <div className="card overflow-hidden shadow-soft">
      <div className="flex items-center justify-between gap-2 border-b border-[var(--border)] bg-[var(--bg-subtle)] px-4 py-3">
        <div className="flex items-center gap-2">
          <Terminal className="size-3.5 text-[var(--text-secondary)]" />
          <span className="font-mono text-[11px] uppercase tracking-[0.12em] text-[var(--text-secondary)]">
            Paket rilis {VERSION_LABEL}
          </span>
        </div>
        <span className="inline-flex items-center gap-1.5 rounded-full border border-[var(--border)] px-2 py-0.5 font-mono text-[10px] text-[var(--text-muted)]">
          <span className="live-dot text-[var(--success)]" />
          READY
        </span>
      </div>

      <div className="space-y-2 px-4 py-4 font-mono text-[11.5px] leading-relaxed">
        <p className="text-[var(--text-primary)]">inTorma-JerseyStudio-v3.1-Plugin.zip</p>
        {files.map((file, i) => (
          <p key={file} className="text-[var(--text-muted)]">
            <span className="text-[var(--border-strong)]">{i === files.length - 1 ? "└─" : "├─"}</span>{" "}
            {file}
          </p>
        ))}
      </div>

      <div className="border-t border-[var(--border)] p-4">
        <div className="mb-2 flex items-center justify-between font-mono text-[10px] uppercase tracking-[0.1em] text-[var(--text-muted)]">
          <span>Live nesting preview</span>
          <span>155 cm roll</span>
        </div>
        <div className="relative overflow-hidden rounded-md border border-[var(--border)] bg-[var(--bg)] p-2">
          <div className="flex flex-wrap gap-1">
            {[
              ["DEPAN", "h-10 w-[38%]", "bg-[var(--text-primary)] text-[var(--bg)]"],
              ["BELAKANG", "h-10 w-[38%]", "bg-[var(--accent)] text-[var(--on-accent)]"],
              ["LENGAN", "h-10 w-[10%]", "bg-[var(--border-strong)] text-[var(--bg)]"],
              ["LENGAN", "h-10 w-[10%]", "bg-[var(--border-strong)] text-[var(--bg)]"],
              ["KERAH", "h-6 w-[16%]", "bg-[var(--surface-hover-strong)] text-[var(--text-primary)]"],
              ["DEPAN", "h-8 w-[30%]", "bg-[var(--text-primary)] text-[var(--bg)]"],
              ["BELAKANG", "h-8 w-[30%]", "bg-[var(--accent)] text-[var(--on-accent)]"],
              ["LENGAN", "h-8 w-[8%]", "bg-[var(--border-strong)] text-[var(--bg)]"],
              ["LENGAN", "h-8 w-[8%]", "bg-[var(--border-strong)] text-[var(--bg)]"],
              ["KERAH", "h-8 w-[16%]", "bg-[var(--surface-hover-strong)] text-[var(--text-primary)]"],
            ].map(([label, size, color], i) => (
              <span
                key={`${label}-${i}`}
                className={`inline-flex items-center justify-center rounded-[2px] font-mono text-[7px] font-bold ${size} ${color}`}
              >
                {label}
              </span>
            ))}
          </div>
        </div>
        <div className="mt-3 flex items-center justify-between font-mono text-[10px] text-[var(--text-muted)]">
          <span>efisiensi 87.4%</span>
          <span>2 halaman · 6.42 m</span>
        </div>
      </div>
    </div>
  );
}

export default function HomePage() {
  return (
    <main className="flex-1">
      {/* Hero */}
      <section className="relative overflow-hidden border-b border-[var(--border)]">
        <div className="pointer-events-none absolute inset-0 surface-grid opacity-50" aria-hidden="true" />
        <div className="shell relative grid grid-cols-1 gap-10 py-12 md:py-16 lg:grid-cols-12 lg:items-center lg:py-20">
          <div className="space-y-6 lg:col-span-7">
            <div className="flex items-center gap-3">
              {/* eslint-disable-next-line @next/next/no-img-element */}
              <img
                src="/brand/icon.svg"
                alt="Ikon in.torma"
                className="size-10 shrink-0 rounded-[10px] border border-[var(--border)]"
              />
              <div>
                <p className="font-mono text-[10px] uppercase tracking-[0.14em] text-[var(--text-muted)]">
                  in.torma Studio · CorelDRAW Automation
                </p>
                <p className="mt-1 font-mono text-[10px] uppercase tracking-[0.14em] text-[var(--text-secondary)]">
                  Jersey Studio {VERSION_LABEL}
                </p>
              </div>
            </div>

            <div>
              <p className="eyebrow">Plugin VBA + Web Studio</p>
              <h1 className="display-1 mt-4 max-w-2xl">
                Satu klik untuk grading, tag, dan nesting jersey.
              </h1>
              <p className="lede mt-5 max-w-xl">
                in.torma Jersey Studio memotong alur produksi jersey: grading
                multi-panel otomatis, penamaan TAG_* dan PANEL_*, pre-flight
                PF-01..14, sampai nesting roll Skyline Bottom-Left langsung di
                CorelDRAW.
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <a href={PLUGIN_ZIP} download className="btn btn-primary btn-lg w-full sm:w-auto">
                <Download className="size-4" />
                Unduh plugin {VERSION_LABEL}
              </a>
              <a href={CSV_TEMPLATE} download className="btn btn-outline btn-lg w-full sm:w-auto">
                <FileSpreadsheet className="size-4" />
                Template CSV
              </a>
              <Link href="/studio" className="btn btn-ghost btn-lg w-full sm:w-auto">
                Buka studio web
                <ArrowRight className="size-4" />
              </Link>
            </div>

            <div className="flex flex-wrap items-center gap-x-3 gap-y-2 border-t border-[var(--border)] pt-4 text-xs text-[var(--text-muted)]">
              <span className="inline-flex items-center gap-1.5">
                <CheckCircle2 className="size-3.5 text-[var(--success)]" />
                Windows + CorelDRAW VBA
              </span>
              <span aria-hidden="true">·</span>
              <span className="font-mono">bridge :47890</span>
              <span aria-hidden="true">·</span>
              <span>Offline-ready</span>
            </div>
          </div>

          <div className="lg:col-span-5">
            <ReleaseCard />
          </div>
        </div>
      </section>

      {/* Stats */}
      <section className="border-b border-[var(--border)] bg-[var(--bg-subtle)]">
        <div className="shell grid grid-cols-2 divide-x divide-[var(--border)] md:grid-cols-4">
          {STATS.map((stat) => (
            <div key={stat.label} className="px-4 py-6 first:pl-0 md:px-6">
              <div className="font-mono text-3xl font-semibold tracking-tight text-[var(--text-primary)]">
                {stat.value}
              </div>
              <div className="mt-1 text-[11px] uppercase tracking-[0.08em] text-[var(--text-muted)]">
                {stat.label}
              </div>
            </div>
          ))}
        </div>
      </section>

      {/* Fitur */}
      <section id="fitur" className="scroll-mt-24 border-b border-[var(--border)]">
        <div className="shell py-14 md:py-20">
          <div className="flex flex-col gap-4 sm:flex-row sm:items-end sm:justify-between">
            <div>
              <p className="eyebrow">Fitur</p>
              <h2 className="display-2 mt-3 max-w-xl">Yang dikerjakan plugin, bukan Anda.</h2>
            </div>
            <p className="max-w-sm text-sm leading-relaxed text-[var(--text-secondary)]">
              Semua mesin produksi berjalan di dalam CorelDRAW lewat VBA; UI lokal dan
              studio web hanya mengirim perintah yang tervalidasi.
            </p>
          </div>

          <div className="mt-10 grid gap-3 sm:grid-cols-2 lg:grid-cols-4">
            {FEATURES.map((feature) => {
              const Icon = feature.icon;
              return (
                <article key={feature.title} className="card card-lift flex flex-col gap-3 p-5">
                  <span className="icon-chip size-9">
                    <Icon className="size-4" />
                  </span>
                  <h3 className="text-sm font-semibold tracking-tight">{feature.title}</h3>
                  <p className="text-xs leading-relaxed text-[var(--text-secondary)]">
                    {feature.body}
                  </p>
                </article>
              );
            })}
          </div>
        </div>
      </section>

      {/* Tutorial ringkas */}
      <section id="tutorial" className="scroll-mt-24 border-b border-[var(--border)] bg-[var(--bg-subtle)]">
        <div className="shell py-14 md:py-20">
          <div className="flex flex-col gap-4 sm:flex-row sm:items-end sm:justify-between">
            <div>
              <p className="eyebrow">Instalasi</p>
              <h2 className="display-2 mt-3 max-w-xl">Dua cara menjalankan studio.</h2>
            </div>
            <Link href="/tutorial" className="btn btn-outline btn-sm">
              Tutorial lengkap
              <ArrowUpRight className="size-3.5" />
            </Link>
          </div>

          <div className="mt-10 grid gap-4 lg:grid-cols-2">
            <article className="card p-5 md:p-6">
              <div className="flex items-center justify-between gap-2 border-b border-[var(--border)] pb-3">
                <h3 className="font-display text-lg font-semibold tracking-[-0.02em]">
                  Cara 1 · Macro langsung
                </h3>
                <span className="chip" data-active="true">
                  Offline
                </span>
              </div>
              <ol className="mt-4 space-y-3">
                {MACRO_STEPS.map((step, i) => (
                  <li key={step} className="flex items-start gap-3 text-sm leading-relaxed text-[var(--text-secondary)]">
                    <span className="inline-flex size-6 shrink-0 items-center justify-center rounded-md bg-[var(--text-primary)] font-mono text-xs font-semibold text-[var(--bg)]">
                      {i + 1}
                    </span>
                    {step}
                  </li>
                ))}
              </ol>
            </article>

            <article className="card p-5 md:p-6">
              <div className="flex items-center justify-between gap-2 border-b border-[var(--border)] pb-3">
                <h3 className="font-display text-lg font-semibold tracking-[-0.02em]">
                  Cara 2 · UI lokal + bridge
                </h3>
                <span className="chip" data-active="true">
                  Direkomendasikan
                </span>
              </div>
              <ol className="mt-4 space-y-3">
                {BRIDGE_STEPS.map((step, i) => (
                  <li key={step} className="flex items-start gap-3 text-sm leading-relaxed text-[var(--text-secondary)]">
                    <span className="inline-flex size-6 shrink-0 items-center justify-center rounded-md bg-[var(--text-primary)] font-mono text-xs font-semibold text-[var(--bg)]">
                      {i + 1}
                    </span>
                    {step}
                  </li>
                ))}
              </ol>
              <p className="mt-4 rounded-md border border-[var(--border)] bg-[var(--bg)] px-3 py-2 font-mono text-[11px] text-[var(--text-muted)]">
                {BRIDGE_URL} · hanya mendengarkan di localhost
              </p>
            </article>
          </div>
        </div>
      </section>

      {/* Unduh */}
      <section id="unduh" className="scroll-mt-24 border-b border-[var(--border)]">
        <div className="shell py-14 md:py-20">
          <p className="eyebrow">Unduh</p>
          <h2 className="display-2 mt-3 max-w-xl">Ambil paket resmi terbaru.</h2>
          <p className="lede mt-4 max-w-xl">
            Nama file dipertahankan persis seperti rilis resmi agar tutorial dan
            dokumentasi tetap cocok.
          </p>

          <div className="mt-10 grid gap-4 lg:grid-cols-3">
            <article className="card flex flex-col gap-4 p-5 md:p-6">
              <span className="icon-chip size-10">
                <Download className="size-5" />
              </span>
              <div>
                <h3 className="font-display text-base font-semibold">Plugin Jersey Studio</h3>
                <p className="mt-1 font-mono text-[11px] text-[var(--text-muted)]">
                  inTorma-JerseyStudio-v3.1-Plugin.zip
                </p>
                <p className="mt-2 text-xs leading-relaxed text-[var(--text-secondary)]">
                  Macro VBA, bridge PowerShell, UI lokal, dan contoh CSV dalam satu paket.
                </p>
              </div>
              <a href={PLUGIN_ZIP} download className="btn btn-primary mt-auto w-full">
                <Download className="size-4" />
                Unduh .zip
              </a>
            </article>

            <article className="card flex flex-col gap-4 p-5 md:p-6">
              <span className="icon-chip size-10">
                <FileSpreadsheet className="size-5" />
              </span>
              <div>
                <h3 className="font-display text-base font-semibold">Template CSV order</h3>
                <p className="mt-1 font-mono text-[11px] text-[var(--text-muted)]">
                  template_order_jersey_v3.csv
                </p>
                <p className="mt-2 break-words font-mono text-[11px] leading-relaxed text-[var(--text-secondary)]">
                  Kolom SIZE;NAMA;NOMOR;NOMOR_KECIL;NAMA_DEPAN;QTY;MODE_TEKS siap Excel Indonesia.
                </p>
              </div>
              <a href={CSV_TEMPLATE} download className="btn btn-outline mt-auto w-full">
                <FileSpreadsheet className="size-4" />
                Unduh .csv
              </a>
            </article>

            <article className="card flex flex-col gap-4 p-5 md:p-6">
              <span className="icon-chip size-10">
                <Github className="size-5" />
              </span>
              <div>
                <h3 className="font-display text-base font-semibold">Kode sumber</h3>
                <p className="mt-1 font-mono text-[11px] text-[var(--text-muted)]">
                  BEEYOGS/plugjrsy
                </p>
                <p className="mt-2 text-xs leading-relaxed text-[var(--text-secondary)]">
                  Repo lengkap: VBA, validator Python, bridge, UI docker, dan website ini.
                </p>
              </div>
              <a
                href={GITHUB_REPO}
                target="_blank"
                rel="noopener noreferrer"
                className="btn btn-outline mt-auto w-full"
              >
                <Github className="size-4" />
                Buka GitHub
              </a>
            </article>
          </div>
        </div>
      </section>

      {/* FAQ */}
      <section id="faq" className="scroll-mt-24 border-b border-[var(--border)] bg-[var(--bg-subtle)]">
        <div className="shell py-14 md:py-20">
          <div className="grid gap-10 lg:grid-cols-12">
            <div className="lg:col-span-4">
              <p className="eyebrow">FAQ</p>
              <h2 className="display-2 mt-3">Pertanyaan yang sering muncul.</h2>
              <p className="mt-4 text-sm leading-relaxed text-[var(--text-secondary)]">
                Belum terjawab? Buka tutorial lengkap atau kirim pertanyaan lewat email.
              </p>
              <Link href="/tutorial" className="btn btn-outline btn-sm mt-5">
                Baca tutorial
                <ArrowRight className="size-3.5" />
              </Link>
            </div>

            <div className="lg:col-span-8">
              <div className="divide-y divide-[var(--border)] overflow-hidden rounded-[var(--radius-lg)] border border-[var(--border)] bg-[var(--surface)]">
                {FAQ_ITEMS.map((item) => (
                  <details key={item.q} className="group">
                    <summary className="flex cursor-pointer list-none items-center justify-between gap-4 px-5 py-4 text-sm font-medium transition-colors hover:bg-[var(--surface-hover)] [&::-webkit-details-marker]:hidden">
                      {item.q}
                      <span className="text-[var(--text-muted)] transition-transform group-open:rotate-45">
                        +
                      </span>
                    </summary>
                    <p className="px-5 pb-5 text-sm leading-relaxed text-[var(--text-secondary)]">
                      {item.a}
                    </p>
                  </details>
                ))}
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* CTA */}
      <section>
        <div className="shell py-14 md:py-20">
          <div className="relative overflow-hidden rounded-[var(--radius-xl)] border border-[var(--border)] bg-[var(--surface)] px-6 py-10 md:px-12 md:py-14">
            <div className="pointer-events-none absolute inset-0 surface-grid opacity-40" aria-hidden="true" />
            <div className="relative flex flex-col items-start justify-between gap-6 md:flex-row md:items-center">
              <div>
                <p className="eyebrow">Siap produksi</p>
                <h2 className="display-3 mt-3 max-w-lg">
                  Coba validasi CSV dan preview nesting tanpa install apa pun.
                </h2>
                <p className="mt-2 max-w-lg text-sm leading-relaxed text-[var(--text-secondary)]">
                  Studio web menjalankan mesin yang sama dengan plugin, langsung di browser.
                </p>
              </div>
              <Link href="/studio" className="btn btn-primary btn-lg shrink-0">
                Buka Studio Web
                <ArrowRight className="size-4" />
              </Link>
            </div>
          </div>
        </div>
      </section>
    </main>
  );
}
