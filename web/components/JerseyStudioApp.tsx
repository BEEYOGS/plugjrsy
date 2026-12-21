"use client";

import React, { useMemo, useState, useRef } from "react";
import {
  Download,
  Copy,
  Check,
  FileSpreadsheet,
  Layers,
  Terminal,
  AlertTriangle,
  CheckCircle2,
  Upload,
} from "lucide-react";
import {
  ADULT_SIZES,
  KIDS_SIZES,
  PRESETS,
  DEFAULT_CSV,
  TAG_CHEATSHEET,
  parseOrderCsv,
  runSimulation,
  type NestMode,
  type RotPolicy,
} from "@/lib/engine";

const PANEL_STYLES: Record<string, { fill: string; stroke: string; text: string }> = {
  DEPAN: { fill: "#18181b", stroke: "#ededed", text: "#ffffff" },
  BELAKANG: { fill: "#0f172a", stroke: "#38bdf8", text: "#e0f2fe" },
  LENGAN_KIRI: { fill: "#141417", stroke: "#71717a", text: "#d4d4d8" },
  LENGAN_KANAN: { fill: "#141417", stroke: "#71717a", text: "#d4d4d8" },
  KERAH: { fill: "#171717", stroke: "#a1a1aa", text: "#f4f4f5" },
  CELANA: { fill: "#111827", stroke: "#64748b", text: "#e2e8f0" },
};

export default function JerseyStudioApp() {
  const [csvText, setCsvText] = useState(DEFAULT_CSV);
  const [baseSize, setBaseSize] = useState("L");
  const [presetId, setPresetId] = useState(1);
  const [rollW, setRollW] = useState(155);
  const [gap, setGap] = useState(1);
  const [nestMode, setNestMode] = useState<NestMode>(1);
  const [rotPolicy, setRotPolicy] = useState<RotPolicy>(1);
  const [splitMaxM, setSplitMaxM] = useState(0);
  const [copiedTag, setCopiedTag] = useState<string | null>(null);
  const [activeTab, setActiveTab] = useState<"studio" | "tags" | "install">("studio");
  const fileRef = useRef<HTMLInputElement>(null);

  const parsed = useMemo(() => parseOrderCsv(csvText), [csvText]);
  const sim = useMemo(
    () =>
      runSimulation(
        parsed.items,
        baseSize,
        presetId,
        Math.max(20, rollW || 155),
        Math.max(0, gap || 0),
        nestMode,
        rotPolicy,
        Math.max(0, splitMaxM || 0)
      ),
    [parsed.items, baseSize, presetId, rollW, gap, nestMode, rotPolicy, splitMaxM]
  );

  const handleCopyTag = (tag: string) => {
    if (typeof navigator !== "undefined" && navigator.clipboard) {
      navigator.clipboard.writeText(tag).catch(() => {});
    }
    setCopiedTag(tag);
    setTimeout(() => setCopiedTag(null), 1400);
  };

  const handleCsvUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === "string") setCsvText(reader.result);
    };
    reader.readAsText(file, "utf-8");
  };

  const svgViewW = Math.max(20, rollW || 155);
  const svgViewH = Math.max(40, sim.usedLengthCm || 100);
  const splitCm = splitMaxM > 0 ? splitMaxM * 100 : 0;

  return (
    <div className="min-h-screen bg-black text-[#ededed]">
      {/* Top Navbar */}
      <header className="sticky top-0 z-20 border-b border-[#222] bg-black/90 backdrop-blur">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-4 px-5 py-3.5">
          <div className="flex items-center gap-3">
            <div className="flex h-7 w-7 items-center justify-center rounded border border-[#333] bg-[#111] font-mono text-xs font-bold text-white">
              in
            </div>
            <div>
              <div className="flex items-center gap-2">
                <span className="text-sm font-semibold tracking-tight text-white">
                  in.torma Jersey Studio
                </span>
                <span className="rounded border border-[#2a2a2a] bg-[#111] px-1.5 py-0.5 font-mono text-[10px] text-[#38bdf8]">
                  v3.1 FINAL
                </span>
              </div>
              <p className="text-[11px] text-[#888]">
                CorelDRAW Multi-Panel Grading, Auto-Fit &amp; Roll Nesting
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <a
              href="/downloads/template_order_jersey_v3.csv"
              download
              className="inline-flex items-center gap-1.5 rounded-md border border-[#2a2a2a] bg-[#0a0a0a] px-3 py-1.5 text-xs font-medium text-[#d4d4d8] transition hover:border-[#444] hover:text-white"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              CSV Template
            </a>
            <a
              href="/downloads/inTorma-JerseyStudio-v3.1-Plugin.zip"
              download
              className="inline-flex items-center gap-1.5 rounded-md bg-white px-3 py-1.5 text-xs font-semibold text-black transition hover:bg-[#d4d4d8]"
            >
              <Download className="h-3.5 w-3.5" />
              Unduh Plugin v3.1 (.zip)
            </a>
          </div>
        </div>

        <div className="mx-auto flex max-w-7xl gap-1 px-5">
          {[
            { id: "studio", label: "Validator & Preview Nesting", icon: Layers },
            { id: "tags", label: "Tag & Panel Cheat Sheet", icon: Copy },
            { id: "install", label: "Instalasi & Bridge", icon: Terminal },
          ].map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                onClick={() => setActiveTab(tab.id as "studio" | "tags" | "install")}
                className={`inline-flex items-center gap-1.5 border-b-2 px-3 py-2 text-xs font-medium transition ${
                  active
                    ? "border-white text-white"
                    : "border-transparent text-[#888] hover:text-[#d4d4d8]"
                }`}
              >
                <Icon className="h-3.5 w-3.5" />
                {tab.label}
              </button>
            );
          })}
        </div>
      </header>

      <main className="mx-auto max-w-7xl px-5 py-6">
        {activeTab === "studio" && (
          <div className="grid gap-6 lg:grid-cols-12">
            {/* Left Controls */}
            <section className="space-y-4 lg:col-span-5">
              <div className="rounded-lg border border-[#222] bg-[#0a0a0a] p-4">
                <div className="mb-3 flex items-center justify-between">
                  <h2 className="text-xs font-semibold uppercase tracking-wider text-[#a1a1aa]">
                    1. Data Order CSV / Excel (;)
                  </h2>
                  <div className="flex items-center gap-2">
                    <span className="rounded border border-[#222] bg-[#111] px-1.5 py-0.5 font-mono text-[10px] text-[#888]">
                      delim: {parsed.delimiter === "\t" ? "TAB" : parsed.delimiter}
                    </span>
                    <button
                      onClick={() => fileRef.current?.click()}
                      className="inline-flex items-center gap-1 rounded border border-[#2a2a2a] bg-[#111] px-2 py-1 text-[11px] text-[#d4d4d8] hover:border-[#444] hover:text-white"
                    >
                      <Upload className="h-3 w-3" />
                      Upload CSV
                    </button>
                    <input
                      ref={fileRef}
                      type="file"
                      accept=".csv,.txt"
                      onChange={handleCsvUpload}
                      className="hidden"
                    />
                  </div>
                </div>
                <textarea
                  value={csvText}
                  onChange={(e) => setCsvText(e.target.value)}
                  rows={8}
                  spellCheck={false}
                  className="w-full rounded-md border border-[#222] bg-black p-3 font-mono text-[11px] leading-relaxed text-[#e4e4e7] outline-none focus:border-[#555]"
                />

                <div className="mt-3 space-y-1.5">
                  {parsed.errors.length === 0 ? (
                    <div className="flex items-center gap-2 rounded border border-[#1d3b2c] bg-[#071911] px-2.5 py-1.5 text-[11px] text-[#6ee7b7]">
                      <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                      {parsed.items.length} pcs order valid siap diproses.
                    </div>
                  ) : (
                    parsed.errors.map((err, i) => (
                      <div
                        key={i}
                        className="flex items-start gap-2 rounded border border-[#451a1a] bg-[#1c0909] px-2.5 py-1.5 text-[11px] text-[#fca5a5]"
                      >
                        <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                        {err}
                      </div>
                    ))
                  )}
                  {parsed.duplicates.length > 0 && (
                    <div className="flex items-start gap-2 rounded border border-[#423315] bg-[#171106] px-2.5 py-1.5 text-[11px] text-[#fcd34d]">
                      <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                      Nomor punggung duplikat: {parsed.duplicates.join(", ")}
                    </div>
                  )}
                  {parsed.warnings.map((w, i) => (
                    <div
                      key={i}
                      className="rounded border border-[#2a2a2a] bg-[#111] px-2.5 py-1 text-[11px] text-[#a1a1aa]"
                    >
                      {w}
                    </div>
                  ))}
                </div>
              </div>

              <div className="rounded-lg border border-[#222] bg-[#0a0a0a] p-4">
                <h2 className="mb-3 text-xs font-semibold uppercase tracking-wider text-[#a1a1aa]">
                  2. Parameter Grading &amp; Roll
                </h2>
                <div className="grid grid-cols-2 gap-3 text-xs">
                  <label className="space-y-1">
                    <span className="text-[11px] text-[#888]">Base Size Master</span>
                    <select
                      value={baseSize}
                      onChange={(e) => setBaseSize(e.target.value)}
                      className="w-full rounded border border-[#222] bg-black px-2.5 py-1.5 text-white outline-none focus:border-[#555]"
                    >
                      <optgroup label="Dewasa">
                        {ADULT_SIZES.map((s) => (
                          <option key={s} value={s}>
                            {s}
                          </option>
                        ))}
                      </optgroup>
                      <optgroup label="Anak">
                        {KIDS_SIZES.map((s) => (
                          <option key={s} value={s}>
                            {s}
                          </option>
                        ))}
                      </optgroup>
                    </select>
                  </label>

                  <label className="space-y-1">
                    <span className="text-[11px] text-[#888]">Preset Pola</span>
                    <select
                      value={presetId}
                      onChange={(e) => setPresetId(Number(e.target.value))}
                      className="w-full rounded border border-[#222] bg-black px-2.5 py-1.5 text-white outline-none focus:border-[#555]"
                    >
                      {PRESETS.map((p) => (
                        <option key={p.id} value={p.id}>
                          {p.id}. {p.label}
                        </option>
                      ))}
                    </select>
                  </label>

                  <label className="space-y-1">
                    <span className="text-[11px] text-[#888]">Lebar Roll (cm)</span>
                    <input
                      type="number"
                      min={20}
                      max={320}
                      value={rollW}
                      onChange={(e) => setRollW(Number(e.target.value))}
                      className="w-full rounded border border-[#222] bg-black px-2.5 py-1.5 font-mono text-white outline-none focus:border-[#555]"
                    />
                  </label>

                  <label className="space-y-1">
                    <span className="text-[11px] text-[#888]">Jarak / Gap (cm)</span>
                    <input
                      type="number"
                      min={0}
                      max={10}
                      step={0.5}
                      value={gap}
                      onChange={(e) => setGap(Number(e.target.value))}
                      className="w-full rounded border border-[#222] bg-black px-2.5 py-1.5 font-mono text-white outline-none focus:border-[#555]"
                    />
                  </label>

                  <label className="space-y-1">
                    <span className="text-[11px] text-[#888]">Strategi Nesting</span>
                    <select
                      value={nestMode}
                      onChange={(e) => setNestMode(Number(e.target.value) as NestMode)}
                      className="w-full rounded border border-[#222] bg-black px-2.5 py-1.5 text-white outline-none focus:border-[#555]"
                    >
                      <option value={1}>Skyline Bottom-Left (Hemat)</option>
                      <option value={2}>Urut Size (XXS → 6XL)</option>
                      <option value={3}>Set Ringkas (1 Baris / Pcs)</option>
                    </select>
                  </label>

                  <label className="space-y-1">
                    <span className="text-[11px] text-[#888]">Rotasi 90°</span>
                    <select
                      value={rotPolicy}
                      onChange={(e) => setRotPolicy(Number(e.target.value) as RotPolicy)}
                      className="w-full rounded border border-[#222] bg-black px-2.5 py-1.5 text-white outline-none focus:border-[#555]"
                    >
                      <option value={1}>Aman Serat (Kerah / Rib)</option>
                      <option value={2}>Hemat (+ Lengan)</option>
                      <option value={3}>Ekstrem (Semua Panel)</option>
                      <option value={0}>Nonaktif (0°)</option>
                    </select>
                  </label>

                  <label className="col-span-2 space-y-1">
                    <span className="text-[11px] text-[#888]">
                      Split Batch RIP per Panjang Roll (meter, 0 = 1 halaman)
                    </span>
                    <input
                      type="number"
                      min={0}
                      max={50}
                      step={0.5}
                      value={splitMaxM}
                      onChange={(e) => setSplitMaxM(Number(e.target.value))}
                      className="w-full rounded border border-[#222] bg-black px-2.5 py-1.5 font-mono text-white outline-none focus:border-[#555]"
                    />
                  </label>
                </div>
              </div>
            </section>

            {/* Right Preview */}
            <section className="space-y-4 lg:col-span-7">
              <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
                {[
                  { label: "Total Order", value: `${parsed.items.length} pcs` },
                  { label: "Total Panel", value: `${sim.rects.length}` },
                  { label: "Panjang Roll", value: `${(sim.usedLengthCm / 100).toFixed(2)} m` },
                  {
                    label: "Efisiensi",
                    value: `${sim.efficiencyPct.toFixed(1)}%`,
                    accent: true,
                  },
                ].map((kpi) => (
                  <div
                    key={kpi.label}
                    className="rounded-lg border border-[#222] bg-[#0a0a0a] px-3.5 py-3"
                  >
                    <div className="text-[10px] uppercase tracking-wider text-[#71717a]">
                      {kpi.label}
                    </div>
                    <div
                      className={`mt-1 font-mono text-lg font-semibold ${
                        kpi.accent ? "text-[#38bdf8]" : "text-white"
                      }`}
                    >
                      {kpi.value}
                    </div>
                  </div>
                ))}
              </div>

              <div className="rounded-lg border border-[#222] bg-[#0a0a0a] p-4">
                <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                  <div className="text-xs font-semibold text-white">
                    Simulasi Layout Roll ({rollW} × {sim.usedLengthCm.toFixed(0)} cm)
                  </div>
                  <div className="flex items-center gap-3 font-mono text-[10px] text-[#888]">
                    <span>Halaman: {sim.pages}</span>
                    {sim.exceedsCount > 0 && (
                      <span className="text-[#f87171]">
                        OVER_ROLL: {sim.exceedsCount}
                      </span>
                    )}
                  </div>
                </div>

                <div className="max-h-[620px] overflow-auto rounded border border-[#1a1a1a] bg-black p-3">
                  <svg
                    viewBox={`0 0 ${svgViewW} ${svgViewH}`}
                    className="mx-auto block w-full max-w-[640px]"
                    preserveAspectRatio="xMidYMin meet"
                  >
                    <rect
                      x={0}
                      y={0}
                      width={svgViewW}
                      height={svgViewH}
                      fill="#050505"
                      stroke="#2a2a2a"
                      strokeWidth={0.5}
                    />
                    {splitCm > 10 &&
                      Array.from({ length: sim.pages - 1 }).map((_, idx) => {
                        const y = (idx + 1) * splitCm;
                        return (
                          <line
                            key={idx}
                            x1={0}
                            y1={y}
                            x2={svgViewW}
                            y2={y}
                            stroke="#38bdf8"
                            strokeWidth={0.6}
                            strokeDasharray="3 2"
                          />
                        );
                      })}
                    {sim.rects.map((r) => {
                      const style = PANEL_STYLES[r.kind] || PANEL_STYLES.DEPAN;
                      const fs = Math.max(2.2, Math.min(r.w / 6.5, r.h / 3.2, 4.8));
                      return (
                        <g key={r.id}>
                          <rect
                            x={r.x}
                            y={r.y}
                            width={r.w}
                            height={r.h}
                            rx={0.5}
                            fill={r.overflow ? "#3b0a0a" : style.fill}
                            stroke={r.overflow ? "#f87171" : style.stroke}
                            strokeWidth={0.4}
                          />
                          {r.w > 12 && r.h > 4 && (
                            <text
                              x={r.x + r.w / 2}
                              y={r.y + r.h / 2}
                              textAnchor="middle"
                              dominantBaseline="central"
                              fill={style.text}
                              fontSize={fs}
                              fontFamily="monospace"
                            >
                              {r.label}
                              {r.rotated ? " ↻" : ""}
                            </text>
                          )}
                        </g>
                      );
                    })}
                  </svg>
                </div>

                <div className="mt-3 flex flex-wrap gap-3 text-[11px] text-[#888]">
                  {[
                    { color: "#ededed", label: "Depan" },
                    { color: "#38bdf8", label: "Belakang" },
                    { color: "#71717a", label: "Lengan" },
                    { color: "#a1a1aa", label: "Kerah" },
                  ].map((lg) => (
                    <span key={lg.label} className="inline-flex items-center gap-1.5">
                      <span
                        className="h-2.5 w-2.5 rounded-sm border"
                        style={{ borderColor: lg.color }}
                      />
                      {lg.label}
                    </span>
                  ))}
                </div>
              </div>
            </section>
          </div>
        )}

        {activeTab === "tags" && (
          <section className="space-y-4">
            <div className="rounded-lg border border-[#222] bg-[#0a0a0a] p-4">
              <h2 className="text-sm font-semibold text-white">
                Daftar Nama Tag &amp; Panel CorelDRAW Object Manager
              </h2>
              <p className="mt-1 text-xs text-[#888]">
                Klik tombol salin, lalu tempel pada nama objek di docker Objects CorelDRAW. Semua objek TAG_* wajib tetap Artistic Text hidup (bukan Convert to Curves).
              </p>
              <div className="mt-4 grid gap-2 sm:grid-cols-2 lg:grid-cols-3">
                {TAG_CHEATSHEET.map((item) => (
                  <div
                    key={item.tag}
                    className="flex items-start justify-between gap-2 rounded-md border border-[#1f1f1f] bg-black p-3"
                  >
                    <div>
                      <div className="flex items-center gap-2">
                        <code className="font-mono text-xs font-semibold text-white">
                          {item.tag}
                        </code>
                        <span className="rounded border border-[#222] bg-[#111] px-1 text-[9px] font-mono text-[#71717a]">
                          {item.group}
                        </span>
                      </div>
                      <p className="mt-1 text-[11px] text-[#888]">{item.role}</p>
                    </div>
                    <button
                      onClick={() => handleCopyTag(item.tag)}
                      className="rounded border border-[#2a2a2a] bg-[#111] p-1.5 text-[#a1a1aa] hover:border-[#444] hover:text-white"
                      title={`Salin ${item.tag}`}
                    >
                      {copiedTag === item.tag ? (
                        <Check className="h-3.5 w-3.5 text-[#6ee7b7]" />
                      ) : (
                        <Copy className="h-3.5 w-3.5" />
                      )}
                    </button>
                  </div>
                ))}
              </div>
            </div>
          </section>
        )}

        {activeTab === "install" && (
          <section className="grid gap-4 md:grid-cols-2">
            <div className="rounded-lg border border-[#222] bg-[#0a0a0a] p-5">
              <h2 className="text-sm font-semibold text-white">
                Opsi A — Macro CorelDRAW Langsung
              </h2>
              <ol className="mt-3 list-decimal space-y-2 pl-4 text-xs leading-relaxed text-[#a1a1aa]">
                <li>Unduh &amp; ekstrak <code className="font-mono text-white">inTorma-JerseyStudio-v3.1-Plugin.zip</code>.</li>
                <li>Buka CorelDRAW, lalu tekan <code className="font-mono text-white">Alt + F11</code> (VBA Editor).</li>
                <li>Klik kanan <code className="font-mono text-white">GlobalMacros</code> → Import File → pilih <code className="font-mono text-white">src/vba/inTorma_JerseyStudio_v3.bas</code>.</li>
                <li>Simpan (<code className="font-mono text-white">Ctrl + S</code>), lalu tutup VBA Editor.</li>
                <li>Seleksi grup master jersey di kanvas, jalankan <code className="font-mono text-white">AutoJerseyStudio</code>.</li>
              </ol>
            </div>

            <div className="rounded-lg border border-[#222] bg-[#0a0a0a] p-5">
              <h2 className="text-sm font-semibold text-white">
                Opsi B — UI Lokal + PowerShell COM Bridge
              </h2>
              <ol className="mt-3 list-decimal space-y-2 pl-4 text-xs leading-relaxed text-[#a1a1aa]">
                <li>Pastikan macro v3.1 sudah terpasang di <code className="font-mono text-white">GlobalMacros</code>.</li>
                <li>Klik dua kali <code className="font-mono text-white">Start_inTorma_Studio.bat</code> di folder hasil ekstrak.</li>
                <li>Bridge lokal aktif di <code className="font-mono text-[#38bdf8]">http://127.0.0.1:47890</code> dan terhubung langsung ke CorelDRAW.</li>
                <li>Jalankan Pre-Flight Check, pilih CSV, lalu klik Jalankan untuk otomatisasi langsung ke kanvas CorelDRAW.</li>
                <li>Gunakan <code className="font-mono text-white">Undo</code> di UI atau <code className="font-mono text-white">Ctrl + Z</code> 1× di CorelDRAW untuk membatalkan seluruh CommandGroup.</li>
              </ol>
            </div>
          </section>
        )}
      </main>
    </div>
  );
}
