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
  Calculator,
} from "lucide-react";
import {
  ADULT_SIZES,
  KIDS_SIZES,
  PRESETS,
  DEFAULT_CSV,
  TAG_CHEATSHEET,
  parseOrderCsv,
  runSimulation,
  planSingleSize,
  type NestMode,
  type RotPolicy,
} from "@/lib/engine";

const PANEL_STYLES: Record<string, { fill: string; stroke: string; text: string }> = {
  DEPAN: { fill: "#e4e4e7", stroke: "#fafafa", text: "#09090b" },
  BELAKANG: { fill: "#fe500d", stroke: "#ff7333", text: "#0b0b0b" },
  LENGAN_KIRI: { fill: "#52525b", stroke: "#a1a1aa", text: "#fafafa" },
  LENGAN_KANAN: { fill: "#52525b", stroke: "#a1a1aa", text: "#fafafa" },
  KERAH: { fill: "#a1a1aa", stroke: "#d4d4d8", text: "#09090b" },
  LABEL: { fill: "#3f3f46", stroke: "#a1a1aa", text: "#fafafa" },
  CELANA: { fill: "#27272a", stroke: "#71717a", text: "#e4e4e7" },
};

const TABS = [
  { id: "studio", label: "Validator & Preview", icon: Layers },
  { id: "planner", label: "Planner 1 Ukuran", icon: Calculator },
  { id: "tags", label: "Tag & Panel", icon: Copy },
  { id: "install", label: "Instalasi & Bridge", icon: Terminal },
] as const;

type TabId = (typeof TABS)[number]["id"];

function PanelCard({
  title,
  meta,
  children,
}: {
  title: string;
  meta?: React.ReactNode;
  children: React.ReactNode;
}) {
  return (
    <div className="card p-4 md:p-5">
      <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
        <h2 className="label-caps">{title}</h2>
        {meta}
      </div>
      {children}
    </div>
  );
}

function FieldLabel({ children }: { children: React.ReactNode }) {
  return <span className="text-[11px] text-[var(--text-muted)]">{children}</span>;
}

export default function JerseyStudioApp() {
  const [csvText, setCsvText] = useState(DEFAULT_CSV);
  const [baseSize, setBaseSize] = useState("L");
  const [presetId, setPresetId] = useState(1);
  const [rollW, setRollW] = useState(155);
  const [gap, setGap] = useState(1);
  const [nestMode, setNestMode] = useState<NestMode>(1);
  const [rotPolicy, setRotPolicy] = useState<RotPolicy>(1);
  const [splitMaxM, setSplitMaxM] = useState(0);
  const [planSize, setPlanSize] = useState("M");
  const [planQty, setPlanQty] = useState(10);
  const [planRollM, setPlanRollM] = useState(25);
  const [copiedTag, setCopiedTag] = useState<string | null>(null);
  const [activeTab, setActiveTab] = useState<TabId>("studio");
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

  const plan = useMemo(
    () =>
      planSingleSize({
        size: planSize,
        qty: planQty,
        presetId,
        rollW: Math.max(20, rollW || 155),
        gap: Math.max(0, gap || 0),
        nestMode,
        rotPolicy,
        rollLengthM: Math.max(1, planRollM || 25),
      }),
    [planSize, planQty, presetId, rollW, gap, nestMode, rotPolicy, planRollM]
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

  const kpi = [
    { label: "Total Order", value: `${parsed.items.length} pcs` },
    { label: "Total Panel", value: `${sim.rects.length}` },
    { label: "Panjang Roll", value: `${(sim.usedLengthCm / 100).toFixed(2)} m` },
    { label: "Efisiensi", value: `${sim.efficiencyPct.toFixed(1)}%`, accent: true },
  ];

  return (
    <div className="shell py-8 md:py-10">
      {/* Toolbar halaman */}
      <div className="flex flex-col gap-4 border-b border-[var(--border)] pb-6 md:flex-row md:items-end md:justify-between">
        <div>
          <p className="eyebrow">Studio Web</p>
          <h1 className="display-3 mt-2">Validator, grading &amp; nesting preview.</h1>
          <p className="mt-2 max-w-xl text-sm leading-relaxed text-[var(--text-secondary)]">
            Mesin yang sama dengan plugin berjalan di browser. Tanpa install, tanpa
            koneksi ke CorelDRAW.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <a
            href="/downloads/template_order_jersey_v3.csv"
            download
            className="btn btn-outline btn-sm"
          >
            <FileSpreadsheet className="size-3.5" />
            CSV Template
          </a>
          <a
            href="/downloads/inTorma-JerseyStudio-v3.1-Plugin.zip"
            download
            className="btn btn-primary btn-sm"
          >
            <Download className="size-3.5" />
            Unduh Plugin v3.1
          </a>
        </div>
      </div>

      {/* Tabs */}
      <nav
        role="tablist"
        aria-label="Bagian studio"
        className="mt-6 flex gap-1 overflow-x-auto pb-1"
      >
        {TABS.map((tab) => {
          const Icon = tab.icon;
          const active = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              role="tab"
              aria-selected={active}
              onClick={() => setActiveTab(tab.id)}
              className="chip shrink-0"
              data-active={active}
            >
              <Icon className="size-3.5" />
              {tab.label}
            </button>
          );
        })}
      </nav>

      <div className="mt-6">
        {activeTab === "studio" && (
          <div className="grid gap-6 lg:grid-cols-12">
            {/* Kontrol */}
            <section className="space-y-4 lg:col-span-5">
              <PanelCard
                title="1. Data Order CSV / Excel"
                meta={
                  <div className="flex items-center gap-2">
                    <span className="rounded border border-[var(--border)] bg-[var(--bg)] px-1.5 py-0.5 font-mono text-[10px] text-[var(--text-muted)]">
                      delim: {parsed.delimiter === "\t" ? "TAB" : parsed.delimiter}
                    </span>
                    <button
                      onClick={() => fileRef.current?.click()}
                      className="btn btn-outline btn-sm h-7 px-2 text-[11px]"
                    >
                      <Upload className="size-3" />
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
                }
              >
                <textarea
                  value={csvText}
                  onChange={(e) => setCsvText(e.target.value)}
                  rows={8}
                  spellCheck={false}
                  className="field h-auto w-full resize-y py-3 font-mono text-[11px] leading-relaxed"
                />

                <div className="mt-3 space-y-1.5">
                  {parsed.errors.length === 0 ? (
                    <div className="flex items-center gap-2 rounded-md border border-[var(--success)]/30 bg-[var(--success)]/10 px-2.5 py-1.5 text-[11px] text-[var(--success)]">
                      <CheckCircle2 className="size-3.5 shrink-0" />
                      {parsed.items.length} pcs order valid siap diproses.
                    </div>
                  ) : (
                    parsed.errors.map((err, i) => (
                      <div
                        key={i}
                        className="flex items-start gap-2 rounded-md border border-[var(--danger)]/30 bg-[var(--danger)]/10 px-2.5 py-1.5 text-[11px] text-[var(--danger)]"
                      >
                        <AlertTriangle className="mt-0.5 size-3.5 shrink-0" />
                        {err}
                      </div>
                    ))
                  )}
                  {parsed.duplicates.length > 0 && (
                    <div className="flex items-start gap-2 rounded-md border border-[var(--warning)]/30 bg-[var(--warning)]/10 px-2.5 py-1.5 text-[11px] text-[var(--warning)]">
                      <AlertTriangle className="mt-0.5 size-3.5 shrink-0" />
                      Nomor punggung duplikat: {parsed.duplicates.join(", ")}
                    </div>
                  )}
                  {parsed.warnings.map((w, i) => (
                    <div
                      key={i}
                      className="rounded-md border border-[var(--border)] bg-[var(--bg)] px-2.5 py-1.5 text-[11px] text-[var(--text-muted)]"
                    >
                      {w}
                    </div>
                  ))}
                </div>
              </PanelCard>

              <PanelCard title="2. Parameter Grading & Roll">
                <div className="grid grid-cols-2 gap-3">
                  <label className="space-y-1.5">
                    <FieldLabel>Base Size Master</FieldLabel>
                    <select
                      value={baseSize}
                      onChange={(e) => setBaseSize(e.target.value)}
                      className="field h-9 text-xs"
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

                  <label className="space-y-1.5">
                    <FieldLabel>Preset Pola</FieldLabel>
                    <select
                      value={presetId}
                      onChange={(e) => setPresetId(Number(e.target.value))}
                      className="field h-9 text-xs"
                    >
                      {PRESETS.map((p) => (
                        <option key={p.id} value={p.id}>
                          {p.id}. {p.label}
                        </option>
                      ))}
                    </select>
                  </label>

                  <label className="space-y-1.5">
                    <FieldLabel>Lebar Roll (cm)</FieldLabel>
                    <input
                      type="number"
                      min={20}
                      max={320}
                      value={rollW}
                      onChange={(e) => setRollW(Number(e.target.value))}
                      className="field h-9 font-mono text-xs"
                    />
                  </label>

                  <label className="space-y-1.5">
                    <FieldLabel>Jarak / Gap (cm)</FieldLabel>
                    <input
                      type="number"
                      min={0}
                      max={10}
                      step={0.5}
                      value={gap}
                      onChange={(e) => setGap(Number(e.target.value))}
                      className="field h-9 font-mono text-xs"
                    />
                  </label>

                  <label className="space-y-1.5">
                    <FieldLabel>Strategi Nesting</FieldLabel>
                    <select
                      value={nestMode}
                      onChange={(e) => setNestMode(Number(e.target.value) as NestMode)}
                      className="field h-9 text-xs"
                    >
                      <option value={1}>Skyline Bottom-Left (Hemat)</option>
                      <option value={2}>Urut Size (XXS → 6XL)</option>
                      <option value={3}>Set Ringkas (1 Baris / Pcs)</option>
                    </select>
                  </label>

                  <label className="space-y-1.5">
                    <FieldLabel>Rotasi 90°</FieldLabel>
                    <select
                      value={rotPolicy}
                      onChange={(e) => setRotPolicy(Number(e.target.value) as RotPolicy)}
                      className="field h-9 text-xs"
                    >
                      <option value={1}>Aman Serat (Kerah / Rib)</option>
                      <option value={2}>Hemat (+ Lengan)</option>
                      <option value={3}>Ekstrem (Semua Panel)</option>
                      <option value={0}>Nonaktif (0°)</option>
                    </select>
                  </label>

                  <label className="col-span-2 space-y-1.5">
                    <FieldLabel>
                      Split Batch RIP per Panjang Roll (meter, 0 = 1 halaman)
                    </FieldLabel>
                    <input
                      type="number"
                      min={0}
                      max={50}
                      step={0.5}
                      value={splitMaxM}
                      onChange={(e) => setSplitMaxM(Number(e.target.value))}
                      className="field h-9 font-mono text-xs"
                    />
                  </label>
                </div>
              </PanelCard>
            </section>

            {/* Preview */}
            <section className="space-y-4 lg:col-span-7">
              <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
                {kpi.map((item) => (
                  <div key={item.label} className="card px-3.5 py-3">
                    <div className="text-[10px] uppercase tracking-wider text-[var(--text-muted)]">
                      {item.label}
                    </div>
                    <div
                      className="mt-1 font-mono text-lg font-semibold tabular-nums"
                      style={item.accent ? { color: "var(--accent)" } : undefined}
                    >
                      {item.value}
                    </div>
                  </div>
                ))}
              </div>

              <div className="card p-4 md:p-5">
                <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                  <div className="text-sm font-semibold">
                    Simulasi Layout Roll ({rollW} × {sim.usedLengthCm.toFixed(0)} cm)
                  </div>
                  <div className="flex items-center gap-3 font-mono text-[10px] text-[var(--text-muted)]">
                    <span>Halaman: {sim.pages}</span>
                    {sim.exceedsCount > 0 && (
                      <span className="text-[var(--danger)]">
                        OVER_ROLL: {sim.exceedsCount}
                      </span>
                    )}
                  </div>
                </div>

                <div className="max-h-[620px] overflow-auto rounded-md border border-[var(--border)] bg-[#09090b] p-3">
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
                      fill="#09090b"
                      stroke="#3f3f46"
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
                            stroke="#fe500d"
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

                <div className="mt-3 flex flex-wrap gap-3 text-[11px] text-[var(--text-muted)]">
                  {[
                    { color: "#e4e4e7", label: "Depan" },
                    { color: "#fe500d", label: "Belakang" },
                    { color: "#52525b", label: "Lengan" },
                    { color: "#a1a1aa", label: "Kerah" },
                  ].map((lg) => (
                    <span key={lg.label} className="inline-flex items-center gap-1.5">
                      <span
                        className="size-2.5 rounded-sm border"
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

        {activeTab === "planner" && (
          <div className="grid gap-6 lg:grid-cols-12">
            <section className="lg:col-span-5">
              <PanelCard title="1 Ukuran, Mau Berapa Banyak">
                <div className="grid grid-cols-2 gap-3">
                  <label className="space-y-1.5">
                    <FieldLabel>Ukuran</FieldLabel>
                    <select
                      value={planSize}
                      onChange={(e) => setPlanSize(e.target.value)}
                      className="field h-9 text-xs"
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

                  <label className="space-y-1.5">
                    <FieldLabel>Mau berapa banyak (pcs)</FieldLabel>
                    <input
                      type="number"
                      min={1}
                      max={200}
                      value={planQty}
                      onChange={(e) => setPlanQty(Number(e.target.value))}
                      className="field h-9 font-mono text-xs"
                    />
                  </label>

                  <label className="col-span-2 space-y-1.5">
                    <FieldLabel>Panjang roll tersedia (meter)</FieldLabel>
                    <input
                      type="number"
                      min={1}
                      max={100}
                      step={1}
                      value={planRollM}
                      onChange={(e) => setPlanRollM(Number(e.target.value))}
                      className="field h-9 font-mono text-xs"
                    />
                  </label>
                </div>
                <p className="mt-3 rounded-md border border-[var(--border)] bg-[var(--bg)] px-3 py-2 text-[11px] leading-relaxed text-[var(--text-muted)]">
                  Preset pola, lebar roll, gap, strategi nesting, dan rotasi mengikuti
                  pengaturan di tab Validator &amp; Preview.
                </p>
              </PanelCard>
            </section>

            <section className="space-y-4 lg:col-span-7">
              <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
                {[
                  { label: "Panel / pcs", value: `${plan.panelsPerPiece}` },
                  { label: "Kebutuhan", value: `${plan.neededM.toFixed(2)} m` },
                  { label: "Muat / roll", value: `${plan.capacityPcs} pcs` },
                  { label: "Efisiensi", value: `${plan.efficiencyPct.toFixed(1)}%`, accent: true },
                ].map((item) => (
                  <div key={item.label} className="card px-3.5 py-3">
                    <div className="text-[10px] uppercase tracking-wider text-[var(--text-muted)]">
                      {item.label}
                    </div>
                    <div
                      className="mt-1 font-mono text-lg font-semibold tabular-nums"
                      style={item.accent ? { color: "var(--accent)" } : undefined}
                    >
                      {item.value}
                    </div>
                  </div>
                ))}
              </div>

              <PanelCard
                title={`Rencana ${plan.size} · ${plan.qty} pcs`}
                meta={
                  <span
                    className="font-mono text-[10px] font-semibold"
                    style={{ color: plan.fits ? "var(--success)" : "var(--danger)" }}
                  >
                    {plan.fits ? "MUAT" : "MELEBIHI ROLL"}
                  </span>
                }
              >
                <div className="space-y-1.5 font-mono text-[11px]">
                  {[
                    ["Total panel", `${plan.totalPanels}`],
                    ["Panjang roll tersedia", `${plan.rollLengthM.toFixed(0)} m`],
                    ["Kebutuhan untuk qty ini", `${plan.neededM.toFixed(2)} m`],
                    ["Kapasitas maksimum", `${plan.capacityPcs} pcs`],
                    ["Panel meluber (overflow)", `${plan.exceedsCount}`],
                  ].map(([k, v]) => (
                    <div
                      key={k}
                      className="flex items-center justify-between gap-3 rounded-md border border-[var(--border)] bg-[var(--bg)] px-2.5 py-1.5"
                    >
                      <span className="text-[var(--text-muted)]">{k}</span>
                      <b className="text-[var(--text-primary)]">{v}</b>
                    </div>
                  ))}
                </div>

                <div className="mt-3">
                  <div className="mb-1 flex items-center justify-between text-[10px] uppercase tracking-wider text-[var(--text-muted)]">
                    <span>Pemakaian roll</span>
                    <span>
                      {Math.min(100, (plan.neededM / plan.rollLengthM) * 100).toFixed(0)}%
                    </span>
                  </div>
                  <div className="h-2 overflow-hidden rounded-full bg-[var(--bg)]">
                    <div
                      className="h-full rounded-full"
                      style={{
                        width: `${Math.min(100, (plan.neededM / plan.rollLengthM) * 100)}%`,
                        background: "var(--gradient-brand)",
                      }}
                    />
                  </div>
                </div>
              </PanelCard>
            </section>
          </div>
        )}

        {activeTab === "tags" && (
          <PanelCard title="Daftar Nama Tag & Panel CorelDRAW Object Manager">
            <p className="text-sm leading-relaxed text-[var(--text-secondary)]">
              Klik tombol salin, lalu tempel pada nama objek di docker Objects
              CorelDRAW. Semua objek TAG_* wajib tetap Artistic Text hidup (bukan
              Convert to Curves).
            </p>
            <div className="mt-4 grid gap-2 sm:grid-cols-2 lg:grid-cols-3">
              {TAG_CHEATSHEET.map((item) => (
                <div
                  key={item.tag}
                  className="flex items-start justify-between gap-2 rounded-md border border-[var(--border)] bg-[var(--bg)] p-3"
                >
                  <div>
                    <div className="flex items-center gap-2">
                      <code className="font-mono text-xs font-semibold text-[var(--text-primary)]">
                        {item.tag}
                      </code>
                      <span className="rounded border border-[var(--border)] bg-[var(--surface)] px-1 font-mono text-[9px] text-[var(--text-muted)]">
                        {item.group}
                      </span>
                    </div>
                    <p className="mt-1 text-[11px] leading-relaxed text-[var(--text-muted)]">
                      {item.role}
                    </p>
                  </div>
                  <button
                    onClick={() => handleCopyTag(item.tag)}
                    className="rounded-md border border-[var(--border)] bg-[var(--surface)] p-1.5 text-[var(--text-secondary)] transition-colors hover:border-[var(--accent)] hover:text-[var(--accent)]"
                    title={`Salin ${item.tag}`}
                  >
                    {copiedTag === item.tag ? (
                      <Check className="size-3.5 text-[var(--success)]" />
                    ) : (
                      <Copy className="size-3.5" />
                    )}
                  </button>
                </div>
              ))}
            </div>
          </PanelCard>
        )}

        {activeTab === "install" && (
          <div className="grid gap-4 md:grid-cols-2">
            <div className="card p-5 md:p-6">
              <h2 className="font-display text-lg font-semibold tracking-[-0.02em]">
                Opsi A · Macro CorelDRAW langsung
              </h2>
              <ol className="mt-4 list-decimal space-y-2.5 pl-4 text-sm leading-relaxed text-[var(--text-secondary)]">
                <li>
                  Unduh &amp; ekstrak{" "}
                  <code className="text-[var(--text-primary)]">
                    inTorma-JerseyStudio-v3.1-Plugin.zip
                  </code>
                  .
                </li>
                <li>
                  Buka CorelDRAW, lalu tekan{" "}
                  <code className="text-[var(--text-primary)]">Alt + F11</code> (VBA
                  Editor).
                </li>
                <li>
                  Klik kanan <code className="text-[var(--text-primary)]">GlobalMacros</code>{" "}
                  → Import File → pilih{" "}
                  <code className="text-[var(--text-primary)]">
                    src/vba/inTorma_JerseyStudio_v3.bas
                  </code>
                  .
                </li>
                <li>
                  Simpan (<code className="text-[var(--text-primary)]">Ctrl + S</code>),
                  lalu tutup VBA Editor.
                </li>
                <li>
                  Seleksi grup master jersey di kanvas, jalankan{" "}
                  <code className="text-[var(--text-primary)]">AutoJerseyStudio</code>.
                </li>
              </ol>
            </div>

            <div className="card p-5 md:p-6">
              <h2 className="font-display text-lg font-semibold tracking-[-0.02em]">
                Opsi B · UI lokal + PowerShell COM Bridge
              </h2>
              <ol className="mt-4 list-decimal space-y-2.5 pl-4 text-sm leading-relaxed text-[var(--text-secondary)]">
                <li>
                  Pastikan macro v3.1 sudah terpasang di{" "}
                  <code className="text-[var(--text-primary)]">GlobalMacros</code>.
                </li>
                <li>
                  Klik dua kali{" "}
                  <code className="text-[var(--text-primary)]">
                    Start_inTorma_Studio.bat
                  </code>{" "}
                  di folder hasil ekstrak.
                </li>
                <li>
                  Bridge lokal aktif di{" "}
                  <code className="text-[var(--accent)]">http://127.0.0.1:47890</code>{" "}
                  dan terhubung langsung ke CorelDRAW.
                </li>
                <li>
                  Jalankan Pre-Flight Check, pilih CSV, lalu klik Jalankan untuk
                  otomatisasi langsung ke kanvas CorelDRAW.
                </li>
                <li>
                  Gunakan <code className="text-[var(--text-primary)]">Undo</code> di
                  UI atau <code className="text-[var(--text-primary)]">Ctrl + Z</code>{" "}
                  1× di CorelDRAW untuk membatalkan seluruh CommandGroup.
                </li>
              </ol>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
