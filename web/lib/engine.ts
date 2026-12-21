export type TrackType = "ADULT" | "KIDS";
export type NestMode = 1 | 2 | 3;
export type RotPolicy = 0 | 1 | 2 | 3;

export interface PresetConfig {
  id: number;
  label: string;
  shortDesc: string;
  stepW: number;
  stepH: number;
  slvW: number;
  slvH: number;
  colW: number;
  sideW: number;
  pantW: number;
  pantH: number;
  maxNamePct: number;
}

export const PRESETS: PresetConfig[] = [
  { id: 1, label: "Oblong O-Neck Set-In", shortDesc: "Badan ±2 cm, Lengan 1.5/1, Kerah 1/tetap", stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65 },
  { id: 2, label: "Oblong V-Neck", shortDesc: "Badan ±2 cm, Lengan 1.5/1, Kerah V ±1", stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65 },
  { id: 3, label: "Raglan Pendek", shortDesc: "Lengan Raglan W1.5 / H1", stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65 },
  { id: 4, label: "Set-In + Panel Samping", shortDesc: "Badan W1.5, Samping W0.25", stepW: 1.5, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65 },
  { id: 5, label: "Polo / Wangki", shortDesc: "Placket lock, Kerah H tetap", stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65 },
  { id: 6, label: "Singlet / Basket", shortDesc: "Tanpa lengan, batas nama 58%", stepW: 2, stepH: 2, slvW: 0, slvH: 0, colW: 0.5, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 58 },
  { id: 7, label: "Lengan Panjang + Manset", shortDesc: "Lengan H±2 cm, Rib W0.5", stepW: 2, stepH: 2, slvW: 1.5, slvH: 2, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65 },
  { id: 8, label: "Setelan Atasan + Celana", shortDesc: "Celana ±1.5 cm W & H", stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65 },
];

export const ADULT_SIZES = ["XXS", "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL", "5XL", "6XL"];
export const KIDS_SIZES = ["K2", "K4", "K6", "K8", "K10", "K12"];

export const DEFAULT_CSV = `SIZE;NAMA;NOMOR;NOMOR_KECIL;NAMA_DEPAN;QTY;MODE_TEKS;VARIAN;OVERRIDE_W;OVERRIDE_H;CATATAN
S;DIMAS;7;7;;1;FULL;;;;Full custom normal
M;ANDI;10;1;;1;FULL;;;;Nomor kecil beda
L;MUHAMMAD RIZKY;99;99;;1;FULL;;;;Test auto-fit nama
XL;;07;-;;1;NOPUNG_ONLY;;;;Nopung saja tanpa nokcl
2XL;HENDRA;-;-;;1;NAPUNG_ONLY;;;;Napung saja tanpa nomor
L;-;-;-;;2;POLOS;;;;Polos beda ukuran saja`;

export interface ParsedSize {
  norm: string;
  track: TrackType;
  rank: number;
  extraH: number;
  valid: boolean;
}

export function parseSizeCode(raw: string): ParsedSize {
  let s = (raw || "").trim().toUpperCase().replace(/\s+/g, "");
  let extraH = 0;
  if (s.endsWith("LONG") || s.endsWith("+4")) {
    extraH = 4;
    s = s.replace(/(LONG|\+4)$/, "");
  } else if (s.endsWith("SHORT") || s.endsWith("-4")) {
    extraH = -4;
    s = s.replace(/(SHORT|-4)$/, "");
  }
  const aliases: Record<string, string> = {
    XXL: "2XL",
    XXXL: "3XL",
    XXXXL: "4XL",
    XXXXXL: "5XL",
    XXXXXXL: "6XL",
    "2X": "2XL",
    "3X": "3XL",
    "4X": "4XL",
    "5X": "5XL",
    "6X": "6XL",
  };
  if (aliases[s]) s = aliases[s];
  const adultIdx = ADULT_SIZES.indexOf(s);
  if (adultIdx >= 0) {
    return { norm: s, track: "ADULT", rank: adultIdx, extraH, valid: true };
  }
  const kidsIdx = KIDS_SIZES.indexOf(s);
  if (kidsIdx >= 0) {
    return { norm: s, track: "KIDS", rank: kidsIdx, extraH, valid: true };
  }
  return { norm: s, track: "ADULT", rank: 99, extraH, valid: false };
}

export interface OrderItem {
  rowNum: number;
  size: string;
  track: TrackType;
  rank: number;
  extraH: number;
  nama: string;
  nomor: string;
  nomorKecil: string;
  modeTeks: string;
  varian: string;
  overrideW: number;
  overrideH: number;
  catatan: string;
}

export interface ParseResult {
  items: OrderItem[];
  delimiter: string;
  errors: string[];
  warnings: string[];
  duplicates: string[];
}

function splitLine(line: string, delim: string): string[] {
  const out: string[] = [];
  let cur = "";
  let inQ = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQ && line[i + 1] === '"') {
        cur += '"';
        i++;
      } else {
        inQ = !inQ;
      }
    } else if (ch === delim && !inQ) {
      out.push(cur.trim());
      cur = "";
    } else {
      cur += ch;
    }
  }
  out.push(cur.trim());
  return out;
}

export function parseOrderCsv(rawText: string): ParseResult {
  const clean = (rawText || "").replace(/^\uFEFF/, "").trim();
  if (!clean) {
    return { items: [], delimiter: ";", errors: ["Teks CSV kosong."], warnings: [], duplicates: [] };
  }
  const lines = clean.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const header = lines[0];
  const semi = (header.match(/;/g) || []).length;
  const comma = (header.match(/,/g) || []).length;
  const tab = (header.match(/\t/g) || []).length;
  const delim = tab >= semi && tab >= comma && tab > 0 ? "\t" : semi >= comma ? ";" : ",";

  const cols = splitLine(header, delim).map((c) => c.toUpperCase());
  const idxOf = (names: string[]) => cols.findIndex((c) => names.includes(c));
  const iSize = idxOf(["SIZE", "UKURAN"]);
  const iNama = idxOf(["NAMA", "NAPUNG"]);
  const iNomor = idxOf(["NOMOR", "NOPUNG", "NO"]);
  const iKecil = idxOf(["NOMOR_KECIL", "NOKCL", "NO_KECIL"]);
  const iQty = idxOf(["QTY", "JUMLAH"]);
  const iMode = idxOf(["MODE_TEKS", "MODE"]);
  const iVarian = idxOf(["VARIAN", "VARIANT"]);
  const iOW = idxOf(["OVERRIDE_W", "LEBAR"]);
  const iOH = idxOf(["OVERRIDE_H", "TINGGI"]);
  const iNote = idxOf(["CATATAN", "NOTE"]);

  const errors: string[] = [];
  const warnings: string[] = [];
  const items: OrderItem[] = [];

  if (iSize === -1) {
    errors.push("Kolom SIZE tidak ditemukan pada header CSV.");
    return { items, delimiter: delim, errors, warnings, duplicates: [] };
  }

  for (let r = 1; r < lines.length; r++) {
    const cells = splitLine(lines[r], delim);
    const rawSize = cells[iSize] || "";
    const ps = parseSizeCode(rawSize);
    if (!ps.valid) {
      errors.push(`Baris ${r + 1}: ukuran "${rawSize}" tidak dikenali.`);
      continue;
    }
    const qtyRaw = iQty >= 0 ? parseInt(cells[iQty] || "1", 10) : 1;
    const qty = Number.isFinite(qtyRaw) && qtyRaw > 0 ? Math.min(qtyRaw, 100) : 1;
    const nama = iNama >= 0 ? cells[iNama] || "" : "";
    const nomor = iNomor >= 0 ? cells[iNomor] || "" : "";
    const nomorKecil = iKecil >= 0 ? cells[iKecil] || "" : "";
    const modeTeks = iMode >= 0 ? (cells[iMode] || "FULL").toUpperCase() : "FULL";
    const varian = iVarian >= 0 ? cells[iVarian] || "" : "";
    const overrideW = iOW >= 0 ? parseFloat((cells[iOW] || "0").replace(",", ".")) || 0 : 0;
    const overrideH = iOH >= 0 ? parseFloat((cells[iOH] || "0").replace(",", ".")) || 0 : 0;
    const catatan = iNote >= 0 ? cells[iNote] || "" : "";

    if (ps.track === "KIDS") {
      warnings.push(`Baris ${r + 1}: ukuran anak (${ps.norm}) memakai jalur grading KIDS.`);
    }
    for (let q = 0; q < qty; q++) {
      items.push({
        rowNum: r + 1,
        size: ps.norm,
        track: ps.track,
        rank: ps.rank,
        extraH: ps.extraH,
        nama,
        nomor,
        nomorKecil,
        modeTeks,
        varian,
        overrideW,
        overrideH,
        catatan,
      });
    }
  }

  const seen: Record<string, number> = {};
  const duplicates: string[] = [];
  for (const it of items) {
    const n = it.nomor.trim();
    if (!n || n === "-" || n.toUpperCase() === "KEEP") continue;
    if (seen[n]) {
      if (!duplicates.includes(n)) duplicates.push(n);
    } else {
      seen[n] = 1;
    }
  }
  return { items, delimiter: delim, errors, warnings, duplicates };
}

export interface PackedRect {
  id: string;
  itemIdx: number;
  kind: string;
  size: string;
  label: string;
  x: number;
  y: number;
  w: number;
  h: number;
  rotated: boolean;
  overflow: boolean;
}

export interface NestResult {
  rects: PackedRect[];
  usedLengthCm: number;
  netAreaCm2: number;
  efficiencyPct: number;
  exceedsCount: number;
  pages: number;
}

function canRotate90(kind: string, policy: RotPolicy): boolean {
  if (policy === 0) return false;
  if (policy === 3) return true;
  if (kind === "KERAH" || kind === "RIB" || kind === "LABEL") return true;
  if (policy === 2 && (kind === "LENGAN_KIRI" || kind === "LENGAN_KANAN")) return true;
  return false;
}

interface RawPanel {
  id: string;
  itemIdx: number;
  kind: string;
  size: string;
  rank: number;
  label: string;
  w: number;
  h: number;
  canRot90: boolean;
}

function buildPanels(items: OrderItem[], baseSize: string, preset: PresetConfig, rotPolicy: RotPolicy): RawPanel[] {
  const base = parseSizeCode(baseSize);
  const baseRank = base.valid ? base.rank : 4;
  const baseTrack = base.track;
  const panels: RawPanel[] = [];

  items.forEach((it, idx) => {
    const delta = it.rank - baseRank;
    const isCrossTrack = it.track !== baseTrack && it.track === "KIDS";
    const bodyW = Math.max(20, it.overrideW > 0 ? it.overrideW : isCrossTrack ? 38 + (it.rank - 3) * 2 : 52 + delta * preset.stepW);
    const bodyH = Math.max(25, it.overrideH > 0 ? it.overrideH : isCrossTrack ? 52 + (it.rank - 3) * 3 : 72 + delta * preset.stepH + it.extraH);
    const slvW = Math.max(12, 40 + delta * preset.slvW);
    const slvH = Math.max(12, 26 + delta * preset.slvH);
    const colW = Math.max(20, 44 + delta * preset.colW);
    const lbl = it.nomor && it.nomor !== "-" ? `#${it.nomor}` : it.nama && it.nama !== "-" ? it.nama.slice(0, 8) : "POLOS";

    panels.push({ id: `${idx}-D`, itemIdx: idx, kind: "DEPAN", size: it.size, rank: it.rank, label: `${it.size} D ${lbl}`, w: bodyW, h: bodyH, canRot90: canRotate90("DEPAN", rotPolicy) });
    panels.push({ id: `${idx}-B`, itemIdx: idx, kind: "BELAKANG", size: it.size, rank: it.rank, label: `${it.size} B ${lbl}`, w: bodyW, h: bodyH, canRot90: canRotate90("BELAKANG", rotPolicy) });
    if (preset.id !== 6) {
      panels.push({ id: `${idx}-LK`, itemIdx: idx, kind: "LENGAN_KIRI", size: it.size, rank: it.rank, label: `${it.size} LK`, w: slvW, h: slvH, canRot90: canRotate90("LENGAN_KIRI", rotPolicy) });
      panels.push({ id: `${idx}-LN`, itemIdx: idx, kind: "LENGAN_KANAN", size: it.size, rank: it.rank, label: `${it.size} LN`, w: slvW, h: slvH, canRot90: canRotate90("LENGAN_KANAN", rotPolicy) });
    }
    panels.push({ id: `${idx}-K`, itemIdx: idx, kind: "KERAH", size: it.size, rank: it.rank, label: `${it.size} K`, w: colW, h: 5.5, canRot90: canRotate90("KERAH", rotPolicy) });
    panels.push({ id: `${idx}-LB`, itemIdx: idx, kind: "LABEL", size: it.size, rank: it.rank, label: `${it.size} SZ`, w: 5, h: 3, canRot90: canRotate90("LABEL", rotPolicy) });
    if (preset.id === 8) {
      const pW = Math.max(22, 54 + delta * preset.pantW);
      const pH = Math.max(30, 48 + delta * preset.pantH);
      panels.push({ id: `${idx}-CD`, itemIdx: idx, kind: "CELANA", size: it.size, rank: it.rank, label: `${it.size} CLN`, w: pW, h: pH, canRot90: canRotate90("CELANA", rotPolicy) });
    }
  });
  return panels;
}

interface SkySeg {
  x0: number;
  x1: number;
  y: number;
}

function packSkyline(panels: RawPanel[], rollW: number, gap: number, startYOffset = 0): { packed: PackedRect[]; maxY: number; exceeds: number } {
  const sorted = [...panels].sort((a, b) => (b.h !== a.h ? b.h - a.h : b.w - a.w));
  let sky: SkySeg[] = [{ x0: gap, x1: rollW - gap, y: gap }];
  let maxY = gap;
  let exceeds = 0;
  const packed: PackedRect[] = [];

  for (const p of sorted) {
    const opts: Array<{ w: number; h: number; rot: boolean }> = [{ w: p.w, h: p.h, rot: false }];
    if (p.canRot90 && Math.abs(p.w - p.h) > 0.1) {
      opts.push({ w: p.h, h: p.w, rot: true });
    }

    let best: { x: number; baseY: number; topY: number; w: number; h: number; rot: boolean } | null = null;
    for (const o of opts) {
      if (o.w > rollW - 2 * gap + 0.01) continue;
      for (const seg of sky) {
        // Dua kandidat per segmen: rata kiri, dan rata kanan ("mentok kanan").
        // Rata kanan memakai ruang sisa di ujung segmen yang sering terbuang.
        const candidates = [seg.x0];
        const rightAligned = seg.x1 - o.w;
        if (rightAligned > seg.x0 + 0.01) candidates.push(rightAligned);
        for (const x0 of candidates) {
          if (x0 < gap - 0.01) continue;
          const x1 = x0 + o.w;
          if (x1 > rollW - gap + 0.01) continue;
          let baseY = 0;
          for (const s2 of sky) {
            if (s2.x1 <= x0 + 0.01) continue;
            if (s2.x0 >= x1 - 0.01) break;
            if (s2.y > baseY) baseY = s2.y;
          }
          const topY = baseY + o.h;
          if (!best || topY < best.topY - 0.01 || (Math.abs(topY - best.topY) <= 0.01 && x0 < best.x)) {
            best = { x: x0, baseY, topY, w: o.w, h: o.h, rot: o.rot };
          }
        }
      }
    }

    let overflow = false;
    if (!best) {
      exceeds++;
      overflow = true;
      best = { x: gap, baseY: maxY, topY: maxY + p.h, w: p.w, h: p.h, rot: false };
    }

    packed.push({
      id: p.id,
      itemIdx: p.itemIdx,
      kind: p.kind,
      size: p.size,
      label: p.label,
      x: best.x,
      y: startYOffset + best.baseY,
      w: best.w,
      h: best.h,
      rotated: best.rot,
      overflow,
    });

    const newX0 = best.x;
    const newX1 = Math.min(rollW - gap, best.x + best.w + gap);
    const newY = best.baseY + best.h + gap;
    if (newY > maxY) maxY = newY;

    const nextSky: SkySeg[] = [];
    for (const s of sky) {
      if (s.x1 <= newX0 + 0.01 || s.x0 >= newX1 - 0.01) {
        nextSky.push(s);
      } else {
        if (s.x0 < newX0 - 0.01) nextSky.push({ x0: s.x0, x1: newX0, y: s.y });
        if (s.x1 > newX1 + 0.01) nextSky.push({ x0: newX1, x1: s.x1, y: s.y });
      }
    }
    nextSky.push({ x0: newX0, x1: newX1, y: newY });
    nextSky.sort((a, b) => a.x0 - b.x0);

    const merged: SkySeg[] = [];
    for (const s of nextSky) {
      if (s.x1 - s.x0 <= 0.01) continue;
      const prev = merged[merged.length - 1];
      if (prev && Math.abs(prev.y - s.y) <= 0.01 && Math.abs(prev.x1 - s.x0) <= 0.01) {
        prev.x1 = s.x1;
      } else {
        merged.push({ ...s });
      }
    }
    sky = merged;
  }

  return { packed, maxY, exceeds };
}

export function runSimulation(
  items: OrderItem[],
  baseSize: string,
  presetId: number,
  rollW: number,
  gap: number,
  nestMode: NestMode,
  rotPolicy: RotPolicy,
  splitMaxM: number
): NestResult {
  const preset = PRESETS.find((p) => p.id === presetId) || PRESETS[0];
  const panels = buildPanels(items, baseSize, preset, rotPolicy);
  if (panels.length === 0) {
    return { rects: [], usedLengthCm: 0, netAreaCm2: 0, efficiencyPct: 0, exceedsCount: 0, pages: 1 };
  }

  let packed: PackedRect[] = [];
  let maxY = gap;
  let exceeds = 0;

  if (nestMode === 1) {
    const res = packSkyline(panels, rollW, gap, 0);
    packed = res.packed;
    maxY = res.maxY;
    exceeds = res.exceeds;
  } else if (nestMode === 2) {
    const sorted = [...panels].sort((a, b) => a.rank - b.rank || b.h - a.h);
    let curX = gap;
    let curY = gap;
    let rowH = 0;
    for (const p of sorted) {
      const overflow = p.w + 2 * gap > rollW;
      if (overflow) exceeds++;
      if (curX > gap + 0.01 && curX + p.w + gap > rollW) {
        curX = gap;
        curY += rowH + gap;
        rowH = 0;
      }
      packed.push({
        id: p.id,
        itemIdx: p.itemIdx,
        kind: p.kind,
        size: p.size,
        label: p.label,
        x: curX,
        y: curY,
        w: p.w,
        h: p.h,
        rotated: false,
        overflow,
      });
      curX += p.w + gap;
      if (p.h > rowH) rowH = p.h;
      if (curY + p.h + gap > maxY) maxY = curY + p.h + gap;
    }
  } else {
    let curY = gap;
    const loose: RawPanel[] = [];
    for (let itIdx = 0; itIdx < items.length; itIdx++) {
      const grp = panels.filter((p) => p.itemIdx === itIdx);
      const sumW = grp.reduce((acc, p) => acc + p.w + gap, gap);
      const rowH = grp.reduce((acc, p) => Math.max(acc, p.h), 0);
      if (sumW <= rollW + 0.01) {
        let curX = gap;
        for (const p of grp) {
          packed.push({
            id: p.id,
            itemIdx: p.itemIdx,
            kind: p.kind,
            size: p.size,
            label: p.label,
            x: curX,
            y: curY,
            w: p.w,
            h: p.h,
            rotated: false,
            overflow: false,
          });
          curX += p.w + gap;
        }
        curY += rowH + gap;
      } else {
        loose.push(...grp);
      }
    }
    if (loose.length > 0) {
      const extra = packSkyline(loose, rollW, gap, Math.max(0, curY - gap));
      packed.push(...extra.packed);
      curY += extra.maxY;
      exceeds += extra.exceeds;
    }
    maxY = curY;
  }

  const netAreaCm2 = panels.reduce((acc, p) => acc + p.w * p.h, 0);
  const efficiencyPct = rollW * maxY > 0 ? (netAreaCm2 / (rollW * maxY)) * 100 : 0;
  const maxCm = splitMaxM * 100;
  const pages = maxCm > 10 && maxY > maxCm ? Math.floor((maxY - 0.01) / maxCm) + 1 : 1;

  return {
    rects: packed,
    usedLengthCm: maxY,
    netAreaCm2,
    efficiencyPct,
    exceedsCount: exceeds,
    pages,
  };
}

export interface SizeQtyResult {
  items: OrderItem[];
  errors: string[];
}

/**
 * Parse input cepat "1 ukuran, mau berapa banyak".
 * Menerima: `M:5, L:3`, `M x 5`, `XL=2`, dipisah koma / titik koma / baris baru.
 */
export function parseSizeQtyText(raw: string): SizeQtyResult {
  const items: OrderItem[] = [];
  const errors: string[] = [];
  const tokens = (raw || "")
    .split(/[\n,;]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  tokens.forEach((token, i) => {
    const m = token.match(/^([A-Za-z0-9+_-]+)\s*(?::|=|x|×|\s)\s*(\d+)$/i);
    if (!m) {
      errors.push(`Token "${token}" tidak dikenali. Contoh: M:5 atau L x 3.`);
      return;
    }
    const ps = parseSizeCode(m[1]);
    if (!ps.valid) {
      errors.push(`Ukuran "${m[1]}" tidak dikenali.`);
      return;
    }
    const qty = Math.min(200, Math.max(1, parseInt(m[2], 10) || 1));
    for (let q = 0; q < qty; q++) {
      items.push({
        rowNum: i + 1,
        size: ps.norm,
        track: ps.track,
        rank: ps.rank,
        extraH: ps.extraH,
        nama: "",
        nomor: "",
        nomorKecil: "",
        modeTeks: "POLOS",
        varian: "",
        overrideW: 0,
        overrideH: 0,
        catatan: "size-qty",
      });
    }
  });

  return { items, errors };
}

export interface SizePlan {
  size: string;
  qty: number;
  panelsPerPiece: number;
  totalPanels: number;
  neededM: number;
  efficiencyPct: number;
  capacityPcs: number;
  rollLengthM: number;
  fits: boolean;
  exceedsCount: number;
}

export interface SizePlanOptions {
  size: string;
  qty: number;
  presetId: number;
  rollW: number;
  gap: number;
  nestMode: NestMode;
  rotPolicy: RotPolicy;
  rollLengthM: number;
}

/**
 * Planner satu ukuran: berapa panel per pcs, berapa meter yang dibutuhkan
 * untuk qty tertentu, dan berapa pcs maksimum yang muat pada panjang roll.
 * Kapasitas dicari dengan binary search terhadap simulasi packing yang sama
 * (bukan sekadar perkiraan luas), jadi hasilnya konsisten dengan preview.
 */
export function planSingleSize(opts: SizePlanOptions): SizePlan {
  const qty = Math.min(200, Math.max(1, Math.round(opts.qty || 1)));
  const rollLengthCm = Math.max(10, opts.rollLengthM * 100);

  const run = (q: number) => {
    if (q <= 0) {
      return {
        rects: [],
        usedLengthCm: 0,
        netAreaCm2: 0,
        efficiencyPct: 0,
        exceedsCount: 0,
        pages: 1,
      };
    }
    const { items } = parseSizeQtyText(`${opts.size}:${q}`);
    return runSimulation(
      items,
      opts.size,
      opts.presetId,
      Math.max(20, opts.rollW),
      Math.max(0, opts.gap),
      opts.nestMode,
      opts.rotPolicy,
      0
    );
  };

  const sim = run(qty);
  const panelsPerPiece = qty > 0 ? Math.round(sim.rects.length / qty) : 0;

  let lo = 0;
  let hi = 200;
  while (lo < hi) {
    const mid = Math.floor((lo + hi + 1) / 2);
    if (run(mid).usedLengthCm <= rollLengthCm + 0.01) lo = mid;
    else hi = mid - 1;
  }

  return {
    size: opts.size,
    qty,
    panelsPerPiece,
    totalPanels: sim.rects.length,
    neededM: sim.usedLengthCm / 100,
    efficiencyPct: sim.efficiencyPct,
    capacityPcs: lo,
    rollLengthM: opts.rollLengthM,
    fits: sim.usedLengthCm <= rollLengthCm + 0.01,
    exceedsCount: sim.exceedsCount,
  };
}

export const TAG_CHEATSHEET: Array<{ tag: string; role: string; group: "TEKS" | "PANEL" }> = [
  { tag: "TAG_NAMA", role: "Nama punggung (Artistic Text, auto-fit lebar)", group: "TEKS" },
  { tag: "TAG_NOMOR", role: "Nomor punggung utama (Artistic Text)", group: "TEKS" },
  { tag: "TAG_NOMOR_KECIL", role: "Nomor kecil dada / celana", group: "TEKS" },
  { tag: "TAG_NAMA_DEPAN", role: "Nama / inisial depan opsional", group: "TEKS" },
  { tag: "TAG_SIZE", role: "Label ukuran otomatis (S..6XL / K2..K12)", group: "TEKS" },
  { tag: "TAG_MARKER_SIZE", role: "Teks penanda ukuran di luar pola", group: "TEKS" },
  { tag: "GRP_NAPUNG", role: "Grup teks + ornamen nama punggung", group: "TEKS" },
  { tag: "GRP_NOPUNG", role: "Grup teks + ornamen nomor punggung", group: "TEKS" },
  { tag: "PANEL_DEPAN", role: "Pola badan depan (grading W/H penuh)", group: "PANEL" },
  { tag: "PANEL_BELAKANG", role: "Pola badan belakang (grading W/H penuh)", group: "PANEL" },
  { tag: "PANEL_LENGAN_KIRI", role: "Lengan kiri (W1.5 / H1)", group: "PANEL" },
  { tag: "PANEL_LENGAN_KANAN", role: "Lengan kanan (W1.5 / H1)", group: "PANEL" },
  { tag: "PANEL_LENGAN_SET", role: "Sepasang lengan dalam 1 grup", group: "PANEL" },
  { tag: "PANEL_KERAH", role: "Kerah oblong / V / polo (H terkunci)", group: "PANEL" },
  { tag: "PANEL_RIB_MANSET", role: "Rib / manset lengan panjang", group: "PANEL" },
  { tag: "PANEL_SAMPING_KIRI", role: "Panel samping kiri (W0.25)", group: "PANEL" },
  { tag: "PANEL_SAMPING_KANAN", role: "Panel samping kanan (W0.25)", group: "PANEL" },
  { tag: "PANEL_LABEL_SIZE", role: "Label ukuran dalam leher (ukuran tetap)", group: "PANEL" },
  { tag: "PANEL_CELANA_DEPAN", role: "Celana depan setelan (±1.5 cm)", group: "PANEL" },
  { tag: "PANEL_CELANA_BELAKANG", role: "Celana belakang setelan (±1.5 cm)", group: "PANEL" },
];
