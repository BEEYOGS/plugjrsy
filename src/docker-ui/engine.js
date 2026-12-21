/**
 * in.torma Jersey Studio v3.1 — Core JS Engine
 * Parity mirror of src/vba/inTorma_JerseyStudio_v3.bas for:
 *  - CorelDRAW Desktop/Docker UI live roll preview
 *  - Web App Playground & CSV Validator
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.InTormaEngine = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const ADULT_SIZES = ['XXS', 'XS', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL', '5XL', '6XL'];
  const KIDS_SIZES = ['K2', 'K4', 'K6', 'K8', 'K10', 'K12'];

  const PRESETS = {
    1: { id: 1, name: 'Oblong O-Neck Set-In', short: 'O-Neck', stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65, desc: 'Badan +/-2 cm, Lengan W1.5/H1, Kerah W1/H tetap' },
    2: { id: 2, name: 'Oblong V-Neck', short: 'V-Neck', stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65, desc: 'Sama dg O-Neck; jaga sudut V kerah tetap simetris' },
    3: { id: 3, name: 'Raglan Pendek', short: 'Raglan', stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65, desc: 'Pola lengan miring raglan, W1.5 / H1 per size' },
    4: { id: 4, name: 'Set-In + Panel Samping', short: 'Side Panel', stepW: 1.5, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65, desc: 'Badan W1.5 + 2 panel samping W0.25 = total +/-2 cm' },
    5: { id: 5, name: 'Polo / Wangki', short: 'Polo', stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65, desc: 'Placket LOCK tetap, tinggi kerah terkunci' },
    6: { id: 6, name: 'Singlet / Basket', short: 'Singlet', stepW: 2, stepH: 2, slvW: 0, slvH: 0, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 58, desc: 'Tanpa lengan, batas lebar aman nama 58%' },
    7: { id: 7, name: 'Lengan Panjang + Manset', short: 'Long Sleeve', stepW: 2, stepH: 2, slvW: 1.5, slvH: 2, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65, desc: 'Tinggi lengan +/-2 cm, rib manset W0.5 / H tetap' },
    8: { id: 8, name: 'Setelan Atasan + Celana', short: 'Full Set', stepW: 2, stepH: 2, slvW: 1.5, slvH: 1, colW: 1, sideW: 0.25, pantW: 1.5, pantH: 1.5, maxNamePct: 65, desc: 'Atasan lengkap + panel celana depan/belakang +/-1.5 cm' },
  };

  function parseDoubleSafe(txt, fallback) {
    if (txt === null || txt === undefined) return fallback;
    const cleaned = String(txt).trim().replace(',', '.');
    if (!cleaned) return fallback;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : fallback;
  }

  function parseSizeCode(raw) {
    let t = String(raw || '').toUpperCase().replace(/\s+/g, '');
    let extraH = 0;
    const plusIdx = t.indexOf('+');
    if (plusIdx > 0) {
      const ext = t.slice(plusIdx + 1).replace(/CM/g, '').replace(/P/g, '');
      extraH = parseDoubleSafe(ext, 0);
      t = t.slice(0, plusIdx);
    }
    const alias = {
      XXL: '2XL', XXXL: '3XL', XXXXL: '4XL', XXXXXL: '5XL', XXXXXXL: '6XL',
      ANAK_S: 'K4', ANAK_M: 'K6', ANAK_L: 'K8', ANAK_XL: 'K10',
    };
    if (alias[t]) t = alias[t];
    const ai = ADULT_SIZES.indexOf(t);
    if (ai >= 0) return { normSize: t, track: 'ADULT', rank: ai, extraH, valid: true };
    const ki = KIDS_SIZES.indexOf(t);
    if (ki >= 0) return { normSize: t, track: 'KIDS', rank: ki, extraH, valid: true };
    return { normSize: t, track: 'UNKNOWN', rank: 99, extraH: 0, valid: false };
  }

  function detectDelimiter(headerLine) {
    const cS = (headerLine.match(/;/g) || []).length;
    const cC = (headerLine.match(/,/g) || []).length;
    const cT = (headerLine.match(/\t/g) || []).length;
    if (cS >= cC && cS >= cT && cS > 0) return ';';
    if (cT >= cC && cT > 0) return '\t';
    return ',';
  }

  function splitCsvLine(line, delim) {
    const res = [];
    let cur = '';
    let inQ = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        inQ = !inQ;
      } else if (ch === delim && !inQ) {
        res.push(cur.trim());
        cur = '';
      } else {
        cur += ch;
      }
    }
    res.push(cur.trim());
    return res;
  }

  function resolveBadge(row) {
    const mt = (row.modeTeks || 'AUTO').toUpperCase();
    const isDel = (v) => ['-', 'NONE', 'NO', 'KOSONG'].includes(String(v || '').trim().toUpperCase());
    if (mt === 'POLOS_KEEP') return 'POLOS_KEEP';
    if (mt === 'POLOS' || (isDel(row.nama) && isDel(row.nomor))) return 'POLOS';
    if (mt === 'NOPUNG_ONLY' || (isDel(row.nama) && row.nomor && !isDel(row.nomor))) return 'NOPUNG_ONLY';
    if (mt === 'NAPUNG_ONLY' || (row.nama && !isDel(row.nama) && isDel(row.nomor))) return 'NAPUNG_ONLY';
    if (!row.nama && row.nomor) return 'NOPUNG_ONLY';
    if (row.nama && !row.nomor) return 'NAPUNG_ONLY';
    return 'FULL';
  }

  function parseCsvOrders(rawText) {
    let text = String(rawText || '').replace(/^\uFEFF/, '');
    const lines = text.split(/\r?\n/);
    const items = [];
    const rejects = [];
    const warns = [];
    let delim = ';';
    let map = { size: 0, nama: 1, nomor: 2, small: 3, depan: 4, qty: 5, mode: 6, varian: 7, ow: 8, oh: 9, note: 10 };
    let headerChecked = false;

    for (let idx = 0; idx < lines.length; idx++) {
      const rawLine = lines[idx];
      if (!headerChecked && rawLine.trim()) {
        delim = detectDelimiter(rawLine);
        const cols = splitCsvLine(rawLine, delim);
        const h0 = (cols[0] || '').toUpperCase();
        if (['SIZE', 'UKURAN', 'SZ'].includes(h0)) {
          map = { size: -1, nama: -1, nomor: -1, small: -1, depan: -1, qty: -1, mode: -1, varian: -1, ow: -1, oh: -1, note: -1 };
          cols.forEach((col, c) => {
            const k = col.toUpperCase();
            if (['SIZE', 'UKURAN', 'SZ'].includes(k)) map.size = c;
            else if (['NAMA', 'NAPUNG', 'NAMA_PUNGGUNG'].includes(k)) map.nama = c;
            else if (['NOMOR', 'NOPUNG', 'NO_PUNGGUNG'].includes(k)) map.nomor = c;
            else if (['NOMOR_KECIL', 'NOKCL', 'NO_DADA', 'NO_KECIL'].includes(k)) map.small = c;
            else if (['NAMA_DEPAN'].includes(k)) map.depan = c;
            else if (['QTY', 'JUMLAH'].includes(k)) map.qty = c;
            else if (['MODE_TEKS'].includes(k)) map.mode = c;
            else if (['VARIAN', 'TIPE', 'MODEL'].includes(k)) map.varian = c;
            else if (['OVERRIDE_W'].includes(k)) map.ow = c;
            else if (['OVERRIDE_H'].includes(k)) map.oh = c;
            else if (['CATATAN'].includes(k)) map.note = c;
          });
          headerChecked = true;
          continue;
        }
        headerChecked = true;
      }

      const trimmed = rawLine.trim();
      if (!trimmed || trimmed.startsWith('#')) continue;
      const cols = splitCsvLine(rawLine, delim);
      const szRaw = map.size >= 0 ? (cols[map.size] || '') : '';
      const parsedSz = parseSizeCode(szRaw);
      if (!parsedSz.valid) {
        rejects.push({ row: idx + 1, reason: `Size tidak dikenal: '${szRaw}'` });
        continue;
      }
      let qty = map.qty >= 0 && cols[map.qty] ? Math.round(parseDoubleSafe(cols[map.qty], 1)) : 1;
      if (qty < 1) qty = 1;
      if (qty > 200) {
        qty = 200;
        warns.push(`Baris #${idx + 1}: QTY dibatasi maks 200.`);
      }
      const baseRow = {
        rowNum: idx + 1,
        sizeRaw: szRaw,
        sizeLabel: parsedSz.normSize,
        track: parsedSz.track,
        rank: parsedSz.rank,
        extraH: parsedSz.extraH,
        nama: map.nama >= 0 ? (cols[map.nama] || '').trim() : '',
        nomor: map.nomor >= 0 ? (cols[map.nomor] || '').trim() : '',
        small: map.small >= 0 ? (cols[map.small] || '').trim() : '',
        depan: map.depan >= 0 ? (cols[map.depan] || '').trim() : '',
        modeTeks: map.mode >= 0 && cols[map.mode] ? cols[map.mode].trim().toUpperCase() : 'AUTO',
        varian: map.varian >= 0 ? (cols[map.varian] || '').trim().toUpperCase() : '',
        ow: map.ow >= 0 ? parseDoubleSafe(cols[map.ow], 0) : 0,
        oh: map.oh >= 0 ? parseDoubleSafe(cols[map.oh], 0) : 0,
        note: map.note >= 0 ? (cols[map.note] || '').trim() : '',
      };
      baseRow.badge = resolveBadge(baseRow);
      for (let q = 0; q < qty; q++) items.push(Object.assign({}, baseRow));
    }

    // Duplicate back number check (ignore empty/sentinels)
    const seen = new Map();
    items.forEach((it) => {
      const n = String(it.nomor || '').trim();
      if (!n || ['-', 'NONE', 'KEEP', 'NO', 'KOSONG'].includes(n.toUpperCase())) return;
      seen.set(n, (seen.get(n) || 0) + 1);
    });
    const duplicates = [];
    seen.forEach((cnt, num) => {
      if (cnt > 1) {
        duplicates.push({ num, cnt });
        warns.push(`Nomor punggung #${num} dipakai ${cnt}x.`);
      }
    });

    return { delim, items, rejects, warns, duplicates };
  }

  function isRot90Allowed(kind, policy) {
    if (policy === 0) return false;
    if (policy === 1) return ['KERAH', 'LABEL', 'RIB', 'PLACKET'].includes(kind);
    if (policy === 2) return ['KERAH', 'LABEL', 'RIB', 'PLACKET', 'LENGAN'].includes(kind);
    return true;
  }

  function buildPanelsForOrder(items, cfg) {
    const preset = PRESETS[cfg.presetId] || PRESETS[1];
    const baseParsed = parseSizeCode(cfg.baseSize || 'L');
    const baseRank = baseParsed.valid ? baseParsed.rank : 4;
    const baseTrack = baseParsed.valid ? baseParsed.track : 'ADULT';
    const rects = [];

    items.forEach((it, idx) => {
      const delta = it.rank - baseRank;
      let bw = 52 + delta * preset.stepW;
      let bh = 72 + delta * preset.stepH + (it.extraH || 0);
      if (it.track === 'KIDS' && baseTrack === 'ADULT') {
        bw = 38 + (it.rank - 3) * 2;
        bh = 52 + (it.rank - 3) * 3;
      }
      if (it.ow > 0) bw = it.ow;
      if (it.oh > 0) bh = it.oh;
      bw = Math.max(5, bw);
      bh = Math.max(5, bh);

      const tag = it.nomor && it.nomor !== '-' ? `${it.sizeLabel} #${it.nomor}` : it.sizeLabel;
      rects.push({ itemIdx: idx, rank: it.rank, kind: 'DEPAN', label: `${tag} D`, w: bw, h: bh, rot: isRot90Allowed('DEPAN', cfg.rotPolicy) });
      rects.push({ itemIdx: idx, rank: it.rank, kind: 'BELAKANG', label: `${tag} B`, w: bw, h: bh, rot: isRot90Allowed('BELAKANG', cfg.rotPolicy) });

      if (cfg.presetId !== 6) {
        const sw = Math.max(5, 36 + delta * preset.slvW);
        const sh = Math.max(5, (cfg.presetId === 7 ? 56 : 24) + delta * preset.slvH);
        rects.push({ itemIdx: idx, rank: it.rank, kind: 'LENGAN', label: `${it.sizeLabel} L1`, w: sw, h: sh, rot: isRot90Allowed('LENGAN', cfg.rotPolicy) });
        rects.push({ itemIdx: idx, rank: it.rank, kind: 'LENGAN', label: `${it.sizeLabel} L2`, w: sw, h: sh, rot: isRot90Allowed('LENGAN', cfg.rotPolicy) });
      }
      if (cfg.presetId === 4) {
        const pw = Math.max(5, 8 + delta * preset.sideW);
        rects.push({ itemIdx: idx, rank: it.rank, kind: 'SAMPING', label: `${it.sizeLabel} S1`, w: pw, h: bh, rot: false });
        rects.push({ itemIdx: idx, rank: it.rank, kind: 'SAMPING', label: `${it.sizeLabel} S2`, w: pw, h: bh, rot: false });
      }
      rects.push({ itemIdx: idx, rank: it.rank, kind: 'KERAH', label: `K ${it.sizeLabel}`, w: Math.max(5, 42 + delta * preset.colW), h: 4, rot: isRot90Allowed('KERAH', cfg.rotPolicy) });
      rects.push({ itemIdx: idx, rank: it.rank, kind: 'LABEL', label: `SZ`, w: 5, h: 3, rot: isRot90Allowed('LABEL', cfg.rotPolicy) });

      if (cfg.presetId === 8) {
        const cw = Math.max(12, 34 + delta * preset.pantW);
        const ch = Math.max(20, 44 + delta * preset.pantH);
        rects.push({ itemIdx: idx, rank: it.rank, kind: 'CELANA', label: `${it.sizeLabel} CD`, w: cw, h: ch, rot: false });
        rects.push({ itemIdx: idx, rank: it.rank, kind: 'CELANA', label: `${it.sizeLabel} CB`, w: cw, h: ch, rot: false });
      }
    });
    return rects;
  }

  function packSkylineBL(rects, rollW, gap) {
    const sorted = rects.slice().sort((a, b) => (b.h - a.h) || (b.w - a.w));
    let sky = [{ x0: gap, x1: rollW - gap, y: gap }];
    let maxY = gap;
    let exceeds = 0;
    const placed = [];

    for (const r of sorted) {
      const opts = [{ w: r.w, h: r.h, rotated: false }];
      if (r.rot && Math.abs(r.w - r.h) > 0.1) opts.push({ w: r.h, h: r.w, rotated: true });

      let best = null;
      for (const o of opts) {
        if (o.w > rollW - 2 * gap + 0.01) continue;
        for (let si = 0; si < sky.length; si++) {
          // Dua kandidat: rata kiri segmen dan rata kanan segmen ("mentok kanan").
          const cands = [sky[si].x0];
          const rightAligned = sky[si].x1 - o.w;
          if (rightAligned > sky[si].x0 + 0.01) cands.push(rightAligned);
          for (let ci = 0; ci < cands.length; ci++) {
            const x0 = cands[ci];
            if (x0 < gap - 0.01) continue;
            const x1 = x0 + o.w;
            if (x1 > rollW - gap + 0.01) continue;
            let baseY = 0;
            for (let sk = 0; sk < sky.length; sk++) {
              if (sky[sk].x1 <= x0 + 0.01) continue;
              if (sky[sk].x0 >= x1 - 0.01) break;
              if (sky[sk].y > baseY) baseY = sky[sk].y;
            }
            const topY = baseY + o.h;
            if (!best || topY < best.topY - 0.01 || (Math.abs(topY - best.topY) <= 0.01 && x0 < best.x)) {
              best = { x: x0, y: baseY, w: o.w, h: o.h, topY, rotated: o.rotated };
            }
          }
        }
      }

      if (!best) {
        exceeds++;
        best = { x: gap, y: maxY, w: r.w, h: r.h, topY: maxY + r.h, rotated: false, over: true };
      }
      placed.push(Object.assign({}, r, best));
      if (best.y + best.h + gap > maxY) maxY = best.y + best.h + gap;

      const nx0 = best.x;
      const nx1 = Math.min(rollW - gap, best.x + best.w + gap);
      const ny = best.y + best.h + gap;
      const tmp = [];
      for (const s of sky) {
        if (s.x1 <= nx0 + 0.01 || s.x0 >= nx1 - 0.01) {
          tmp.push(s);
        } else {
          if (s.x0 < nx0 - 0.01) tmp.push({ x0: s.x0, x1: nx0, y: s.y });
          if (s.x1 > nx1 + 0.01) tmp.push({ x0: nx1, x1: s.x1, y: s.y });
        }
      }
      tmp.push({ x0: nx0, x1: nx1, y: ny });
      tmp.sort((a, b) => a.x0 - b.x0);
      const merged = [];
      for (const s of tmp) {
        if (s.x1 - s.x0 <= 0.01) continue;
        const last = merged[merged.length - 1];
        if (last && Math.abs(last.y - s.y) <= 0.01 && Math.abs(last.x1 - s.x0) <= 0.01) {
          last.x1 = s.x1;
        } else {
          merged.push({ x0: s.x0, x1: s.x1, y: s.y });
        }
      }
      sky = merged;
    }

    const netArea = placed.reduce((acc, p) => acc + p.w * p.h, 0);
    return { placed, lengthCm: maxY, exceeds, efficiencyPct: rollW * maxY > 0 ? (netArea / (rollW * maxY)) * 100 : 0, netArea };
  }

  function packOrderedShelf(rects, rollW, gap) {
    const sorted = rects.slice().sort((a, b) => (a.rank - b.rank) || (b.h - a.h));
    let cx = gap, cy = gap, rowH = 0, maxY = gap, exceeds = 0;
    const placed = [];
    for (const r of sorted) {
      if (r.w + 2 * gap > rollW) exceeds++;
      if (cx > gap + 0.01 && cx + r.w + gap > rollW) {
        cx = gap; cy += rowH + gap; rowH = 0;
      }
      placed.push(Object.assign({}, r, { x: cx, y: cy, rotated: false }));
      cx += r.w + gap;
      if (r.h > rowH) rowH = r.h;
      if (cy + r.h + gap > maxY) maxY = cy + r.h + gap;
    }
    const netArea = placed.reduce((acc, p) => acc + p.w * p.h, 0);
    return { placed, lengthCm: maxY, exceeds, efficiencyPct: rollW * maxY > 0 ? (netArea / (rollW * maxY)) * 100 : 0, netArea };
  }

  function packSetRingkas(rects, itemCount, rollW, gap) {
    let curY = gap, exceeds = 0;
    const placed = [];
    const loose = [];
    for (let it = 0; it < itemCount; it++) {
      const group = rects.filter((r) => r.itemIdx === it);
      const sumW = group.reduce((a, r) => a + r.w + gap, gap);
      const rowH = Math.max(0, ...group.map((r) => r.h));
      if (sumW <= rollW + 0.01) {
        let cx = gap;
        for (const r of group) {
          placed.push(Object.assign({}, r, { x: cx, y: curY, rotated: false }));
          cx += r.w + gap;
        }
        curY += rowH + gap;
      } else {
        loose.push(...group);
      }
    }
    if (loose.length) {
      const extra = packSkylineBL(loose, rollW, gap);
      exceeds += extra.exceeds;
      extra.placed.forEach((p) => placed.push(Object.assign({}, p, { y: p.y + curY })));
      curY += extra.lengthCm;
    }
    const netArea = placed.reduce((acc, p) => acc + p.w * p.h, 0);
    return { placed, lengthCm: curY, exceeds, efficiencyPct: rollW * curY > 0 ? (netArea / (rollW * curY)) * 100 : 0, netArea };
  }

  function simulateBatch(items, cfg) {
    const rollW = Math.max(20, parseDoubleSafe(cfg.rollWidth, 155));
    const gap = Math.max(0, parseDoubleSafe(cfg.gap, 1));
    const rects = buildPanelsForOrder(items, cfg);
    let result;
    if (cfg.nestMode === 1) result = packSkylineBL(rects, rollW, gap);
    else if (cfg.nestMode === 2) result = packOrderedShelf(rects, rollW, gap);
    else result = packSetRingkas(rects, items.length, rollW, gap);
    const splitMaxM = Math.max(0, parseDoubleSafe(cfg.splitMaxM, 0));
    const pages = splitMaxM > 0 ? Math.max(1, Math.ceil((result.lengthCm / 100) / splitMaxM)) : 1;
    return Object.assign({ panelCount: rects.length, itemCount: items.length, rollW, gap, pages, splitMaxM }, result);
  }

  function simulateAutoFit(name, bodyWidthCm, maxNamePct) {
    const clean = String(name || '').trim().toUpperCase();
    const maxW = bodyWidthCm * (maxNamePct / 100);
    // Rough bold sports-font width heuristic: ~2.1 cm per char at default height 7 cm
    const estW = clean.length * 2.1;
    if (!clean) return { mode: 'DELETE', ratio: 0, widthCm: 0, maxW };
    if (estW <= maxW) return { mode: 'TETAP', ratio: 1, widthCm: estW, maxW };
    const ratio = maxW / estW;
    if (ratio >= 0.68) return { mode: 'PROPORTIONAL', ratio, widthCm: maxW, maxW };
    return { mode: 'CONDENSED_68%', ratio: 0.68, widthCm: maxW, maxW, warn: ratio < 0.4 };
  }

  /**
   * Parse input cepat "1 ukuran, mau berapa banyak".
   * Menerima: `M:5, L:3`, `M x 5`, `XL=2`, dipisah koma / titik koma / baris baru.
   */
  function parseSizeQty(raw) {
    const items = [];
    const rejects = [];
    const tokens = String(raw || '')
      .split(/[\n,;]+/)
      .map((t) => t.trim())
      .filter(Boolean);
    tokens.forEach((token, i) => {
      const m = token.match(/^([A-Za-z0-9+_-]+)\s*(?::|=|x|×|\s)\s*(\d+)$/i);
      if (!m) {
        rejects.push({ token, reason: 'Format tidak dikenal (contoh: M:5)' });
        return;
      }
      const ps = parseSizeCode(m[1]);
      if (!ps.valid) {
        rejects.push({ token, reason: `Size tidak dikenal: ${m[1]}` });
        return;
      }
      let qty = Math.round(parseDoubleSafe(m[2], 1));
      if (qty < 1) qty = 1;
      if (qty > 200) qty = 200;
      const baseRow = {
        rowNum: i + 1,
        sizeRaw: m[1],
        sizeLabel: ps.normSize,
        track: ps.track,
        rank: ps.rank,
        extraH: ps.extraH,
        nama: '',
        nomor: '',
        small: '',
        depan: '',
        modeTeks: 'POLOS',
        varian: '',
        ow: 0,
        oh: 0,
        note: 'size-qty',
      };
      baseRow.badge = resolveBadge(baseRow);
      for (let q = 0; q < qty; q++) items.push(Object.assign({}, baseRow));
    });
    return { items, rejects };
  }

  /**
   * Planner satu ukuran: panel per pcs, kebutuhan meter untuk qty tertentu,
   * dan kapasitas maksimum pcs pada panjang roll (binary search ke simulasi
   * packing yang sama, bukan perkiraan luas).
   */
  function planSingleSize(cfg) {
    const qty = Math.min(200, Math.max(1, Math.round(parseDoubleSafe(cfg.qty, 1))));
    const rollLengthCm = Math.max(10, parseDoubleSafe(cfg.rollLengthM, 25) * 100);
    const baseCfg = Object.assign({}, cfg, { baseSize: cfg.size, splitMaxM: 0 });

    const run = (q) => {
      if (q <= 0) return { placed: [], lengthCm: 0, efficiencyPct: 0, exceeds: 0 };
      const parsed = parseSizeQty(`${cfg.size}:${q}`);
      return simulateBatch(parsed.items, baseCfg);
    };

    const sim = run(qty);
    const panelsPerPiece = qty > 0 ? Math.round(sim.placed.length / qty) : 0;

    let lo = 0;
    let hi = 200;
    while (lo < hi) {
      const mid = Math.floor((lo + hi + 1) / 2);
      if (run(mid).lengthCm <= rollLengthCm + 0.01) lo = mid;
      else hi = mid - 1;
    }

    return {
      size: cfg.size,
      qty,
      panelsPerPiece,
      totalPanels: sim.placed.length,
      neededM: sim.lengthCm / 100,
      efficiencyPct: sim.efficiencyPct,
      capacityPcs: lo,
      rollLengthM: rollLengthCm / 100,
      fits: sim.lengthCm <= rollLengthCm + 0.01,
      exceedsCount: sim.exceeds,
    };
  }

  return {
    ADULT_SIZES,
    KIDS_SIZES,
    PRESETS,
    parseDoubleSafe,
    parseSizeCode,
    detectDelimiter,
    parseCsvOrders,
    parseSizeQty,
    planSingleSize,
    simulateBatch,
    simulateAutoFit,
  };
}));
