/*
  PDF -> Word (.docx) converter that runs fully in the browser.
  1. pdf.js reads the text, images and ruling lines of every page.
  2. We rebuild them as paragraphs, tables and pictures.
  3. JSZip packs the XML into a .docx file.
  All measurements are in PDF points (1/72 inch), origin at the top left.
*/
const convertPdfToDocx = (() => {
  const SCALE = 2; // page render scale, used to sample colors
  const twip = v => Math.round(v * 20);
  const emu = v => Math.round(v * 12700);
  const esc = s => s
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const measurer = document.createElement("canvas").getContext("2d");

  const mul = (m, n) => [
    m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
    m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
    m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
  const apply = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];

  /* ---------- reading a page ---------- */

  function getObject(page, id) {
    const store = id.startsWith("g_") ? page.commonObjs : page.objs;
    return new Promise(resolve => {
      const timer = setTimeout(() => resolve(null), 4000);
      store.get(id, obj => { clearTimeout(timer); resolve(obj); });
    });
  }

  // turns a pdf.js image object into PNG bytes
  async function imageToPng(img) {
    if (!img || !img.width) return null;
    const c = document.createElement("canvas");
    c.width = img.width; c.height = img.height;
    const ctx = c.getContext("2d");
    if (img.bitmap) {
      ctx.drawImage(img.bitmap, 0, 0);
    } else if (img.data) {
      const out = ctx.createImageData(img.width, img.height);
      const d = img.data, o = out.data;
      if (img.kind === 3) o.set(d);
      else if (img.kind === 2) {
        for (let i = 0, j = 0; j < o.length; i += 3, j += 4) {
          o[j] = d[i]; o[j + 1] = d[i + 1]; o[j + 2] = d[i + 2]; o[j + 3] = 255;
        }
      } else {
        const row = (img.width + 7) >> 3;
        for (let y = 0; y < img.height; y++) for (let x = 0; x < img.width; x++) {
          const v = (d[y * row + (x >> 3)] >> (7 - (x & 7))) & 1 ? 255 : 0;
          const j = (y * img.width + x) * 4;
          o[j] = o[j + 1] = o[j + 2] = v; o[j + 3] = 255;
        }
      }
      ctx.putImageData(out, 0, 0);
    } else return null;
    return canvasToPng(c);
  }
  const canvasToPng = c => new Promise(r => c.toBlob(b => r(b), "image/png"));

  function cropPage(canvas, box) {
    const c = document.createElement("canvas");
    c.width = Math.max(1, Math.round((box.x1 - box.x0) * SCALE));
    c.height = Math.max(1, Math.round((box.y1 - box.y0) * SCALE));
    c.getContext("2d").drawImage(canvas, box.x0 * SCALE, box.y0 * SCALE, c.width, c.height, 0, 0, c.width, c.height);
    return canvasToPng(c);
  }

  // walks the drawing commands to find pictures and straight lines
  async function readGraphics(page, ops, viewport, canvas) {
    const O = pdfjsLib.OPS;
    const images = [], hLines = [], vLines = [];
    let ctm = viewport.transform.slice(), width = 1;
    const stack = [];

    const addLine = (ax, ay, bx, by, thick) => {
      if (Math.abs(ay - by) < 0.8 && Math.abs(ax - bx) > 4)
        hLines.push({ y: (ay + by) / 2, a: Math.min(ax, bx), b: Math.max(ax, bx), w: thick });
      else if (Math.abs(ax - bx) < 0.8 && Math.abs(ay - by) > 4)
        vLines.push({ x: (ax + bx) / 2, a: Math.min(ay, by), b: Math.max(ay, by), w: thick });
    };
    const strokeOps = [O.stroke, O.closeStroke, O.fillStroke, O.eoFillStroke, O.closeFillStroke, O.closeEOFillStroke];
    const fillOps = [O.fill, O.eoFill];

    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i], args = ops.argsArray[i];
      if (fn === O.save) stack.push([ctm.slice(), width]);
      else if (fn === O.restore) { if (stack.length) [ctm, width] = stack.pop(); }
      else if (fn === O.transform) ctm = mul(ctm, args);
      else if (fn === O.setLineWidth) width = args[0];
      else if (fn === O.paintFormXObjectBegin) { stack.push([ctm.slice(), width]); if (args[0]) ctm = mul(ctm, args[0]); }
      else if (fn === O.paintFormXObjectEnd) { if (stack.length) [ctm, width] = stack.pop(); }
      else if (fn === O.constructPath) {
        let next = i + 1;
        while (next < ops.fnArray.length && (ops.fnArray[next] === O.clip || ops.fnArray[next] === O.eoClip)) next++;
        const stroked = strokeOps.includes(ops.fnArray[next]), filled = fillOps.includes(ops.fnArray[next]);
        if (!stroked && !filled) continue;
        const [codes, c] = args;
        const thick = Math.max(0.5, width * Math.hypot(ctm[0], ctm[1]));
        let k = 0, cur = null, start = null;
        for (const code of codes) {
          if (code === O.rectangle) {
            const [x, y, w, h] = [c[k++], c[k++], c[k++], c[k++]];
            const p = apply(ctm, x, y), q = apply(ctm, x + w, y + h);
            const x0 = Math.min(p[0], q[0]), x1 = Math.max(p[0], q[0]);
            const y0 = Math.min(p[1], q[1]), y1 = Math.max(p[1], q[1]);
            if (stroked) {
              addLine(x0, y0, x1, y0, thick); addLine(x0, y1, x1, y1, thick);
              addLine(x0, y0, x0, y1, thick); addLine(x1, y0, x1, y1, thick);
            } else if (y1 - y0 < 2.5) addLine(x0, (y0 + y1) / 2, x1, (y0 + y1) / 2, y1 - y0);
            else if (x1 - x0 < 2.5) addLine((x0 + x1) / 2, y0, (x0 + x1) / 2, y1, x1 - x0);
          } else if (code === O.moveTo) {
            cur = start = apply(ctm, c[k++], c[k++]);
          } else if (code === O.lineTo) {
            const p = apply(ctm, c[k++], c[k++]);
            if (cur && stroked) addLine(cur[0], cur[1], p[0], p[1], thick);
            cur = p;
          } else if (code === O.curveTo) { k += 4; cur = apply(ctm, c[k++], c[k++]); }
          else if (code === O.curveTo2 || code === O.curveTo3) { k += 2; cur = apply(ctm, c[k++], c[k++]); }
          else if (code === O.closePath && cur && start && stroked) addLine(cur[0], cur[1], start[0], start[1], thick);
        }
      }
      else if (fn === O.paintImageXObject || fn === O.paintInlineImageXObject || fn === O.paintImageMaskXObject) {
        const pts = [apply(ctm, 0, 0), apply(ctm, 1, 0), apply(ctm, 0, 1), apply(ctm, 1, 1)];
        const box = {
          x0: Math.max(0, Math.min(...pts.map(p => p[0]))), x1: Math.min(viewport.width, Math.max(...pts.map(p => p[0]))),
          y0: Math.max(0, Math.min(...pts.map(p => p[1]))), y1: Math.min(viewport.height, Math.max(...pts.map(p => p[1])))
        };
        if (box.x1 - box.x0 < 4 || box.y1 - box.y0 < 4) continue;
        const upright = Math.abs(ctm[1]) < 0.01 && Math.abs(ctm[2]) < 0.01 && ctm[0] > 0 && ctm[3] < 0;
        let png = null;
        if (upright && fn !== O.paintImageMaskXObject) {
          const img = fn === O.paintImageXObject ? await getObject(page, args[0]) : args[0];
          png = await imageToPng(img);
        }
        images.push({ ...box, png: png || await cropPage(canvas, box) });
      }
    }
    return { images, hLines, vLines };
  }

  /* ---------- text ---------- */

  function fontInfo(page, id, styles) {
    let font = null;
    try { font = page.commonObjs.get(id); } catch (e) { /* not loaded */ }
    const raw = ((font && font.name) || "").replace(/^[A-Z]{6}\+/, "");
    const bold = !!(font && (font.bold || font.black)) || /bold|black|heavy|semibold|demi/i.test(raw);
    const italic = !!(font && font.italic) || /italic|oblique/i.test(raw);
    let family;
    if (/arial|helvetica|liberationsans/i.test(raw)) family = "Arial";
    else if (/times|liberationserif/i.test(raw)) family = "Times New Roman";
    else if (/courier|liberationmono/i.test(raw)) family = "Courier New";
    else if (/calibri|carlito/i.test(raw)) family = "Calibri";
    else if (/cambria|caladea/i.test(raw)) family = "Cambria";
    else family = raw.split(/[-,]/)[0].replace(/(PSMT|PS|MT)$/, "").replace(/([a-z])([A-Z])/g, "$1 $2");
    if (!family || /^(g_|symbol|wingding)/i.test(family)) {
      const generic = (styles[id] && styles[id].fontFamily) || "";
      family = /monospace/.test(generic) ? "Courier New" : /sans/.test(generic) ? "Arial" : "Times New Roman";
    }
    return { family, bold, italic };
  }

  // picks the text color by looking at the rendered page
  function colorOf(pixels, w, h, box) {
    const x0 = Math.max(0, Math.floor(box.x0 * SCALE)), x1 = Math.min(w, Math.ceil(box.x1 * SCALE));
    const y0 = Math.max(0, Math.floor(box.y0 * SCALE)), y1 = Math.min(h, Math.ceil(box.y1 * SCALE));
    if (x1 <= x0 || y1 <= y0) return "000000";
    const at = (x, y) => { const i = (y * w + x) * 4; return [pixels[i], pixels[i + 1], pixels[i + 2]]; };
    const bg = at(x0, y0);
    let best = bg, far = 0;
    for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) {
      const p = at(x, y);
      const d = Math.abs(p[0] - bg[0]) + Math.abs(p[1] - bg[1]) + Math.abs(p[2] - bg[2]);
      if (d > far) { far = d; best = p; }
    }
    if (far < 40 || (best[0] < 60 && best[1] < 60 && best[2] < 60)) return "000000";
    return best.map(v => v.toString(16).padStart(2, "0")).join("").toUpperCase();
  }

  function readText(page, content, viewport, pixels, cw, ch) {
    const runs = [];
    for (const it of content.items) {
      if (!it.str || !it.str.trim()) continue;
      const t = pdfjsLib.Util.transform(viewport.transform, it.transform);
      const size = Math.round((Math.hypot(t[2], t[3]) || it.height) * 2) / 2;
      if (size < 2) continue;
      const x = t[4], y = t[5]; // y = baseline
      const text = it.str.replace(/[]/g, "•").replace(//g, "➢").replace(//g, "✓");
      runs.push({
        text, x, y, size, w: it.width, ...fontInfo(page, it.fontName, content.styles),
        color: colorOf(pixels, cw, ch, { x0: x, x1: x + it.width, y0: y - size * 0.75, y1: y + size * 0.2 })
      });
    }
    return runs;
  }

  // groups runs that share a baseline; big gaps become separate "parts" (tab stops)
  function toLines(runs) {
    const rows = [];
    for (const r of [...runs].sort((a, b) => a.y - b.y || a.x - b.x)) {
      const row = rows.find(l => Math.abs(l.y - r.y) < Math.max(l.size, r.size) * 0.35);
      if (row) { row.runs.push(r); if (r.size > row.size) { row.size = r.size; row.y = r.y; } }
      else rows.push({ y: r.y, size: r.size, runs: [r] });
    }
    return rows.sort((a, b) => a.y - b.y).map(row => {
      row.runs.sort((a, b) => a.x - b.x);
      const parts = [];
      let end = null;
      for (const r of row.runs) {
        const gap = end === null ? 0 : r.x - end;
        // a bullet or list number gets its own part, so Word keeps the gap as a tab
        const marker = parts.length === 1 && parts[0].runs.length === 1 && MARKER.test(parts[0].runs[0].text) && gap > row.size * 0.3;
        if (end === null || gap > row.size * 1.6 || marker) parts.push({ x: r.x, runs: [], marker });
        const part = parts[parts.length - 1];
        const last = part.runs[part.runs.length - 1];
        const space = last && gap > row.size * 0.18 && !/\s$/.test(last.text) && !/^\s/.test(r.text) ? " " : "";
        if (last && ["family", "size", "bold", "italic", "color", "underline"].every(k => last[k] === r[k])) { last.text += space + r.text; last.w = r.x + r.w - last.x; }
        else { if (space) last.text += space; part.runs.push({ ...r }); }
        end = r.x + r.w;
        part.end = end;
      }
      return { y: row.y, size: row.size, parts, x0: parts[0].x, x1: end };
    });
  }

  const BULLET = /^\s*([•●▪➢✓o\-–*]\s|\(?\d{1,2}[.)]\s|\(?[a-zA-Z][.)]\s)/;
  const MARKER = /^\s*([\u2022\u25CF\u25AA\u27A2\u2713o\-\u2013*]|\(?\d{1,2}[.)]|\(?[a-zA-Z][.)])\s*$/;
  const textOf = line => line.parts.map(p => p.runs.map(r => r.text).join("")).join(" ");
  const sameStyle = (a, b) => {
    const p = a.parts[0].runs[0], q = b.parts[0].runs[0];
    return Math.abs(a.size - b.size) < 0.6 && p.family === q.family && p.color === q.color;
  };

  // joins wrapped lines into one paragraph so the text stays easy to edit
  function toParagraphs(lines, left, right) {
    const paras = [];
    for (const line of lines) {
      const p = paras[paras.length - 1];
      if (p && line.parts.length === 1) {
        const prev = p.lines[p.lines.length - 1];
        const pitch = line.y - prev.y;
        const nextWord = textOf(line).trim().split(/\s+/)[0].length * line.size * 0.5;
        const listItem = p.lines.length === 1 && prev.parts.length === 2 && prev.parts[1].marker;
        if ((prev.parts.length === 1 || listItem) && sameStyle(prev, line) && !BULLET.test(textOf(line)) &&
            pitch < line.size * 2.4 && (!p.pitch || Math.abs(pitch - p.pitch) < 1.5) &&
            prev.x1 > right - Math.max(nextWord, (right - left) * 0.08) &&
            prev.x1 - prev.x0 > (right - left) * 0.6 &&
            (listItem ? Math.abs(line.x0 - prev.parts[1].x) < 3 :
              p.lines.length === 1 ? line.x0 <= prev.x0 + 2 : Math.abs(line.x0 - prev.x0) < 3)) {
          p.lines.push(line);
          p.pitch = pitch;
          continue;
        }
      }
      paras.push({ lines: [line], pitch: 0 });
    }
    return paras;
  }

  /* ---------- tables ---------- */

  const cluster = values => {
    const out = [];
    for (const v of [...values].sort((a, b) => a - b))
      if (!out.length || v - out[out.length - 1] > 3) out.push(v);
    return out;
  };

  function findTables(hLines, vLines, pageW, pageH) {
    const all = [...hLines.map(l => ({ ...l, h: true })), ...vLines.map(l => ({ ...l, h: false }))];
    const parent = all.map((_, i) => i);
    const root = i => parent[i] === i ? i : (parent[i] = root(parent[i]));
    const box = l => l.h ? [l.a, l.y, l.b, l.y] : [l.x, l.a, l.x, l.b];
    for (let i = 0; i < all.length; i++) for (let j = i + 1; j < all.length; j++) {
      const a = box(all[i]), b = box(all[j]);
      if (a[0] <= b[2] + 2 && b[0] <= a[2] + 2 && a[1] <= b[3] + 2 && b[1] <= a[3] + 2) parent[root(i)] = root(j);
    }
    const groups = {};
    all.forEach((l, i) => (groups[root(i)] = groups[root(i)] || []).push(l));

    const tables = [], used = new Set();
    for (const g of Object.values(groups)) {
      const hs = g.filter(l => l.h), vs = g.filter(l => !l.h);
      if (hs.length < 2 || vs.length < 2) continue;
      const xs = cluster(vs.map(l => l.x)), ys = cluster(hs.map(l => l.y));
      if (xs.length < 2 || ys.length < 2) continue;
      const w = xs[xs.length - 1] - xs[0], h = ys[ys.length - 1] - ys[0];
      g.forEach(l => used.add(l.y !== undefined ? `h${l.y}:${l.a}` : `v${l.x}:${l.a}`));
      if (xs.length === 2 && ys.length === 2 && w > pageW * 0.7 && h > pageH * 0.7) continue; // page border
      const hasV = (x, y) => vs.some(l => Math.abs(l.x - x) <= 3 && l.a <= y && l.b >= y);
      const hasH = (y, x) => hs.some(l => Math.abs(l.y - y) <= 3 && l.a <= x && l.b >= x);

      // find merged cells: keep growing while there is no dividing line
      const rows = ys.length - 1, cols = xs.length - 1;
      const owner = Array.from({ length: rows }, () => Array(cols).fill(null));
      const cells = [];
      for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) {
        if (owner[r][c]) continue;
        let cs = 1, rs = 1;
        while (c + cs < cols && !owner[r][c + cs] && !hasV(xs[c + cs], (ys[r] + ys[r + 1]) / 2)) cs++;
        while (r + rs < rows && !hasH(ys[r + rs], (xs[c] + xs[c + 1]) / 2)) rs++;
        const cell = { r, c, rs, cs, x0: xs[c], x1: xs[c + cs], y0: ys[r], y1: ys[r + rs], runs: [] };
        for (let i = r; i < r + rs; i++) for (let j = c; j < c + cs; j++) owner[i][j] = cell;
        cells.push(cell);
      }
      tables.push({ xs, ys, owner, cells, x0: xs[0], x1: xs[cols], y0: ys[0], y1: ys[rows] });
    }
    return { tables, used };
  }

  /* ---------- writing Word XML ---------- */

  function runXml(r, squeeze) {
    const f = esc(r.family);
    const half = Math.max(2, Math.round(r.size * 2));
    return `<w:r><w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/>` +
      (r.bold ? "<w:b/><w:bCs/>" : "") + (r.italic ? "<w:i/><w:iCs/>" : "") +
      `<w:color w:val="${r.color}"/>` + (squeeze ? `<w:spacing w:val="${squeeze}"/>` : "") +
      `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/>` + (r.underline ? '<w:u w:val="single"/>' : "") +
      `</w:rPr><w:t xml:space="preserve">${esc(r.text)}</w:t></w:r>`;
  }

  // if Word's font is wider than the PDF's, tighten the letters so the line does not wrap
  function squeezeFor(run) {
    measurer.font = `${run.italic ? "italic " : ""}${run.bold ? "bold " : ""}${run.size}px "${run.family}", sans-serif`;
    const extra = measurer.measureText(run.text).width - run.w;
    if (!run.w || extra <= 0.5 || !run.text.length) return 0;
    return -Math.min(twip(run.size * 0.08), Math.ceil(twip(extra) / run.text.length));
  }

  function paraXml(p, left, right, before) {
    const first = p.lines[0], multi = p.lines.length > 1;
    const lineH = multi ? p.pitch : first.size * 1.2;
    const x0 = Math.min(...p.lines.map(l => l.x0)), x1 = Math.max(...p.lines.map(l => l.x1));
    const mid = (left + right) / 2;
    let jc = "left", indL = x0 - left, indR = 0, firstLine = 0, tabs = "";

    const centered = p.lines.every(l => l.parts.length === 1 && Math.abs((l.x0 + l.x1) / 2 - (first.x0 + first.x1) / 2) < 3) &&
      x0 - left > 8 && right - x1 > 8 && Math.abs((x0 + x1) / 2 - mid) < 14;

    if (centered) {
      jc = "center";
      const shift = (x0 + x1) / 2 - mid;
      indL = Math.max(0, 2 * shift); indR = Math.max(0, -2 * shift);
    } else if (!multi && first.parts.length === 1 && Math.abs(x1 - right) < 3 && x0 - left > (right - left) * 0.4) {
      jc = "right"; indL = 0; indR = right - x1;
    } else if (multi) {
      indL = p.lines[1].x0 - left;
      firstLine = first.x0 - p.lines[1].x0;
      const body = p.lines.slice(0, -1);
      indR = Math.max(0, right - x1 - 2);
      if (p.lines.length > 2 && body.every(l => x1 - l.x1 < 3)) jc = "both";
    } else {
      tabs = first.parts.slice(1).map(part => `<w:tab w:val="left" w:pos="${twip(part.x - left)}"/>`).join("");
    }

    let runs = "";
    p.lines.forEach((line, i) => {
      line.parts.forEach((part, j) => {
        if (j) runs += "<w:r><w:tab/></w:r>";
        part.runs.forEach((r, k) => {
          let run = r;
          const lastOfLine = j === line.parts.length - 1 && k === part.runs.length - 1;
          if (lastOfLine && i < p.lines.length - 1 && !/[\s-]$/.test(r.text)) run = { ...r, text: r.text + " " };
          runs += runXml(run, multi ? 0 : squeezeFor(r));
        });
      });
    });

    return `<w:p><w:pPr>${tabs ? `<w:tabs>${tabs}</w:tabs>` : ""}` +
      `<w:spacing w:before="${twip(before)}" w:after="0" w:line="${twip(lineH)}" w:lineRule="exact"/>` +
      `<w:ind w:left="${twip(indL)}" w:right="${twip(indR)}"` +
      (firstLine >= 0 ? ` w:firstLine="${twip(firstLine)}"` : ` w:hanging="${twip(-firstLine)}"`) +
      `/><w:jc w:val="${jc}"/></w:pPr>${runs}</w:p>`;
  }

  const spacer = (height, extra = "") =>
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${Math.max(20, twip(height))}" w:lineRule="exact"/>${extra}` +
    `<w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>`;

  // stacks paragraphs from top to bottom, returns XML and where it ended
  function flow(paras, left, right, cursor) {
    let xml = "";
    for (const p of paras) {
      const first = p.lines[0];
      const lineH = p.lines.length > 1 ? p.pitch : first.size * 1.2;
      const before = Math.max(0, first.y - lineH * 0.8 - cursor);
      xml += paraXml(p, left, right, before);
      cursor += before + lineH * p.lines.length;
    }
    return { xml, cursor };
  }

  function tableXml(t, marginL) {
    const side = n => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
    let xml = `<w:tbl><w:tblPr><w:tblW w:w="${twip(t.x1 - t.x0)}" w:type="dxa"/>` +
      `<w:tblInd w:w="${twip(t.x0 - marginL)}" w:type="dxa"/>` +
      `<w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(side).join("")}</w:tblBorders>` +
      `<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>` +
      t.xs.slice(1).map((x, i) => `<w:gridCol w:w="${twip(x - t.xs[i])}"/>`).join("") + "</w:tblGrid>";

    for (let r = 0; r < t.ys.length - 1; r++) {
      xml += `<w:tr><w:trPr><w:trHeight w:val="${twip(t.ys[r + 1] - t.ys[r] - 0.5)}" w:hRule="atLeast"/></w:trPr>`;
      for (let c = 0; c < t.xs.length - 1;) {
        const cell = t.owner[r][c];
        const start = cell.r === r;
        xml += `<w:tc><w:tcPr><w:tcW w:w="${twip(t.xs[c + cell.cs] - t.xs[c])}" w:type="dxa"/>` +
          (cell.cs > 1 ? `<w:gridSpan w:val="${cell.cs}"/>` : "") +
          (cell.rs > 1 ? `<w:vMerge w:val="${start ? "restart" : "continue"}"/>` : "") +
          (cell.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${cell.fill}"/>` : "") + "</w:tcPr>";
        let body = "";
        if (start && cell.runs.length) body = flow(toParagraphs(toLines(cell.runs), cell.x0 + 3, cell.x1 - 3), cell.x0, cell.x1, cell.y0).xml;
        xml += (body || spacer(1)) + "</w:tc>";
        c += cell.cs;
      }
      xml += "</w:tr>";
    }
    return xml + "</w:tbl>";
  }

  function pictureXml(img, rid, id, behind) {
    const w = emu(img.x1 - img.x0), h = emu(img.y1 - img.y0);
    return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${id}" behindDoc="${behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${emu(img.x0)}</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="page"><wp:posOffset>${emu(img.y0)}</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="${w}" cy="${h}"/><wp:wrapNone/><wp:docPr id="${id}" name="Picture ${id}"/>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>` +
      `<pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      `</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  }

  /* ---------- one page ---------- */

  async function convertPage(page, media) {
    const viewport = page.getViewport({ scale: 1 });
    const W = viewport.width, H = viewport.height;
    const canvas = document.createElement("canvas");
    canvas.width = Math.ceil(W * SCALE); canvas.height = Math.ceil(H * SCALE);
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    await page.render({ canvasContext: ctx, viewport: page.getViewport({ scale: SCALE }), intent: "print" }).promise;
    const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data;

    const ops = await page.getOperatorList();
    const content = await page.getTextContent();
    let runs = readText(page, content, viewport, pixels, canvas.width, canvas.height);
    const { images, hLines, vLines } = await readGraphics(page, ops, viewport, canvas);
    const { tables, used } = findTables(hLines, vLines, W, H);

    // thin lines right under text are underlines, the others are divider lines
    const rules = [];
    for (const l of hLines) {
      if (used.has(`h${l.y}:${l.a}`)) continue;
      const under = runs.filter(r => l.y - r.y > -0.5 && l.y - r.y < r.size * 0.3 && r.x >= l.a - 3 && r.x + r.w <= l.b + 3);
      if (under.length) under.forEach(r => (r.underline = true));
      else if (l.b - l.a > 40) rules.push(l);
    }

    // put text that sits inside a table into its cell
    runs = runs.filter(r => {
      const cx = r.x + Math.min(r.w, 4) / 2, cy = r.y - r.size * 0.3;
      for (const t of tables) {
        const cell = t.cells.find(c => cx >= c.x0 && cx <= c.x1 && cy >= c.y0 && cy <= c.y1);
        if (cell) { cell.runs.push(r); return false; }
      }
      return true;
    });
    for (const t of tables) for (const c of t.cells) {
      const i = (Math.round((c.y0 + 2) * SCALE) * canvas.width + Math.round((c.x0 + 2) * SCALE)) * 4;
      const rgb = [pixels[i], pixels[i + 1], pixels[i + 2]];
      if (rgb.some(v => v < 248) && rgb.reduce((a, b) => a + b) > 150)
        c.fill = rgb.map(v => v.toString(16).padStart(2, "0")).join("").toUpperCase();
    }

    const lines = toLines(runs);
    const boxes = [...lines, ...tables, ...rules.map(l => ({ x0: l.a, x1: l.b }))];
    const marginL = boxes.length ? Math.max(14, Math.min(...boxes.map(b => b.x0))) : 36;
    const maxX = boxes.length ? Math.max(...boxes.map(b => b.x1)) : W - 36;
    const marginR = Math.max(10, Math.min(marginL, W - maxX));
    const right = W - marginR;

    const blocks = [
      ...toParagraphs(lines, marginL, maxX).map(p => ({ top: p.lines[0].y - p.lines[0].size, para: p })),
      ...tables.map(t => ({ top: t.y0, table: t })),
      ...rules.map(l => ({ top: l.y, rule: l }))
    ].sort((a, b) => a.top - b.top);

    const tops = blocks.map(b => b.para ? b.para.lines[0].y - b.para.lines[0].size * 0.96 : b.top);
    const marginT = Math.max(0, Math.min(72, ...tops));
    let cursor = marginT, body = "";

    for (const b of blocks) {
      if (b.para) {
        const res = flow([b.para], marginL, right, cursor);
        body += res.xml; cursor = res.cursor;
      } else if (b.table) {
        if (b.table.y0 - cursor > 1) body += spacer(b.table.y0 - cursor);
        body += tableXml(b.table, marginL);
        cursor = b.table.y1;
      } else {
        const height = Math.max(1, b.rule.y - cursor);
        body += spacer(height,
          `<w:pBdr><w:bottom w:val="single" w:sz="${Math.min(48, Math.max(4, Math.round(b.rule.w * 8)))}" w:space="0" w:color="000000"/></w:pBdr>` +
          `<w:ind w:left="${twip(b.rule.a - marginL)}" w:right="${twip(right - b.rule.b)}"/>`);
        cursor += height;
      }
    }

    let pictures = "";
    for (const img of images) {
      media.push(img.png);
      const n = media.length;
      const covers = (img.x1 - img.x0) * (img.y1 - img.y0) > W * H * 0.7;
      const underText = lines.some(l => l.y > img.y0 && l.y < img.y1 && l.x0 < img.x1 && l.x1 > img.x0);
      pictures += pictureXml(img, "rIdImg" + n, n, covers || underText);
    }
    // the first paragraph of a page holds its pictures
    const anchor = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>${pictures}</w:p>`;

    const sect = `<w:sectPr><w:pgSz w:w="${twip(W)}" w:h="${twip(H)}"${W > H ? ' w:orient="landscape"' : ""}/>` +
      `<w:pgMar w:top="${twip(marginT)}" w:right="${twip(marginR)}" w:bottom="0" w:left="${twip(marginL)}" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
    return { body: anchor + body, sect, hasText: content.items.some(i => i.str.trim()) };
  }

  /* ---------- the .docx package ---------- */

  async function buildDocx(pages, media) {
    const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
    const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    const body = pages.map((p, i) => i < pages.length - 1
      ? p.body + spacer(1, p.sect) // ends this page's section
      : p.body + p.sect).join("");

    const zip = new JSZip();
    zip.file("[Content_Types].xml", head +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
    zip.file("_rels/.rels", head +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    zip.file("word/styles.xml", head + `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>` +
      '<w:pPrDefault><w:pPr><w:spacing w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>');
    zip.file("word/_rels/document.xml.rels", head +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      media.map((_, i) => `<Relationship Id="rIdImg${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image${i + 1}.png"/>`).join("") +
      "</Relationships>");
    zip.file("word/document.xml", `${head}<w:document ${NS}><w:body>${body}</w:body></w:document>`);
    media.forEach((png, i) => zip.file(`word/media/image${i + 1}.png`, png));
    return zip.generateAsync({
      type: "blob", compression: "DEFLATE",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    });
  }

  return async function (data, onProgress) {
    const pdf = await pdfjsLib.getDocument({ data }).promise;
    const pages = [], media = [];
    for (let n = 1; n <= pdf.numPages; n++) {
      onProgress(n, pdf.numPages);
      const page = await pdf.getPage(n);
      pages.push(await convertPage(page, media));
      page.cleanup();
    }
    await pdf.destroy();
    return { blob: await buildDocx(pages, media), hasText: pages.some(p => p.hasText) };
  };
})();
