'use strict';
/*
 * Converts page HTML into a neutral block model used by the Word, Excel and plain-text exporters.
 *
 * Block types
 *   { t:'p', style:'p'|'h1'..'h6'|'quote'|'pre', align?, list?:{kind:'ul'|'ol', level, n, id}, runs:[Run] }
 *   { t:'table', rows:[[ { blocks:[Block], bg? } ]] }
 *   { t:'img', mime, b64, w, h }
 *   { t:'hr' }
 * Run: { text, b?, i?, u?, s?, sup?, sub?, code?, color?, bg?, href? }  or  { br:true }
 */
(function (g) {
  const MAX_IMG_W = 600;

  // ---------- image size from header bytes ----------
  function b64Head(b64, n) {
    const clean = b64.replace(/\s+/g, '');
    const len = Math.min(clean.length, Math.ceil(n / 3) * 4);
    const bin = atob(clean.slice(0, len - (len % 4)));
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }
  function pngSize(b64) {
    const h = b64Head(b64, 32);
    if (h.length < 24 || h[0] !== 0x89 || h[1] !== 0x50) return null;
    const dv = new DataView(h.buffer);
    return { w: dv.getUint32(16), h: dv.getUint32(20) };
  }
  function gifSize(b64) {
    const h = b64Head(b64, 16);
    if (h.length < 10 || h[0] !== 0x47) return null;
    return { w: h[6] | (h[7] << 8), h: h[8] | (h[9] << 8) };
  }
  function jpegSize(b64) {
    const clean = b64.replace(/\s+/g, '');
    const bin = atob(clean.slice(0, clean.length - (clean.length % 4)));
    const b = (i) => bin.charCodeAt(i);
    if (b(0) !== 0xff || b(1) !== 0xd8) return null;
    let i = 2;
    while (i + 9 < bin.length) {
      if (b(i) !== 0xff) { i++; continue; }
      const m = b(i + 1);
      if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7) || m === 0xff) { i += (m === 0xff ? 1 : 2); continue; }
      const len = (b(i + 2) << 8) | b(i + 3);
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { h: (b(i + 5) << 8) | b(i + 6), w: (b(i + 7) << 8) | b(i + 8) };
      i += 2 + len;
    }
    return null;
  }
  function imageSize(mime, b64) {
    try {
      if (/png/.test(mime)) return pngSize(b64);
      if (/gif/.test(mime)) return gifSize(b64);
      if (/jpe?g/.test(mime)) return jpegSize(b64);
    } catch (_) { /* fall through */ }
    return null;
  }

  // ---------- DOM walk ----------
  const styleOf = (el, prop) => {
    const m = new RegExp('(?:^|;)\\s*' + prop + '\\s*:\\s*([^;]+)', 'i').exec(el.getAttribute('style') || '');
    return m ? m[1].trim() : null;
  };
  function cssColor(v) {
    if (!v) return null;
    let m = /^#([0-9a-f]{6})$/i.exec(v);
    if (m) return m[1].toUpperCase();
    m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(v);
    if (m) return (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase();
    m = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(v);
    if (m) return [m[1], m[2], m[3]].map((x) => Math.min(255, +x).toString(16).padStart(2, '0')).join('').toUpperCase();
    return null;
  }

  class Ctx {
    constructor() { this.blocks = []; this.cur = null; this.listSeq = 0; }
    para(fmt) {
      if (!this.cur) {
        this.cur = { t: 'p', style: fmt.style || 'p', runs: [] };
        if (fmt.align) this.cur.align = fmt.align;
        if (fmt.list) this.cur.list = fmt.list;
      }
      return this.cur;
    }
    flush() {
      if (!this.cur) return;
      const runs = this.cur.runs;
      // trim whitespace at both ends of the paragraph
      while (runs.length && runs[0].text !== undefined && !runs[0].text.trim() && !runs[0].br) runs.shift();
      while (runs.length && runs[runs.length - 1].text !== undefined && !runs[runs.length - 1].text.trim()) runs.pop();
      if (runs.length && runs[0].text !== undefined && this.cur.style !== 'pre') runs[0].text = runs[0].text.replace(/^\s+/, '');
      const last = runs[runs.length - 1];
      if (last && last.text !== undefined && this.cur.style !== 'pre') last.text = last.text.replace(/\s+$/, '');
      const hadAny = runs.length > 0;
      while (runs.length && runs[runs.length - 1].br) runs.pop(); // a trailing <br> is not visible
      if (runs.length || this.cur.list || hadAny) this.blocks.push(this.cur);
      this.cur = null;
    }
    text(txt, fmt) {
      if (fmt.style !== 'pre') txt = txt.replace(/[ \t\r\n\f]+/g, ' ');
      txt = txt.replace(/ /g, ' ');
      if (!txt) return;
      const p = this.para(fmt);
      if (fmt.style !== 'pre') {
        const prev = p.runs[p.runs.length - 1];
        if (!prev || prev.br || /\s$/.test(prev.text || '')) txt = txt.replace(/^ +/, ''); // collapse leading/duplicate space
        if (!txt) return;
      }
      const r = { text: txt };
      for (const k of ['b', 'i', 'u', 's', 'sup', 'sub', 'code', 'color', 'bg', 'href']) if (fmt[k]) r[k] = fmt[k];
      p.runs.push(r);
    }
  }

  const BLOCKISH = new Set(['P', 'DIV', 'UL', 'OL', 'LI', 'TABLE', 'BLOCKQUOTE', 'PRE', 'HR', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6']);

  function walk(node, fmt, ctx) {
    for (const n of node.childNodes) {
      if (n.nodeType === 3) { ctx.text(n.nodeValue, fmt); continue; }
      if (n.nodeType !== 1) continue;
      const t = n.tagName;
      if (/^H[1-6]$/.test(t)) {
        ctx.flush();
        walk(n, Object.assign({}, fmt, { style: 'h' + t[1], b: true, align: alignOf(n, fmt) }), ctx);
        ctx.flush();
      } else if (t === 'P' || t === 'DIV') {
        ctx.flush();
        const before = ctx.blocks.length;
        walk(n, Object.assign({}, fmt, { align: alignOf(n, fmt) }), ctx);
        ctx.flush();
        if (t === 'P' && ctx.blocks.length === before) ctx.blocks.push({ t: 'p', style: fmt.style || 'p', runs: [] }); // intentional empty line
      } else if (t === 'BR') {
        ctx.para(fmt).runs.push({ br: true });
      } else if (t === 'UL' || t === 'OL') {
        ctx.flush();
        const level = (fmt.listLevel === undefined ? -1 : fmt.listLevel) + 1;
        const id = ++ctx.listSeq;
        let k = 0;
        for (const li of n.children) {
          if (li.tagName !== 'LI') continue;
          k++;
          ctx.flush();
          walk(li, Object.assign({}, fmt, { listLevel: level, list: { kind: t === 'OL' ? 'ol' : 'ul', level: Math.min(level, 3), n: k, id } }), ctx);
          ctx.flush();
        }
      } else if (t === 'BLOCKQUOTE') {
        ctx.flush();
        walk(n, Object.assign({}, fmt, { style: 'quote', i: true }), ctx);
        ctx.flush();
      } else if (t === 'PRE') {
        ctx.flush();
        const lines = n.textContent.replace(/\n$/, '').split('\n');
        const p = { t: 'p', style: 'pre', runs: [] };
        lines.forEach((ln, i) => { if (i) p.runs.push({ br: true }); if (ln) p.runs.push({ text: ln, code: true }); });
        ctx.blocks.push(p);
      } else if (t === 'HR') {
        ctx.flush();
        ctx.blocks.push({ t: 'hr' });
      } else if (t === 'TABLE') {
        ctx.flush();
        const rows = [];
        for (const tr of n.querySelectorAll('tr')) {
          if (tr.closest('table') !== n) continue; // nested tables belong to their own cell
          const cells = [];
          for (const td of tr.children) {
            if (td.tagName !== 'TD' && td.tagName !== 'TH') continue;
            const sub = new Ctx();
            walk(td, td.tagName === 'TH' ? Object.assign({}, fmt, { b: true, list: undefined, listLevel: undefined, style: undefined }) : { align: undefined }, sub);
            sub.flush();
            cells.push({ blocks: sub.blocks, bg: cssColor(styleOf(td, 'background-color')) });
          }
          if (cells.length) rows.push(cells);
        }
        if (rows.length) ctx.blocks.push({ t: 'table', rows });
      } else if (t === 'IMG') {
        const m = /^data:(image\/[a-z0-9.+-]+);base64,(.+)$/is.exec(n.getAttribute('src') || '');
        if (!m) continue;
        ctx.flush();
        const mime = m[1].toLowerCase();
        const b64 = m[2].replace(/\s+/g, '');
        const nat = imageSize(mime, b64) || { w: 320, h: 240 };
        let w = nat.w;
        const sw = styleOf(n, 'width') || n.getAttribute('width');
        if (sw) {
          const px = /^([\d.]+)px$/i.exec(sw) || /^([\d.]+)$/.exec(sw);
          const pc = /^([\d.]+)%$/.exec(sw);
          if (px) w = parseFloat(px[1]);
          else if (pc) w = (parseFloat(pc[1]) / 100) * MAX_IMG_W;
        }
        w = Math.max(8, Math.min(MAX_IMG_W, w));
        ctx.blocks.push({ t: 'img', mime, b64, w: Math.round(w), h: Math.round(w * nat.h / nat.w), alt: n.getAttribute('alt') || '' });
      } else if (t === 'INPUT') {
        if ((n.getAttribute('type') || '').toLowerCase() === 'checkbox') ctx.text((n.hasAttribute('checked') || n.checked ? '☑' : '☐') + ' ', fmt);
      } else {
        // inline formatting elements
        const f = Object.assign({}, fmt);
        if (t === 'B' || t === 'STRONG') f.b = true;
        else if (t === 'I' || t === 'EM') f.i = true;
        else if (t === 'U') f.u = true;
        else if (t === 'S' || t === 'STRIKE' || t === 'DEL') f.s = true;
        else if (t === 'SUP') f.sup = true;
        else if (t === 'SUB') f.sub = true;
        else if (t === 'CODE') f.code = true;
        else if (t === 'MARK') f.bg = 'FFF176';
        else if (t === 'A') { const h = n.getAttribute('href'); if (h && !h.startsWith('#')) { f.href = h; f.u = true; f.color = f.color || '0563C1'; } }
        const c = cssColor(styleOf(n, 'color'));
        if (c) f.color = c;
        const bg = cssColor(styleOf(n, 'background-color'));
        if (bg && bg !== 'FFFFFF') f.bg = bg;
        const fw = styleOf(n, 'font-weight');
        if (fw && (/bold/i.test(fw) || parseInt(fw, 10) >= 600)) f.b = true;
        if (/italic/i.test(styleOf(n, 'font-style') || '')) f.i = true;
        const td = (styleOf(n, 'text-decoration') || '') + ' ' + (styleOf(n, 'text-decoration-line') || '');
        if (/underline/i.test(td)) f.u = true;
        if (/line-through/i.test(td)) f.s = true;
        if (BLOCKISH.has(t)) { ctx.flush(); walk(n, f, ctx); ctx.flush(); } else walk(n, f, ctx);
      }
    }
  }
  function alignOf(el, fmt) {
    const a = styleOf(el, 'text-align');
    return a && /^(left|right|center|justify)$/i.test(a) ? a.toLowerCase() : fmt.align;
  }

  function htmlToBlocks(html) {
    const clean = typeof Sanitize !== 'undefined' ? Sanitize.html(html || '') : String(html || '');
    const doc = new DOMParser().parseFromString('<!doctype html><body>' + clean, 'text/html');
    const ctx = new Ctx();
    walk(doc.body, {}, ctx);
    ctx.flush();
    return ctx.blocks;
  }

  /** mode: 'page' | 'section' | 'notebook'. sections: [{name, pages:[{title, level, modified, html}]}] */
  function buildModel(title, mode, sections) {
    return {
      title: String(title || 'Notebook'),
      mode,
      sections: sections.map((s) => ({
        name: String(s.name || ''),
        pages: s.pages.map((p) => ({
          title: String(p.title || 'Untitled page'),
          level: p.level | 0,
          modified: p.modified || null,
          blocks: htmlToBlocks(p.html),
        })),
      })),
    };
  }

  // ---------- plain text ----------
  function runsText(runs) {
    let out = '';
    for (const r of runs) {
      if (r.br) { out += '\n'; continue; }
      out += r.text;
      if (r.href && r.href !== r.text && !/^mailto:/i.test(r.href)) out += ' (' + r.href + ')';
    }
    return out;
  }
  function blocksText(blocks, indent) {
    const lines = [];
    const counters = {};
    for (const b of blocks) {
      if (b.t === 'p') {
        let txt = runsText(b.runs);
        if (b.list) {
          const pad = '  '.repeat(b.list.level);
          const mark = b.list.kind === 'ol' ? b.list.n + '. ' : '- ';
          txt = pad + mark + txt.replace(/\n/g, '\n' + pad + '   ');
        } else if (b.style === 'quote') txt = txt.split('\n').map((l) => '> ' + l).join('\n');
        else if (/^h[1-6]$/.test(b.style)) txt = txt.toUpperCase();
        lines.push(indent + txt.replace(/\n/g, '\n' + indent));
      } else if (b.t === 'table') {
        lines.push(b.rows.map((row) => indent + row.map((c) => blocksText(c.blocks, '').replace(/\s*\n+\s*/g, ' ').trim()).join('\t')).join('\n'));
      } else if (b.t === 'img') lines.push(indent + '[image' + (b.alt ? ': ' + b.alt : '') + ']');
      else if (b.t === 'hr') lines.push(indent + '----------------------------------------');
    }
    // keep list items tight, separate other blocks with blank lines
    let out = '';
    blocks.forEach((b, i) => {
      if (i) out += (b.t === 'p' && b.list && blocks[i - 1].t === 'p' && blocks[i - 1].list && blocks[i - 1].list.id === b.list.id) ? '\n' : '\n\n';
      out += lines[i];
    });
    return out;
  }
  function modelToText(model) {
    const rule = (s, ch) => s + '\n' + ch.repeat(Math.max(3, s.length));
    let out = rule(model.title, '=') + '\n\n';
    for (const s of model.sections) {
      if (model.mode === 'notebook' && s.name) out += rule(s.name, '=') + '\n\n';
      for (const p of s.pages) {
        if (!(model.mode === 'page')) out += rule('  '.repeat(p.level) + p.title, '-') + '\n\n';
        const body = blocksText(p.blocks, '');
        if (body.trim()) out += body + '\n\n';
      }
    }
    return out.replace(/\n{4,}/g, '\n\n\n').trimEnd() + '\n';
  }

  g.ExportModel = { htmlToBlocks, buildModel, modelToText };
  if (typeof module !== 'undefined' && module.exports) module.exports = g.ExportModel;
})(typeof window !== 'undefined' ? window : globalThis);
