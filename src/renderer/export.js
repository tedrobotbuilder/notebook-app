'use strict';
/* Export pages / notebooks to standalone HTML or Markdown. */
(function (g) {
  const esc = (s) => Sanitize.escapeHtml(s);

  const CSS = 'body{font:15px/1.55 "Segoe UI",system-ui,sans-serif;max-width:860px;margin:2rem auto;padding:0 1rem;color:#222}' +
    'h1.page{font-size:1.7rem;margin-bottom:.2rem}.meta{color:#777;font-size:.8rem;margin-bottom:1rem}' +
    'img{max-width:100%}table{border-collapse:collapse}td,th{border:1px solid #bbb;padding:4px 8px}' +
    'blockquote{border-left:3px solid #bbb;margin-left:0;padding-left:1rem;color:#555}pre{background:#f4f4f4;padding:.6rem;overflow:auto}' +
    'section.sec{margin-top:3rem;border-top:4px solid #7719aa;padding-top:1rem}article{margin:2rem 0;padding-bottom:1rem;border-bottom:1px solid #ddd}';

  // Extra rules for PDF output: full-width text, every page starts on a new sheet, no stray breaks inside rows/images.
  const PRINT_CSS = 'body{max-width:none;margin:0;padding:0;font-size:11pt}article{border-bottom:0;margin:0;padding:0}.pg{break-before:page}.sec>.pg:first-of-type{break-before:auto}' +
    'section.sec{break-before:page;margin-top:0;border-top:0;padding-top:0}' +
    'h1.page{font-size:18pt;margin-top:0}tr,img{break-inside:avoid}h1,h2,h3{break-after:avoid}pre{white-space:pre-wrap}' +
    'a{color:#0563c1}.toc a{text-decoration:none}';
  const PRINT_CSP = '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; style-src \'unsafe-inline\'">';

  function doc(title, body, print) {
    return '<!doctype html>\n<html lang="en"><head><meta charset="utf-8">' + (print ? PRINT_CSP : '') + '<title>' + esc(title) + '</title><style>' + CSS + (print ? PRINT_CSS : '') + '</style></head><body>\n' + body + '\n</body></html>\n';
  }

  function pageBlock(page, tag) {
    return '<article><h1 class="page">' + esc(page.title || 'Untitled page') + '</h1><div class="meta">' +
      esc(new Date(page.modified || Date.now()).toLocaleString()) + '</div>' + Sanitize.html(page.html) + '</article>';
  }

  function pageHtml(page, opts) {
    return doc(page.title || 'Page', pageBlock(page), opts && opts.print);
  }

  function notebookHtml(nb, opts) {
    let toc = '<h1>' + esc(nb.title) + '</h1><ul class="toc">';
    let body = '';
    nb.sections.forEach((s, si) => {
      toc += '<li><a href="#s' + si + '">' + esc(s.name) + '</a><ul>';
      body += '<section class="sec" id="s' + si + '"><h2>' + esc(s.name) + '</h2>';
      s.pages.forEach((p, pi) => {
        toc += '<li><a href="#p' + si + '-' + pi + '">' + esc(p.title || 'Untitled page') + '</a></li>';
        body += '<div class="pg" id="p' + si + '-' + pi + '">' + pageBlock(p) + '</div>';
      });
      toc += '</ul></li>';
      body += '</section>';
    });
    return doc(nb.title, toc + '</ul>' + body, opts && opts.print);
  }

  // ---------- HTML -> Markdown ----------
  const escText = (t) => t.replace(/ /g, ' ').replace(/\s+/g, ' ').replace(/([\\`*_[\]])/g, '\\$1');

  function walk(node, depth) {
    let out = '';
    for (const n of node.childNodes) {
      if (n.nodeType === 3) { out += escText(n.nodeValue); continue; }
      if (n.nodeType !== 1) continue;
      const t = n.tagName;
      if (/^H[1-6]$/.test(t)) out += '\n\n' + '#'.repeat(Number(t[1])) + ' ' + walk(n, depth).trim() + '\n\n';
      else if (t === 'P' || t === 'DIV') out += '\n\n' + walk(n, depth).trim() + '\n\n';
      else if (t === 'BR') out += '  \n';
      else if (t === 'B' || t === 'STRONG') { const s = walk(n, depth); out += s.trim() ? '**' + s.trim() + '**' : s; }
      else if (t === 'I' || t === 'EM') { const s = walk(n, depth); out += s.trim() ? '*' + s.trim() + '*' : s; }
      else if (t === 'S' || t === 'STRIKE' || t === 'DEL') { const s = walk(n, depth); out += s.trim() ? '~~' + s.trim() + '~~' : s; }
      else if (t === 'U') out += '<u>' + walk(n, depth) + '</u>';
      else if (t === 'CODE') out += '`' + n.textContent + '`';
      else if (t === 'PRE') out += '\n\n```\n' + n.textContent.replace(/\n$/, '') + '\n```\n\n';
      else if (t === 'A') out += '[' + walk(n, depth).trim() + '](' + (n.getAttribute('href') || '') + ')';
      else if (t === 'IMG') out += '![' + (n.getAttribute('alt') || 'image') + '](' + (n.getAttribute('src') || '') + ')';
      else if (t === 'HR') out += '\n\n---\n\n';
      else if (t === 'INPUT') out += n.hasAttribute('checked') || n.checked ? '[x] ' : '[ ] ';
      else if (t === 'BLOCKQUOTE') out += '\n\n' + walk(n, depth).trim().split('\n').map((l) => '> ' + l).join('\n') + '\n\n';
      else if (t === 'UL' || t === 'OL') out += '\n' + list(n, depth) + '\n';
      else if (t === 'TABLE') out += '\n\n' + table(n) + '\n\n';
      else out += walk(n, depth);
    }
    return out;
  }

  function list(n, depth) {
    let i = 0;
    let out = '';
    for (const li of n.children) {
      if (li.tagName !== 'LI') continue;
      i++;
      const marker = n.tagName === 'OL' ? i + '. ' : '- ';
      const body = walk(li, depth + 1).trim().replace(/\n{2,}/g, '\n');
      out += '   '.repeat(depth) + marker + body + '\n';
    }
    return out;
  }

  function table(n) {
    const rows = Array.from(n.querySelectorAll('tr')).map((tr) =>
      Array.from(tr.children).map((c) => walk(c, 0).trim().replace(/\n+/g, ' ').replace(/\|/g, '\\|')));
    if (!rows.length) return '';
    const width = Math.max(...rows.map((r) => r.length));
    const pad = (r) => { const x = r.slice(); while (x.length < width) x.push(''); return '| ' + x.join(' | ') + ' |'; };
    const lines = [pad(rows[0]), '| ' + Array(width).fill('---').join(' | ') + ' |'];
    rows.slice(1).forEach((r) => lines.push(pad(r)));
    return lines.join('\n');
  }

  function htmlToMd(html) {
    const doc2 = new DOMParser().parseFromString('<!doctype html><body>' + Sanitize.html(html), 'text/html');
    return walk(doc2.body, 0).replace(/[ \t]+\n/g, (m) => (m.startsWith('  ') && m.length === 3 ? m : '\n')).replace(/\n{3,}/g, '\n\n').trim() + '\n';
  }

  function pageMd(page) {
    return '# ' + (page.title || 'Untitled page') + '\n\n' + htmlToMd(page.html);
  }

  function notebookMd(nb) {
    let out = '# ' + nb.title + '\n\n';
    for (const s of nb.sections) {
      out += '## ' + s.name + '\n\n';
      for (const p of s.pages) out += '### ' + (p.title || 'Untitled page') + '\n\n' + htmlToMd(p.html) + '\n';
    }
    return out;
  }

  g.Exporter = { pageHtml, notebookHtml, pageMd, notebookMd, htmlToMd };
})(typeof window !== 'undefined' ? window : globalThis);
