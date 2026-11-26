'use strict';
/* HTML sanitizer for note content: whitelist of tags, attributes and CSS. */
(function (g) {
  const ALLOWED = new Set(['A', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'DEL', 'SUB', 'SUP', 'MARK', 'SPAN', 'DIV', 'P', 'BR', 'HR',
    'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'LI', 'BLOCKQUOTE', 'PRE', 'CODE', 'TABLE', 'THEAD', 'TBODY', 'TFOOT', 'TR', 'TD', 'TH',
    'COLGROUP', 'COL', 'IMG', 'INPUT']);
  const DROP = new Set(['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'LINK', 'META', 'BASE', 'FORM', 'TEMPLATE', 'NOSCRIPT', 'SVG', 'MATH',
    'TITLE', 'HEAD', 'VIDEO', 'AUDIO', 'CANVAS', 'APPLET', 'FRAME', 'FRAMESET', 'SELECT', 'TEXTAREA', 'BUTTON']);
  const STYLE_PROPS = new Set(['color', 'background-color', 'font-weight', 'font-style', 'text-decoration', 'text-decoration-line',
    'text-align', 'margin-left', 'padding-left', 'width']);
  const IMG_SRC = /^data:image\/(png|jpe?g|gif|webp|bmp);base64,[A-Za-z0-9+/=\s]+$/i;
  const SAFE_URL = /^(https?:|mailto:|tel:|#)/i;

  function cleanStyle(value) {
    const kept = [];
    for (const decl of String(value).split(';')) {
      const i = decl.indexOf(':');
      if (i < 1) continue;
      const prop = decl.slice(0, i).trim().toLowerCase();
      const val = decl.slice(i + 1).trim();
      if (!STYLE_PROPS.has(prop) || val.length > 80) continue;
      if (/url\(|expression|javascript|@import|\\|[<>]/i.test(val)) continue;
      kept.push(prop + ':' + val);
    }
    return kept.join(';');
  }

  function cleanAttrs(el) {
    const tag = el.tagName;
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();
      const val = attr.value;
      let keep = false;
      if (name === 'style') {
        const s = cleanStyle(val);
        if (s) { el.setAttribute('style', s); keep = true; }
      } else if (tag === 'A' && name === 'href') keep = SAFE_URL.test(val.trim());
      else if (tag === 'A' && name === 'title') keep = true;
      else if (tag === 'IMG' && name === 'src') keep = IMG_SRC.test(val.trim());
      else if (tag === 'IMG' && name === 'alt') keep = true;
      else if (tag === 'IMG' && (name === 'width' || name === 'height')) keep = /^\d{1,4}%?$/.test(val.trim());
      else if ((tag === 'TD' || tag === 'TH') && (name === 'colspan' || name === 'rowspan')) keep = /^\d{1,3}$/.test(val.trim());
      else if (tag === 'INPUT' && (name === 'type' || name === 'checked')) keep = true;
      if (!keep) el.removeAttribute(attr.name);
    }
  }

  function clean(node) {
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType === 3) continue;
      if (child.nodeType !== 1) { child.remove(); continue; }
      const tag = child.tagName;
      if (DROP.has(tag)) { child.remove(); continue; }
      if (tag === 'INPUT' && (child.getAttribute('type') || '').toLowerCase() !== 'checkbox') { child.remove(); continue; }
      if (tag === 'IMG' && !IMG_SRC.test((child.getAttribute('src') || '').trim())) { child.remove(); continue; }
      if (!ALLOWED.has(tag)) { clean(child); child.replaceWith(...Array.from(child.childNodes)); continue; }
      cleanAttrs(child);
      clean(child);
    }
  }

  function html(input) {
    const doc = new DOMParser().parseFromString('<!doctype html><body>' + String(input == null ? '' : input), 'text/html');
    clean(doc.body);
    return doc.body.innerHTML;
  }

  function escapeHtml(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function plainText(input) {
    const doc = new DOMParser().parseFromString('<!doctype html><body>' + String(input || ''), 'text/html');
    doc.querySelectorAll('script,style').forEach((n) => n.remove());
    return (doc.body.textContent || '').replace(/\s+/g, ' ').trim();
  }

  g.Sanitize = { html, escapeHtml, plainText };
})(typeof window !== 'undefined' ? window : globalThis);
