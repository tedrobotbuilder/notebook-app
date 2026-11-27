'use strict';
(() => {
  const $ = (s, r = document) => r.querySelector(s);
  const api = window.api;
  const COLORS = ['#7b83eb', '#e3008c', '#f7630c', '#c19c00', '#00b294', '#0078d4', '#8e8cd8', '#69797e', '#107c10', '#d13438'];
  const COLOR_NAMES = ['Indigo', 'Magenta', 'Orange', 'Gold', 'Teal', 'Blue', 'Lavender', 'Grey', 'Green', 'Red'];
  const uid = () => (window.crypto && crypto.randomUUID ? crypto.randomUUID() : 'id-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 10));
  const now = () => Date.now();

  const editor = $('#editor');
  const titleInput = $('#page-title');
  const blockSelect = $('#block-select');

  const state = { nb: null, path: null, dirty: false, rev: 0, sectionId: null, pageId: null, search: '' };
  const lastPage = {};
  const textCache = new Map();
  let editorPageId = null;
  let editorDirty = false;
  let savedRange = null;
  let saving = false;
  let pendingSave = false;
  let dragId = null;
  let captureTimer = null;
  let saveTimer = null;
  let toastTimer = null;

  // ---------------------------------------------------------------- model
  function newPage(title = 'Untitled page', html = '<p><br></p>') {
    return { id: uid(), title, html, created: now(), modified: now() };
  }
  function newSection(name = 'New Section', color) {
    return { id: uid(), name, color: color || COLORS[Math.floor(Math.random() * COLORS.length)], pages: [newPage()] };
  }
  function blankNotebook() {
    return { format: 'standalone-notebook', version: 1, title: 'Untitled notebook', sections: [newSection('Quick Notes', COLORS[0])] };
  }
  function welcomeNotebook() {
    const html = '<h2>Welcome to Notebook</h2>' +
      '<p>This is a stand-alone notebook with sections, pages and rich text, in the style of OneNote.</p>' +
      '<ul><li>Add sections with <b>+</b> above and pages with <b>+ Add page</b> on the right. Right-click either to rename, recolour, reorder or delete.</li>' +
      '<li>Drag pages in the list to reorder them. Paste or drop pictures straight into a page.</li>' +
      '<li>Use <b>File &gt; Open…</b> to open a OneNote <b>.one</b> or <b>.onepkg</b> file. Text and images are recovered into a new notebook; your original file is never changed.</li>' +
      '<li>Press <b>Ctrl+S</b> to save as a <b>.nbk</b> notebook file. After the first save, changes autosave.</li>' +
      '<li>Export a page or the whole notebook to HTML or Markdown from the File menu.</li></ul>' +
      '<p><input type="checkbox">&nbsp;Try ticking this to-do box.</p>';
    const nb = blankNotebook();
    nb.title = 'My Notebook';
    nb.sections[0].pages = [newPage('Welcome', html)];
    return nb;
  }
  function normalizeNotebook(d) {
    if (!d || typeof d !== 'object' || !Array.isArray(d.sections)) throw new Error('This is not a valid notebook file.');
    const nb = { format: 'standalone-notebook', version: 1, title: typeof d.title === 'string' && d.title.trim() ? d.title : 'Notebook', sections: [] };
    for (const s of d.sections) {
      if (!s || typeof s !== 'object') continue;
      const sec = {
        id: typeof s.id === 'string' ? s.id : uid(),
        name: String(s.name || 'Section'),
        color: /^#[0-9a-f]{6}$/i.test(s.color) ? s.color : COLORS[0],
        pages: [],
      };
      for (const p of Array.isArray(s.pages) ? s.pages : []) {
        if (!p || typeof p !== 'object') continue;
        sec.pages.push({
          id: typeof p.id === 'string' ? p.id : uid(),
          title: String(p.title || ''),
          html: typeof p.html === 'string' ? p.html : '',
          created: Number(p.created) || now(),
          modified: Number(p.modified) || now(),
          level: Math.max(0, Math.min(3, Number(p.level) | 0)),
        });
      }
      if (!sec.pages.length) sec.pages.push(newPage());
      nb.sections.push(sec);
    }
    if (!nb.sections.length) nb.sections.push(newSection('Quick Notes', COLORS[0]));
    return nb;
  }
  const curSection = () => state.nb.sections.find((s) => s.id === state.sectionId) || state.nb.sections[0];
  const curPage = () => { const s = curSection(); return s.pages.find((p) => p.id === state.pageId) || s.pages[0]; };
  function findPage(id) {
    for (const s of state.nb.sections) { const p = s.pages.find((x) => x.id === id); if (p) return p; }
    return null;
  }
  const basename = (p) => String(p || '').split(/[\\/]/).pop();

  // ---------------------------------------------------------------- UI helpers
  function toast(msg, isError) {
    const t = $('#toast');
    t.textContent = msg;
    t.className = isError ? 'error' : '';
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { t.hidden = true; }, isError ? 6000 : 3000);
  }

  function modal({ title, content, buttons }) {
    return new Promise((resolve) => {
      const dlg = $('#dlg');
      $('#dlg-title').textContent = title;
      const body = $('#dlg-body');
      body.replaceChildren();
      if (typeof content === 'string') { const p = document.createElement('p'); p.textContent = content; body.append(p); } else if (content) body.append(content);
      const foot = $('#dlg-foot');
      foot.replaceChildren();
      for (const b of buttons) {
        const el = document.createElement('button');
        el.textContent = b.label;
        if (b.primary) el.className = 'primary';
        el.addEventListener('click', () => dlg.close(b.value));
        foot.append(el);
      }
      dlg.addEventListener('close', () => resolve(dlg.returnValue), { once: true });
      dlg.returnValue = '';
      dlg.showModal();
      const first = body.querySelector('input,select');
      if (first) { first.focus(); if (first.select) first.select(); }
    });
  }
  async function askText(title, value = '') {
    const inp = document.createElement('input');
    inp.type = 'text'; inp.className = 'dlg-input'; inp.value = value;
    const r = await modal({ title, content: inp, buttons: [{ label: 'Cancel', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }] });
    return r === 'ok' ? inp.value : null;
  }
  async function askConfirm(title, message, okLabel = 'Delete') {
    const r = await modal({ title, content: message, buttons: [{ label: 'Cancel', value: 'cancel' }, { label: okLabel, value: 'ok', primary: true }] });
    return r === 'ok';
  }
  const choose = (title, message, buttons) => modal({ title, content: message, buttons });

  const menuEl = $('#ctxmenu');
  function hideMenu() { menuEl.hidden = true; }
  function showMenu(x, y, items) {
    menuEl.replaceChildren();
    for (const it of items) {
      if (it === '-') { menuEl.append(document.createElement('hr')); continue; }
      const b = document.createElement('button');
      b.textContent = it.label;
      if (it.disabled) b.disabled = true;
      b.addEventListener('click', () => { hideMenu(); it.action(); });
      menuEl.append(b);
    }
    menuEl.hidden = false;
    const r = menuEl.getBoundingClientRect();
    menuEl.style.left = Math.max(4, Math.min(x, window.innerWidth - r.width - 4)) + 'px';
    menuEl.style.top = Math.max(4, Math.min(y, window.innerHeight - r.height - 4)) + 'px';
  }

  // ---------------------------------------------------------------- rendering
  function renderAll() { renderSections(); renderPages(); loadEditor(); }

  function renderSections() {
    const box = $('#section-tabs');
    box.replaceChildren();
    for (const s of state.nb.sections) {
      const t = document.createElement('div');
      t.className = 'sec-tab' + (s.id === state.sectionId ? ' active' : '');
      t.textContent = s.name;
      t.style.background = s.color;
      t.setAttribute('role', 'tab');
      t.addEventListener('click', () => selectSection(s.id));
      t.addEventListener('dblclick', () => renameSection(s));
      t.addEventListener('contextmenu', (e) => { e.preventDefault(); sectionMenu(e, s); });
      box.append(t);
    }
  }

  function pageText(p) {
    const c = textCache.get(p.id);
    if (c && c.html === p.html) return c.text;
    const text = Sanitize.plainText(p.html);
    textCache.set(p.id, { html: p.html, text });
    return text;
  }

  function renderPages() {
    const ul = $('#page-list');
    ul.replaceChildren();
    if (state.search.trim()) { renderSearch(ul); return; }
    const sec = curSection();
    for (const p of sec.pages) {
      const li = document.createElement('li');
      li.dataset.id = p.id;
      li.draggable = true;
      if (p.level) li.style.paddingLeft = (12 + p.level * 18) + 'px';
      if (p.id === state.pageId) li.classList.add('active');
      const t = document.createElement('div');
      t.className = 'p-title';
      t.textContent = p.title || 'Untitled page';
      const sub = document.createElement('div');
      sub.className = 'p-sub';
      sub.textContent = new Date(p.modified).toLocaleDateString();
      li.append(t, sub);
      li.addEventListener('click', () => selectPage(p.id));
      li.addEventListener('contextmenu', (e) => { e.preventDefault(); pageMenu(e, sec, p); });
      li.addEventListener('dragstart', (e) => { dragId = p.id; e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', p.id); });
      li.addEventListener('dragover', (e) => { if (dragId) { e.preventDefault(); li.classList.add('dragover'); } });
      li.addEventListener('dragleave', () => li.classList.remove('dragover'));
      li.addEventListener('drop', (e) => { e.preventDefault(); li.classList.remove('dragover'); if (dragId) movePageTo(dragId, p.id); dragId = null; });
      li.addEventListener('dragend', () => { dragId = null; });
      ul.append(li);
    }
  }

  function renderSearch(ul) {
    const q = state.search.trim().toLowerCase();
    let n = 0;
    outer:
    for (const s of state.nb.sections) {
      for (const p of s.pages) {
        const text = pageText(p);
        const idx = text.toLowerCase().indexOf(q);
        if (idx < 0 && !(p.title || '').toLowerCase().includes(q)) continue;
        if (++n > 200) break outer;
        const li = document.createElement('li');
        const sec = document.createElement('div');
        sec.className = 'p-sec';
        sec.textContent = s.name;
        const t = document.createElement('div');
        t.className = 'p-title';
        t.textContent = p.title || 'Untitled page';
        const sub = document.createElement('div');
        sub.className = 'p-sub';
        sub.textContent = idx >= 0 ? text.slice(Math.max(0, idx - 25), idx + 60) : '';
        li.append(sec, t, sub);
        li.addEventListener('click', () => {
          state.search = '';
          $('#search').value = '';
          selectSection(s.id);
          selectPage(p.id);
        });
        ul.append(li);
      }
    }
    if (!n) {
      const li = document.createElement('li');
      li.textContent = 'No results';
      li.style.cursor = 'default';
      ul.append(li);
    }
  }

  function loadEditor() {
    const p = curPage();
    state.pageId = p.id;
    lastPage[state.sectionId] = p.id;
    editorPageId = p.id;
    editorDirty = false;
    titleInput.value = p.title;
    $('#page-date').textContent = 'Created ' + new Date(p.created).toLocaleString();
    editor.innerHTML = Sanitize.html(p.html) || '<p><br></p>';
    $('#page-scroll').scrollTop = 0;
    savedRange = null;
    updateToolbarState();
  }

  // ---------------------------------------------------------------- selection & navigation
  function captureEditor() {
    clearTimeout(captureTimer);
    if (!state.nb || !editorPageId || !editorDirty) return;
    const p = findPage(editorPageId);
    if (p) p.html = editor.innerHTML;
    editorDirty = false;
  }
  function selectSection(id) {
    captureEditor();
    state.sectionId = id;
    const sec = curSection();
    state.pageId = (sec.pages.find((p) => p.id === lastPage[id]) || sec.pages[0]).id;
    renderSections(); renderPages(); loadEditor();
  }
  function selectPage(id) {
    if (id === state.pageId && editorPageId === id) return;
    captureEditor();
    state.pageId = id;
    renderPages(); loadEditor();
  }

  // ---------------------------------------------------------------- dirty / save
  function markDirty() {
    state.rev++;
    state.dirty = true;
    updateSaveState();
    clearTimeout(saveTimer);
    saveTimer = setTimeout(autosave, 1500);
  }
  function updateSaveState() {
    const el = $('#save-state');
    if (!state.path) el.textContent = state.dirty ? 'Not saved yet — press Ctrl+S to save' : '';
    else el.textContent = (saving ? 'Saving…' : state.dirty ? 'Unsaved changes' : 'Saved') + ' — ' + basename(state.path);
    document.title = (state.dirty ? '• ' : '') + (state.nb ? state.nb.title : 'Notebook') + ' — Notebook';
  }
  async function autosave() {
    captureEditor();
    if (state.path) await save(true); else storeDraft();
  }
  function storeDraft() {
    try { localStorage.setItem('nb-draft', JSON.stringify({ savedAt: now(), nb: state.nb })); } catch (_) { /* too large or unavailable */ }
  }
  function clearDraft() { try { localStorage.removeItem('nb-draft'); } catch (_) { /* ignore */ } }
  function readDraft() {
    try {
      const d = JSON.parse(localStorage.getItem('nb-draft') || 'null');
      if (!d || !d.nb || !Array.isArray(d.nb.sections)) return null;
      const hasContent = d.nb.sections.some((s) => (s.pages || []).some((p) => Sanitize.plainText(p.html || '').length > 0 || (p.html || '').includes('<img')));
      return hasContent ? d : null;
    } catch (_) { return null; }
  }

  async function save(silent) {
    if (!state.path) return saveAs();
    if (saving) { pendingSave = true; return true; }
    captureEditor();
    saving = true;
    updateSaveState();
    const rev = state.rev;
    let ok = false;
    try {
      const r = await api.save(state.path, JSON.stringify(state.nb));
      if (r.error) toast('Save failed: ' + r.error, true);
      else { ok = true; if (rev === state.rev) state.dirty = false; if (!silent) toast('Saved'); }
    } catch (err) { toast('Save failed: ' + err.message, true); }
    saving = false;
    updateSaveState();
    if (pendingSave) { pendingSave = false; save(true); }
    return ok;
  }
  async function saveAs() {
    captureEditor();
    const rev = state.rev;
    const r = await api.saveAs(state.nb.title, JSON.stringify(state.nb));
    if (!r || r.canceled) return false;
    if (r.error) { toast('Save failed: ' + r.error, true); return false; }
    state.path = r.path;
    if (rev === state.rev) state.dirty = false;
    clearDraft();
    updateSaveState();
    toast('Saved to ' + basename(r.path));
    return true;
  }
  async function ensureSaved() {
    captureEditor();
    if (!state.dirty) return true;
    if (state.path) {
      if (await save(true)) return true;
      const c = await choose('Could not save', 'Your changes could not be saved. Continue without saving them?', [
        { label: 'Cancel', value: 'cancel' }, { label: 'Continue without saving', value: 'discard', primary: true }]);
      return c === 'discard';
    }
    const c = await choose('Save changes?', 'Save changes to “' + state.nb.title + '” before continuing?', [
      { label: 'Cancel', value: 'cancel' }, { label: 'Don’t save', value: 'discard' }, { label: 'Save…', value: 'save', primary: true }]);
    if (c === 'save') return saveAs();
    if (c === 'discard') { clearDraft(); return true; }
    return false;
  }

  // ---------------------------------------------------------------- notebook load/open/import
  function loadNotebook(nb, path, dirty) {
    clearTimeout(saveTimer);
    state.nb = nb;
    state.path = path;
    state.dirty = dirty;
    state.rev = 0;
    state.search = '';
    $('#search').value = '';
    for (const k of Object.keys(lastPage)) delete lastPage[k];
    state.sectionId = nb.sections[0].id;
    state.pageId = nb.sections[0].pages[0].id;
    editorPageId = null;
    $('#notebook-title').value = nb.title;
    renderAll();
    updateSaveState();
    if (dirty) { clearTimeout(saveTimer); saveTimer = setTimeout(autosave, 1500); }
  }

  async function showImportSummary(r) {
    const pages = r.sections.reduce((n, s) => n + s.pages.length, 0);
    let msg = 'Imported ' + r.sections.length + ' section(s) (' + pages + ' page(s)).\n\n' +
      'Pages were imported separately, in their original order, with their titles and sub-page levels. Text, tables, pictures, lists and checkboxes are kept; attachments and exact page layout are not (handwriting and drawings are converted to pictures). Your original file was not changed.';
    if (r.warnings && r.warnings.length) msg += '\n\nNotes:\n• ' + r.warnings.join('\n• ');
    await choose('OneNote import', msg, [{ label: 'OK', value: 'ok', primary: true }]);
  }

  function handleLoaded(r, mode) {
    if (!r || r.canceled) return;
    if (r.error) { toast(r.error, true); return; }
    if (r.kind === 'notebook') {
      try {
        const nb = normalizeNotebook(r.data);
        clearDraft();
        loadNotebook(nb, r.path, false);
        toast('Opened ' + basename(r.path));
      } catch (err) { toast(err.message, true); }
      return;
    }
    if (r.kind === 'import') {
      if (mode === 'open' || !state.nb) {
        const nb = normalizeNotebook({ title: r.sections.length === 1 ? r.sections[0].name : 'Imported notebook', sections: r.sections });
        loadNotebook(nb, null, true);
      } else {
        captureEditor();
        const added = normalizeNotebook({ sections: r.sections }).sections;
        state.nb.sections.push(...added);
        state.sectionId = added[0].id;
        state.pageId = added[0].pages[0].id;
        markDirty();
        renderAll();
      }
      return showImportSummary(r);
    }
  }

  async function cmdNew() {
    if (!(await ensureSaved())) return;
    clearDraft();
    loadNotebook(blankNotebook(), null, false);
  }
  async function cmdOpen() {
    if (!(await ensureSaved())) return;
    handleLoaded(await api.open('open'), 'open');
  }
  async function cmdOpenRecent(p) {
    if (!(await ensureSaved())) return;
    handleLoaded(await api.openRecent(p), 'open');
  }
  async function cmdClose() {
    if (!(await ensureSaved())) return;
    clearDraft();
    loadNotebook(blankNotebook(), null, false);
    toast('Notebook closed');
  }
  async function cmdImport() {
    handleLoaded(await api.open('import'), 'import');
  }

  // ---------------------------------------------------------------- export
  const safeName = (s) => String(s || 'Untitled').replace(/[\\/:*?"<>|]+/g, '_').trim() || 'Untitled';
  const EXPORT_LABELS = { page: 'page', section: 'section', notebook: 'notebook' };
  async function doExport(arg) {
    const [what, ext] = String(arg || '').split(':');
    if (!EXPORT_LABELS[what] || !['html', 'md', 'txt', 'docx', 'xlsx', 'pdf'].includes(ext)) return;
    captureEditor();
    let nb;
    let name;
    if (what === 'page') {
      const p = curPage();
      name = safeName(p.title);
      nb = { title: p.title || 'Untitled page', sections: [{ name: '', pages: [p] }] };
    } else if (what === 'section') {
      const s = curSection();
      name = safeName(s.name);
      nb = { title: s.name, sections: [s] };
    } else {
      name = safeName(state.nb.title);
      nb = state.nb;
    }
    toast('Exporting…');
    let r;
    try {
      if (ext === 'html' || ext === 'md') {
        let content;
        if (what === 'page') content = ext === 'html' ? Exporter.pageHtml(nb.sections[0].pages[0]) : Exporter.pageMd(nb.sections[0].pages[0]);
        else content = ext === 'html' ? Exporter.notebookHtml(nb) : Exporter.notebookMd(nb);
        r = await api.exportFile(name + '.' + ext, ext, content);
      } else if (ext === 'pdf') {
        const html = what === 'page' ? Exporter.pageHtml(nb.sections[0].pages[0], { print: true }) : Exporter.notebookHtml(nb, { print: true });
        r = await api.exportBinary('pdf', name + '.pdf', html);
      } else {
        const model = ExportModel.buildModel(nb.title, what, nb.sections);
        if (ext === 'txt') r = await api.exportFile(name + '.txt', 'txt', ExportModel.modelToText(model));
        else r = await api.exportBinary(ext, name + '.' + ext, model);
      }
    } catch (err) { r = { error: String(err && err.message ? err.message : err) }; }
    if (r && r.error) toast('Export failed: ' + r.error, true);
    else if (r && r.ok) toast('Exported to ' + basename(r.path));
    else if (r && r.canceled) toast('Export canceled');
  }

  // ---------------------------------------------------------------- sections & pages
  async function addSection() {
    captureEditor();
    const used = state.nb.sections.length;
    const sec = newSection('New Section', COLORS[used % COLORS.length]);
    state.nb.sections.push(sec);
    markDirty();
    selectSection(sec.id);
    const name = await askText('Section name', sec.name);
    if (name && name.trim()) { sec.name = name.trim(); renderSections(); }
  }
  async function renameSection(s) {
    const name = await askText('Rename section', s.name);
    if (name && name.trim()) { s.name = name.trim(); markDirty(); renderSections(); }
  }
  async function deleteSection(s) {
    if (!(await askConfirm('Delete section', 'Delete the section “' + s.name + '” and its ' + s.pages.length + ' page(s)? This cannot be undone.'))) return;
    editorPageId = null;
    const i = state.nb.sections.indexOf(s);
    state.nb.sections.splice(i, 1);
    if (!state.nb.sections.length) state.nb.sections.push(newSection('Quick Notes', COLORS[0]));
    state.sectionId = state.nb.sections[Math.min(i, state.nb.sections.length - 1)].id;
    state.pageId = null;
    markDirty();
    selectSection(state.sectionId);
  }
  function moveSection(s, delta) {
    const arr = state.nb.sections;
    const i = arr.indexOf(s);
    const j = i + delta;
    if (j < 0 || j >= arr.length) return;
    arr.splice(i, 1);
    arr.splice(j, 0, s);
    markDirty();
    renderSections();
  }
  function sectionMenu(e, s) {
    const items = [
      { label: 'Rename…', action: () => renameSection(s) },
      '-',
      ...COLORS.map((c, i) => ({ label: 'Colour: ' + COLOR_NAMES[i] + (s.color === c ? '  ✓' : ''), action: () => { s.color = c; markDirty(); renderSections(); } })),
      '-',
      { label: 'Move left', action: () => moveSection(s, -1), disabled: state.nb.sections.indexOf(s) === 0 },
      { label: 'Move right', action: () => moveSection(s, 1), disabled: state.nb.sections.indexOf(s) === state.nb.sections.length - 1 },
      '-',
      { label: 'Delete section…', action: () => deleteSection(s) },
    ];
    showMenu(e.clientX, e.clientY, items);
  }

  function addPage() {
    captureEditor();
    const sec = curSection();
    const p = newPage();
    sec.pages.push(p);
    markDirty();
    state.pageId = p.id;
    renderPages();
    loadEditor();
    titleInput.focus();
  }
  async function renamePage(p) {
    const name = await askText('Rename page', p.title);
    if (name === null) return;
    p.title = name.trim();
    if (p.id === state.pageId) titleInput.value = p.title;
    markDirty();
    renderPages();
  }
  function duplicatePage(sec, p) {
    captureEditor();
    const copy = { ...p, id: uid(), title: (p.title || 'Untitled page') + ' (copy)', created: now(), modified: now() };
    sec.pages.splice(sec.pages.indexOf(p) + 1, 0, copy);
    markDirty();
    selectPage(copy.id);
  }
  async function deletePage(sec, p) {
    if (!(await askConfirm('Delete page', 'Delete the page “' + (p.title || 'Untitled page') + '”? This cannot be undone.'))) return;
    removePage(sec, p);
  }
  function removePage(sec, p) {
    const i = sec.pages.indexOf(p);
    if (p.id === editorPageId) editorPageId = null;
    sec.pages.splice(i, 1);
    if (!sec.pages.length) sec.pages.push(newPage());
    if (p.id === state.pageId || !sec.pages.find((x) => x.id === state.pageId)) state.pageId = sec.pages[Math.min(i, sec.pages.length - 1)].id;
    markDirty();
    renderPages();
    loadEditor();
  }
  function movePageBy(sec, p, delta) {
    const i = sec.pages.indexOf(p);
    const j = i + delta;
    if (j < 0 || j >= sec.pages.length) return;
    sec.pages.splice(i, 1);
    sec.pages.splice(j, 0, p);
    markDirty();
    renderPages();
  }
  function indentPage(sec, p, delta) {
    const i = sec.pages.indexOf(p);
    const max = i === 0 ? 0 : Math.min(3, (sec.pages[i - 1].level || 0) + 1);
    const lvl = Math.max(0, Math.min(max, (p.level || 0) + delta));
    if (lvl === (p.level || 0)) return;
    p.level = lvl;
    // keep the outline valid: a page can be at most one level deeper than the page before it
    for (let k = i + 1; k < sec.pages.length; k++) {
      const cap = (sec.pages[k - 1].level || 0) + 1;
      if ((sec.pages[k].level || 0) > cap) sec.pages[k].level = cap;
    }
    markDirty();
    renderPages();
  }
  function movePageTo(srcId, targetId) {
    const sec = curSection();
    const src = sec.pages.find((p) => p.id === srcId);
    const tgt = sec.pages.find((p) => p.id === targetId);
    if (!src || !tgt || src === tgt) return;
    sec.pages.splice(sec.pages.indexOf(src), 1);
    sec.pages.splice(sec.pages.indexOf(tgt), 0, src);
    markDirty();
    renderPages();
  }
  function movePageToSection(sec, p, dest) {
    captureEditor();
    sec.pages.splice(sec.pages.indexOf(p), 1);
    dest.pages.push(p);
    if (!sec.pages.length) sec.pages.push(newPage());
    if (state.pageId === p.id) { state.pageId = sec.pages[0].id; editorPageId = null; }
    markDirty();
    renderPages();
    loadEditor();
    toast('Moved to “' + dest.name + '”');
  }
  function pageMenu(e, sec, p) {
    const i = sec.pages.indexOf(p);
    const others = state.nb.sections.filter((s) => s !== sec);
    showMenu(e.clientX, e.clientY, [
      { label: 'Rename…', action: () => renamePage(p) },
      { label: 'Duplicate', action: () => duplicatePage(sec, p) },
      '-',
      { label: 'Indent (make sub-page)', action: () => indentPage(sec, p, 1), disabled: i === 0 || (p.level || 0) >= Math.min(3, (sec.pages[i - 1].level || 0) + 1) },
      { label: 'Outdent', action: () => indentPage(sec, p, -1), disabled: !(p.level || 0) },
      '-',
      { label: 'Move up', action: () => movePageBy(sec, p, -1), disabled: i === 0 },
      { label: 'Move down', action: () => movePageBy(sec, p, 1), disabled: i === sec.pages.length - 1 },
      ...others.map((s) => ({ label: 'Move to section: ' + s.name, action: () => movePageToSection(sec, p, s) })),
      '-',
      { label: 'Delete page…', action: () => deletePage(sec, p) },
    ]);
  }

  // ---------------------------------------------------------------- editing
  let savedSelectionOwner = null;
  document.addEventListener('selectionchange', () => {
    const s = window.getSelection();
    if (s && s.rangeCount && editor.contains(s.anchorNode)) {
      savedRange = s.getRangeAt(0).cloneRange();
      savedSelectionOwner = editor;
      updateToolbarState();
    }
  });
  function focusEditor() {
    if (document.activeElement !== editor) {
      editor.focus();
      if (savedRange && savedSelectionOwner === editor) {
        const s = window.getSelection();
        s.removeAllRanges();
        s.addRange(savedRange);
      }
    }
  }
  function onEditorChange() {
    editorDirty = true;
    const p = findPage(editorPageId);
    if (p) p.modified = now();
    clearTimeout(captureTimer);
    captureTimer = setTimeout(captureEditor, 500);
    markDirty();
  }
  function exec(cmd, val) {
    focusEditor();
    try { document.execCommand('styleWithCSS', false, cmd === 'hiliteColor' || cmd === 'foreColor'); } catch (_) { /* ignore */ }
    document.execCommand(cmd, false, val);
    onEditorChange();
    updateToolbarState();
  }

  const STATE_CMDS = ['bold', 'italic', 'underline', 'strikeThrough', 'subscript', 'superscript', 'insertUnorderedList', 'insertOrderedList', 'justifyLeft', 'justifyCenter'];
  function selInEditor() {
    const s = window.getSelection();
    return !!(s && s.rangeCount && editor.contains(s.anchorNode));
  }
  function updateToolbarState() {
    if (!selInEditor()) return;
    for (const cmd of STATE_CMDS) {
      const b = $('#toolbar [data-cmd="' + cmd + '"]');
      let on = false;
      try { on = document.queryCommandState(cmd); } catch (_) { /* ignore */ }
      if (b) b.classList.toggle('active', on);
    }
    let v = '';
    try { v = (document.queryCommandValue('formatBlock') || '').toLowerCase().replace(/[<>]/g, ''); } catch (_) { /* ignore */ }
    blockSelect.value = ['h1', 'h2', 'h3', 'blockquote', 'pre'].includes(v) ? v : 'p';
    $('#table-tools').hidden = !selCell();
  }

  // --- tables
  function cellOf(node) {
    let n = node;
    while (n && n !== editor) {
      if (n.nodeType === 1 && (n.tagName === 'TD' || n.tagName === 'TH')) return n;
      n = n.parentNode;
    }
    return null;
  }
  function selCell() {
    const s = window.getSelection();
    if (s && s.rangeCount && editor.contains(s.anchorNode)) return cellOf(s.anchorNode);
    return savedRange ? cellOf(savedRange.startContainer) : null;
  }
  function placeCaret(el) {
    const r = document.createRange();
    r.selectNodeContents(el);
    r.collapse(true);
    const s = window.getSelection();
    s.removeAllRanges();
    s.addRange(r);
  }
  function insertTable(rows, cols) {
    let h = '<table><tbody>';
    for (let r = 0; r < rows; r++) {
      h += '<tr>';
      for (let c = 0; c < cols; c++) h += '<td><br></td>';
      h += '</tr>';
    }
    h += '</tbody></table><p><br></p>';
    exec('insertHTML', h);
  }
  function tableOp(op) {
    const cell = selCell();
    if (!cell) return;
    const tr = cell.parentElement;
    const table = cell.closest('table');
    const idx = cell.cellIndex;
    if (op === 'rowAdd') {
      const nt = document.createElement('tr');
      for (let i = 0; i < tr.cells.length; i++) { const td = document.createElement('td'); td.innerHTML = '<br>'; nt.append(td); }
      tr.after(nt);
    } else if (op === 'colAdd') {
      for (const row of table.rows) { const c = row.insertCell(Math.min(idx + 1, row.cells.length)); c.innerHTML = '<br>'; }
    } else if (op === 'rowDel') {
      tr.remove();
      if (!table.rows.length) table.remove();
    } else if (op === 'colDel') {
      for (const row of table.rows) if (row.cells[idx]) row.deleteCell(idx);
      if (!table.rows.length || !table.rows[0].cells.length) table.remove();
    } else if (op === 'tableDel') {
      table.remove();
    }
    onEditorChange();
    updateToolbarState();
  }

  // --- links & images
  async function addLink() {
    const rng = savedRange;
    const hadSel = !!(rng && !rng.collapsed);
    const url = await askText('Insert link', 'https://');
    if (!url || !url.trim() || url.trim() === 'https://') return;
    let u = url.trim();
    if (!/^(https?:|mailto:|tel:)/i.test(u)) u = 'https://' + u;
    savedSelectionOwner = editor;
    focusEditor();
    if (hadSel) exec('createLink', u);
    else exec('insertHTML', '<a href="' + Sanitize.escapeHtml(u) + '">' + Sanitize.escapeHtml(u) + '</a>');
  }
  function fileToDataUrl(file) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onerror = () => reject(new Error('Could not read the image file.'));
      fr.onload = () => {
        const raw = fr.result;
        if (file.type === 'image/gif') { resolve(raw); return; }
        const img = new Image();
        img.onerror = () => reject(new Error('Could not decode the image.'));
        img.onload = () => {
          const max = 1600;
          if (img.width <= max && file.size < 1.5e6) { resolve(raw); return; }
          const sc = Math.min(1, max / img.width);
          const c = document.createElement('canvas');
          c.width = Math.max(1, Math.round(img.width * sc));
          c.height = Math.max(1, Math.round(img.height * sc));
          c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
          resolve(c.toDataURL(file.type === 'image/png' ? 'image/png' : 'image/jpeg', 0.9));
        };
        img.src = raw;
      };
      fr.readAsDataURL(file);
    });
  }
  async function insertImageFile(file) {
    if (!/^image\/(png|jpeg|gif|webp|bmp)$/.test(file.type)) { toast('That image type is not supported.', true); return; }
    try {
      const url = await fileToDataUrl(file);
      exec('insertImage', url);
    } catch (err) { toast(err.message, true); }
  }

  // --- toolbar commands
  async function runCmd(cmd) {
    switch (cmd) {
      case 'highlight': {
        let cur = '';
        try { cur = document.queryCommandValue('hiliteColor'); } catch (_) { /* ignore */ }
        exec('hiliteColor', /255,\s*245,\s*157/.test(cur) ? 'transparent' : '#fff59d');
        break;
      }
      case 'todo': exec('insertHTML', '<input type="checkbox">&nbsp;'); break;
      case 'link': await addLink(); break;
      case 'image': $('#img-input').click(); break;
      case 'table': insertTable(3, 3); break;
      case 'hr': exec('insertHorizontalRule'); break;
      case 'date': exec('insertText', new Date().toLocaleString()); break;
      case 'rowAdd': case 'colAdd': case 'rowDel': case 'colDel': case 'tableDel': tableOp(cmd); break;
      default: exec(cmd);
    }
  }

  // ---------------------------------------------------------------- event wiring
  function bind() {
    const toolbar = $('#toolbar');
    toolbar.addEventListener('mousedown', (e) => { if (e.target.closest('button')) e.preventDefault(); });
    toolbar.addEventListener('click', (e) => {
      const b = e.target.closest('button[data-cmd]');
      if (b) runCmd(b.dataset.cmd);
    });
    blockSelect.addEventListener('change', () => { exec('formatBlock', '<' + blockSelect.value + '>'); });
    $('#color-select').addEventListener('change', (e) => {
      if (e.target.value) exec('foreColor', e.target.value);
      e.target.selectedIndex = 0;
    });
    $('#img-input').addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      e.target.value = '';
      for (const f of files) await insertImageFile(f);
    });

    editor.addEventListener('input', onEditorChange);
    editor.addEventListener('change', (e) => {
      const t = e.target;
      if (t.tagName === 'INPUT' && t.type === 'checkbox') {
        if (t.checked) t.setAttribute('checked', ''); else t.removeAttribute('checked');
        onEditorChange();
      }
    });
    editor.addEventListener('click', (e) => {
      const a = e.target.closest && e.target.closest('a[href]');
      if (a && (e.ctrlKey || e.metaKey)) { e.preventDefault(); api.openExternal(a.getAttribute('href')); }
    });
    editor.addEventListener('paste', (e) => {
      const cd = e.clipboardData;
      if (!cd) return;
      const imgs = Array.from(cd.files || []).filter((f) => f.type.startsWith('image/'));
      if (imgs.length) { e.preventDefault(); imgs.forEach(insertImageFile); return; }
      const html = cd.getData('text/html');
      if (html) { e.preventDefault(); exec('insertHTML', Sanitize.html(html)); }
    });
    editor.addEventListener('drop', (e) => {
      const files = Array.from((e.dataTransfer && e.dataTransfer.files) || []);
      if (!files.length) return;
      e.preventDefault();
      files.filter((f) => f.type.startsWith('image/')).forEach(insertImageFile);
    });
    editor.addEventListener('keydown', (e) => {
      if (e.key !== 'Tab') return;
      e.preventDefault();
      const cell = selCell();
      const inList = (() => { const s = window.getSelection(); return s && s.anchorNode && s.anchorNode.parentElement && s.anchorNode.parentElement.closest('li'); })();
      if (cell && !inList) {
        let next = e.shiftKey ? cell.previousElementSibling : cell.nextElementSibling;
        if (!next) {
          const row = e.shiftKey ? cell.parentElement.previousElementSibling : cell.parentElement.nextElementSibling;
          if (row) next = e.shiftKey ? row.lastElementChild : row.firstElementChild;
          else if (!e.shiftKey) { tableOp('rowAdd'); next = cell.parentElement.nextElementSibling.firstElementChild; }
        }
        if (next) placeCaret(next);
      } else if (inList) exec(e.shiftKey ? 'outdent' : 'indent');
      else if (!e.shiftKey) exec('insertText', '    ');
    });
    editor.addEventListener('contextmenu', (e) => {
      if (e.target.tagName !== 'IMG') return;
      e.preventDefault();
      const img = e.target;
      const setW = (w) => { if (w) img.style.width = w; else img.style.removeProperty('width'); if (!img.getAttribute('style')) img.removeAttribute('style'); onEditorChange(); };
      showMenu(e.clientX, e.clientY, [
        { label: 'Width 25%', action: () => setW('25%') },
        { label: 'Width 50%', action: () => setW('50%') },
        { label: 'Width 75%', action: () => setW('75%') },
        { label: 'Width 100%', action: () => setW('100%') },
        { label: 'Original size', action: () => setW('') },
        '-',
        { label: 'Delete picture', action: () => { img.remove(); onEditorChange(); } },
      ]);
    });

    titleInput.addEventListener('input', () => {
      const p = findPage(editorPageId);
      if (!p) return;
      p.title = titleInput.value;
      p.modified = now();
      const li = $('#page-list li.active .p-title');
      if (li) li.textContent = p.title || 'Untitled page';
      markDirty();
    });
    titleInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); editor.focus(); placeCaret(editor); }
    });
    $('#notebook-title').addEventListener('input', (e) => { state.nb.title = e.target.value || 'Untitled notebook'; markDirty(); });

    let searchTimer = null;
    $('#search').addEventListener('input', (e) => {
      clearTimeout(searchTimer);
      searchTimer = setTimeout(() => { state.search = e.target.value; renderPages(); }, 120);
    });
    $('#search').addEventListener('keydown', (e) => {
      if (e.key === 'Escape') { e.target.value = ''; state.search = ''; renderPages(); editor.focus(); }
    });
    $('#add-section').addEventListener('click', addSection);
    $('#add-page').addEventListener('click', addPage);

    document.addEventListener('mousedown', (e) => { if (!e.target.closest('#ctxmenu')) hideMenu(); });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') hideMenu();
      // Alt+Shift+Right / Left: indent or outdent the current page (when not typing in a field)
      if (e.altKey && e.shiftKey && !e.ctrlKey && (e.key === 'ArrowRight' || e.key === 'ArrowLeft') && !e.target.closest('input, textarea')) {
        const sec = curSection();
        const p = sec && sec.pages.find((x) => x.id === state.pageId);
        if (p) { e.preventDefault(); indentPage(sec, p, e.key === 'ArrowRight' ? 1 : -1); }
      }
    });
    window.addEventListener('blur', hideMenu);
    window.addEventListener('dragover', (e) => e.preventDefault());
    window.addEventListener('drop', (e) => { if (!editor.contains(e.target)) e.preventDefault(); });
    $('#dlg').addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && e.target.tagName !== 'BUTTON') {
        const p = $('#dlg-foot .primary');
        if (p) { e.preventDefault(); p.click(); }
      }
    });

    api.onBusy((text) => {
      const el = $('#busy');
      $('#busy-text').textContent = text || '';
      el.hidden = !text;
    });
    api.onMenu((cmd, arg) => {
      switch (cmd) {
        case 'new': cmdNew(); break;
        case 'open': cmdOpen(); break;
        case 'import': cmdImport(); break;
        case 'openRecent': cmdOpenRecent(arg); break;
        case 'close': cmdClose(); break;
        case 'save': save(false); break;
        case 'saveAs': saveAs(); break;
        case 'export': doExport(arg); break;
        case 'find': $('#search').focus(); $('#search').select(); break;
        case 'newPage': addPage(); break;
        case 'newSection': addSection(); break;
        default: break;
      }
    });
    api.onRequestClose(async () => {
      try {
        if (await ensureSaved()) api.confirmClose();
      } catch (_) { api.confirmClose(); }
    });
  }

  // ---------------------------------------------------------------- startup
  async function init() {
    bind();
    try {
      const initial = await api.getInitial();
      if (initial) handleLoaded(initial, 'open');
    } catch (_) { /* ignore */ }
    if (!state.nb) {
      const draft = readDraft();
      if (draft) {
        const c = await choose('Restore unsaved notebook?', 'An unsaved notebook from ' + new Date(draft.savedAt).toLocaleString() + ' was found. Restore it?', [
          { label: 'Discard', value: 'discard' }, { label: 'Restore', value: 'restore', primary: true }]);
        if (c === 'restore') {
          try { loadNotebook(normalizeNotebook(draft.nb), null, true); } catch (_) { /* fall through */ }
        } else if (c === 'discard') clearDraft();
      }
    }
    if (!state.nb) loadNotebook(welcomeNotebook(), null, false);
  }

  init();
})();
