'use strict';
const Ink = require('./ink');
/**
 * Structured parser for OneNote 2010+ section files (.one), implementing the
 * MS-ONESTORE "revision store" container and the MS-ONE object model.
 *
 * Produces one entry per OneNote page, in OneNote's page order, with the real
 * page title, sub-page level, timestamps, and content (text with basic
 * formatting, lists, tables, pictures).
 *
 * Not supported (throws UnsupportedFormatError so the caller can fall back):
 *  - the FSSHTTPB package format used by files downloaded from OneDrive / OneNote Online
 *  - OneNote 2007 files
 *  - encrypted (password-protected) sections
 */

class UnsupportedFormatError extends Error {}

// ---------------------------------------------------------------- constants
const FILE_TYPE_ONE = '7b5c52e4d88c4da7aeb15378d02996d3'; // {7B5C52E4-D88C-4DA7-AEB1-5378D02996D3} (raw bytes below)
const GUID_FILE_TYPE_ONE = Buffer.from('E4525C7B8CD8A74DAEB15378D02996D3', 'hex');
const GUID_FORMAT_REVISION_STORE = Buffer.from('3FDD9A101B91F549A5D01791EDC8AED8', 'hex'); // {109ADD3F-911B-49F5-A5D0-1791EDC8AED8}
const FRAG_MAGIC_LO = 0xF5F7F4C4;
const FRAG_MAGIC_HI = 0xA4567AB1;
const FRAG_FOOTER_LO = 0x8233BA4B;
const FRAG_FOOTER_HI = 0x8BC215C3;
void FILE_TYPE_ONE;

const J = { // JCID property-set ids
  SectionNode: 0x00060007, PageSeriesNode: 0x00060008, PageNode: 0x0006000B, OutlineNode: 0x0006000C,
  OutlineElementNode: 0x0006000D, RichTextNode: 0x0006000E, ImageNode: 0x00060011, NumberListNode: 0x00060012,
  OutlineGroup: 0x00060019, TableNode: 0x00060022, TableRowNode: 0x00060023, TableCellNode: 0x00060024,
  TitleNode: 0x0006002C, EmbeddedFileNode: 0x00060035, PageManifestNode: 0x00060037, InkContainer: 0x00060014,
  PageMetadata: 0x00020030, SectionMetadata: 0x00020031, ParagraphStyleObject: 0x0012004D,
  NoteTagSharedDefinitionContainer: 0x00120043,
};

const K = (v) => v & 0x3ffffff; // property key = low 26 bits of the property id
const P = {
  ElementChildNodes: K(0x24001C20), ContentChildNodes: K(0x24001C1F), StructureElementChildNodes: K(0x24001D5F),
  ChildGraphSpaceElementNodes: K(0x2C001D63), CachedTitleString: K(0x1C001CF3), CachedTitleStringFromPage: K(0x1C001D3C),
  PageLevel: K(0x14001DFF), IsDeletedGraphSpaceContent: K(0x08001DE9), TopologyCreationTimeStamp: K(0x18001C65),
  CreationTimeStamp: K(0x14001D09), LastModifiedTime: K(0x14001D7A),
  RichEditTextUnicode: K(0x1C001C22), TextExtendedAscii: K(0x1C003498), TextRunIndex: K(0x1C001E12),
  TextRunFormatting: K(0x24001E13), ParagraphStyle: K(0x2000342C), ParagraphStyleId: K(0x1C00345A),
  Bold: K(0x08001C04), Italic: K(0x08001C05), Underline: K(0x08001C06), Strikethrough: K(0x08001C07),
  Superscript: K(0x08001C08), Subscript: K(0x08001C09), FontColor: K(0x14001C0C), Highlight: K(0x14001C0D),
  Hyperlink: K(0x08001E14), Hidden: K(0x08001E16), TextRunIsEmbeddedObject: K(0x08001E22),
  ListNodes: K(0x24001C26), NumberListFormat: K(0x1C001C1A),
  OffsetFromParentHoriz: K(0x14001C14), OffsetFromParentVert: K(0x14001C15),
  PictureContainer: K(0x20001C3F), ImageAltText: K(0x1C001E58), ImageFilename: K(0x1C001DD7),
  PictureWidth: K(0x140034CD), PictureHeight: K(0x140034CE), LayoutMaxWidth: K(0x14001C1B), LayoutMaxHeight: K(0x14001C1C),
  WebPictureContainer14: K(0x200034C8),
  RowCount: K(0x14001D57), ColumnCount: K(0x14001D58), CellBackgroundColor: K(0x14001E26),
  EmbeddedFileContainer: K(0x20001D9B), EmbeddedFileName: K(0x1C001D9C),
  SectionDisplayName: K(0x1C00349B), SectionColor: K(0x14001CBE),
  NoteTagStates: K(0x40003489), NoteTagShape: K(0x10003464), NoteTagCompleted: K(0x1400346F),
  NoteTagDefinitionOid: K(0x20003488),
  InkData: K(0x20003415), InkStrokes: K(0x24003416), InkBoundingBox: K(0x1C003418), InkPath: K(0x1C00340B),
  InkStrokeProperties: K(0x20003409), InkDimensions: K(0x1C00340A), InkPenTip: K(0x0C003412),
  InkTransparency: K(0x0C003414), InkHeight: K(0x1400340C), InkWidth: K(0x1400340D), InkColor: K(0x1400340F),
  InkScalingX: K(0x14001C46), InkScalingY: K(0x14001C47),
};

// ---------------------------------------------------------------- low-level helpers
const exKey = (guidHex, n) => guidHex + ':' + n;
const NIL_GUID = '00000000000000000000000000000000';
const NIL_KEY = exKey(NIL_GUID, 0);

function guidHex(buf, off) { return buf.toString('hex', off, off + 16); }

function guidCanonical(hex) { // raw (mixed-endian) bytes hex -> canonical lowercase GUID text
  const b = (i) => hex.substr(i * 2, 2);
  return (b(3) + b(2) + b(1) + b(0) + '-' + b(5) + b(4) + '-' + b(7) + b(6) + '-' + b(8) + b(9) + '-' +
    b(10) + b(11) + b(12) + b(13) + b(14) + b(15));
}

function u64(buf, off) { return buf.readUInt32LE(off) + buf.readUInt32LE(off + 4) * 4294967296; }

class Cursor {
  constructor(buf, p) { this.buf = buf; this.p = p; }
  u8() { const v = this.buf.readUInt8(this.p); this.p += 1; return v; }
  u16() { const v = this.buf.readUInt16LE(this.p); this.p += 2; return v; }
  u32() { const v = this.buf.readUInt32LE(this.p); this.p += 4; return v; }
  u64() { const v = u64(this.buf, this.p); this.p += 8; return v; }
  guid() { const v = guidHex(this.buf, this.p); this.p += 16; return v; }
  exguid() { const g = this.guid(); const n = this.u32(); return exKey(g, n); }
  skip(n) { this.p += n; }
  bytes(n) { const v = this.buf.subarray(this.p, this.p + n); this.p += n; return v; }
}

class It {
  constructor(nodes) { this.nodes = nodes; this.i = 0; }
  peek() { return this.nodes[this.i]; }
  next() { return this.nodes[this.i++]; }
}

function readChunkRef(buf, p, stpFmt, cbFmt) {
  let stp; let stpAllFF; let cb; let cbZero;
  switch (stpFmt) {
    case 0: stp = u64(buf, p); stpAllFF = buf.readUInt32LE(p) === 0xFFFFFFFF && buf.readUInt32LE(p + 4) === 0xFFFFFFFF; p += 8; break;
    case 1: { const v = buf.readUInt32LE(p); stp = v; stpAllFF = v === 0xFFFFFFFF; p += 4; break; }
    case 2: { const v = buf.readUInt16LE(p); stp = v * 8; stpAllFF = v === 0xFFFF; p += 2; break; }
    default: { const v = buf.readUInt32LE(p); stp = v * 8; stpAllFF = v === 0xFFFFFFFF; p += 4; break; }
  }
  switch (cbFmt) {
    case 0: { const v = buf.readUInt32LE(p); cb = v; cbZero = v === 0; p += 4; break; }
    case 1: cb = u64(buf, p); cbZero = cb === 0; p += 8; break;
    case 2: { const v = buf.readUInt8(p); cb = v * 8; cbZero = v === 0; p += 1; break; }
    default: { const v = buf.readUInt16LE(p); cb = v * 8; cbZero = v === 0; p += 2; break; }
  }
  return { stp, cb, nil: stpAllFF && cbZero, end: p };
}

// ---------------------------------------------------------------- property sets
function parseProps(c) {
  const count = c.u16();
  const ids = [];
  for (let i = 0; i < count; i++) ids.push(c.u32());
  const out = [];
  for (const id of ids) {
    const type = (id >>> 26) & 0x1f;
    const key = id & 0x3ffffff;
    let val = null;
    switch (type) {
      case 0x1: break;
      case 0x2: val = (id >>> 31) === 1; break;
      case 0x3: val = c.u8(); break;
      case 0x4: val = c.u16(); break;
      case 0x5: val = c.u32(); break;
      case 0x6: val = c.u64(); break;
      case 0x7: { const n = c.u32(); if (c.p + n > c.buf.length) throw new Error('property data out of range'); val = c.bytes(n); break; }
      case 0x8: case 0xA: case 0xC: break;
      case 0x9: case 0xB: case 0xD: val = c.u32(); break;
      case 0x10: {
        const n = c.u32();
        const innerId = c.u32();
        const sets = [];
        for (let i = 0; i < n; i++) sets.push(parseProps(c));
        val = { id: innerId, sets };
        break;
      }
      case 0x11: val = parseProps(c); break;
      default: throw new Error('unexpected property type 0x' + type.toString(16));
    }
    out.push({ key, type, val });
  }
  return out;
}

function parseObjectPropSet(buf, ref, direct) {
  let c;
  if (direct) c = new Cursor(direct, 0);
  else {
    if (!ref || ref.nil) return { oids: [], osids: [], ctxids: [], list: [] };
    if (ref.stp + ref.cb > buf.length) throw new Error('property set out of range');
    c = new Cursor(buf, ref.stp);
  }
  const compactIds = (n) => { const a = []; for (let i = 0; i < n; i++) { const v = c.u32(); a.push({ n: v & 0xff, idx: v >>> 8 }); } return a; };
  const h = c.u32();
  const oids = compactIds(h & 0xffffff);
  let osids = []; let ctxids = [];
  if ((h >>> 31) === 0) {
    const h2 = c.u32();
    osids = compactIds(h2 & 0xffffff);
    if (((h2 >>> 30) & 1) === 1) { const h3 = c.u32(); ctxids = compactIds(h3 & 0xffffff); }
  }
  return { oids, osids, ctxids, list: parseProps(c) };
}

// ---------------------------------------------------------------- file node lists
function parseFragment(ctx, start, size) {
  const buf = ctx.buf;
  if (start < 0 || size < 36 || start + size > buf.length) throw new Error('file node list fragment out of range');
  if (buf.readUInt32LE(start) !== FRAG_MAGIC_LO || buf.readUInt32LE(start + 4) !== FRAG_MAGIC_HI) throw new Error('bad file node list magic');
  const listId = buf.readUInt32LE(start + 8);
  const seq = buf.readUInt32LE(start + 12);
  const nodes = [];
  let p = start + 16;
  let used = 0;
  let max = ctx.counts.has(listId) ? ctx.counts.get(listId) : Infinity;
  while (size - 36 - used >= 4 && max > 0) {
    const node = parseNode(ctx, p);
    used += node.size; p += node.size;
    if (node.id !== 0xFF && node.id !== 0) max--;
    if (node.id !== 0) nodes.push(node);
    if (node.id === 0xFF) break;
  }
  ctx.counts.set(listId, max);
  const nextPos = start + size - 20;
  const stp = u64(buf, nextPos);
  const cb = buf.readUInt32LE(nextPos + 8);
  const nil = buf.readUInt32LE(nextPos) === 0xFFFFFFFF && buf.readUInt32LE(nextPos + 4) === 0xFFFFFFFF && cb === 0;
  const zero = stp === 0 && cb === 0;
  if (buf.readUInt32LE(nextPos + 12) !== FRAG_FOOTER_LO || buf.readUInt32LE(nextPos + 16) !== FRAG_FOOTER_HI) throw new Error('bad file node list footer');
  return { seq, nodes, next: { stp, cb, nil, zero } };
}

function parseFileNodeList(ctx, start, size) {
  const out = [];
  let frag = { stp: start, cb: size };
  let expectSeq = 0;
  for (let guard = 0; guard < 100000; guard++) {
    const f = parseFragment(ctx, frag.stp, frag.cb);
    if (f.seq !== expectSeq) throw new Error('bad fragment sequence');
    expectSeq++;
    for (const n of f.nodes) if (n.id !== 0xFF) out.push(n);
    if (f.next.nil || f.next.zero) return out;
    frag = f.next;
  }
  throw new Error('file node list too long');
}

function readStorageString(c) {
  const cch = c.u32();
  const n = cch * 2;
  if (c.p + n > c.buf.length) throw new Error('string out of range');
  const s = c.buf.toString('utf16le', c.p, c.p + n);
  c.p += n;
  return s;
}

function parseNode(ctx, p0) {
  const buf = ctx.buf;
  const hdr = buf.readUInt32LE(p0);
  const id = hdr & 0x3ff;
  const size = (hdr >>> 10) & 0x1fff;
  const stpFmt = (hdr >>> 23) & 3;
  const cbFmt = (hdr >>> 25) & 3;
  const base = (hdr >>> 27) & 0xf;
  const c = new Cursor(buf, p0 + 4);
  const n = { id, size: 0, ref: null, list: null };

  if (base === 1 || base === 2) {
    const r = readChunkRef(buf, c.p, stpFmt, cbFmt);
    c.p = r.end;
    n.ref = r;
    if (base === 2) n.list = r.nil ? [] : parseFileNodeList(ctx, r.stp, r.cb);
  }

  const decl2 = (cRefBytes) => { n.oid = c.u32(); n.jcid = c.u32(); c.u8(); c.skip(cRefBytes); };
  switch (id) {
    case 0x004: n.gosidRoot = c.exguid(); break;
    case 0x008: n.gosid = c.exguid(); break;
    case 0x00C: n.gsoid = c.exguid(); break;
    case 0x010: break;
    case 0x014: n.gsoid = c.exguid(); c.skip(4); break;
    case 0x01B: n.rid = c.exguid(); n.ridDep = c.exguid(); c.skip(8); n.role = c.u32(); c.skip(2); break;
    case 0x01C: break;
    case 0x01E: n.rid = c.exguid(); n.ridDep = c.exguid(); n.role = c.u32(); c.skip(2); break;
    case 0x01F: n.rid = c.exguid(); n.ridDep = c.exguid(); n.role = c.u32(); c.skip(2); n.gctxid = c.exguid(); break;
    case 0x021: c.skip(1); break;
    case 0x022: break;
    case 0x024: n.index = c.u32(); n.guid = c.guid(); break;
    case 0x025: n.from = c.u32(); n.to = c.u32(); break;
    case 0x026: n.fromStart = c.u32(); n.count = c.u32(); n.toStart = c.u32(); break;
    case 0x028: break;
    case 0x02D: case 0x02E: {
      n.oid = c.u32(); const d = c.u32(); c.skip(2);
      n.jcid = ((d & 0x3ff) | 0x20000) >>> 0;
      c.skip(id === 0x02D ? 1 : 4);
      break;
    }
    case 0x041: n.oid = c.u32(); c.skip(1); break;
    case 0x042: n.oid = c.u32(); c.skip(8); break;
    case 0x059: n.oidRootCompact = c.u32(); n.role = c.u32(); break;
    case 0x05A: n.oidRoot = c.exguid(); n.role = c.u32(); break;
    case 0x05C: n.rid = c.exguid(); n.role = c.u32(); break;
    case 0x05D: n.rid = c.exguid(); n.role = c.u32(); n.gctxid = c.exguid(); break;
    case 0x072: case 0x073: {
      n.oid = c.u32(); n.jcid = c.u32(); c.skip(id === 0x072 ? 1 : 4);
      n.fileRef = readStorageString(c); n.fileExt = readStorageString(c);
      break;
    }
    case 0x07C: break;
    case 0x084:
      if (n.ref && n.ref.nil) { const c8 = c.u32(); const c32 = c.u32(); c.skip(4); c.skip(c8 * 5 + c32 * 8); }
      break;
    case 0x08C: c.exguid(); break;
    case 0x090: break;
    case 0x094: {
      n.guid = c.guid();
      if (n.ref && !n.ref.nil) {
        const len = u64(buf, n.ref.stp + 16);
        n.fileOff = n.ref.stp + 36; n.fileLen = len;
        if (n.fileOff + len > buf.length) throw new Error('file data out of range');
      }
      break;
    }
    case 0x0A4: decl2(1); break;
    case 0x0A5: decl2(4); break;
    case 0x0B0: n.id2 = c.exguid(); break;
    case 0x0B4: n.oidGroup = c.exguid(); break;
    case 0x0B8: break;
    case 0x0C2: c.skip(16); break;
    case 0x0C4: decl2(1); c.skip(16); break;
    case 0x0C5: decl2(4); c.skip(16); break;
    case 0x0FF: break;
    case 0: break;
    default: c.p = p0 + size; break;
  }
  const actual = c.p - p0;
  if (id !== 0 && actual !== size) throw new Error('file node size mismatch (id 0x' + id.toString(16) + ': ' + actual + ' vs ' + size + ')');
  n.size = actual;
  n.propRef = n.ref; // property set reference for declaration nodes
  return n;
}

// ---------------------------------------------------------------- object graph (MS-ONESTORE)
const DECL_IDS = new Set([0x0A4, 0x0A5, 0x0C4, 0x0C5, 0x072, 0x073, 0x02D, 0x02E]);

function makeObject(ctx, node, mapping) {
  const isFile = node.id === 0x072 || node.id === 0x073;
  const props = isFile ? { oids: [], osids: [], ctxids: [], list: [] } : parseObjectPropSet(ctx.buf, node.propRef);
  return { jcid: node.jcid >>> 0, props, mapping: mappingFor(mapping), file: isFile ? { ref: node.fileRef, ext: node.fileExt } : null, blob: null };
}

function resolveCompact(map, cid) { // desktop global-id-table lookup
  const g = map.get(cid.idx);
  return g === undefined ? null : exKey(g, cid.n);
}

class DesktopMapping {
  constructor(map) { this.map = map; }
  obj(cid) { return resolveCompact(this.map, cid); }
  space(cid) { return resolveCompact(this.map, cid); }
}
const mappingCache = new WeakMap();
function mappingFor(map) { let m = mappingCache.get(map); if (!m) { m = new DesktopMapping(map); mappingCache.set(map, m); } return m; }

function parseGlobalIdTable(it, parentMap) {
  const start = it.peek();
  if (!start || (start.id !== 0x021 && start.id !== 0x022)) return null;
  it.next();
  const map = new Map();
  for (let n = it.next(); n; n = it.next()) {
    if (n.id === 0x028) break;
    if (n.id === 0x024) map.set(n.index, n.guid);
    else if (n.id === 0x025) {
      const g = parentMap && parentMap.get(n.from);
      if (g === undefined) throw new Error('global id table entry references a missing parent index');
      map.set(n.to, g);
    } else if (n.id === 0x026) {
      for (let k = 0; k < n.count; k++) {
        const g = parentMap && parentMap.get(n.fromStart + k);
        if (g === undefined) throw new Error('global id table range references a missing parent index');
        map.set(n.toStart + k, g);
      }
    }
  }
  return map;
}

function parseObjectGroupInto(ctx, it, objects) {
  const start = it.next();
  if (!start || start.id !== 0x0B4) throw new Error('object group must start with ObjectGroupStartFND');
  const table = parseGlobalIdTable(it, null);
  if (!table) throw new Error('object group has no global id table');
  for (let n = it.peek(); n; n = it.peek()) {
    if (n.id === 0x0B8) break;
    if (DECL_IDS.has(n.id)) {
      it.next();
      const obj = makeObject(ctx, n, table);
      const key = resolveCompact(table, { n: n.oid & 0xff, idx: n.oid >>> 8 });
      if (key) objects.set(key, obj);
    } else it.next();
  }
}

function tryParseObjectGroup(ctx, it, objects) {
  const cur = it.peek();
  if (!cur) return false;
  if (cur.id === 0x0B0) { it.next(); parseObjectGroupInto(ctx, new It(cur.list), objects); return true; }
  if (cur.id === 0x0B4) { parseObjectGroupInto(ctx, it, objects); return true; }
  return false;
}

function findInChain(revisions, revId, objKey) {
  let id = revId;
  while (id && id !== NIL_KEY) {
    const r = revisions.get(id);
    if (!r) return null;
    const o = r.objects.get(objKey);
    if (o) return o;
    id = r.parentId;
  }
  return null;
}

function parseRevision(ctx, it, revisions) {
  const start = it.next();
  const rid = start.rid; const parentId = start.ridDep;
  const role = start.role; const revCtx = start.gctxid || null;
  let idMap;
  let parentMap = null;
  if (!parentId || parentId === NIL_KEY) idMap = new Map();
  else {
    const parent = revisions.get(parentId);
    if (!parent) throw new Error('revision depends on an undeclared revision');
    idMap = new Map(parent.idMap);
    parentMap = parent.idMap;
  }
  const roots = new Map();
  const objects = new Map();
  const tables = [];

  for (let cur = it.peek(); cur; cur = it.peek()) {
    if (cur.id === 0x01C) { it.next(); break; }
    if (tryParseObjectGroup(ctx, it, objects)) {
      if (it.peek() && it.peek().id === 0x084) it.next();
    } else if (cur.id === 0x021 || cur.id === 0x022) {
      const table = parseGlobalIdTable(it, parentMap);
      for (const [k, v] of table) idMap.set(k, v);
      if (it.peek() && it.peek().id === 0x08C) it.next();
      for (;;) {
        const n = it.peek();
        if (!n) break;
        if (DECL_IDS.has(n.id)) {
          it.next();
          const obj = makeObject(ctx, n, table);
          const key = resolveCompact(table, { n: n.oid & 0xff, idx: n.oid >>> 8 });
          if (key) objects.set(key, obj);
        } else if (n.id === 0x041 || n.id === 0x042) {
          it.next();
          const key = resolveCompact(table, { n: n.oid & 0xff, idx: n.oid >>> 8 });
          const existing = key && (objects.get(key) || findInChain(revisions, parentId, key));
          if (!existing) throw new Error('object revision has no declaration in its dependency chain');
          objects.set(key, { jcid: existing.jcid, props: parseObjectPropSet(ctx.buf, n.propRef), mapping: mappingFor(table), file: null, blob: null });
        } else break;
        if (it.peek() && it.peek().id === 0x084) it.next();
      }
      tables.push(table);
    } else if (cur.id === 0x05A) {
      it.next(); roots.set(cur.role, cur.oidRoot);
    } else if (cur.id === 0x059) {
      it.next();
      const last = tables[tables.length - 1];
      if (!last) throw new Error('RootObjectReference2FNDX with no global id table');
      const key = resolveCompact(last, { n: cur.oidRootCompact & 0xff, idx: cur.oidRootCompact >>> 8 });
      if (key) roots.set(cur.role, key);
    } else it.next(); // DataSignatureGroupDefinition, ObjectInfoDependencyOverrides, anything unknown
  }
  return { id: rid, parentId, context: revCtx, role, roots, objects, idMap };
}

function parseRevisionManifestList(ctx, nodes) {
  const it = new It(nodes);
  const first = it.peek();
  if (!first || first.id !== 0x014) throw new Error('object space must point to a revision manifest list');
  it.next();
  const revisions = new Map();
  const labels = new Map();
  const labelKey = (c, r) => (c || 'null') + '|' + r;
  for (let cur = it.peek(); cur; cur = it.peek()) {
    if (cur.id === 0x01C) break;
    if (cur.id === 0x05C || cur.id === 0x05D) {
      if (!revisions.has(cur.rid)) throw new Error('revision role declaration for an undeclared revision');
      labels.set(labelKey(cur.id === 0x05D ? cur.gctxid : null, cur.role), cur.rid);
      it.next();
    } else if (cur.id === 0x01B || cur.id === 0x01E || cur.id === 0x01F) {
      const rev = parseRevision(ctx, it, revisions);
      labels.set(labelKey(rev.context, rev.role), rev.id);
      revisions.set(rev.id, rev);
    } else it.next();
  }
  const activeId = labels.get(labelKey(null, 1));
  if (!activeId) throw new Error('revision manifest list has no active revision');
  const chain = [];
  for (let id = activeId; id && id !== NIL_KEY;) {
    const r = revisions.get(id);
    if (!r) throw new Error('revision chain points to an undeclared revision');
    chain.push(r); id = r.parentId;
  }
  const roots = new Map(); const objects = new Map();
  for (const r of chain.reverse()) {
    for (const [k, v] of r.roots) roots.set(k, v);
    for (const [k, v] of r.objects) objects.set(k, v);
  }
  return { roots, objects };
}

function parseDesktopStore(buf) {
  const ctx = { buf, counts: new Map() };
  const refAt = (off) => {
    const stp = u64(buf, off); const cb = buf.readUInt32LE(off + 8);
    const nil = buf.readUInt32LE(off) === 0xFFFFFFFF && buf.readUInt32LE(off + 4) === 0xFFFFFFFF && cb === 0;
    return { stp, cb, nil, zero: stp === 0 && cb === 0 };
  };

  // transaction log: committed node counts per list
  let tl = refAt(160);
  for (let guard = 0; guard < 10000 && !tl.nil && !tl.zero; guard++) {
    if (tl.stp + tl.cb > buf.length || tl.cb < 12) throw new Error('transaction log out of range');
    const entries = Math.floor((tl.cb - 12) / 8);
    for (let i = 0; i < entries; i++) {
      const src = buf.readUInt32LE(tl.stp + i * 8);
      const val = buf.readUInt32LE(tl.stp + i * 8 + 4);
      if (src === 1) continue;
      const cur = ctx.counts.get(src);
      if (cur === undefined || cur < val) ctx.counts.set(src, val);
    }
    tl = refAt(tl.stp + tl.cb - 12);
  }

  const rootRef = refAt(172);
  if (rootRef.nil || rootRef.zero) throw new Error('file has no root file node list');
  const rootNodes = parseFileNodeList(ctx, rootRef.stp, rootRef.cb);

  const files = new Map();
  const spaces = new Map();
  let rootSpace = null;
  for (const n of rootNodes) {
    if (n.id === 0x090) {
      for (const f of n.list) if (f.id === 0x094 && f.fileOff !== undefined) files.set(guidCanonical(f.guid), { off: f.fileOff, len: f.fileLen });
    }
  }
  for (const n of rootNodes) {
    if (n.id === 0x004) rootSpace = n.gosidRoot;
    else if (n.id === 0x008) {
      let last = null;
      for (const x of n.list) if (x.id === 0x010) last = x;
      if (!last) throw new Error('object space has no revisions');
      const { roots, objects } = parseRevisionManifestList(ctx, last.list);
      spaces.set(n.gosid, { id: n.gosid, roots, objects });
    }
  }
  if (!rootSpace || !spaces.has(rootSpace)) throw new Error('root object space not found');
  return { buf, files, spaces, root: spaces.get(rootSpace) };
}

// ---------------------------------------------------------------- FSSHTTPB package container
// Used by files downloaded from OneDrive / OneNote for the web / the OneNote app.
const GUID_FORMAT_PACKAGE = Buffer.from('2FE98D63D4A6C14B9A36B3FC2511A5B7', 'hex'); // {638DE92F-A6D4-4BC1-9A36-B3FC2511A5B7}

function rawGuid(canonical) { // canonical GUID text -> raw (mixed-endian) bytes hex
  const h = canonical.replace(/[{}-]/g, '').toLowerCase();
  const rev = (s) => s.match(/../g).reverse().join('');
  return rev(h.slice(0, 8)) + rev(h.slice(8, 12)) + rev(h.slice(12, 16)) + h.slice(16);
}
const ROOT_HEADER_CELL = exKey(rawGuid('1A5A319C-C26B-41AA-B9C5-9BD8C44E07D4'), 1);
const ROOT_DATA_CELL = exKey(rawGuid('84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073'), 2);
const ROLE_GUID = rawGuid('4A3717F8-1C14-49E7-9526-81D942DE1741');

const OT = {
  CellManifest: 0x0B, DataElement: 0x01, DataElementFragment: 0x6A, DataElementPackage: 0x15, ObjectDataBlob: 0x02,
  ObjectGroupBlobReference: 0x1C, ObjectGroupData: 0x1E, ObjectGroupDataBlob: 0x05, ObjectGroupDataExcluded: 0x03,
  ObjectGroupDataObject: 0x16, ObjectGroupDeclaration: 0x1D, ObjectGroupMetadata: 0x78, ObjectGroupMetadataBlock: 0x79,
  ObjectGroupObject: 0x18, OneNotePackaging: 0x7A, RevisionManifest: 0x1A, RevisionManifestGroupReference: 0x19,
  RevisionManifestRoot: 0x0A, StorageIndexCellMapping: 0x0E, StorageIndexManifestMapping: 0x11,
  StorageIndexRevisionMapping: 0x0D, StorageManifest: 0x0C, StorageManifestRoot: 0x07,
};

function compactU64(c) {
  const b = c.buf;
  const first = b.readUInt8(c.p);
  if (first === 0) { c.p += 1; return 0; }
  const readN = (n) => { let v = 0; for (let i = n - 1; i >= 0; i--) v = v * 256 + b[c.p + i]; c.p += n; return v; };
  for (let n = 1; n <= 7; n++) {
    if (first & (1 << (n - 1))) return Math.floor(readN(n) / Math.pow(2, n));
  }
  if (first & 128) { c.p += 1; return c.u64(); }
  throw new Error('bad compact u64');
}

function exguidC(c) { // compressed ExGuid
  const d = c.u8();
  if (d === 0) return NIL_KEY;
  if ((d & 7) === 4) return exKey(c.guid(), d >>> 3);
  if ((d & 0x3f) === 32) { const v = (c.u8() << 2) | (d >>> 6); return exKey(c.guid(), v); }
  if ((d & 0x7f) === 64) { const v = c.u16() * 2 + (d >>> 7); return exKey(c.guid(), v); }
  if (d === 128) { const v = c.u32(); return exKey(c.guid(), v); }
  throw new Error('unexpected ExGuid prefix ' + d);
}
const exguidArray = (c) => { const n = compactU64(c); const a = []; for (let i = 0; i < n; i++) a.push(exguidC(c)); return a; };
const cellIdC = (c) => { const a = exguidC(c); const b = exguidC(c); return { a, b, key: a + '|' + b }; };
const cellIdArray = (c) => { const n = compactU64(c); const a = []; for (let i = 0; i < n; i++) a.push(cellIdC(c)); return a; };
function serialC(c) { const t = c.u8(); if (t === 0) return { guid: NIL_GUID, serial: 0 }; const guid = c.guid(); return { guid, serial: c.u64() }; }

function hdr16(c) { const d = c.u16(); if ((d & 3) !== 0) throw new Error('bad 16-bit object header'); return { type: (d >>> 3) & 0x3f, length: d >>> 9 }; }
function hdr32(c) { const d = c.u32(); if ((d & 3) !== 2) throw new Error('bad 32-bit object header'); let length = d >>> 17; if (length === 0x7fff) length = compactU64(c); return { type: (d >>> 3) & 0x3fff, length }; }
function hdrAny(c) { const t = c.buf.readUInt8(c.p) & 3; if (t === 0) return hdr16(c); if (t === 2) return hdr32(c); throw new Error('bad object header'); }
function expect(h, type) { if (h.type !== type) throw new Error('unexpected object type 0x' + h.type.toString(16) + ' (wanted 0x' + type.toString(16) + ')'); }
function endHdr8(c, type) { const d = c.u8(); if ((d & 3) !== 1 || (d >>> 2) !== type) throw new Error('bad end header'); }
function endHdr16(c, type) { const d = c.u16(); if ((d & 3) !== 3 || (d >>> 2) !== type) throw new Error('bad end header'); }
function hasEnd8(c, type) { const d = c.buf.readUInt8(c.p); return (d & 3) === 1 && (d >>> 2) === type; }

function parseDataElement(c, pkg) {
  expect(hdr16(c), OT.DataElement);
  const id = exguidC(c);
  serialC(c);
  const type = compactU64(c);
  switch (type) {
    case 0x01: { // storage index
      const idx = { cellMappings: new Map(), revisionMappings: new Map(), manifestMappings: [] };
      while (!hasEnd8(c, OT.DataElement)) {
        const h = hdr16(c);
        if (h.type === OT.StorageIndexManifestMapping) { const mid = exguidC(c); serialC(c); idx.manifestMappings.push(mid); }
        else if (h.type === OT.StorageIndexCellMapping) { const cell = cellIdC(c); const mid = exguidC(c); const serial = serialC(c); idx.cellMappings.set(cell.key, { cell, id: mid, serial }); }
        else if (h.type === OT.StorageIndexRevisionMapping) { const rid = exguidC(c); const rm = exguidC(c); const serial = serialC(c); idx.revisionMappings.set(rid, { revisionMapping: rm, serial }); }
        else throw new Error('unexpected storage index object');
      }
      endHdr8(c, OT.DataElement);
      pkg.storageIndexes.set(id, idx);
      break;
    }
    case 0x02: { // storage manifest
      expect(hdr16(c), OT.StorageManifest);
      c.guid();
      const roots = new Map();
      while (!hasEnd8(c, OT.DataElement)) { expect(hdr16(c), OT.StorageManifestRoot); const root = exguidC(c); roots.set(root, cellIdC(c)); }
      endHdr8(c, OT.DataElement);
      pkg.storageManifests.set(id, { roots });
      break;
    }
    case 0x03: { expect(hdr16(c), OT.CellManifest); pkg.cellManifests.set(id, exguidC(c)); endHdr8(c, OT.DataElement); break; }
    case 0x04: { // revision manifest
      expect(hdr16(c), OT.RevisionManifest);
      const revId = exguidC(c); const baseRevId = exguidC(c);
      const rm = { revId, baseRevId, rootDeclare: [], groupRefs: [] };
      while (!hasEnd8(c, OT.DataElement)) {
        const h = hdr16(c);
        if (h.type === OT.RevisionManifestRoot) { const rootId = exguidC(c); rm.rootDeclare.push({ rootId, objectId: exguidC(c) }); }
        else if (h.type === OT.RevisionManifestGroupReference) rm.groupRefs.push(exguidC(c));
        else throw new Error('unexpected revision manifest object');
      }
      endHdr8(c, OT.DataElement);
      pkg.revisionManifests.set(id, rm);
      break;
    }
    case 0x05: { // object group
      expect(hdrAny(c), OT.ObjectGroupDeclaration);
      const decls = [];
      while (!hasEnd8(c, OT.ObjectGroupDeclaration)) {
        const h = hdrAny(c);
        if (h.type === OT.ObjectGroupObject) { const objectId = exguidC(c); const partition = compactU64(c); compactU64(c); compactU64(c); compactU64(c); decls.push({ objectId, partition }); }
        else if (h.type === OT.ObjectGroupDataBlob) { const objectId = exguidC(c); exguidC(c); const partition = compactU64(c); compactU64(c); compactU64(c); decls.push({ objectId, partition }); }
        else throw new Error('unexpected object group declaration');
      }
      endHdr8(c, OT.ObjectGroupDeclaration);
      let h = hdrAny(c);
      if (h.type === OT.ObjectGroupMetadataBlock) {
        while (!hasEnd8(c, OT.ObjectGroupMetadataBlock)) { expect(hdr32(c), OT.ObjectGroupMetadata); compactU64(c); }
        endHdr8(c, OT.ObjectGroupMetadataBlock);
        h = hdrAny(c);
      }
      expect(h, OT.ObjectGroupData);
      const data = [];
      while (!hasEnd8(c, OT.ObjectGroupData)) {
        const hh = hdrAny(c);
        if (hh.type === OT.ObjectGroupDataExcluded) { const group = exguidArray(c); const cells = cellIdArray(c); compactU64(c); data.push({ kind: 'excluded', group, cells }); }
        else if (hh.type === OT.ObjectGroupDataObject) { const group = exguidArray(c); const cells = cellIdArray(c); const n = compactU64(c); if (c.p + n > c.buf.length) throw new Error('object data out of range'); data.push({ kind: 'object', group, cells, data: c.bytes(n) }); }
        else if (hh.type === OT.ObjectGroupBlobReference) { const group = exguidArray(c); const cells = cellIdArray(c); data.push({ kind: 'blob', group, cells, blob: exguidC(c) }); }
        else throw new Error('unexpected object group data');
      }
      endHdr8(c, OT.ObjectGroupData);
      endHdr8(c, OT.DataElement);
      pkg.objectGroups.set(id, { decls, data });
      break;
    }
    case 0x06: { // data element fragment (not used by readers of real files)
      hdrAny(c); exguidC(c); const size = compactU64(c); compactU64(c); compactU64(c); c.p += size;
      break;
    }
    case 0x0A: { // object data blob
      hdrAny(c);
      const n = compactU64(c);
      if (c.p + n > c.buf.length) throw new Error('blob out of range');
      pkg.blobs.set(id, { off: c.p, len: n });
      c.p += n;
      endHdr8(c, OT.DataElement);
      break;
    }
    default: throw new Error('invalid data element type 0x' + type.toString(16));
  }
}

class FssMapping {
  constructor(objEntries, spaceEntries) {
    this.objs = new Map(); this.spaces = new Map();
    objEntries.forEach(([cid, val], i) => { const k = cid.idx + ':' + cid.n; if (!this.objs.has(k)) this.objs.set(k, []); this.objs.get(k).push([i, val]); });
    spaceEntries.forEach(([cid, val], i) => { const k = cid.idx + ':' + cid.n; if (!this.spaces.has(k)) this.spaces.set(k, []); this.spaces.get(k).push([i, val]); });
  }
  pick(table, cid, idx) {
    const e = table.get(cid.idx + ':' + cid.n);
    if (!e) return null;
    if (e.length === 1) return e[0][1];
    const m = e.find(([i]) => i === idx);
    return m ? m[1] : null;
  }
  obj(cid, idx) { return this.pick(this.objs, cid, idx); }
  space(cid, idx) { return this.pick(this.spaces, cid, idx); }
  allSpaces() { const out = []; for (const e of this.spaces.values()) for (const [, v] of e) out.push(v); return out; }
}

function fssParseObject(pkg, objectId, objectSpaceId, groupData) {
  const meta = groupData.get(objectId + '|4');
  const data = groupData.get(objectId + '|1');
  if (!meta || meta.kind !== 'object') throw new Error('object metadata is missing');
  if (!data || data.kind !== 'object') throw new Error('object data is missing');
  const jcid = meta.data.readUInt32LE(0);
  const props = parseObjectPropSet(pkg.buf, null, data.data);
  const fileRef = groupData.get(objectId + '|2');
  let blob = null;
  if (fileRef && fileRef.kind === 'blob') blob = pkg.blobs.get(fileRef.blob) || null;
  const ctxRefs = data.cells.filter((x) => x.b === objectSpaceId).map((x) => x.a);
  const spaceRefs = data.cells.filter((x) => x.b !== objectSpaceId);
  const objEntries = props.oids.map((cid, i) => [cid, data.group[i]]).slice(0, Math.min(props.oids.length, data.group.length));
  const ctxEntries = props.ctxids.map((cid, i) => [cid, ctxRefs[i]]).slice(0, Math.min(props.ctxids.length, ctxRefs.length));
  const spaceEntries = props.osids.map((cid, i) => [cid, spaceRefs[i] && spaceRefs[i].key]).slice(0, Math.min(props.osids.length, spaceRefs.length));
  return { jcid, props, mapping: new FssMapping(objEntries.concat(ctxEntries), spaceEntries), file: null, blob };
}

function fssParseSpace(pkg, idx, cellMapping) {
  const { cell } = cellMapping;
  const objectSpaceId = cell.b;
  const resolveRev = (id) => { const m = idx.revisionMappings.get(id); return m ? m.revisionMapping : (pkg.revisionManifests.has(id) ? id : null); };
  const cellRev = pkg.cellManifests.get(cellMapping.id);
  let revId = (cellRev !== undefined ? resolveRev(cellRev) : null) || resolveRev(cellMapping.id);
  if (!revId) {
    for (const m of idx.revisionMappings.values()) if (m.serial.guid === cellMapping.serial.guid && m.serial.serial === cellMapping.serial.serial) { revId = m.revisionMapping; break; }
  }
  if (!revId) {
    if (cellRev === NIL_KEY) return { id: cell.key, roots: new Map(), objects: new Map() };
    throw new Error('no revision manifest found for object space');
  }
  const objects = new Map(); const roots = new Map();
  const seen = new Set();
  while (revId && !seen.has(revId)) {
    seen.add(revId);
    const rm = pkg.revisionManifests.get(revId);
    if (!rm) throw new Error('revision manifest not found');
    for (const r of rm.rootDeclare) {
      if (!r.rootId.startsWith(ROLE_GUID + ':')) continue;
      const role = Number(r.rootId.split(':')[1]);
      if (!roots.has(role)) roots.set(role, r.objectId);
    }
    for (const gid of rm.groupRefs) {
      const group = pkg.objectGroups.get(gid);
      if (!group) throw new Error('object group not found');
      const groupData = new Map();
      group.decls.forEach((d, i) => { if (group.data[i]) groupData.set(d.objectId + '|' + d.partition, group.data[i]); });
      for (const d of group.decls) if (!objects.has(d.objectId)) objects.set(d.objectId, fssParseObject(pkg, d.objectId, objectSpaceId, groupData));
    }
    revId = rm.baseRevId !== NIL_KEY ? resolveRev(rm.baseRevId) : null;
  }
  return { id: cell.key, roots, objects };
}

function parseFsshttpbStore(buf, off) {
  const c = new Cursor(buf, off + 64);
  if (c.u32() !== 0) throw new Error('invalid packaging padding');
  expect(hdr32(c), OT.OneNotePackaging);
  const storageIndexId = exguidC(c);
  c.guid(); // cell schema
  const pkg = { buf, storageIndexes: new Map(), storageManifests: new Map(), cellManifests: new Map(), revisionManifests: new Map(), objectGroups: new Map(), blobs: new Map() };
  expect(hdr16(c), OT.DataElementPackage);
  if (c.u8() !== 0) throw new Error('invalid package padding');
  while (!hasEnd8(c, OT.DataElementPackage)) parseDataElement(c, pkg);

  const idx = pkg.storageIndexes.get(storageIndexId) || pkg.storageIndexes.values().next().value;
  const manifest = pkg.storageManifests.values().next().value;
  if (!idx || !manifest) throw new Error('storage index / manifest missing');
  const rootCell = manifest.roots.get(ROOT_DATA_CELL);
  if (!rootCell) throw new Error('no data root cell');
  const rootMapping = idx.cellMappings.get(rootCell.key);
  if (!rootMapping) throw new Error('data root cell mapping not found');
  const root = fssParseSpace(pkg, idx, rootMapping);

  const spaces = new Map();
  const visited = new Set([rootCell.key]);
  const queue = [];
  const enqueue = (space) => { for (const o of space.objects.values()) for (const k of o.mapping.allSpaces()) queue.push(k); };
  enqueue(root);
  const failed = [];
  while (queue.length) {
    const key = queue.shift();
    if (!key || visited.has(key)) continue;
    visited.add(key);
    const m = idx.cellMappings.get(key);
    if (!m || m.id === NIL_KEY) continue;
    try {
      const sp = fssParseSpace(pkg, idx, m);
      spaces.set(key, sp);
      enqueue(sp);
    } catch (err) { failed.push(err.message); }
  }
  return { buf, files: new Map(), spaces, root, failedSpaces: failed.length };
}

function openStore(buf) {
  if (buf.length < 1024) throw new UnsupportedFormatError('file too small');
  if (!buf.subarray(0, 16).equals(GUID_FILE_TYPE_ONE)) throw new UnsupportedFormatError('not a OneNote section file');
  const format = buf.subarray(48, 64);
  const legacyNil = buf.subarray(32, 48).every((b) => b === 0);
  if (format.equals(GUID_FORMAT_PACKAGE)) return parseFsshttpbStore(buf, 0);
  if (format.equals(GUID_FORMAT_REVISION_STORE)) {
    if (!legacyNil) throw new UnsupportedFormatError('OneNote 2007 file format');
    const tlEnd = u64(buf, 160) + buf.readUInt32LE(168);
    if (tlEnd + 64 <= buf.length && buf.subarray(tlEnd + 48, tlEnd + 64).equals(GUID_FORMAT_PACKAGE)) return parseFsshttpbStore(buf, tlEnd);
    return parseDesktopStore(buf);
  }
  throw new UnsupportedFormatError('unknown OneNote storage format');
}

// ---------------------------------------------------------------- property access (MS-ONE)
const getProp = (obj, key) => { for (const p of obj.props.list) if (p.key === key) return p; return null; };

function countRefs(list, single, multi) {
  let n = 0;
  for (const p of list) {
    if (p.type === single) n += 1;
    else if (p.type === multi) n += p.val;
    else if (p.type === 0x10) for (const s of p.val.sets) n += countRefs(s, single, multi);
  }
  return n;
}

function refOffset(obj, key, single, multi) {
  const idx = obj.props.list.findIndex((p) => p.key === key);
  return countRefs(obj.props.list.slice(0, idx), single, multi);
}

function objRefs(obj, key) { // ObjectIDs property -> array of object keys
  const p = getProp(obj, key);
  if (!p || p.type !== 9) return null;
  const off = refOffset(obj, key, 8, 9);
  return obj.props.oids.slice(off, off + p.val).map((c, i) => obj.mapping.obj(c, off + i)).filter(Boolean);
}
function objRef(obj, key) { // single ObjectID property
  const p = getProp(obj, key);
  if (!p || p.type !== 8) return null;
  const off = refOffset(obj, key, 8, 9);
  const c = obj.props.oids[off];
  return c ? obj.mapping.obj(c, off) : null;
}
function osidRefs(obj, key) {
  const p = getProp(obj, key);
  if (!p || p.type !== 0xB) return null;
  const off = refOffset(obj, key, 0xA, 0xB);
  return obj.props.osids.slice(off, off + p.val).map((c, i) => obj.mapping.space(c, off + i)).filter(Boolean);
}

const num = (obj, key) => { const p = getProp(obj, key); return p && typeof p.val === 'number' ? p.val : null; };
const bool = (obj, key) => { const p = getProp(obj, key); return !!(p && p.val === true); };
const f32 = (obj, key) => { const v = num(obj, key); if (v === null) return null; const b = Buffer.alloc(4); b.writeUInt32LE(v >>> 0); return b.readFloatLE(0); };
const vec = (obj, key) => { const p = getProp(obj, key); return p && Buffer.isBuffer(p.val) ? p.val : null; };
const str = (obj, key) => {
  const v = vec(obj, key);
  if (!v) return null;
  let s = v.toString('utf16le', 0, v.length - (v.length % 2));
  const z = s.indexOf(String.fromCharCode(0));
  if (z >= 0) s = s.slice(0, z);
  return s;
};
let cp1252 = null;
function decodeAscii(buf) {
  try { cp1252 = cp1252 || new TextDecoder('windows-1252'); return cp1252.decode(buf); } catch (_) { return buf.toString('latin1'); }
}

const FILETIME_EPOCH_MS = 11644473600000;
const filetimeToMs = (v) => (v === null ? null : Math.round(v / 10000 - FILETIME_EPOCH_MS));
const time32ToMs = (v) => (v === null ? null : Date.UTC(1980, 0, 1) + v * 1000);

// ---------------------------------------------------------------- HTML rendering
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
// Built from char codes: these characters are invalid or invisible inside source literals.
const LS = String.fromCharCode(0x2028);
const PS = String.fromCharCode(0x2029);
const VT = String.fromCharCode(0x0b);
const FDDF = String.fromCharCode(0xfddf);
const HYPERLINK_MARK = FDDF + 'HYPERLINK "';
const RE_HYPERLINK_MARKER = new RegExp(FDDF + 'HYPERLINK "[^"]*"', 'g');
const RE_BREAKS_TO_SPACE = new RegExp('[\\r\\n' + VT + LS + PS + ']+', 'g');
const RE_NEWLINES = new RegExp('\\r\\n|\\r|' + LS + '|' + PS, 'g');
const RE_SOFT_BREAK = new RegExp('\\n|' + VT, 'g');

function colorRef(obj, key) {
  const v = num(obj, key);
  if (v === null) return null;
  const b = [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, (v >>> 24) & 0xff];
  if (b[3] !== 0) return null;
  return '#' + b.slice(0, 3).map((x) => x.toString(16).padStart(2, '0')).join('');
}

function readStyle(space, id) {
  const o = id && space.objects.get(id);
  if (!o || o.jcid !== J.ParagraphStyleObject) return {};
  return {
    bold: bool(o, P.Bold), italic: bool(o, P.Italic), underline: bool(o, P.Underline), strike: bool(o, P.Strikethrough),
    sup: bool(o, P.Superscript), sub: bool(o, P.Subscript), hyperlink: bool(o, P.Hyperlink), hidden: bool(o, P.Hidden),
    color: colorRef(o, P.FontColor), highlight: colorRef(o, P.Highlight), embedded: bool(o, P.TextRunIsEmbeddedObject),
    styleId: str(o, P.ParagraphStyleId),
  };
}

function richTextRuns(space, obj) {
  let text = '';
  const uni = vec(obj, P.RichEditTextUnicode);
  if (uni) text = uni.toString('utf16le', 0, uni.length - (uni.length % 2));
  else { const a = vec(obj, P.TextExtendedAscii); if (a) text = decodeAscii(a); }
  const fmtIds = objRefs(obj, P.TextRunFormatting) || [];
  const idxBuf = vec(obj, P.TextRunIndex);
  const indices = [];
  if (idxBuf) for (let i = 0; i + 4 <= idxBuf.length; i += 4) indices.push(idxBuf.readUInt32LE(i));
  const runs = [];
  const len = text.length;
  if (!fmtIds.length) return [{ text, style: {} }];
  const bounds = [0, ...indices];
  if (bounds.length === fmtIds.length) bounds.push(len);
  for (let i = 0; i < fmtIds.length; i++) {
    const s = Math.min(bounds[i], len);
    const e = Math.min(bounds[i + 1] === undefined ? len : bounds[i + 1], len);
    const style = readStyle(space, fmtIds[i]);
    if (s < e) runs.push({ text: text.slice(s, e), style });
  }
  return runs;
}

function runsToPlain(runs) {
  let out = '';
  for (const r of runs) if (!r.style.hidden) out += r.text;
  return out.replace(RE_HYPERLINK_MARKER, '').replace(RE_BREAKS_TO_SPACE, ' ').trim();
}

function runsToHtml(runs) {
  let html = '';
  let pendingUrl = null;
  for (const r of runs) {
    const st = r.style;
    if (st.hidden) {
      const i = r.text.indexOf(HYPERLINK_MARK);
      if (i >= 0) { const rest = r.text.slice(i + HYPERLINK_MARK.length); const q = rest.indexOf('"'); pendingUrl = q >= 0 ? rest.slice(0, q) : null; }
      continue;
    }
    let t = r.text.replace(RE_NEWLINES, '\n');
    t = esc(t).replace(RE_SOFT_BREAK, '<br>');
    if (!t) continue;
    let styleCss = '';
    if (st.color) styleCss += 'color:' + st.color + ';';
    if (st.highlight) styleCss += 'background-color:' + st.highlight + ';';
    if (styleCss) t = '<span style="' + styleCss + '">' + t + '</span>';
    if (st.bold) t = '<b>' + t + '</b>';
    if (st.italic) t = '<i>' + t + '</i>';
    if (st.underline && !st.hyperlink) t = '<u>' + t + '</u>';
    if (st.strike) t = '<s>' + t + '</s>';
    if (st.sup) t = '<sup>' + t + '</sup>';
    if (st.sub) t = '<sub>' + t + '</sub>';
    if (st.hyperlink && pendingUrl && /^(https?:|mailto:|tel:)/i.test(pendingUrl)) t = '<a href="' + esc(pendingUrl) + '">' + t + '</a>';
    else if (!st.hyperlink) pendingUrl = null;
    html += t;
  }
  return html;
}

function sniffImage(b) {
  if (b.length > 8 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'image/png';
  if (b.length > 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'image/jpeg';
  if (b.length > 6 && b.toString('latin1', 0, 3) === 'GIF') return 'image/gif';
  if (b.length > 2 && b[0] === 0x42 && b[1] === 0x4d) return 'image/bmp';
  if (b.length > 12 && b.toString('latin1', 0, 4) === 'RIFF' && b.toString('latin1', 8, 12) === 'WEBP') return 'image/webp';
  return null;
}

function fileBytes(store, obj) {
  if (obj && obj.blob) return store.buf.subarray(obj.blob.off, obj.blob.off + obj.blob.len);
  if (!obj || !obj.file) return null;
  const ref = obj.file.ref || '';
  if (!ref.startsWith('<ifndf>')) return null;
  const guid = ref.slice('<ifndf>'.length).replace(/[{}]/g, '').toLowerCase();
  const f = store.files.get(guid);
  return f ? store.buf.subarray(f.off, f.off + f.len) : null;
}

class Renderer {
  constructor(store, space, warnings) { this.store = store; this.space = space; this.warnings = warnings; this.stats = { images: 0, tables: 0, files: 0, ink: 0 }; }

  obj(id) { return id ? this.space.objects.get(id) : null; }

  renderImage(id) {
    const o = this.obj(id);
    if (!o) return '';
    const alt = str(o, P.ImageAltText) || str(o, P.ImageFilename) || 'image';
    const cands = [objRef(o, P.PictureContainer), objRef(o, P.WebPictureContainer14)];
    for (const cid of cands) {
      const bytes = fileBytes(this.store, this.obj(cid));
      if (!bytes) continue;
      const mime = sniffImage(bytes);
      if (!mime) continue;
      let w = f32(o, P.PictureWidth);
      if (!(w > 0)) w = f32(o, P.LayoutMaxWidth);
      const style = w > 0 && w < 400 ? ' style="width:' + Math.round(w * 48) + 'px"' : '';
      this.stats.images++;
      return '<p><img src="data:' + mime + ';base64,' + bytes.toString('base64') + '" alt="' + esc(alt) + '"' + style + '></p>';
    }
    this.warnings.add('Some pictures are in a format that cannot be displayed (for example Windows metafiles) and were replaced by a placeholder.');
    return '<p><em>[Picture: ' + esc(alt) + ' — unsupported format]</em></p>';
  }

  renderEmbeddedFile(id) {
    const o = this.obj(id);
    if (!o) return '';
    this.stats.files++;
    this.warnings.add('File attachments are not imported; their names are kept as placeholders.');
    return '<p><em>📎 Attachment: ' + esc(str(o, P.EmbeddedFileName) || 'file') + ' (not imported)</em></p>';
  }

  noteTag(o) {
    const p = getProp(o, P.NoteTagStates);
    if (!p || p.type !== 0x10 || !p.val.sets.length) return null;
    const set = p.val.sets[0];
    const setOff = refOffset(o, P.NoteTagStates, 8, 9);
    const defIdx = set.findIndex((q) => q.key === P.NoteTagDefinitionOid);
    let shape = null;
    if (defIdx >= 0) {
      const c = o.props.oids[setOff + countRefs(set.slice(0, defIdx), 8, 9)];
      const def = c && this.obj(o.mapping.obj(c, setOff + countRefs(set.slice(0, defIdx), 8, 9)));
      if (def) shape = num(def, P.NoteTagShape);
    }
    const completedP = set.find((q) => q.key === P.NoteTagCompleted);
    const completed = !!(completedP && completedP.val && completedP.val !== 0xFFFFFFFF);
    const isBox = shape !== null && ((shape >= 1 && shape <= 12) || [28, 30, 32, 48, 50, 52].includes(shape));
    return isBox ? { checkbox: true, completed } : null;
  }

  renderRichText(id) {
    const o = this.obj(id);
    if (!o) return { html: '', tag: 'p' };
    const runs = richTextRuns(this.space, o);
    const inner = runsToHtml(runs);
    const baseStyle = readStyle(this.space, objRef(o, P.ParagraphStyle));
    let tag = 'p';
    const sid = (baseStyle.styleId || '').toLowerCase();
    if (/^h[1-6]$/.test(sid)) tag = sid; else if (sid === 'cite') tag = 'blockquote'; else if (sid === 'code') tag = 'pre';
    const tagInfo = this.noteTag(o);
    const box = tagInfo ? '<input type="checkbox"' + (tagInfo.completed ? ' checked' : '') + '>&nbsp;' : '';
    return { html: inner || box ? '<' + tag + '>' + box + (inner || '<br>') + '</' + tag + '>' : '', tag };
  }

  renderTable(id) {
    const o = this.obj(id);
    if (!o) return '';
    this.stats.tables++;
    let html = '<table><tbody>';
    for (const rid of objRefs(o, P.ElementChildNodes) || []) {
      const row = this.obj(rid);
      if (!row) continue;
      html += '<tr>';
      for (const cid of objRefs(row, P.ElementChildNodes) || []) {
        const cell = this.obj(cid);
        if (!cell) { html += '<td></td>'; continue; }
        const bg = colorRef(cell, P.CellBackgroundColor);
        html += '<td' + (bg && bg !== '#ffffff' ? ' style="background-color:' + bg + '"' : '') + '>' + this.renderItems(objRefs(cell, P.ElementChildNodes) || [], 0) + '</td>';
      }
      html += '</tr>';
    }
    return html + '</tbody></table>';
  }

  renderElementContents(el) {
    let html = '';
    for (const cid of objRefs(el, P.ContentChildNodes) || []) {
      const c = this.obj(cid);
      if (!c) continue;
      switch (c.jcid) {
        case J.RichTextNode: html += this.renderRichText(cid).html; break;
        case J.ImageNode: html += this.renderImage(cid); break;
        case J.TableNode: html += this.renderTable(cid); break;
        case J.EmbeddedFileNode: html += this.renderEmbeddedFile(cid); break;
        case J.InkContainer: html += this.renderInk([cid]); break;
        default: break;
      }
    }
    return html;
  }

  listKind(el) {
    const ids = objRefs(el, P.ListNodes) || [];
    if (!ids.length) return null;
    const ln = this.obj(ids[0]);
    if (!ln) return null;
    const fmt = vec(ln, P.NumberListFormat);
    if (!fmt || fmt.length < 4) return 'ul';
    for (let i = 2; i + 1 < fmt.length; i += 2) if (fmt.readUInt16LE(i) < 0x20) return 'ol';
    return 'ul';
  }

  renderItems(ids, depth) {
    let html = '';
    let openList = null;
    const closeList = () => { if (openList) { html += '</' + openList + '>'; openList = null; } };
    for (const id of ids) {
      const o = this.obj(id);
      if (!o) continue;
      if (o.jcid === J.OutlineGroup) { closeList(); html += this.renderItems(objRefs(o, P.ElementChildNodes) || [], depth); continue; }
      if (o.jcid !== J.OutlineElementNode) continue;
      const kind = this.listKind(o);
      const content = this.renderElementContents(o);
      const kids = objRefs(o, P.ElementChildNodes) || [];
      if (kind) {
        if (openList !== kind) { closeList(); html += '<' + kind + '>'; openList = kind; }
        const inner = content.replace(/^<p>([\s\S]*?)<\/p>/, '$1');
        html += '<li>' + (inner || '<br>') + (kids.length ? this.renderItems(kids, depth + 1) : '') + '</li>';
      } else {
        closeList();
        html += content;
        if (kids.length) html += depth < 8 ? '<div style="margin-left:24px">' + this.renderItems(kids, depth + 1) + '</div>' : this.renderItems(kids, depth + 1);
      }
    }
    closeList();
    return html;
  }


  // ---- ink: collect strokes (in ink units, relative to the page) and draw them into a PNG ----
  collectInk(id, ox, oy, out, depth) {
    const o = this.obj(id);
    if (!o || depth > 16) return;
    const HALF_INCH = 1270; // ink units (0.01 mm) in a half inch, the unit of layout offsets
    const px = ox + (f32(o, P.OffsetFromParentHoriz) || 0) * HALF_INCH;
    const py = oy + (f32(o, P.OffsetFromParentVert) || 0) * HALF_INCH;
    const dataId = objRef(o, P.InkData);
    const data = dataId && this.obj(dataId);
    if (data) {
      const sx = f32(o, P.InkScalingX) || 1;
      const sy = f32(o, P.InkScalingY) || 1;
      for (const sid of objRefs(data, P.InkStrokes) || []) {
        const st = this.obj(sid);
        if (!st) continue;
        try {
          const props = this.obj(objRef(st, P.InkStrokeProperties));
          if (!props) continue;
          const dims = Ink.dimensionIndexes(vec(props, P.InkDimensions));
          const pts = Ink.strokePoints(vec(st, P.InkPath), dims, sx, sy);
          if (!pts.length) continue;
          const w = f32(props, P.InkWidth);
          const h = f32(props, P.InkHeight);
          const pen = num(props, P.InkPenTip);
          const tr = num(props, P.InkTransparency);
          const width = Math.max(w || 0, h || 0) || 100;
          let alpha = 1;
          if (pen === 1) alpha = 0.4; // highlighter
          else if (tr !== null && tr > 0 && tr < 255) alpha = 1 - tr / 255;
          out.push({ pts: pts.map(([x, y]) => [x + px, y + py]), width, color: Ink.colorRefToRgb(num(props, P.InkColor)), alpha });
        } catch (_) { /* skip a damaged stroke */ }
      }
    }
    for (const cid of objRefs(o, P.ContentChildNodes) || []) this.collectInk(cid, px, py, out, depth + 1);
  }

  /** Draws the given ink containers (one drawing) as a PNG picture. Returns HTML. */
  renderInk(ids) {
    this.stats.ink += ids.length;
    const strokes = [];
    for (const id of ids) this.collectInk(id, 0, 0, strokes, 0);
    let img = null;
    try { img = Ink.renderStrokes(strokes); } catch (_) { img = null; }
    if (!img) { this.warnings.add('Some ink drawings could not be drawn.'); return ''; }
    this.stats.inkImages = (this.stats.inkImages || 0) + 1;
    return '<p><img src="data:image/png;base64,' + img.png.toString('base64') + '" alt="Ink drawing" style="width:' + Math.min(img.cssW, 900) + 'px"></p>';
  }

  firstText(outlineId) {
    const o = this.obj(outlineId);
    if (!o) return null;
    const visit = (ids) => {
      for (const id of ids) {
        const e = this.obj(id);
        if (!e) continue;
        if (e.jcid === J.OutlineGroup) { const t = visit(objRefs(e, P.ElementChildNodes) || []); if (t) return t; continue; }
        for (const cid of objRefs(e, P.ContentChildNodes) || []) {
          const c = this.obj(cid);
          if (c && c.jcid === J.RichTextNode) { const t = runsToPlain(richTextRuns(this.space, c)); if (t) return t; }
        }
        const t = visit(objRefs(e, P.ElementChildNodes) || []);
        if (t) return t;
      }
      return null;
    };
    return visit(objRefs(o, P.ElementChildNodes) || []);
  }
}

function parsePage(store, space, warnings) {
  const metaId = space.roots.get(2);
  const meta = metaId && space.objects.get(metaId);
  const manifestId = space.roots.get(1);
  const manifest = manifestId && space.objects.get(manifestId);
  if (!manifest || manifest.jcid !== J.PageManifestNode) throw new Error('page has no manifest');
  const pageId = (objRefs(manifest, P.ContentChildNodes) || [])[0];
  const page = pageId && space.objects.get(pageId);
  if (!page || page.jcid !== J.PageNode) throw new Error('page object missing');

  const r = new Renderer(store, space, warnings);

  const titleId = (objRefs(page, P.StructureElementChildNodes) || [])[0];
  const titleObj = titleId && space.objects.get(titleId);
  let title = null;
  if (titleObj) for (const oid of objRefs(titleObj, P.ElementChildNodes) || []) { title = r.firstText(oid); if (title) break; }
  title = title || (meta && str(meta, P.CachedTitleString)) || str(page, P.CachedTitleStringFromPage) || null;

  // body: top-level content in visual (top-to-bottom, left-to-right) order
  const items = (objRefs(page, P.ElementChildNodes) || []).map((id, i) => {
    const o = space.objects.get(id);
    return { id, o, i, v: o ? f32(o, P.OffsetFromParentVert) : null, h: o ? f32(o, P.OffsetFromParentHoriz) : null };
  }).filter((x) => x.o);
  items.sort((a, b) => ((a.v ?? 0) - (b.v ?? 0)) || ((a.h ?? 0) - (b.h ?? 0)) || (a.i - b.i));

  let html = '';
  for (let n = 0; n < items.length; n++) {
    const it = items[n];
    if (it.o.jcid === J.InkContainer) {
      // consecutive ink objects form one drawing so their positions relative to each other are kept
      const run = [it.id];
      while (n + 1 < items.length && items[n + 1].o.jcid === J.InkContainer) run.push(items[++n].id);
      html += r.renderInk(run);
      continue;
    }
    switch (it.o.jcid) {
      case J.OutlineNode: html += r.renderItems(objRefs(it.o, P.ElementChildNodes) || [], 0); break;
      case J.ImageNode: html += r.renderImage(it.id); break;
      case J.EmbeddedFileNode: html += r.renderEmbeddedFile(it.id); break;
      default: break;
    }
  }

  const levelRaw = meta ? num(meta, P.PageLevel) : null;
  const level = levelRaw === null ? 0 : (levelRaw | 0);
  return {
    title: (title || '').replace(RE_HYPERLINK_MARKER, '').split(String.fromCharCode(0)).join('').trim() || 'Untitled page',
    level: Math.max(0, Math.min(level - 1, 3)),
    created: filetimeToMs(meta ? num(meta, P.TopologyCreationTimeStamp) : null),
    modified: time32ToMs(num(page, P.LastModifiedTime)),
    deleted: meta ? bool(meta, P.IsDeletedGraphSpaceContent) : false,
    html: html || '<p><br></p>',
    stats: r.stats,
  };
}

/** Parse a .one section file buffer. Returns { name, color, pages, warnings }. */
function parseSectionBuffer(buf) {
  const store = openStore(buf);
  const root = store.root;
  const warnings = new Set();

  const metaId = root.roots.get(2);
  const meta = metaId && root.objects.get(metaId);
  const contentId = root.roots.get(1);
  const section = contentId && root.objects.get(contentId);
  if (!section || section.jcid !== J.SectionNode) throw new Error('section content root missing');

  let color = null;
  if (meta) {
    const v = num(meta, P.SectionColor);
    if (v !== null && ((v >>> 24) & 0xff) !== 0xff) color = '#' + [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff].map((x) => x.toString(16).padStart(2, '0')).join('');
  }

  const pages = [];
  let skippedDeleted = 0; let failed = 0; let missing = 0;
  for (const seriesId of objRefs(section, P.ElementChildNodes) || []) {
    const series = root.objects.get(seriesId);
    if (!series || series.jcid !== J.PageSeriesNode) continue;
    for (const spaceKey of osidRefs(series, P.ChildGraphSpaceElementNodes) || []) {
      const space = store.spaces.get(spaceKey);
      if (!space) { missing++; continue; }
      try {
        const pg = parsePage(store, space, warnings);
        if (pg.deleted) { skippedDeleted++; continue; }
        pages.push(pg);
      } catch (err) {
        failed++;
        pages.push({ title: 'Page could not be read', level: 0, created: null, modified: null, html: '<p><em>This page could not be decoded (' + esc(err.message) + ').</em></p>', stats: {} });
      }
    }
  }
  if (failed) warnings.add(failed + ' page(s) could not be fully decoded.');
  if (missing) warnings.add(missing + ' page(s) referenced by the section are missing from the file.');
  return {
    name: meta ? str(meta, P.SectionDisplayName) : null,
    color,
    pages,
    skippedDeleted,
    warnings: Array.from(warnings),
  };
}

module.exports = { parseSectionBuffer, UnsupportedFormatError };
