/*
 * Excel Tab Checker - reads the tabs of an Excel file without any library.
 *
 *   .xlsx / .xlsm  a ZIP file with XML parts inside
 *   .xls           an OLE2 "compound file" with a stream of BIFF records inside
 *
 * readTabs(bytes) -> [{ name, state, cells: [{ row, col, text }] }]
 * state is "visible", "hidden" or "very hidden".
 */
(function (root) {
  'use strict';

  const MAX_PART = 300 * 1024 * 1024; // stop on files that unpack to something huge
  const STATES = ['visible', 'hidden', 'very hidden'];

  class ReadError extends Error {}

  // ---------------------------------------------------------------- ZIP

  async function inflate(bytes, limit) {
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    const reader = stream.getReader();
    const chunks = [];
    let size = 0;
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value.length;
      if (size > limit) {
        await reader.cancel();
        throw new ReadError('This file is too big to check.');
      }
      chunks.push(value);
    }
    const out = new Uint8Array(size);
    let at = 0;
    for (const c of chunks) {
      out.set(c, at);
      at += c.length;
    }
    return out;
  }

  /** Returns a function that gives the text of one part of the ZIP, or '' when it is not there. */
  function openZip(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let end = bytes.length - 22;
    while (end >= 0 && view.getUint32(end, true) !== 0x06054b50) end--;
    if (end < 0) throw new ReadError('This file is damaged. Excel may be able to repair it.');

    const parts = new Map();
    const count = view.getUint16(end + 10, true);
    let at = view.getUint32(end + 16, true);
    for (let i = 0; i < count; i++) {
      if (view.getUint32(at, true) !== 0x02014b50) break;
      const nameLength = view.getUint16(at + 28, true);
      const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength));
      parts.set(name.replace(/\\/g, '/').toLowerCase(), {
        method: view.getUint16(at + 10, true),
        size: view.getUint32(at + 20, true),
        start: view.getUint32(at + 42, true),
      });
      at += 46 + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
    }

    return async function text(name) {
      const part = parts.get(name.toLowerCase());
      if (!part) return '';
      const data = part.start + 30 + view.getUint16(part.start + 26, true) + view.getUint16(part.start + 28, true);
      const packed = bytes.subarray(data, data + part.size);
      if (part.method !== 0 && part.method !== 8) throw new ReadError('This file is packed in a way this tool cannot read.');
      return new TextDecoder().decode(part.method === 0 ? packed : await inflate(packed, MAX_PART));
    };
  }

  // ---------------------------------------------------------------- .xlsx

  const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

  function unescapeXml(s) {
    if (!s.includes('&')) return s;
    return s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (all, code) => {
      if (code[0] !== '#') return ENTITIES[code] ?? all;
      const n = /^#x/i.test(code) ? parseInt(code.slice(2), 16) : parseInt(code.slice(1), 10);
      return n > 0 && n <= 0x10ffff ? String.fromCodePoint(n) : all;
    });
  }

  function attributes(tag) {
    const out = {};
    for (const m of tag.matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) out[m[1]] = unescapeXml(m[2] ?? m[3]);
    return out;
  }

  /** All <t> texts inside a string item, without the phonetic (<rPh>) ones. */
  function joinText(xml) {
    let out = '';
    const clean = xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
    for (const m of clean.matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)) out += unescapeXml(m[1]);
    return out;
  }

  function relationships(xml, folder) {
    const out = {};
    for (const m of xml.matchAll(/<(?:\w+:)?Relationship\s[^>]*>/g)) {
      const a = attributes(m[0]);
      if (!a.Id || !a.Target) continue;
      const path = a.Target[0] === '/' ? a.Target.slice(1) : folder + a.Target;
      const clean = [];
      for (const bit of path.split('/')) {
        if (bit === '..') clean.pop();
        else if (bit !== '.' && bit !== '') clean.push(bit);
      }
      out[a.Id] = { type: a.Type || '', path: clean.join('/') };
    }
    return out;
  }

  function columnNumber(letters) {
    let n = 0;
    for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64;
    return n - 1;
  }

  function sheetCells(xml, strings) {
    const cells = [];
    let row = -1;
    let col = -1;
    for (const m of xml.matchAll(/<(?:\w+:)?row\b([^>]*)>|<(?:\w+:)?c(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)) {
      if (m[1] !== undefined) {
        const r = attributes(m[1]).r;
        row = r ? Number(r) - 1 : row + 1;
        col = -1;
        continue;
      }
      const a = attributes(m[2] || '');
      const ref = /^([A-Z]+)(\d+)$/.exec(a.r || '');
      if (ref) {
        col = columnNumber(ref[1]);
        row = Number(ref[2]) - 1;
      } else col++;
      const body = m[3];
      if (!body) continue;
      let text;
      if (a.t === 'inlineStr') text = joinText(body);
      else {
        const v = /<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/.exec(body);
        if (!v) continue;
        text = a.t === 's' ? strings[Number(v[1])] ?? '' : unescapeXml(v[1]);
      }
      if (text.trim()) cells.push({ row, col, text: text.trim() });
    }
    return cells;
  }

  async function readXlsx(bytes) {
    const part = openZip(bytes);
    const top = Object.values(relationships(await part('_rels/.rels'), ''));
    const main = top.find((r) => /\/officeDocument$/.test(r.type))?.path || 'xl/workbook.xml';
    if (/\.bin$/i.test(main)) throw new ReadError('This is a binary Excel file (.xlsb). Save it as .xlsx and try again.');
    const book = await part(main);
    if (!book) throw new ReadError('This is not an Excel file.');
    const folder = main.slice(0, main.lastIndexOf('/') + 1);
    const rels = relationships(await part(`${folder}_rels/${main.slice(folder.length)}.rels`), folder);

    const stringsPath = Object.values(rels).find((r) => /\/sharedStrings$/.test(r.type))?.path;
    const strings = [];
    if (stringsPath) {
      for (const m of (await part(stringsPath)).matchAll(/<(?:\w+:)?si(?:\s[^>]*)?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g)) {
        strings.push(joinText(m[1] || ''));
      }
    }

    const tabs = [];
    for (const m of book.matchAll(/<(?:\w+:)?sheet\s[^>]*>/g)) {
      const a = attributes(m[0]);
      const id = Object.keys(a).find((k) => /:id$/.test(k));
      const path = id && rels[a[id]]?.path;
      tabs.push({
        name: a.name ?? '',
        state: a.state === 'hidden' ? 'hidden' : a.state === 'veryHidden' ? 'very hidden' : 'visible',
        cells: path ? sheetCells(await part(path), strings) : [],
      });
    }
    return tabs;
  }

  // ---------------------------------------------------------------- OLE2 compound file

  /** Returns the streams of the compound file by name (lower case). */
  function openCompound(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const size = 1 << view.getUint16(0x1e, true);
    const miniSize = 1 << view.getUint16(0x20, true);
    const cutoff = view.getUint32(0x38, true);
    const last = Math.ceil(bytes.length / size); // more steps than this means a loop
    const offset = (sector) => (sector + 1) * size;
    const isSector = (s) => s < 0xfffffffa && offset(s) < bytes.length;

    // the list of sectors that hold the allocation table
    const fatSectors = [];
    for (let i = 0; i < 109; i++) fatSectors.push(view.getUint32(0x4c + i * 4, true));
    let more = view.getUint32(0x44, true);
    for (let n = 0; isSector(more) && n < last; n++) {
      for (let i = 0; i < size / 4 - 1; i++) fatSectors.push(view.getUint32(offset(more) + i * 4, true));
      more = view.getUint32(offset(more) + size - 4, true);
    }
    const fat = [];
    for (const s of fatSectors) {
      if (!isSector(s)) continue;
      for (let i = 0; i < size / 4; i++) {
        const at = offset(s) + i * 4;
        fat.push(at + 4 <= bytes.length ? view.getUint32(at, true) : 0xffffffff);
      }
    }

    function chain(first) {
      const pieces = [];
      for (let s = first, n = 0; isSector(s) && n <= last; s = fat[s] ?? 0xfffffffe, n++) {
        pieces.push(bytes.subarray(offset(s), offset(s) + size));
      }
      const out = new Uint8Array(pieces.reduce((sum, p) => sum + p.length, 0));
      let at = 0;
      for (const p of pieces) {
        out.set(p, at);
        at += p.length;
      }
      return out;
    }

    const directory = chain(view.getUint32(0x30, true));
    const dir = new DataView(directory.buffer);
    const entries = [];
    for (let at = 0; at + 128 <= directory.length; at += 128) {
      const nameLength = Math.min(dir.getUint16(at + 0x40, true), 64);
      if (nameLength < 2) continue;
      entries.push({
        name: new TextDecoder('utf-16le').decode(directory.subarray(at, at + nameLength - 2)).toLowerCase(),
        type: directory[at + 0x42],
        first: dir.getUint32(at + 0x74, true),
        size: dir.getUint32(at + 0x78, true),
      });
    }

    let mini; // small streams live inside the stream of the root entry
    function miniChain(first, length) {
      if (!mini) {
        const rootEntry = entries.find((e) => e.type === 5);
        const table = chain(view.getUint32(0x3c, true));
        mini = { data: rootEntry ? chain(rootEntry.first) : new Uint8Array(0), table: new DataView(table.buffer) };
      }
      const out = new Uint8Array(length);
      const steps = Math.ceil(length / miniSize);
      for (let s = first, n = 0; n < steps && s < 0xfffffffa; n++) {
        const piece = mini.data.subarray(s * miniSize, (s + 1) * miniSize);
        out.set(piece.subarray(0, length - n * miniSize), n * miniSize);
        s = s * 4 + 4 <= mini.table.byteLength ? mini.table.getUint32(s * 4, true) : 0xfffffffe;
      }
      return out;
    }

    const streams = new Map();
    for (const e of entries) {
      if (e.type !== 2 || streams.has(e.name)) continue;
      streams.set(e.name, () => (e.size < cutoff ? miniChain(e.first, e.size) : chain(e.first).subarray(0, e.size)));
    }
    return streams;
  }

  // ---------------------------------------------------------------- .xls (BIFF5 and BIFF8)

  /** Reads the shared string table, which can be cut over several CONTINUE records. */
  function sharedStrings(pieces) {
    let p = 0;
    let at = 0;
    const done = () => p >= pieces.length;
    const settle = () => {
      while (!done() && at >= pieces[p].length) {
        p++;
        at = 0;
      }
    };
    const byte = () => {
      settle();
      return done() ? 0 : pieces[p][at++];
    };
    const u16 = () => byte() | (byte() << 8);
    const u32 = () => (u16() | (u16() << 16)) >>> 0;
    const skip = (n) => {
      while (n > 0) {
        settle();
        if (done()) return;
        const step = Math.min(n, pieces[p].length - at);
        at += step;
        n -= step;
      }
    };

    u32(); // number of uses
    const count = u32();
    const out = [];
    for (let i = 0; i < count; i++) {
      settle();
      if (done()) break;
      let left = u16();
      let flags = byte();
      const runs = flags & 8 ? u16() : 0;
      const extra = flags & 4 ? u32() : 0;
      let text = '';
      while (left > 0 && !done()) {
        if (at >= pieces[p].length) {
          // the letters go on in the next record, which starts with a new flag
          p++;
          at = 0;
          if (done()) break;
          flags = pieces[p][at++];
        }
        const wide = flags & 1;
        const fits = Math.min(left, Math.floor((pieces[p].length - at) / (wide ? 2 : 1)));
        if (fits === 0) {
          at = pieces[p].length;
          continue;
        }
        const raw = pieces[p].subarray(at, at + fits * (wide ? 2 : 1));
        text += wide ? new TextDecoder('utf-16le').decode(raw) : latin(raw);
        at += raw.length;
        left -= fits;
      }
      skip(runs * 4 + extra);
      out.push(text);
    }
    return out;
  }

  function latin(raw) {
    let s = '';
    for (const b of raw) s += String.fromCharCode(b);
    return s;
  }

  function rkNumber(rk) {
    let n;
    if (rk & 2) n = rk >> 2;
    else {
      const v = new DataView(new ArrayBuffer(8));
      v.setUint32(4, rk & 0xfffffffc, true);
      n = v.getFloat64(0, true);
    }
    return rk & 1 ? n / 100 : n;
  }

  function readXls(bytes) {
    const streams = openCompound(bytes);
    if (streams.has('encryptedpackage')) throw new ReadError('This file has a password. Open it in Excel, save a copy without the password, and check the copy.');
    const open = streams.get('workbook') || streams.get('book');
    if (!open) throw new ReadError('This is not an Excel file.');
    const data = open();
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);

    function* records(from) {
      for (let at = from; at + 4 <= data.length; ) {
        const length = view.getUint16(at + 2, true);
        yield { id: view.getUint16(at, true), at: at + 4, body: data.subarray(at + 4, at + 4 + length) };
        at += 4 + length;
      }
    }

    let biff8 = true;
    let sst = null;
    let previous = 0;
    const tabs = [];
    const starts = [];
    for (const r of records(0)) {
      if (r.id === 0x0809 && r.at === 4) biff8 = view.getUint16(r.at, true) >= 0x0600;
      else if (r.id === 0x002f) throw new ReadError('This file has a password. Open it in Excel, save a copy without the password, and check the copy.');
      else if (r.id === 0x0085) {
        if (r.body[5] === 6) continue; // old macro code, not a tab
        const length = r.body[6];
        const wide = biff8 && r.body[7] & 1;
        const raw = r.body.subarray(biff8 ? 8 : 7, (biff8 ? 8 : 7) + length * (wide ? 2 : 1));
        starts.push(view.getUint32(r.at, true));
        tabs.push({ name: wide ? new TextDecoder('utf-16le').decode(raw) : latin(raw), state: STATES[r.body[4] & 3] || 'visible', cells: [] });
      } else if (r.id === 0x00fc) sst = [r.body];
      else if (r.id === 0x003c && previous === 0x00fc) sst.push(r.body);
      else if (r.id === 0x000a) break;
      if (r.id !== 0x003c) previous = r.id;
    }
    const strings = sst ? sharedStrings(sst) : [];

    tabs.forEach((tab, i) => {
      let depth = 0; // charts inside a tab have their own begin and end
      let formula = null;
      const add = (row, col, text) => {
        const t = String(text).trim();
        if (t) tab.cells.push({ row, col, text: t });
      };
      for (const r of records(starts[i])) {
        if (r.id === 0x0809) depth++;
        else if (r.id === 0x000a) {
          if (--depth <= 0) break;
        }
        if (depth !== 1 || r.body.length < 6) {
          if (r.id !== 0x0207) continue;
        }
        const u16 = (n) => view.getUint16(r.at + n, true);
        const string = (n) => {
          const length = u16(n);
          const wide = biff8 && r.body[n + 2] & 1;
          const raw = r.body.subarray(n + (biff8 ? 3 : 2), n + (biff8 ? 3 : 2) + length * (wide ? 2 : 1));
          return wide ? new TextDecoder('utf-16le').decode(raw) : latin(raw);
        };
        if (r.id === 0x00fd) add(u16(0), u16(2), strings[view.getUint32(r.at + 6, true)] ?? '');
        else if (r.id === 0x0204 || r.id === 0x00d6) add(u16(0), u16(2), string(6));
        else if (r.id === 0x0203) add(u16(0), u16(2), view.getFloat64(r.at + 6, true));
        else if (r.id === 0x027e) add(u16(0), u16(2), rkNumber(view.getInt32(r.at + 6, true)));
        else if (r.id === 0x00bd) {
          for (let n = 4, c = u16(2); n + 6 <= r.body.length - 2; n += 6, c++) add(u16(0), c, rkNumber(view.getInt32(r.at + n + 2, true)));
        } else if (r.id === 0x0006) {
          formula = null;
          if (u16(12) !== 0xffff) add(u16(0), u16(2), view.getFloat64(r.at + 6, true));
          else if (r.body[6] === 0) formula = [u16(0), u16(2)]; // the text comes in the next STRING record
        } else if (r.id === 0x0207 && formula) {
          if (r.body.length > 2) add(formula[0], formula[1], string(0));
          formula = null;
        }
      }
    });
    return tabs;
  }

  // ---------------------------------------------------------------- public

  async function readTabs(input) {
    const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
    const starts = (...sig) => sig.every((b, i) => bytes[i] === b);
    let tabs;
    try {
      if (starts(0x50, 0x4b)) tabs = await readXlsx(bytes);
      else if (starts(0xd0, 0xcf, 0x11, 0xe0)) tabs = readXls(bytes);
      else throw new ReadError('This is not a real Excel file. Some programs save a text or web page with an Excel name. Open it in Excel, save it as .xlsx and try again.');
    } catch (e) {
      if (e instanceof ReadError) throw e;
      throw new ReadError('This file is damaged. Excel may be able to repair it.');
    }
    if (!tabs.length) throw new ReadError('No tabs were found in this file.');
    return tabs;
  }

  const api = { readTabs, ReadError };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ExcelReader = api;
})(typeof self !== 'undefined' ? self : globalThis);
