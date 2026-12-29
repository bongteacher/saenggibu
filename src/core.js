/* ===== 1. 엑셀 읽기 (외부 라이브러리 없음) ===== */
const Core = (() => {
'use strict';
const unxml = s => s.replace(/&(#x?[0-9a-fA-F]+|\w+);/g, (m, k) => k[0] === '#'
  ? String.fromCodePoint(k[1] === 'x' ? parseInt(k.slice(2), 16) : +k.slice(1))
  : ({ lt: '<', gt: '>', amp: '&', quot: '"', apos: "'", nbsp: '\u00a0' }[k] ?? m))
  .replace(/_x([0-9A-Fa-f]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));

async function unzip(buf) {
  const u = new Uint8Array(buf), v = new DataView(buf);
  let e = u.length - 22;
  while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw Error('파일이 손상되었거나 엑셀 파일이 아닙니다.');
  const n = v.getUint16(e + 10, true), out = {};
  let p = v.getUint32(e + 16, true);
  for (let i = 0; i < n; i++) {
    const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true);
    const nl = v.getUint16(p + 28, true), xl = v.getUint16(p + 30, true), cl = v.getUint16(p + 32, true);
    const off = v.getUint32(p + 42, true), name = new TextDecoder().decode(u.subarray(p + 46, p + 46 + nl));
    const st = off + 30 + v.getUint16(off + 26, true) + v.getUint16(off + 28, true);
    const raw = u.subarray(st, st + size);
    out[name.replace(/^\//, '')] = async bin => {
      if (method === 0) return bin ? raw : new TextDecoder().decode(raw);
      const s = new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      const o = await new Response(s).arrayBuffer(); return bin ? new Uint8Array(o) : new TextDecoder().decode(o);
    };
    p += 46 + nl + xl + cl;
  }
  return out;
}
const colNo = ref => { let n = 0; for (const c of ref.match(/^[A-Z]+/)[0]) n = n * 26 + c.charCodeAt(0) - 64; return n - 1; };
const tText = x => [...x.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '').matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)].map(m => unxml(m[1])).join('');
const attr = (s, k) => { const m = s.match(new RegExp('(?:^|\\s)(?:\\w+:)?' + k + '="([^"]*)"')); return m ? unxml(m[1]) : null; };

async function readXlsx(buf) {
  const z = await unzip(buf);
  if (z['xl/workbook.bin']) return readXlsb(z);
  if (z['content.xml']) return readOds(await z['content.xml']());
  if (!z['xl/workbook.xml']) throw Error('엑셀 통합 문서가 아닙니다.');
  const wb = await z['xl/workbook.xml']();
  const rels = z['xl/_rels/workbook.xml.rels'] ? await z['xl/_rels/workbook.xml.rels']() : '';
  const target = {};
  for (const m of rels.matchAll(/<(?:\w+:)?Relationship\b([^>]*)>/g)) target[attr(m[1], 'Id')] = attr(m[1], 'Target');
  const sst = z['xl/sharedStrings.xml'] ? [...(await z['xl/sharedStrings.xml']()).matchAll(/<(?:\w+:)?si\s*(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g)].map(m => tText(m[1] || '')) : [];
  const sheets = [];
  for (const m of wb.matchAll(/<(?:\w+:)?sheet\s([^>]*)>/g)) {
    let t = target[attr(m[1], 'id')] || '';
    t = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
    if (!z[t]) continue;
    const xml = await z[t](), rows = [];
    let rn = -1;
    for (const r of xml.matchAll(/<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g)) {
      const a = attr(r[1], 'r'); rn = a ? +a - 1 : rn + 1;
      const row = []; let cn = -1;
      for (const c of (r[2] || '').matchAll(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)) {
        const ref = attr(c[1], 'r'); cn = ref ? colNo(ref) : cn + 1;
        const ty = attr(c[1], 't'), body = c[2] || '';
        if (ty === 'inlineStr') { row[cn] = tText(body); continue; }
        const val = body.match(/<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/);
        if (val) row[cn] = ty === 's' ? sst[+val[1]] ?? '' : unxml(val[1]);
      }
      rows[rn] = row;
    }
    sheets.push({ name: attr(m[1], 'name'), rows: fill(rows) });
  }
  return sheets;
}
function fill(rows) {
  let w = 0; for (const r of rows) if (r) w = Math.max(w, r.length);
  return Array.from(rows, r => Array.from({ length: w }, (_, i) => r && r[i] != null ? String(r[i]) : ''));
}

/* 바이너리 통합 문서(.xlsb) */
async function readXlsb(z) {
  const recs = a => { const o = []; let p = 0; const num = k => { let v = 0; for (let i = 0; i < k; i++) { const b = a[p++]; v |= (b & 127) << 7 * i; if (!(b & 128)) break; } return v; };
    while (p < a.length) { const t = (() => { const b = a[p++]; return b & 128 ? b & 127 | (a[p++] & 127) << 7 : b; })(), n = num(4); o.push([t, a.subarray(p, p + n)]); p += n; } return o; };
  const dv = a => new DataView(a.buffer, a.byteOffset, a.byteLength), str = (a, i) => { const n = dv(a).getUint32(i, true); return [new TextDecoder('utf-16le').decode(a.subarray(i + 4, i + 4 + n * 2)), i + 4 + n * 2]; };
  const target = {}; for (const m of (await z['xl/_rels/workbook.bin.rels']()).matchAll(/<Relationship\b([^>]*)>/g)) target[attr(m[1], 'Id')] = attr(m[1], 'Target');
  const sst = z['xl/sharedStrings.bin'] ? recs(await z['xl/sharedStrings.bin'](1)).filter(r => r[0] === 19).map(r => str(r[1], 1)[0]) : [], sheets = [];
  for (const [t, a] of recs(await z['xl/workbook.bin'](1))) {
    if (t !== 156) continue;
    const [id, q] = str(a, 8), name = str(a, q)[0], file = z['xl/' + target[id]]; if (!file) continue;
    const rows = []; let r = 0;
    for (const [k, d] of recs(await file(1))) {
      if (k === 0) { r = dv(d).getUint32(0, true); continue; }
      if (k < 2 || k > 9) continue;
      const c = dv(d).getUint32(0, true), put = x => { (rows[r] ??= [])[c] = x; };
      if (k === 2) put(rkNum(dv(d).getInt32(8, true))); else if (k === 5 || k === 9) put(dv(d).getFloat64(8, true));
      else if (k === 6 || k === 8) put(str(d, 8)[0]); else if (k === 7) put(sst[dv(d).getUint32(8, true)] ?? '');
    }
    sheets.push({ name, rows: fill(rows) });
  }
  return sheets;
}
/* 오픈도큐먼트(.ods) */
function readOds(x) {
  return [...x.matchAll(/<table:table\s([^>]*)>([\s\S]*?)<\/table:table>/g)].map(m => {
    const rows = [];
    for (const r of m[2].matchAll(/<table:table-row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/table:table-row>)/g)) {
      const row = [];
      for (const c of (r[2] || '').matchAll(/<table:(?:covered-)?table-cell\b([^>]*?)(?:\/>|>([\s\S]*?)<\/table:(?:covered-)?table-cell>)/g)) {
        const v = [...(c[2] || '').matchAll(/<text:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/text:p>)/g)].map(p => unxml((p[1] || '').replace(/<text:s\b([^>]*)\/>/g, (q, a) => ' '.repeat(+(attr(a, 'c') || 1))).replace(/<text:line-break\/>/g, '\n').replace(/<[^>]+>/g, ''))).join('\n');
        const n = +(attr(c[1], 'number-columns-repeated') || 1); for (let k = 0; k < (v ? n : Math.min(n, 60)); k++) row.push(v);
      }
      const has = row.some(v => v), n = +(attr(r[1], 'number-rows-repeated') || 1); for (let k = 0; k < (has ? n : 1); k++) rows.push(row);
    }
    return { name: attr(m[1], 'name'), rows: fill(rows) };
  });
}
const rkNum = x => { let n = x & 2 ? x >> 2 : (() => { const b = new DataView(new ArrayBuffer(8)); b.setUint32(4, x & 0xfffffffc, true); return b.getFloat64(0, true); })(); return x & 1 ? n / 100 : n; };

/* 옛 형식(.xls, BIFF8과 95 이전의 BIFF5) */
function readXls(buf) {
  const u = new Uint8Array(buf), v = new DataView(buf), END = 0xfffffffa;
  const ss = 1 << v.getUint16(30, true), ms = 1 << v.getUint16(32, true);
  const at = s => (s + 1) * ss, fat = [], difat = [];
  for (let i = 0; i < 109; i++) difat.push(v.getUint32(76 + i * 4, true));
  for (let s = v.getUint32(68, true), k = v.getUint32(72, true); k-- > 0 && s < END;) {
    for (let i = 0; i < ss / 4 - 1; i++) difat.push(v.getUint32(at(s) + i * 4, true));
    s = v.getUint32(at(s) + ss - 4, true);
  }
  for (const s of difat) if (s < END) for (let i = 0; i < ss / 4; i++) fat.push(v.getUint32(at(s) + i * 4, true));
  const join = parts => { const o = new Uint8Array(parts.reduce((a, b) => a + b.length, 0)); let p = 0; for (const x of parts) { o.set(x, p); p += x.length; } return o; };
  const chain = (s, next, get) => { const o = []; let guard = 0; while (s < END && guard++ < 1e6) { o.push(get(s)); s = next[s]; } return join(o); };
  const big = s => chain(s, fat, x => u.subarray(at(x), at(x) + ss));
  const dir = big(v.getUint32(48, true)), dv = new DataView(dir.buffer), ent = {};
  for (let p = 0; p + 128 <= dir.length; p += 128) {
    const nl = dv.getUint16(p + 64, true); if (!nl) continue;
    ent[new TextDecoder('utf-16le').decode(dir.subarray(p, p + nl - 2))] = { start: dv.getUint32(p + 116, true), size: dv.getUint32(p + 120, true) };
  }
  if (ent.EncryptedPackage) throw Error('암호가 걸린 엑셀 파일입니다. 암호를 풀고 다시 저장해 주세요.');
  const f = ent.Workbook || ent.Book; if (!f) throw Error('지원하지 않는 옛 엑셀 형식입니다. 엑셀에서 .xlsx로 다시 저장해 주세요.');
  let d;
  if (f.size < v.getUint32(56, true)) {
    const mf = big(v.getUint32(60, true)), mv = new DataView(mf.buffer), mini = big(ent['Root Entry'].start), next = [];
    for (let i = 0; i + 4 <= mf.length; i += 4) next.push(mv.getUint32(i, true));
    d = chain(f.start, next, x => mini.subarray(x * ms, x * ms + ms));
  } else d = big(f.start);
  d = d.slice(0, f.size);
  const w = new DataView(d.buffer), recs = [];
  for (let p = 0; p + 4 <= d.length;) { const t = w.getUint16(p, true), n = w.getUint16(p + 2, true); recs.push({ t, p, d: d.subarray(p + 4, p + 4 + n) }); p += 4 + n; }
  if (recs.some(r => r.t === 0x2f)) throw Error('암호가 걸린 엑셀 파일입니다. 암호를 풀고 다시 저장해 주세요.');
  const u16 = (a, i) => a[i] | a[i + 1] << 8, u32 = (a, i) => (u16(a, i) | u16(a, i + 2) << 16) >>> 0;
  const v8 = u16(recs[0].d, 0) === 0x600, ansi = new TextDecoder('euc-kr');
  const str = (a, i) => { if (!v8) { if (u16(a, i) > 253) throw Error('엑셀 95 형식은 한 칸에 255바이트까지만 담아 글이 잘려 있습니다. 나이스에서 다시 받아 주세요.'); return ansi.decode(a.subarray(i + 2, i + 2 + u16(a, i))); } const n = u16(a, i), wide = a[i + 2] & 1; let o = ''; for (let k = 0; k < n; k++) o += String.fromCharCode(wide ? u16(a, i + 3 + k * 2) : a[i + 3 + k]); return o; };
  const sst = [];
  const si = recs.findIndex(r => r.t === 0xfc);
  if (si >= 0) {
    const seg = [recs[si].d]; for (let i = si + 1; recs[i]?.t === 0x3c; i++) seg.push(recs[i].d);
    let g = 0, p = 8; const total = u32(seg[0], 4);
    const byte = () => { while (p >= seg[g].length) { g++; p = 0; } return seg[g][p++]; };
    const two = () => byte() | byte() << 8;
    for (let k = 0; k < total; k++) {
      const n = two(); let fl = byte();
      const runs = fl & 8 ? two() : 0, ext = fl & 4 ? two() + two() * 65536 : 0;
      let o = '';
      for (let i = 0; i < n; i++) {
        if (p >= seg[g].length) { g++; p = 0; fl = byte(); }
        o += String.fromCharCode(fl & 1 ? two() : byte());
      }
      for (let i = runs * 4 + ext; i > 0; i--) byte();
      sst.push(o);
    }
  }
  const rk = rkNum;
  const sheets = [];
  for (const b of recs.filter(r => r.t === 0x85)) {
    if (b.d[5] !== 0) continue;
    const n = b.d[6], wide = b.d[7] & 1; let name = '';
    if (!v8) name = ansi.decode(b.d.subarray(7, 7 + n));
    else for (let k = 0; k < n; k++) name += String.fromCharCode(wide ? u16(b.d, 8 + k * 2) : b.d[8 + k]);
    const rows = [], put = (r, c, x) => { (rows[r] ??= [])[c] = x; };
    let i = recs.findIndex(r => r.p === u32(b.d, 0)), depth = 0, last = null;
    for (; i >= 0 && i < recs.length; i++) {
      const { t, d: a } = recs[i];
      if (t === 0x809) { depth++; continue; }
      if (t === 0x0a) { if (--depth === 0) break; continue; }
      if (depth !== 1) continue;
      const r = a.length > 3 ? u16(a, 0) : 0, c = a.length > 3 ? u16(a, 2) : 0;
      const f64 = o => new DataView(a.buffer, a.byteOffset + o, 8).getFloat64(0, true);
      if (t === 0xfd) put(r, c, sst[u32(a, 6)] ?? '');
      else if (t === 0x204 || t === 0xd6) put(r, c, str(a, 6));
      else if (t === 0x203) put(r, c, f64(6));
      else if (t === 0x27e) put(r, c, rk(u32(a, 6) | 0));
      else if (t === 0xbd) for (let k = 0; k * 6 + 6 < a.length; k++) put(r, c + k, rk(u32(a, 6 + k * 6) | 0));
      else if (t === 6) { if (u16(a, 12) === 0xffff) last = [r, c]; else put(r, c, f64(6)); }
      else if (t === 0x207 && last) { put(last[0], last[1], str(a, 0)); last = null; }
    }
    sheets.push({ name, rows: fill(rows) });
  }
  return sheets;
}
/* 확장자만 xls인 HTML 표, XML 스프레드시트, CSV */
function decode(buf) {
  const u = new Uint8Array(buf);
  if (u[0] === 0xff && u[1] === 0xfe) return new TextDecoder('utf-16le').decode(buf);
  if (u[0] === 0xfe && u[1] === 0xff) return new TextDecoder('utf-16be').decode(buf);
  const s = new TextDecoder('utf-8').decode(buf); return s.includes('\ufffd') ? new TextDecoder('euc-kr').decode(buf) : s;
}
function readHtml(s) {
  const span = []; // rowspan으로 아래까지 차지한 칸
  const rows = [...s.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)].map(r => {
    const o = []; let c = 0; const skip = () => { while (span[c] > 0) { span[c]--; o[c++] = ''; } };
    for (const m of r[1].matchAll(/<t[dh]\b([^>]*)>([\s\S]*?)<\/t[dh]>/gi)) {
      skip(); const num = k => +(m[1].match(new RegExp(k + '\\s*=\\s*["\']?(\\d+)', 'i'))?.[1] || 1), w = num('colspan'), h = num('rowspan');
      const v = unxml(m[2].replace(/\r?\n\s*/g, ' ').replace(/<br\b[^>]*>/gi, '\n').replace(/<[^>]+>/g, '')).trim();
      for (let k = 0; k < w; k++) { o[c] = k ? '' : v; span[c++] = h - 1; }
    }
    while (c < span.length) { if (span[c] > 0) { span[c]--; o[c] = ''; } c++; }
    return o;
  });
  return [{ name: 'sheet1', rows: fill(rows) }];
}
function readXml(s) {
  const P = '(?:\\w+:)?';
  return [...s.matchAll(new RegExp(`<${P}Worksheet\\b([^>]*)>([\\s\\S]*?)</${P}Worksheet>`, 'g'))].map(m => {
    const rows = []; let r = -1;
    for (const x of m[2].matchAll(new RegExp(`<${P}Row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${P}Row>)`, 'g'))) {
      const i = attr(x[1], 'Index'); r = i ? +i - 1 : r + 1; const row = rows[r] = []; let c = -1;
      for (const y of (x[2] || '').matchAll(new RegExp(`<${P}Cell\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${P}Cell>)`, 'g'))) {
        const k = attr(y[1], 'Index'); c = k ? +k - 1 : c + 1;
        const d = (y[2] || '').match(new RegExp(`<${P}Data\\b[^>]*>([\\s\\S]*?)</${P}Data>`)); if (d) row[c] = unxml(d[1].replace(/<[^>]+>/g, ''));
        c += +(attr(y[1], 'MergeAcross') || 0);
      }
    }
    return { name: attr(m[1], 'Name'), rows: fill(rows) };
  });
}
function readCsv(s) {
  s = s.replace(/^\ufeff/, ''); const D = (s.match(/\t/g) || []).length > (s.match(/,/g) || []).length / 8 && s.includes('\t') ? '\t' : ',';
  const rows = []; let row = [], v = '', q = false;
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (q) { if (c === '"') { if (s[i + 1] === '"') { v += c; i++; } else q = false; } else v += c; }
    else if (c === '"' && !v) q = true; else if (c === D) { row.push(v); v = ''; }
    else if (c === '\n' || c === '\r') { if (c === '\r' && s[i + 1] === '\n') i++; row.push(v); rows.push(row); row = []; v = ''; } else v += c;
  }
  if (v || row.length) { row.push(v); rows.push(row); }
  return [{ name: 'sheet1', rows: fill(rows) }];
}
async function readBook(buf) {
  const h = new Uint8Array(buf, 0, Math.min(8, buf.byteLength));
  if (h[0] === 0x50 && h[1] === 0x4b) return readXlsx(buf);
  if (h[0] === 0xd0 && h[1] === 0xcf) return readXls(buf);
  const s = decode(buf);
  if (/urn:schemas-microsoft-com:office:spreadsheet/.test(s) && /<(?:\w+:)?Worksheet\b/.test(s)) return readXml(s);
  if (/<frameset\b/i.test(s)) throw Error('웹 페이지로 저장한 파일이라 표가 다른 폴더에 있습니다. 엑셀에서 .xlsx로 다시 저장해 주세요.');
  if (/<tr\b/i.test(s)) return readHtml(s);
  if (!/[\u0000-\u0008]/.test(s.slice(0, 2000)) && /[,\t]/.test(s)) return readCsv(s);
  throw Error('엑셀 파일이 아니거나 표를 찾지 못했습니다. 엑셀에서 .xlsx로 다시 저장해 주세요.');
}

/* ===== 2. 나이스 양식 해석 ===== */
const flat = s => String(s || '').replace(/\s+/g, '');
const bytes = t => { let n = 0; for (const c of t.replace(/\r\n?/g, '\n')) n += c.charCodeAt(0) > 127 ? 3 : 1; return n; };

const colName = i => (i > 25 ? String.fromCharCode(64 + Math.floor(i / 26)) : '') + String.fromCharCode(65 + i % 26);
/* 열 위치가 아니라 제목 칸의 글자로 찾으므로, 받은 형태나 지운 열이 달라도 읽음 */
function parseBook(sheets, file) {
  const recs = new Map(), left = new Map(); let type = null, skippedNames = false;
  const mark = (k, where) => { if (!left.has(k)) left.set(k, new Set()); left.get(k).add(where); };
  for (const sh of sheets) {
    let H = null, cls = '', no = '', grade = '', area = '', subj = '', term = '', cur = null, solo = false, head = [];
    const get = (key, init) => { if (!recs.has(key)) recs.set(key, { ...init, file, text: '', joins: [] }); return recs.get(key); };
    const add = (r, t) => { if (r.text && t) r.joins.push(r.text.length); r.text += t; };
    const setNo = (n, c) => { n = String(+n); if (c && c !== cls) cls = c; if (n !== no || c && c !== H.last) area = ''; H.last = c; no = n; cur = null; };
    sh.rows.forEach((row, ri) => {
      const f = row.map(flat), find = re => f.findIndex(c => re.test(c)), full = f.filter(x => x);
      if (!full.length) return;
      // 개인정보가 남아 있는지
      f.forEach((c, i) => {
        if (/^사용자명/.test(c)) {
          const rest = c.replace(/^사용자명[:：]?/, '') || f.slice(i + 1).find(x => x) || '';
          if (rest && !/^[\d.:]+$/.test(rest)) mark('사용자명', ri + 1 + '행');
        }
        if (c.length < 25 && /^[가-힣]{1,15}(고등학교|중학교)$/.test(c)) mark('학교명', colName(i) + '열');
      });
      // 표 밖의 제목 줄: 학년과 학기, 과목
      const cl = f.find(c => /^\d학년\S{1,6}반$/.test(c));
      const title = f.find(c => c.length < 60 && /^\d{4}학년도/.test(c) && /학기|[1-3]학년/.test(c));
      if (title) { const g = title.replace(/^\d{4}학년도/, '').match(/([1-3])학년/), t = title.match(/([12])학기/); if (g) grade = g[1]; if (t) term = t[1]; }
      const sj = f.findIndex(c => /^(?:교과목|과목명?)[:：]/.test(c));
      if (sj >= 0) subj = (f[sj].replace(/^[^:：]*[:：]/, '') || f.slice(sj + 1).find(x => x) || '').replace(/\(\d+\)$/, '');
      if (/^개인별세부능력/.test(full[0])) { solo = true; return; }

      const K = { no: find(/^번호$/), bn: find(/^반[\/.,·-]?번호$/), id: find(/^학번$/), ban: find(/^반$/) };
      if (K.no >= 0 || K.bn >= 0 || K.id >= 0) {
        const ar = find(/^(?:영역|활동영역|구분)$/), plain = find(/^(?:특기사항|활동내용|내용)(?:기록)?$/), se = find(/^(?:과목별)?세부능력(?:및|·)?특기사항/), ha = find(/^행동특성(?:및|·)?종합의견/);
        let h = null;
        if (find(/^창의적체험활동/) >= 0 && plain < 0) h = { k: '창체', area: -1 };
        else if (se >= 0) h = { k: '세특', tx: se, subj: find(/^(?:과목|교과목|과목명)$/), term: find(/^학기$/) };
        else if (ha >= 0) h = { k: '행특', tx: ha };
        else if (plain >= 0 && ar >= 0) h = { k: '창체', area: ar, time: find(/^(?:이수)?시간$/), tx: plain };
        else if (plain >= 0) { const w = /동아리/.test(file) ? '동아리활동' : /진로/.test(file) ? '진로활동' : /자율|자치/.test(file) ? '자율·자치활동' : ''; h = w ? { k: '창체', area: -1, fixed: w, tx: plain } : { k: '세특', tx: plain, subj: find(/^(?:과목|교과목|과목명)$/), term: find(/^학기$/) }; }
        if (h) {
          if (!H || H.k !== h.k) { no = ''; area = ''; }
          H = { ...h, K, g: find(/^학년$/), nm: find(/^(?:성명|이름|학생명|학생성명)$/), last: H?.last }; head = f; type = h.k; cur = null;
          if (h.k === '세특' && h.subj < 0 && solo) { subj = '개인별 세부능력 및 특기사항'; term = ''; no = ''; } else solo = false;
          return;
        }
      }
      if (H?.k === '창체' && find(/^영역$/) >= 0 && find(/^특기사항$/) >= 0) { H.area = find(/^영역$/); H.time = find(/^시간$/); H.tx = find(/^특기사항$/); head = f.map((c, i) => c || head[i]); return; }
      const key = H && [H.K.no, H.K.bn, H.K.id].filter(i => i >= 0).map(i => f[i]).find(x => x) || '';
      if (cl) { const c = cl.replace(/^(\d학년)/, '$1 '); if (c !== cls) { cls = c; no = ''; area = ''; cur = null; } if (!H || !key) return; }
      if (!H || H.tx == null) return;
      if (f.includes('/') && !/\d/.test(key)) return;                 // 쪽 번호
      if (full.length === 1 && /^<.*>$/.test(full[0])) return;        // <체육·예술> 같은 구분 제목
      if (f.some(x => /^조회된데이터가없습니다/.test(x)) || title || sj >= 0) return;
      if (H.nm >= 0 && f[H.nm]) { skippedNames = true; mark('이름', colName(H.nm) + '열'); }
      if (H.g >= 0 && /^[1-3](?:학년)?$/.test(f[H.g])) grade = f[H.g][0];
      const g = () => grade || cls.match(/^([1-3])학년/)?.[1] || '', room = b => `${g() ? g() + '학년 ' : ''}${+b}반`;
      const bn = H.K.bn >= 0 && f[H.K.bn].match(/^(\d{1,2})\D{1,2}(\d{1,2})번?$/), id = H.K.id >= 0 && f[H.K.id].match(/^([1-3])(\d{1,2})(\d\d)$/), n = H.K.no >= 0 && f[H.K.no].match(/^(\d{1,3})번?$/);
      if (bn) setNo(bn[2], room(bn[1]));
      else if (id) { grade = id[1]; setNo(id[3], room(id[2])); }
      else if (n) { const b = H.K.ban >= 0 && f[H.K.ban].match(/^(\d{1,2})반?$/); if (b) setNo(n[1], room(b[1])); else { if (String(+n[1]) !== no) area = ''; no = String(+n[1]); cur = null; } }
      // 병합된 칸 때문에 글이 제목 옆 칸에 있을 때
      let tx = row[H.tx]; if (!flat(tx)) { const k = row.findIndex((c, i) => !head[i] && flat(c).length > 30 && /[가-힣]/.test(c)); if (k >= 0) tx = row[k]; }
      if (H.k === '창체') {
        if (H.fixed) area = H.fixed; else if (f[H.area]) { area = f[H.area]; cur = null; }
        if (!area || !no) return;
        cur = get([sh.name, cls, no, area].join('|'), { type: '창체', cls, no, grade: g(), item: area, term: '' });
        if (H.time >= 0 && f[H.time]) cur.hours = f[H.time];
        if (f[H.tx] === '희망분야') { cur.hope = row.slice(H.tx + 1).join('').trim(); return; }
        if (tx) add(cur, tx);
      } else if (H.k === '세특') {
        if (H.subj >= 0 && f[H.subj]) subj = f[H.subj];
        if (H.term >= 0 && /^[12]/.test(f[H.term])) term = f[H.term][0];
        if (!no) return;
        add(get([sh.name, cls, no, subj, term].join('|'), { type: '세특', cls, no, grade: g(), item: subj || '과목 미입력', term }), tx);
      } else {
        if (!no) return;
        add(get([sh.name, cls, no].join('|'), { type: '행특', cls, no, grade: g(), item: '행동특성 및 종합의견', term: '' }), tx);
      }
    });
  }
  if (!type) throw Error("표의 제목 줄을 찾지 못했습니다. '번호'와 '특기사항' 같은 제목이 있는 줄이 남아 있는지 확인해 주세요.");
  const list = [...recs.values()];
  for (const r of list) { r.text = r.text.replace(/\r\n?/g, '\n').replace(/\s+$/, ''); r.joins = r.joins.filter(j => j < r.text.length); }
  if (!list.length) throw Error('양식은 찾았지만 학생 기록이 없습니다. 열을 지울 때 번호나 내용 열까지 지우지 않았는지 확인해 주세요.');
  const warn = left.size ? [`개인정보 보호를 위해 지워 주세요. ${[...left].map(([k, v]) => `${k}: ${[...v].slice(0, 4).join(', ')}`).join(' / ')}. 여러 열은 Ctrl을 누른 채 함께 골라 한 번에 지우면 위치가 밀리지 않습니다. 남아 있는 칸은 검사에 쓰지 않았습니다.`] : [];
  return { type, recs: list, warn, skippedNames };
}
/* 동아리는 글 맨 앞의 (동아리명)(시간)으로 나눔 */
const clubOf = r => r.type === '창체' && /동아리/.test(r.item) ? (r.text.match(/^\s*\(([^()]{1,30})\)\s*(?=\(\s*\d+\s*시간)/)?.[1].trim() || '이름 미확인') : '';

/* ===== 3. 기본 단어 목록 ===== */
const P_BAN = '2026 기재요령 p.18~19', P_BLIND = '2026 기재요령 p.19', P_SYN = '기재 유의어 대체 표현(예시 자료)';
const D = (lv, words, fix, why, ref) => ({ lv, words, fix, why, ref });
const DEFAULT_WORDS = [
  D('위반', '이천고등학교, 이천고', '학교를 알 수 없게 삭제', '재학 학교를 알 수 있는 내용은 쓸 수 없습니다.', P_BLIND),
  D('위반', 'Google Classroom, 구글 클래스룸', '학습 플랫폼', '상호명', P_BAN),
  D('위반', 'EBS 온라인클래스, 클래스팅, classting', '학습 플랫폼', '상호명', P_BAN),
  D('위반', 'Google Docs, 구글 문서, 구글 독스', '온라인 문서 편집기', '상호명', P_BAN),
  D('위반', '구글, Google, 네이버, NAVER', '포털 사이트', '상호명', P_BAN),
  D('위반', '틱톡, TikTok', '숏폼 플랫폼', '상호명', P_BAN),
  D('위반', '개더타운, Gather Town, 제페토, ZEPETO, 이프랜드, ifland', '메타버스 플랫폼', '상호명', P_BAN),
  D('위반', '미리캔버스, miricanvas, 망고보드, mangoboard, 캔바, Canva', '디자인 제작 플랫폼', '상호명', P_BAN),
  D('위반', '유튜버, YouTuber', '동영상 제작자', '상호명에서 온 말', P_BAN),
  D('위반', '유튜브, YouTube, 넷플릭스, Netflix, 티빙, TVING, 왓챠, watcha, wavve, 디즈니플러스, 디즈니+', '동영상 공유 플랫폼', '상호명', P_BAN),
  D('위반', '블로(VLLO), Vllo, 프리미어 프로, Premiere Pro, 파워디렉터, 키네마스터, 파이널 컷 프로, Final Cut Pro', '영상 편집 프로그램', '상호명', P_BAN),
  D('위반', '카카오톡, 카톡, KakaoTalk', '메신저', '상호명', P_BAN),
  D('위반', '인스타그램, Instagram, 트위터, Twitter, 페이스북, Facebook', '누리소통망(SNS)', '상호명', P_BAN),
  D('위반', '패들렛, Padlet, 띵커벨, ThinkerBell', '온라인 협업 도구', '상호명', P_BAN),
  D('위반', '챗GPT, 챗 GPT, ChatGPT, Chat GPT, 챗지피티, 제미나이, Gemini, 코파일럿, Copilot, 뤼튼', '대화형 인공지능 챗봇', '상호명', P_BAN),
  D('위반', '오픈AI, OpenAI, 마이크로소프트, Microsoft, 삼성전자, 삼성, 카카오, 엔비디아, NVIDIA, 테슬라, 현대자동차, 쿠팡', '기업명을 빼고 업종으로 표현', '상호명', P_BAN),
  D('위반', '네이버 웨일온', '화상 회의', '상호명', P_BAN),
  D('위반', 'Zoom', '화상 회의', '상호명', P_BAN),
  D('위반', '당근마켓', '중고 거래 애플리케이션', '상호명', P_BAN),
  D('위반', '스타벅스', '프랜차이즈 카페', '상호명', P_BAN),
  D('위반', '유네스코, UNESCO, 유니세프, UNICEF, 유엔, UN, 국제연합, 유럽연합, EU, 세계보건기구, 세계 보건 기구, WHO, 세계무역기구, WTO, OECD, 경제협력개발기구, IMF, 국제통화기금, IAEA, 국제원자력기구, NATO, 북대서양조약기구', '국제기구', '구체적인 기관명', P_BAN),
  D('위반', '통계청, NASA, 미국항공우주국', '기관명을 빼고 표현(예: 정부 기관, 공공 통계 자료)', '구체적인 기관명', P_BAN),
  D('위반', '토익, TOEIC, 토플, TOEFL, 텝스, TEPS, 아이엘츠, IELTS, 오픽, OPIc, HSK, JPT, JLPT, DELF, DALF, TESTDAF, DSH, DSD, TORFL, DELE, 한자능력검정, 한자급수', '삭제', '공인어학시험 참여 사실과 성적은 쓸 수 없습니다.', P_BAN),
  D('위반', '장학금, 장학생', '삭제', '장학생·장학금 관련 내용은 쓸 수 없습니다.', P_BAN),
  D('위반', 'K-MOOC, MOOC, KOCW', '삭제', '온라인 공개강좌 관련 내용은 쓸 수 없습니다.', '2026 기재요령 p.118, p.149'),
  D('위반', '방과후학교, 방과 후 학교', '삭제', '방과후학교 활동은 쓸 수 없습니다.', '2026 기재요령 p.118, p.159'),
  D('주의', '포토샵, Photoshop, 페인트샵 프로, 김프', '사진 편집 프로그램', '유의어', P_SYN),
  D('주의', '커리어넷, careernet, 워크넷, 메이저맵, majormap', '진로 정보망', '유의어', P_SYN),
  D('주의', '홀랜드 검사, Holland', '직업 선호도 검사', '유의어', P_SYN),
  D('주의', 'KTX, 케이티엑스, SRT, 에스알티', '고속 열차', '유의어', P_SYN),
  D('주의', 'MBTI', '성격유형 검사', '유의어', P_SYN),
  D('주의', 'TED', '온라인 강연 영상', '유의어', P_SYN),
  D('주의', 'VR, 브이알', '가상현실', '유의어', P_SYN),
  D('주의', 'AR, 에이알', '증강현실', '유의어', P_SYN),
  D('주의', 'HTML', '웹 페이지 제작 언어', '유의어', P_SYN),
  D('주의', 'CSS', '스타일 시트 언어', '유의어', P_SYN),
  D('주의', 'CCD', '전하 결합 소자', '유의어', P_SYN),
  D('주의', '아이패드, iPad, 갤럭시탭, 갤럭시 탭, Galaxy Tab', '태블릿 컴퓨터', '유의어', P_SYN),
  D('주의', '크롬북, chromebook, chrome book', '휴대용 컴퓨터', '유의어', P_SYN),
  D('주의', 'hwp, MS워드, MS 워드', '문서 작성 프로그램', '유의어', P_SYN),
  D('주의', '엑셀, Excel, 한셀', '스프레드시트', '유의어', P_SYN),
  D('주의', '아두이노, Arduino', '마이크로컨트롤러 보드', '유의어', P_SYN),
  D('주의', '파이썬, Python', '프로그래밍 언어', '유의어', P_SYN),
];
const DEFAULT_ALLOW = ('CEO PD UCC IT POP CF TV PAPS SNS PPT AI DNA pH ms cm mm km nm kg mg mL dB Hz kHz MHz GHz kW kWh Pa hPa kPa mol lx bar ppm rpm cal kcal').split(' ');
const DEFAULT_SET = { t1s: '2026.03.01', t1e: '2026.08.13', t2s: '2026.08.14', ye: '2027.02.28', grad: '' };

/* 문맥 확인이 필요한 말 */
const CTX = [
  [/(?<!고)이천(?!고|\s?(?:년|만|명|원|여|개|억|십|오|이십))/g, '지역 이름으로 학교를 짐작할 수 있는지 확인하세요.', P_BLIND, '학교 노출'],
  [/[가-힣]{2,8}(?:고등학교|외고|과학고|여고)(?![가-힣]*생물)/g, '구체적인 고등학교 이름인지 확인하세요.', P_BLIND, '학교 노출', /^(?:일반|특성화|자율|마이스터|인문계|우리|전국|지역|특목|목적|인근|타지역|희망|진학)/],
  [/대회/g, "'대회' 참가와 수상 사실은 수상경력에만 쓸 수 있습니다.", '2026 기재요령 p.18~19, p.61', '대회·수상'],
  [/경시(?=\s?대회)|입상|최우수상|우수상|장려상|금상|은상|동상(?=을 (?:받|수상))|표창|감사장|공로상/g, '수상 사실이라면 쓸 수 없습니다.', P_BAN, '대회·수상'],
  [/수상(?!\s?(?:가옥|스키|레저|스포츠|교통|생물|식물|태양광|안전|록|버스|택시|한|쩍|구조|도시|돛|식|생활|경력이 있는))/g, '수상 사실이라면 쓸 수 없습니다.', P_BAN, '대회·수상'],
  [/모의고사|학력평가|전국연합/g, '모의고사·학력평가 성적 관련 내용은 쓸 수 없습니다.', P_BAN, '시험·자격'],
  [/자격증|기능사|산업기사|정보처리기사|인증\s?시험/g, '자격증 이름과 취득 사실은 자격증 항목에만 쓸 수 있습니다.', '2026 기재요령 p.66', '시험·자격'],
  [/논문|학회지|투고/g, '논문 투고·등재·발표 사실과 소논문 실적(제목, 주제, 인원, 시간)은 쓸 수 없습니다.', '2026 기재요령 p.18~19, p.82', '논문·출판·특허'],
  [/특허|실용신안|상표\s?(?:권|등록|출원)|디자인권|출간|출판(?!사)/g, '지식재산권 출원·등록, 도서 출간 사실은 쓸 수 없습니다.', P_BAN, '논문·출판·특허'],
  [/어학\s?연수|해외\s?(?:봉사|연수|탐방|체험)|교환\s?학생/g, '해외 활동 실적은 쓸 수 없습니다.', P_BAN, '해외 활동'],
  [/부모|아버지|어머니|부친|모친|할아버지|할머니|삼촌|고모/g, '부모·친인척의 직업이나 지위를 암시하는지 확인하세요.', P_BAN, '부모·친인척'],
  [/강사/g, '학생이 참여한 강의의 강사 이름은 쓸 수 없습니다.', P_BAN, '기관·강사'],
  [/청소년\s?단체|스카우트|청소년연맹|적십자/g, '정규교육과정 외 청소년단체 활동은 쓸 수 없습니다.', '2026 기재요령 p.78', '기관·강사'],
  [/[가-힣]{2,12}(?:연구원|연구소|재단|협회|박물관|미술관|과학관|진흥원|공단)/g, '구체적인 기관 이름이면 쓸 수 없습니다. 교육부·교육청 소속 기관은 가능합니다.', P_BAN, '기관·강사'],
  [/아마존|애플(?!리)/g, '기업 이름이면 쓸 수 없습니다.', P_BAN, '기관·강사', /^$/, /파인$/],
];
const PJ = '(?=학교|에|의|를|을|와|과|가|는|은|도|로 진학|[^가-힣]|$)';
const UNIV = [
  new RegExp('(?:서울|연세|고려|서강|성균관|한양|중앙|경희|한국외|서울시립|건국|동국|홍익|인하|아주|부산|경북|전남|전북|충남|충북|강원|제주|단국|숭실|국민|세종|가천|경기|이화여|숙명여)대(?:학교|' + PJ + ')', 'g'),
  /카이스트|KAIST|포스텍|POSTECH|유니스트|UNIST|지스트|GIST|디지스트|DGIST|하버드|스탠퍼드|옥스퍼드|케임브리지|(?<![A-Za-z])MIT(?![A-Za-z])/g,
  /[가-힣]{2,7}대학교/g,
];
const UNIV_OK = /^(?:희망|진학|목표|인근|지역|해외|국내|관심|지원|여러|일반|우리)대학교$/;
const EDU_OK = /대한민국학술원|국사편찬위원회|국립국제교육원|국립특수교육원|교원소청심사위원회|중앙교육연수원|교육청|교육지원청|교육부/;

/* 맞춤법: 확실한 것만 [찾을 말, 고칠 말(함수 가능)] */
const SPELL = [
  ['됬', '됐'], ['몇일', '며칠'], ['금새', '금세'], ['오랫만', '오랜만'], ['역활', '역할'], ['설레임', '설렘'], ['댓가', '대가'], ['촛점', '초점'], ['갯수', '개수'], ['헛점', '허점'],
  ['뒤쳐', '뒤처'], ['일일히', '일일이'], ['곰곰히', '곰곰이'], ['꼼꼼이', '꼼꼼히'], ['깊숙히', '깊숙이'], ['틈틈히', '틈틈이'], ['꾸준이', '꾸준히'], ['깨끗히', '깨끗이'], ['번번히', '번번이'], ['솔직이', '솔직히'],
  ['짜집기', '짜깁기'], ['할려고', '하려고'], ['할께', '할게'], ['희안', '희한'], ['통채로', '통째로'], ['익숙치', '익숙지'], ['서슴치', '서슴지'], ['생각컨데', '생각건대'], ['예컨데', '예컨대'], ['웬지', '왠지'],
  ['눈쌀', '눈살'], ['어의없', '어이없'], ['제작년', '재작년'], ['삼가하', '삼가'], ['않된', '안 된'], ['않되', '안 되'], ['않하', '안 하'], ['함으로서', '함으로써'], ['됨으로서', '됨으로써'], ['하므로써', '함으로써'],
  ['만듬', '만듦'], ['이끔', '이끎'], ['베품', '베풂'], ['힘듬', '힘듦'], ['머뭄', '머묾'], ['돕습', '도움'], 
  ['컨텐츠', '콘텐츠'], ['메세지', '메시지'], ['리더쉽', '리더십'], ['멤버쉽', '멤버십'], ['파트너쉽', '파트너십'], ['프리젠테이션', '프레젠테이션'], ['악세사리', '액세서리'], ['어플리케이션', '애플리케이션'], ['메뉴얼', '매뉴얼'], ['네비게이션', '내비게이션'],
  ['타겟', '타깃'], ['블럭', '블록'], ['레포트', '리포트'], ['워크샵', '워크숍'], ['팜플렛', '팸플릿'], ['앙케이트', '앙케트'], ['케릭터', '캐릭터'], ['데이타', '데이터'], ['디지탈', '디지털'], ['로보트', '로봇'], ['스케쥴', '스케줄'], ['비젼', '비전'], ['카톨릭', '가톨릭'],
  ['우리 나라', '우리나라'], ['뿐만아니라', '뿐만 아니라'], ['뿐 만 아니라', '뿐만 아니라'], ['여러가지', '여러 가지'], ['몇가지', '몇 가지'], ['첫번째', '첫 번째'],
  ['어떻해', '어떡해'], ['오랜동안', '오랫동안'], ['요세', '요새'], ['건들이', '건드리'], ['구렛나루', '구레나룻'], ['널부러', '널브러'], ['닥달', '닦달'], ['덤테기', '덤터기'], ['되물림', '대물림'], ['뒷처리', '뒤처리'], ['뒷풀이', '뒤풀이'],
  ['맛배기', '맛보기'], ['무릎쓰', '무릅쓰'], ['미쳐 못', '미처 못'], ['바램을', '바람을'], ['바램이', '바람이'], ['발자욱', '발자국'], ['부주위', '부주의'], ['설겆이', '설거지'], ['승락', '승낙'], ['쑥맥', '숙맥'], ['안절부절하', '안절부절못하'], ['애띤', '앳된'], ['어줍잖', '어쭙잖'], ['얼키고설', '얽히고설'],
  ['유래없', '유례없'], ['유래 없', '유례없'], ['으례', '으레'], ['인권비', '인건비'], ['임마', '인마'], ['있다가 다시', '이따가 다시'], ['잠궜', '잠갔'], ['장농', '장롱'], ['절대절명', '절체절명'], ['주워진', '주어진'], ['주위깊', '주의 깊'], ['주의깊', '주의 깊'], ['책임감있', '책임감 있'], ['천상 ', '천생 '],
  ['체계잡', '체계 잡'], ['통털어', '통틀어'], ['풍지박산', '풍비박산'], ['하마트면', '하마터면'], ['해꼬지', '해코지'], ['핼쓱', '핼쑥'], ['흐트려', '흩트려'], ['흩으러', '흐트러'], ['끈임없', '끊임없'], ['끊임 없', '끊임없'], ['거침 없', '거침없'], ['꾸준 히', '꾸준히'], ['서스럼', '스스럼'], ['아낌 없', '아낌없'], ['변함 없', '변함없'],
  ['열심이 ', '열심히 '], ['열씸', '열심'], ['깊히', '깊이'], ['높히', '높이'], ['가까히', '가까이'], ['많히', '많이'], ['틈틈 히', '틈틈이'], ['반듯히', '반듯이'], ['뚜렷히', '뚜렷이'], ['또렷히', '또렷이'], ['느긋히', '느긋이'], ['지긋히', '지긋이'], ['따뜻히', '따뜻이'], ['낱낱히', '낱낱이'], ['겹겹히', '겹겹이'], ['샅샅히', '샅샅이'], ['간간히', '간간이'], ['번거로히', '번거로이'],
  ['꼼꼼이', '꼼꼼히'], ['간단이', '간단히'], ['솔직이', '솔직히'], ['성실이 ', '성실히 '], ['충분이 ', '충분히 '], ['당당이 ', '당당히 '], ['철저이', '철저히'], ['명확이', '명확히'], ['정확이', '정확히'], ['적극적으러', '적극적으로'], ['적극적르로', '적극적으로'],
  ['있슴니다', '있습니다'], ['낳은 결과', '나은 결과'], ['더 낳은', '더 나은'], ['보다 낳은', '보다 나은'], ['병이 낳', '병이 나'], ['문제를 맞추', '문제를 맞히'], ['정답을 맞추', '정답을 맞히'], ['답을 맞춤', '답을 맞힘'], ['가르켜 줌', '가르쳐 줌'], ['친구를 가르키', '친구를 가르치'], ['친구들을 가르키', '친구들을 가르치'], ['방향을 가르치', '방향을 가리키'],
  ['로써의', '로서의'], ['학생으로써', '학생으로서'], ['반장으로써', '반장으로서'], ['부장으로써', '부장으로서'], ['일원으로써', '일원으로서'], ['구성원으로써', '구성원으로서'], ['리더로써', '리더로서'], ['회장으로써', '회장으로서'], ['조장으로써', '조장으로서'], ['대표로써', '대표로서'],
  ['를 통한여', '를 통하여'], ['함께하 는', '함께하는'], ['일으켜킴', '일으킴'], ['부딪혀 봄', '부딪쳐 봄'], ['뒤덮힌', '뒤덮인'], ['뒤덮혀', '뒤덮여'], ['쌓여진', '쌓인'], ['나뉘어진', '나뉜'], ['보여진', '보인'], ['보여짐', '보임'], ['잊혀진', '잊힌'], ['잊혀짐', '잊힘'], ['쓰여진', '쓰인'], ['씌여진', '쓰인'], ['짜여진', '짜인'], ['불리워', '불려'], ['되어짐', '됨'], ['되어진', '된'], ['생각되어지', '생각되'],
  ['알맞는', '알맞은'], ['걸맞는', '걸맞은'], ['거칠은', '거친'], ['녹슬은', '녹슨'], ['낯설은', '낯선'], ['서투른 ', '서투른 '], ['서툴은', '서툰'], ['내노라', '내로라'], ['내딛었', '내디뎠'], ['내딛음', '내디딤'], ['머물었', '머물렀'], ['서둘었', '서둘렀'], ['치뤘', '치렀'], ['치룸', '치름'], ['치루', '치르'], ['담궜', '담갔'], ['들렸다가', '들렀다가'], ['본따', '본떠'], ['본딴', '본뜬'], ['잇따른', '잇따른'],
  ['깨닳', '깨달'], ['깨닿', '깨달'], ['꺠닫', '깨닫'], ['열띈', '열띤'], ['띄고 있', '띠고 있'], ['두드려짐', '두드러짐'], ['두들어지', '두드러지'], ['돋보임을 보임', '돋보임'], ['뛰어 남', '뛰어남'], ['뛰어 난', '뛰어난'], ['남 다른', '남다른'], ['남 달리', '남달리'],
  ['피로회복', '피로 해소'], ['유도심문', '유도신문'], ['삼오제', '삼우제'], ['성대묘사', '성대모사'], ['괴변', '궤변'], ['막연한 사이', '막역한 사이'], ['희노애락', '희로애락'], ['혈혈단신', '혈혈단신'], ['산수갑산', '삼수갑산'], ['동거동락', '동고동락'], ['일사분란', '일사불란'], ['야밤도주', '야반도주'], ['양수겹장', '양수겸장'], ['사사받', '사사하'],
  ['컨트롤 타워', '컨트롤 타워'], ['까페', '카페'], ['꽁트', '콩트'], ['나레이션', '내레이션'], ['다이나믹', '다이내믹'], ['데뷰', '데뷔'], ['디렉토리', '디렉터리'], ['라이센스', '라이선스'], ['랑데뷰', '랑데부'], ['런닝', '러닝'], ['레크레이션', '레크리에이션'], ['렌트카', '렌터카'], ['로케트', '로켓'], ['리모콘', '리모컨'], ['마니아층', '마니아층'], ['매니아', '마니아'], ['맛사지', '마사지'], ['모짜르트', '모차르트'],
  ['미스테리', '미스터리'], ['바베큐', '바비큐'], ['밧데리', '배터리'], ['뱃지', '배지'], ['부페', '뷔페'], ['브릿지', '브리지'], ['비지니스', '비즈니스'], ['비스켓', '비스킷'], ['세레모니', '세리머니'], ['센타', '센터'], ['소세지', '소시지'], ['쇼파', '소파'], ['수퍼', '슈퍼'], ['스폰지', '스펀지'], ['스티로폴', '스티로폼'], ['심볼', '심벌'], ['싸이트', '사이트'], ['싸이클', '사이클'], ['쏘스', '소스'], ['아이디얼', '아이디얼'],
  ['알콜', '알코올'], ['앰블란스', '앰뷸런스'], ['에어콘', '에어컨'], ['엔돌핀', '엔도르핀'], ['오리지날', '오리지널'], ['옵저버', '옵서버'], ['윈도우즈', '윈도'], ['인스턴스', '인스턴스'], ['자켓', '재킷'], ['째즈', '재즈'], ['쥬스', '주스'], ['초콜렛', '초콜릿'], ['카운셀링', '카운슬링'], ['카달로그', '카탈로그'], ['카라멜', '캐러멜'], ['커텐', '커튼'], ['컴플렉스', '콤플렉스'], ['컷팅', '커팅'], ['콘테이너', '컨테이너'], ['콜렉션', '컬렉션'], ['콤마', '콤마'], ['쿠테타', '쿠데타'],
  ['크리스찬', '크리스천'], ['타이타닉', '타이태닉'], ['탈랜트', '탤런트'], ['텔레비젼', '텔레비전'], ['트랜드', '트렌드'], ['판넬', '패널'], ['팡파레', '팡파르'], ['퍼니쳐', '퍼니처'], ['페스티발', '페스티벌'], ['포탈 사이트', '포털 사이트'], ['포퓰러', '포퓰러'], ['푸드트럭', '푸드 트럭'], ['플래쉬', '플래시'], ['플랭카드', '플래카드'], ['플랜카드', '플래카드'], ['피켓팅', '피케팅'], ['해드폰', '헤드폰'], ['헐리우드', '할리우드'], ['화이팅', '파이팅'], ['후라이팬', '프라이팬'], ['휴매니즘', '휴머니즘'],
  ['시뮬레이숀', '시뮬레이션'], ['알고리듬', '알고리즘'], ['프로토콜 ', '프로토콜 '], ['컨퍼런스', '콘퍼런스'], ['컨셉트', '콘셉트'], ['컨테스트', '콘테스트'], ['컨소시움', '컨소시엄'], ['커리큘럼', '커리큘럼'], ['캐릭타', '캐릭터'], ['테크놀러지', '테크놀로지'], ['메카니즘', '메커니즘'], ['매커니즘', '메커니즘'], ['매카니즘', '메커니즘'], ['포트폴리어', '포트폴리오'], ['프로포즈', '프러포즈'], ['팜플랫', '팸플릿'], ['심포지움', '심포지엄'], ['스페샬', '스페셜'], ['스태미너', '스태미나'], ['아이덴티디', '아이덴티티'],
].filter(([a, b]) => a !== b).map(([a, b]) => [new RegExp(a, 'g'), () => b, a]).concat([
  [/컨셉(?!트)/g, () => '콘셉트'],
  [/(?<=^|\s)들어(?=내|남|났)/g, () => '드러'],
  [/(?<=^|\s)구지(?=\s)/g, () => '굳이'],
  [/[았었였했]슴/g, m => m[0] + '음'], [/[있없]슴/g, m => m[0] + '음'],
  [/(?<![가-힣])(?:두|세|네|여러)번(?=\s|에|의|을|이나|씩|[,.]|$)/g, m => m.replace('번', ' 번')],
  [/(?<![가-힣])(?:(?:한|두|세|네|몇)(?:명|개|가지|단계|문장|종류|권)|[두세네몇](?:시간|편))(?=[가-힣\s,.])/g, m => m[0] + ' ' + m.slice(1)],
  [/(?<=[가-힣])(?:하기|되기|보기|찾기|이기|높이기|돕기|알기)위(?=해|한|하여)/g, m => m.replace('위', ' 위')],
  [/(?<=[가-힣](?:을|를|에|과|와))(?:통해|위해|대해|대한|관한|관해|따라|따른|비해|의해|함께)(?=\s|서|[,.])/g, m => ' ' + m],
  [/(?<=[가-힣](?:하는|있는|없는|되는|다른|같은))(?:점(?=이|을|에)|데(?=\s|에)|등(?=\s|의|을))/g, m => ' ' + m],
  [/(?<=[가-힣](?:하는|있는|없는|되는))(?:방법|과정|모습|태도|능력|방안|이유|자세|학생)(?=을|이|에|으|과|의|임|\s)/g, m => ' ' + m],
  [/(?<=^|\s)(?:이러한|그러한|다양한|새로운|훌륭한|뛰어난|꾸준한|적극적인|창의적인|구체적인|논리적인)(?=[가-힣])/g, m => m + ' '],
  [/(?<=[가-힣]) (?=(?:에서|에게|으로|까지|부터|처럼|조차|마저|을|를|은|는|의)(?:\s|[,.]))/g, () => '앞말에 붙이기'],
  [/(?<=[가-힣]) (?=(?:하였음|하였으며|했음|함으로써|됨으로써|시킴|되었음)(?:\s|[,.]))/g, () => '앞말에 붙이기'],
  [/([가-힣]{2,}(?:을|를|은|는|에서|으로)) \1(?=\s)/g, m => m.split(' ')[0]],
  [/(?<=[가-힣])(을를|를을|은는|에에|를를)(?=\s)/g, m => '조사 하나만 남기기'],
  [/(?<=^|\s)(?:두|세|네|다섯)번째/g, m => m.replace('번째', ' 번째')],
  [/(?:할|한|된|될|인|하는|있는|없는)것(?=을|이|은|임|의|과|으)/g, m => m.replace('것', ' 것')],
  [/(?:할|될|볼|갈|쓸)때/g, m => m.replace('때', ' 때')],
  [/해야(?:함|할|하는|한다)/g, m => m.replace('해야', '해야 ')],
  [/(?<=[가-힣])고있/g, () => '고 있'],
  [/(?<=\s)수(?:있|없)/g, m => '수 ' + m[1]],
  [/(?<![가-힣])[가-힣]*[할될볼갈쓸알줄올살풀릴길칠을]수\s?(?:있|없)/g, m => m.replace(/수\s?(.)$/, ' 수 $1')],
]);

const SPELL_ANY = new RegExp(SPELL.filter(x => x[2]).map(x => x[2]).join('|'));

/* ===== 4. 검사 ===== */
const jong = c => { const k = c.charCodeAt(0) - 0xac00; return k >= 0 && k < 11172 ? k % 28 : -1; };
const escRe = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s*');
function wordRe(w) {
  const latin = /^[A-Za-z]/.test(w), latinEnd = /[A-Za-z]$/.test(w), letters = (w.match(/[A-Za-z]/g) || []).length;
  return new RegExp((latin ? '(?<![A-Za-z])' : '') + escRe(w) + (latinEnd ? '(?![A-Za-z])' : ''), latin && letters >= 4 ? 'gi' : 'g');
}
const splitWords = s => s.split(',').map(x => x.trim()).filter(Boolean);
const DICT_EXC = { '카카오': /^카카오\s?(?:열매|나무|콩|농|재배|함량|버터|매스|닙스|가루|빈)/, '김프': /^김프로/ };

function sentences(t) {
  const out = []; let s = 0, depth = 0;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (c === '(') depth++; else if (c === ')') depth = Math.max(0, depth - 1);
    const end = c === '\n' || (c === '.' && depth === 0 && /[가-힣)'"’”」』》%]/.test(t[i - 1] || '') && !/[\d)'"’”.]/.test(t[i + 1] || ''));
    if (end) { out.push([s, i]); s = i + 1; }
  }
  if (t.slice(s).trim()) out.push([s, t.length]);
  return out.map(([a, b]) => { while (a < b && /\s/.test(t[a])) a++; return [a, b]; }).filter(([a, b]) => b > a);
}
const SHORT = 200;
const LIMIT = { '창체': 1500, '세특': 1500, '행특': 900 };
const COMMON = /^(공통국어|공통수학|공통영어|통합사회|통합과학|한국사|과학탐구실험)[12]$/;
const EMPTY_OK = /^(?:장기결석|위탁학생|순회교육)으로 (?:특이사항|활동 내용이) 없음\.?$/;

/* 표기 통일: 조사와 어미를 뗀 앞부분만 견줌 */
const TAIL = /(?:에서는|에서의|에서도|으로서|으로써|으로는|으로의|이라는|에서|에게|으로|로서|로써|까지|부터|처럼|보다|이나|이며|이고|라는|에는|에도|하는|하며|하고|하여|하기|하게|하면|했고|했으며|을|를|이|가|은|는|의|에|로|과|와|도|만|함|한|할|해|임|인|됨|된)$/;
const stem = w => { const m = w.match(TAIL); return m && w.length - m[0].length > 3 ? w.slice(0, -m[0].length) : w; };
const VERBAL = /(?:[을를은는의에와]|으로|에서|하고|하며|하여|해|하는|되는|있는|없는|[아어여워려켜쳐져며면고]|한|할|된|될)$/;
function analyze(recs, cfg) {
  const off = new Set(cfg.off || []), dupMin = Math.max(10, +cfg.dupMin || 30), regNames = (cfg.names || []).filter(n => n.trim().length > 1);
  const words = cfg.words, allow = new Set(cfg.allow), set = { ...DEFAULT_SET, ...cfg.set };
  const dict = words.flatMap(d => splitWords(d.words).map(w => ({ w, d, re: wordRe(w) }))).sort((a, b) => b.w.length - a.w.length);
  for (const x of dict) x.two = x.w.replace(/\s+/g, '').slice(0, 2).toLowerCase();
  const all = [];
  const F = (rec, lv, cat, s, e, why, fix = '', ref = '') => {
    if (off.has(cat)) return null;
    const hit = s == null ? '' : rec.text.slice(s, e);
    if (hit && allow.has(hit.trim())) return null;
    const f = { rec, lv, cat, s, e, hit, why, fix, ref }; all.push(f); return f;
  };
  for (const r of recs) { r.bytes = bytes(r.text); scan(r); }

  function scan(r) {
    const t = r.text, taken = [];
    const free = (s, e) => !taken.some(([a, b]) => s < b && a < e);
    if (r.hope !== undefined && !r.hope) F(r, '확인', '빈칸', null, null, "희망분야가 비어 있습니다. 정하지 못했으면 '진로탐색 중임.'처럼 입력합니다.", '', '2026 기재요령 p.85');
    if (r.type === '창체' && r.grade === '3' && /자치/.test(r.item)) F(r, '확인', '항목 이름', null, null, "3학년은 '자율활동'입니다.", '자율활동', '2026 기재요령 p.83');
    if (!t.trim()) { F(r, '확인', '빈칸', null, null, '내용이 비어 있습니다.', '', r.type === '행특' ? '2026 기재요령 p.158' : r.type === '세특' ? '2026 기재요령 p.117, p.148' : '2026 기재요령 p.82'); return; }
    if (EMPTY_OK.test(t.trim())) return;
    if (/^특이사항 없음\.?$/.test(t.trim())) { F(r, '확인', '빈칸', 0, t.length, "'특이사항 없음'은 학업성적관리위원회 심의를 거쳐야 합니다.", '', '2026 기재요령 p.117, p.148'); return; }

    // 글자 수
    const lim = LIMIT[r.type], glued = [...t.matchAll(/[가-힣]\.(?=[가-힣'"‘“])/g)].filter(m => !/['"’”]/.test(t[m.index + 2]) || /[가-힣]/.test(t[m.index + 3] || ''));
    const glue = glued.filter(m => !r.joins.includes(m.index + 2));
    if (r.bytes > lim) F(r, '위반', '글자 수', null, null, `${r.bytes}바이트로 ${lim}바이트(한글 ${lim / 3}자)를 ${r.bytes - lim}바이트 넘었습니다.`, '', '2026 기재요령 p.208');
    else if (glue.length && r.bytes + glue.length > lim) F(r, '확인', '글자 수', null, null, `${r.bytes}바이트입니다. 저장 파일에서 빠진 줄바꿈을 더하면 ${lim}바이트를 넘을 수 있습니다.`, '', '2026 기재요령 p.208');

    if (r.bytes < SHORT && !/^개인별/.test(r.item)) F(r, '확인', '짧은 글', null, null, `${r.bytes}바이트로 분량이 유난히 짧습니다. 덜 쓴 문안인지 확인하세요.`);

    // 도서명(저자)로 보이는 부분
    const books = [...t.matchAll(/['‘“"《<「『][^'’”"》>」』]{1,60}['’”"》>」』]\s?\([가-힣A-Za-z.,·\s]{2,40}\)/g)].map(m => [m.index, m.index + m[0].length]);
    const inBook = (s, e) => books.some(([a, b]) => s >= a && e <= b);
    const BOOK = ' 도서명·저자명이면 그대로 쓸 수 있습니다(p.157).';

    // 금지어·유의어
    const tight = t.replace(/\s+/g, '').toLowerCase(), near = new Set(); for (let i = 0; i < tight.length; i++) near.add(tight.substr(i, 2));   // 글에 있는 첫 두 글자로 후보를 줄임
    for (const { w, d, re, two } of dict) if (two.length < 2 || near.has(two)) for (const m of t.matchAll(re)) {
      const s = m.index, e = s + m[0].length;
      if (!free(s, e) || DICT_EXC[w]?.test(t.slice(s, s + 12))) continue;
      taken.push([s, e]);
      const bk = inBook(s, e);
      F(r, bk ? '확인' : d.lv, d.lv === '주의' ? '유의어' : '기재 불가', s, e, d.why + (bk ? BOOK : ''), d.fix, d.ref);
    }
    for (const re of UNIV) for (const m of t.matchAll(re)) {
      const s = m.index, e = s + m[0].length;
      if (!free(s, e) || UNIV_OK.test(m[0])) continue;
      taken.push([s, e]); const bk = inBook(s, e);
      F(r, bk ? '확인' : '위반', '기재 불가', s, e, '구체적인 대학 이름은 쓸 수 없습니다.' + (bk ? BOOK : ''), '대학', P_BAN);
    }
    for (const [re, why, ref, cat, not, before] of CTX) for (const m of t.matchAll(re)) {
      const s = m.index, e = s + m[0].length;
      if (!free(s, e) || not?.test(m[0]) || before?.test(t.slice(0, s)) || EDU_OK.test(m[0])) continue;
      taken.push([s, e]); F(r, '확인', cat, s, e, why, '', ref);
    }

    // 영문, 외국어, 특수문자
    const latin = (s, x) => { const e = s + x.length; if (!free(s, e) || allow.has(x) || /^[A-Za-z]\d*$/.test(x)) return; F(r, inBook(s, e) ? '확인' : '주의', '영문', s, e, '한글로 쓰는 것이 원칙입니다. 널리 쓰는 말이나 단위라면 허용하세요.' + (inBook(s, e) ? BOOK : ''), '한글로 풀어 쓰기', '2026 기재요령 p.28'); };
    for (const m of t.matchAll(/[A-Za-z][A-Za-z0-9]*(?:[ '’-][A-Za-z][A-Za-z0-9]*)*/g)) {
      const parts = [...m[0].matchAll(/[A-Za-z][A-Za-z0-9]*/g)];
      if (parts.length > 1 && parts.some(p => /^[A-Z]?[a-z]{2,}$/.test(p[0]) && !allow.has(p[0]))) latin(m.index, m[0]);
      else for (const p of parts) latin(m.index + p.index, p[0]);
    }
    for (const m of t.matchAll(/[\u3040-\u30ff\u3400-\u9fff\u0400-\u04ff]+/g)) F(r, '주의', '외국 문자', m.index, m.index + m[0].length, '한글과 부득이한 영문 외의 문자는 쓰지 않습니다.', '한글로 바꾸기', '2026 기재요령 p.28');
    for (const m of t.matchAll(/[ㄱ-ㅎㅏ-ㅣ]+/g)) F(r, '주의', '맞춤법', m.index, m.index + m[0].length, '낱자가 섞여 있습니다. 오타인지 확인하세요.');
    for (const m of t.matchAll(/(?:^|(?<=\s))(?:\d{1,2}\)|[①-⑳]|[-*•▶■□○●※]\s)/g)) F(r, '주의', '특수문자', m.index, m.index + m[0].length, '문단 구분 기호나 번호는 쓰지 않습니다.', '삭제', '2026 기재요령 p.30');
    for (const m of t.matchAll(/[^\s가-힣ㄱ-ㅣA-Za-z0-9.,'"‘’‛“”„´`′″()\-–~·･ㆍ‧•?!:/%℃°Α-ω\u3040-\u30ff\u3400-\u9fff\u0400-\u04ff①-⑳]+/g)) if (!/^[*•▶■□○●※]$/.test(m[0]) || !/^\s|^$/.test(t[m.index - 1] || '')) F(r, '주의', '특수문자', m.index, m.index + m[0].length, '특수문자는 되도록 쓰지 않습니다.', '우리말로 바꾸거나 삭제', '2026 기재요령 p.30');

    if (/[·･ㆍ‧•∙⋅]/.test(t)) for (const m of t.matchAll(/[가-힣A-Za-z0-9]*(?:\s?[·･ㆍ‧•∙⋅]\s?[가-힣A-Za-z0-9]+)+|[·･ㆍ‧∙⋅]/g)) if (!allow.has('·') && !/^•\s/.test(m[0])) F(r, '주의', '가운뎃점', m.index, m.index + m[0].length, '가운뎃점은 되도록 쓰지 않습니다. 정식 명칭이면 허용하세요.', "쉼표나 '와/과'로 바꾸기", '2026 기재요령 p.30(특수문자)');
    const curly = [...t.matchAll(/[‘’‛“”„´`′″]/g)].filter(m => !allow.has(m[0])).map(m => [m.index, m.index + 1]);
    if (curly.length) { const f = F(r, '주의', '따옴표', ...curly[0], `한글 프로그램에서 온 따옴표가 ${curly.length}개 있습니다. 엑셀이나 나이스에서 직접 입력한 '로 바꿔 주세요.`, "'"); if (f) f.more = curly; }

    // 문장 끝맺음, 긴 문장
    const sen = sentences(t); r.sen = sen;
    const spellHit = [];
    const someLit = SPELL_ANY.test(t);
    for (const [re, fx, lit] of SPELL) if (!lit || someLit) for (const m of t.matchAll(re)) { spellHit.push([m.index, m.index + m[0].length]); F(r, '주의', '맞춤법', m.index, m.index + m[0].length, '맞춤법이나 띄어쓰기를 확인하세요.', fx(m[0])); }
    for (const [a, b] of sen) {
      let e = b; while (e > a && /[\s'"’”」』》.!?]/.test(t[e - 1])) e--;
      let core = t.slice(a, e); if (core.endsWith(')')) { const o = core.lastIndexOf('('); if (o > 0) core = core.slice(0, o).trimEnd(); }
      const c = core.slice(-1), j = jong(c), s = a + Math.max(0, core.lastIndexOf(' ') + 1), en = a + core.length;
      if (j !== 16 && j !== 10 && !spellHit.some(([x, y]) => x < en && s < y)) F(r, '주의', '끝맺음', s, en, "문장은 '~함, ~임'처럼 명사형 어미로 끝냅니다.", '', '2026 기재요령 p.30');
      if (b - a > 150) F(r, '확인', '긴 문장', a, Math.min(b, a + 20), `한 문장이 ${b - a}자입니다. 나누는 것을 고려하세요.`);
    }
    const lastCh = t.trimEnd().slice(-1);
    if (!/[.!?]/.test(lastCh)) F(r, '주의', '문장부호', Math.max(0, t.length - 6), t.length, '글이 마침표 없이 끝납니다. 잘린 글인지도 확인하세요.', '마침표 넣기');

    // 띄어쓰기, 문장부호
    const cut = i => r.joins.includes(i);
    for (const m of t.matchAll(/(?<=\S)[ \u00a0\t\u1680\u2000-\u200b\u202f\u3000]{2,}(?=\S)/g)) if (!r.joins.some(j => j > m.index && j < m.index + m[0].length)) F(r, '주의', '띄어쓰기', m.index, m.index + m[0].length, '빈칸이 두 번 이상 들어 있습니다.', '빈칸 하나로');
    for (const m of t.matchAll(/(?<=^|\n)[ \u00a0\t\u3000]+(?=\S)/g)) F(r, '주의', '띄어쓰기', m.index, m.index + m[0].length, '글이나 문단 첫머리에 빈칸이 있습니다.', '빈칸 삭제');
    for (const m of t.matchAll(/\( +(?=\S)|(?<=\S) +\)/g)) F(r, '주의', '띄어쓰기', m.index, m.index + m[0].length, '괄호 안쪽에 빈칸이 있습니다.', '빈칸 삭제');
    // 마침표 뒤가 붙은 곳은 나이스에서 나눈 문단이므로 지적하지 않음
    for (const m of t.matchAll(/[가-힣],(?=[가-힣])/g)) if (!cut(m.index + 2)) F(r, '주의', '띄어쓰기', m.index, m.index + 3, '쉼표 뒤를 띄어 씁니다.', '쉼표 뒤 띄우기');
    for (const m of t.matchAll(/(?<=[가-힣)])\s+[.,](?!\d)/g)) F(r, '주의', '문장부호', m.index, m.index + m[0].length, '문장부호 앞에 빈칸이 있습니다.', '빈칸 삭제');
    for (const m of t.matchAll(/(?<!\.)\.\.(?!\.)|,,|\.,/g)) F(r, '주의', '문장부호', m.index, m.index + m[0].length, '문장부호가 겹쳤습니다.', '하나만 남기기');
    for (const m of t.matchAll(/(?<=^|\s)([가-힣]{2,})\s\1(?=\s)/g)) F(r, '확인', '맞춤법', m.index, m.index + m[0].length, '같은 말이 이어서 두 번 나옵니다.', m[1]);
    for (const [o, c] of ['()', '‘’', '“”']) {
      const n = t.split(o).length, k = t.split(c).length;
      if (n !== k) { const i = n > k ? t.lastIndexOf(o) : t.lastIndexOf(c); F(r, '주의', '문장부호', i, i + 1, `'${o}'와 '${c}'의 짝이 맞지 않습니다.`); }
    }
    const q = [...t.matchAll(/'/g)].filter(m => !(/[A-Za-z]/.test(t[m.index - 1] || '') && /[A-Za-z]/.test(t[m.index + 1] || '')));
    if (q.length % 2) F(r, '주의', '문장부호', q[q.length - 1].index, q[q.length - 1].index + 1, '작은따옴표의 짝이 맞지 않습니다.');
    if ((t.split('"').length - 1) % 2) { const i = t.lastIndexOf('"'); F(r, '주의', '문장부호', i, i + 1, '큰따옴표의 짝이 맞지 않습니다.'); }

    // 날짜와 임원 재임기간
    const okEnd = r.grade === '3' ? set.grad : set.ye;
    if (/장\s?\(\d/.test(t)) for (const m of t.matchAll(/(전교|학년|학급)?[^.(]{0,12}?(?:부회장|회장|부반장|반장|부실장|실장)\s?\((\d{4}\.\d{1,2}\.\d{1,2})\.?\s?[-~]\s?(\d{4}\.\d{1,2}\.\d{1,2})\.?\)/g)) {
      const s = m.index + m[0].lastIndexOf('('), e = m.index + m[0].length, [, , a, b] = m, REF = '2026 기재요령 p.83';
      if (!/전교|학년|학급/.test(t.slice(Math.max(0, m.index - 12), s))) F(r, '확인', '재임기간', s, e, "'전교', '학년', '학급' 가운데 어떤 임원인지 함께 씁니다.", '', REF);
      const ok = (a === set.t1s && (b === set.t1e || b === okEnd)) || (a === set.t2s && b === okEnd);
      if (!ok) F(r, '확인', '재임기간', s, e, r.grade === '3' && !set.grad && (a === set.t1s || a === set.t2s) ? '3학년 졸업일이 설정되지 않아 종료일을 확인하지 못했습니다.' : '설정한 학기 날짜와 다릅니다. 중간에 바뀐 임원이면 실제 날짜가 맞습니다.', `${set.t1s}.-${set.t1e}. / ${set.t2s}.-${okEnd || '졸업일'}.`, REF);
    }
    if (/자율/.test(r.item)) for (const m of t.matchAll(/(?:부회장|회장|부반장|반장)(?=으로|로서|을 맡|직을)/g)) F(r, '확인', '재임기간', m.index, m.index + m[0].length, '임원 활동이면 재임기간을 괄호 안에 함께 씁니다.', '', '2026 기재요령 p.83');
    for (const m of t.matchAll(/(?<!\d)(\d{4})\.\s?(\d{1,2})\.\s?(\d{1,2})(?!\d)\.?/g)) {
      const [x, y, mo, d] = m, v = +y * 10000 + +mo * 100 + +d, s = m.index, e = s + x.length;
      const real = new Date(+y, mo - 1, +d); 
      if (real.getMonth() !== mo - 1 || real.getDate() !== +d) F(r, '주의', '날짜', s, e, '없는 날짜입니다.');
      else if (v < 20260301 || v > 20270228) F(r, '확인', '날짜', s, e, '2026학년도(2026.3.1.~2027.2.28.) 밖의 날짜입니다.');
      else if (mo.length < 2 || d.length < 2) F(r, '확인', '날짜', s, e, '한 자리 숫자 날짜입니다. 다른 글과 표기를 맞추세요.', `${y}.${mo.padStart(2, 0)}.${d.padStart(2, 0)}.`);
    }
  }

  // 공통과목 합산
  const sum = new Map();
  for (const r of recs) if (r.type === '세특' && r.text) {
    const common = r.grade !== '3' && COMMON.test(r.item);
    if (!common && r.grade !== '3') continue;
    const k = [r.file, r.cls, r.no, common ? r.item.replace(/[12]$/, '') : r.item].join('|');
    if (!sum.has(k)) sum.set(k, { common, l: [] }); sum.get(k).l.push(r);
  }
  for (const { common, l } of sum.values()) {
    const tot = l.reduce((a, r) => a + r.bytes, 0);
    if (l.length < 2 || tot <= 1500) continue;
    const r = l[l.length - 1];
    F(r, common ? '위반' : '확인', '글자 수', null, null, common ? `공통과목 ${l.map(x => x.item).join('·')} 합계가 ${tot}바이트로 1500바이트(500자)를 넘었습니다.` : `1·2학기 합계가 ${tot}바이트입니다. 학년 단위로 500자인 과목인지 확인하세요.`, '', '2026 기재요령 p.208');
  }
  // 같은 글, 같은 문장
  const who = r => (r.cls ? r.cls + ' ' : '') + r.no + '번';
  const names = (l, me) => { const o = l.filter(x => x !== me).map(x => x.cls === me.cls && x.file === me.file ? x.no + '번' : who(x)); return o.slice(0, 8).join(', ') + (o.length > 8 ? ` 외 ${o.length - 8}명` : ''); };
  const full = new Map(), same = new Set();
  for (const r of recs) {
    const n = r.text.replace(/\s+/g, ' ').trim(); if (n.length < 15 || EMPTY_OK.test(n)) continue;
    const k = r.type + r.item + '|' + n; full.has(k) ? full.get(k).push(r) : full.set(k, [r]);
  }
  for (const l of full.values()) if (l.length > 1) for (const r of l) { same.add(r); F(r, '주의', '같은 글', null, null, `글 전체가 ${names(l, r)}과 같습니다.`, '학생별 특성이 드러나게 고치기', '2026 기재요령 p.82, p.95'); }
  const groups = off.has('같은 문장') ? [] : sameSentences();
  /* 띄어쓰기와 문장부호를 빼고 비교해, 두 명 이상이 dupMin자 넘게 똑같이 쓴 곳을 찾음 */
  function sameSentences() {
    const out = [], used = new Set(), bucket = new Map(), put = (k, r) => bucket.has(k) ? bucket.get(k).push(r) : bucket.set(k, [r]);
    for (const r of recs) if (r.sen && !EMPTY_OK.test(r.text.trim())) put('a|' + r.type + '|' + r.item, r);
    for (const r of recs) if (r.sen && r.cls && !EMPTY_OK.test(r.text.trim())) put('s|' + r.cls + '|' + r.no, r);   // 한 학생의 여러 항목
    for (const [key, list] of bucket) {
      if (list.length < 2) continue;
      const nodes = [], seen = new Map(), up = []; const root = x => { while (up[x] !== x) x = up[x] = up[up[x]]; return x; };
      list.forEach(r => r.sen.forEach(([a, b], si) => {
        const pos = []; let n = ''; for (let i = a; i < b; i++) if (/[가-힣A-Za-z0-9]/.test(r.text[i])) { pos.push(i); n += r.text[i]; }
        if (n.length < 12) return;
        const id = nodes.length, hit = new Uint8Array(n.length), K = Math.min(dupMin, n.length); nodes.push({ r, si, pos, n, hit }); up.push(id);
        for (let i = 0; i + K <= n.length; i++) {
          const g = K < dupMin ? '=' + n : n.substr(i, K), p = seen.get(g);
          if (!p) { seen.set(g, [id, i]); continue; }
          const o = nodes[p[0]]; if (o.r === r) continue;
          hit.fill(1, i, i + K); o.hit.fill(1, p[1], p[1] + K); up[root(id)] = root(p[0]);
        }
      }));
      const cl = new Map(); nodes.forEach((x, i) => { if (x.hit.includes(1)) { const k = root(i); cl.has(k) ? cl.get(k).push(x) : cl.set(k, [x]); } });
      for (const g of cl.values()) {
        const rs = [...new Set(g.map(x => x.r))]; if (rs.length < 2) continue;
        if (rs.every(r => same.has(r)) && new Set(rs.map(r => r.text)).size === 1) continue;     // 글 전체가 같은 경우는 '같은 글'로 이미 알림
        const mem = [], crowd = new Set(list.map(r => r.cls + r.no)).size, many = new Set(rs.map(r => r.cls + r.no)).size, common = key[0] === 'a' && many >= 8 && many >= crowd / 2;
        for (const x of g) {
          const k = x.r.id + '|' + x.r.item + x.r.term + x.r.no + '|' + x.si; if (used.has(k)) continue; used.add(k);
          const seg = []; for (let i = 0; i < x.n.length; i++) if (x.hit[i]) { const s = i; while (x.hit[i + 1]) i++; seg.push([x.pos[s], x.pos[i] + 1]); }
          const whole = x.hit.reduce((a, b) => a + b, 0) >= x.n.length * .9, one = key[0] === 's';
          const oth = rs.filter(y => y !== x.r), lab = one ? oth.map(y => y.item + (y.term ? ` ${y.term}학기` : '')).join(', ') : names2(oth, x.r);
          const mk = common ? (rec, lv, cat, s, e, why, fix) => ({ rec, lv, cat, s, e, hit: rec.text.slice(s, e), why, fix, ref: '' }) : F;
          const f = mk(x.r, '확인', '같은 문장', seg[0][0], seg[0][1], `${lab} 글과 ${whole ? '문장이 같습니다' : '문장 일부가 같습니다'}. 공통 활동 설명이면 괜찮습니다.`, '학생마다 다르게 쓰기');
          if (f) { if (seg.length > 1) f.more = seg; f.sen = x.r.sen[x.si]; f.whole = whole; mem.push(f); }
        }
        if (mem.length) { const id = out.length; mem.forEach(f => f.group = id); out.push({ list: mem, one: key[0] === 's', common }); }
      }
    }
    return out;
  }
  function names2(l, me) { const o = [...new Set(l.map(x => (x.cls === me.cls ? '' : x.cls + ' ') + x.no + '번'))]; return o.slice(0, 8).join(', ') + (o.length > 8 ? ` 외 ${o.length - 8}명` : ''); }
  const variants = off.has('표기 통일') ? [] : unify();
  /* 같은 말을 붙여 쓰기도 하고 띄어 쓰기도 한 곳: 등록한 이름, 없으면 더 많이 쓴 쪽으로 */
  function unify() {
    const flatK = x => x.replace(/[\s·ㆍ・‧]/g, ''), use = new Map(), took = new Map(), out = [];
    const add = (k, form, r, s, e) => { if (!use.has(k)) use.set(k, new Map()); const m = use.get(k); m.has(form) ? m.get(form).push([r, s, e]) : m.set(form, [[r, s, e]]); };
    const free = (r, s, e) => !(took.get(r) || []).some(([a, b]) => s < b && a < e), take = (r, s, e) => took.has(r) ? took.get(r).push([s, e]) : took.set(r, [[s, e]]);
    const reg = new Map(regNames.map(n => [flatK(n), n.trim()]));
    for (const k of [...reg.keys()].sort((a, b) => b.length - a.length)) {
      const re = new RegExp('(?<![가-힣A-Za-z0-9])' + [...k].map(c => c.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('[\\s·ㆍ・‧]*'), 'g');
      for (const r of recs) for (const m of r.text.matchAll(re)) if (free(r, m.index, m.index + m[0].length)) { take(r, m.index, m.index + m[0].length); add(k, m[0], r, m.index, m.index + m[0].length); }
    }
    const tok = recs.map(r => [...r.text.matchAll(/[가-힣A-Za-z0-9]+/g)].map(m => [m.index, m[0], m[0].length < 2 || VERBAL.test(m[0]), stem(m[0])]));
    const solo = new Set(); for (const l of tok) for (const [, , , k] of l) if (k.length > 3 && /^[가-힣]+$/.test(k)) solo.add(k);
    const head = new Set([...solo].map(k => k.slice(0, 4)));
    for (const n of [4, 3, 2, 1]) recs.forEach((r, ri) => {
      const l = tok[ri];
      for (let i = 0; i + n <= l.length; i++) {
        if (n > 1) { let bad = false; for (let x = i; x < i + n - 1; x++) if (l[x][2]) { bad = true; break; } if (bad) continue; }
        const end = l[i + n - 1], part = n > 1 ? l.slice(i, i + n) : [l[i]]; if (n > 1 && part.some((p, x) => x && r.text.slice(part[x - 1][0] + part[x - 1][1].length, p[0]) !== ' ')) continue;
        const j = n > 1 ? part.map(p => p[1]).join('') : end[1]; if (j.length < 4 || !head.has(j.slice(0, 4))) continue;
        const k = n > 1 ? stem(j) : end[3]; if (!solo.has(k) || reg.has(k)) continue;
        const cut = j.length - k.length; if (cut >= end[1].length) continue;
        const s = part[0][0], e = end[0] + end[1].length - cut; if (!free(r, s, e)) continue;
        if (n > 1) take(r, s, e); add(k, r.text.slice(s, e), r, s, e);
      }
    });
    for (const [k, m] of use) {
      const want = reg.get(k), forms = [...m].sort((a, b) => b[1].length - a[1].length || b[0].length - a[0].length); if (!want && forms.length < 2) continue;
      const pick = want || forms[0][0], cnt = forms.map(([f, l]) => `'${f}' ${l.length}번`).join(', '); let hit = 0;
      for (const [f, l] of forms) if (f !== pick) for (const [r, s, e] of l) if (F(r, '주의', '표기 통일', s, e, want ? `등록한 이름은 '${want}'입니다.` : `같은 말의 띄어쓰기가 서로 다릅니다(${cnt}).`, pick)) hit++;
      if (hit) out.push({ key: k, pick, reg: !!want, forms: forms.map(([f, l]) => [f, l.length]) });
    }
    return out.sort((a, b) => b.forms.reduce((x, y) => x + y[1], 0) - a.forms.reduce((x, y) => x + y[1], 0));
  }
  // 입력되지 않은 과목
  const missing = [], roster = new Map(), subj = new Map();
  for (const r of recs) {
    const c = r.file + '|' + r.cls; if (!roster.has(c)) roster.set(c, new Set()); roster.get(c).add(r.no);
    const k = c + '|' + r.item + '|' + r.term; if (!subj.has(k)) subj.set(k, { r, c, s: new Set() }); subj.get(k).s.add(r.no);
  }
  for (const { r, c, s } of subj.values()) {
    const no = [...roster.get(c)].filter(x => !s.has(x)).sort((a, b) => a - b);
    if (no.length) missing.push({ cls: r.cls, file: r.file, type: r.type, item: r.item, term: r.term, have: s.size, total: roster.get(c).size, no });
  }
  const rank = { '위반': 0, '주의': 1, '확인': 2 };
  all.sort((a, b) => rank[a.lv] - rank[b.lv] || (a.s ?? -1) - (b.s ?? -1));
  return { findings: all, missing, groups, variants };
}

/* ===== 5. 엑셀 만들기 ===== */
const crcT = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ n >>> 1 : n >>> 1; return n >>> 0; });
const crc = u => { let c = ~0; for (const b of u) c = crcT[(c ^ b) & 255] ^ c >>> 8; return ~c >>> 0; };
const X = s => String(s ?? '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
function writeXlsx(sheets) {
  const col = i => (i > 25 ? String.fromCharCode(64 + Math.floor(i / 26)) : '') + String.fromCharCode(65 + i % 26);
  const NS = 'http://schemas.openxmlformats.org/', HD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const files = {
    '[Content_Types].xml': `${HD}<Types xmlns="${NS}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`,
    '_rels/.rels': `${HD}<Relationships xmlns="${NS}package/2006/relationships"><Relationship Id="r1" Type="${NS}officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${HD}<workbook xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${NS}officeDocument/2006/relationships"><sheets>${sheets.map((s, i) => `<sheet name="${X(s.name)}" sheetId="${i + 1}" r:id="r${i + 1}"/>`).join('')}</sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `${HD}<Relationships xmlns="${NS}package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="r${i + 1}" Type="${NS}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rs" Type="${NS}officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `${HD}<styleSheet xmlns="${NS}spreadsheetml/2006/main"><fonts count="2"><font><sz val="10"/><name val="맑은 고딕"/></font><font><b/><sz val="10"/><name val="맑은 고딕"/></font></fonts><fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${['FFE7ECEA', 'FFFBD9D5', 'FFFCE8B8', 'FFD9E6F7'].map(c => `<fill><patternFill patternType="solid"><fgColor rgb="${c}"/></patternFill></fill>`).join('')}</fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf fontId="0" fillId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>${[2, 3, 4, 5].map(f => `<xf fontId="1" fillId="${f}" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>`).join('')}</cellXfs></styleSheet>`,
  };
  const ST = { '위반': 2, '주의': 3, '확인': 4 };
  sheets.forEach((s, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] = `${HD}<worksheet xmlns="${NS}spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${s.widths.map((w, k) => `<col min="${k + 1}" max="${k + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${s.rows.map((r, y) => `<row r="${y + 1}">${r.map((c, x) => typeof c === 'number' ? `<c r="${col(x)}${y + 1}"><v>${c}</v></c>` : `<c r="${col(x)}${y + 1}" t="inlineStr" s="${y === 0 ? 1 : ST[c] || 0}"><is><t xml:space="preserve">${X(c)}</t></is></c>`).join('')}</row>`).join('')}</sheetData><autoFilter ref="A1:${col(s.widths.length - 1)}${s.rows.length}"/></worksheet>`;
  });
  const enc = new TextEncoder(), parts = [], cen = []; let off = 0;
  for (const [n, body] of Object.entries(files)) {
    const nb = enc.encode(n), d = enc.encode(body), c = crc(d);
    const h = new DataView(new ArrayBuffer(30)), k = new DataView(new ArrayBuffer(46));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x800, true); h.setUint16(12, 0x5c21, true); h.setUint32(14, c, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, nb.length, true);
    k.setUint32(0, 0x02014b50, true); k.setUint16(4, 20, true); k.setUint16(6, 20, true); k.setUint16(8, 0x800, true); k.setUint16(14, 0x5c21, true); k.setUint32(16, c, true); k.setUint32(20, d.length, true); k.setUint32(24, d.length, true); k.setUint16(28, nb.length, true); k.setUint32(42, off, true);
    parts.push(new Uint8Array(h.buffer), nb, d); cen.push(new Uint8Array(k.buffer), nb); off += 30 + nb.length + d.length;
  }
  const cl = cen.reduce((a, b) => a + b.length, 0), e = new DataView(new ArrayBuffer(22)), n = Object.keys(files).length;
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, n, true); e.setUint16(10, n, true); e.setUint32(12, cl, true); e.setUint32(16, off, true);
  const list = [...parts, ...cen, new Uint8Array(e.buffer)], out = new Uint8Array(list.reduce((a, b) => a + b.length, 0)); let p = 0;
  for (const x of list) { out.set(x, p); p += x.length; }
  return out;
}
function report({ findings, missing, groups = [], variants = [] }, recs) {
  const ctx = f => f.s == null ? '' : (f.s > 15 ? '…' : '') + f.rec.text.slice(Math.max(0, f.s - 15), f.e + 15) + (f.e + 15 < f.rec.text.length ? '…' : '');
  const a = [['반', '번호', '종류', '항목', '학기', '단계', '분류', '문제 표현', '앞뒤 문맥', '이유', '대체 표현·고칠 방향', '근거', '처리', '파일']];
  const ord = [...findings].sort((x, y) => x.rec.cls.localeCompare(y.rec.cls, 'ko', { numeric: true }) || x.rec.no - y.rec.no);
  for (const f of ord) a.push([f.rec.cls, +f.rec.no, f.rec.type, f.rec.item, f.rec.term, f.lv, f.cat, f.hit, ctx(f), f.why, f.fix, f.ref, f.done || '', f.rec.file]);
  for (const m of missing) a.push([m.cls, '', m.type, m.item, m.term, '확인', '미입력', '', '', `${m.total}명 중 ${m.have}명만 입력되어 있습니다. 없는 번호: ${m.no.join(', ')}`, '', '', '', m.file]);
  const g = new Map(); for (const f of findings) { const k = [f.lv, f.cat, f.hit.length > 40 ? '' : f.hit, f.fix].join('\u0001'); g.set(k, (g.get(k) || 0) + 1); }
  const b = [['단계', '분류', '문제 표현', '대체 표현·고칠 방향', '횟수'], ...[...g].sort((x, y) => y[1] - x[1]).map(([k, n]) => [...k.split('\u0001'), n])];
  const c = [['반', '번호', '종류', '항목', '학기', '바이트', '최대 바이트', '남은 바이트'], ...recs.map(r => [r.cls, +r.no, r.type, r.item, r.term, r.bytes, LIMIT[r.type], LIMIT[r.type] - r.bytes])];
  const d = [['묶음', '반', '번호', '항목', '학기', '구분', '같은 부분', '공통 활동으로 보임'], ...groups.flatMap((g, i) => g.list.map(f => [i + 1, f.rec.cls, +f.rec.no, f.rec.item, f.rec.term, f.whole ? '문장 전체' : '문장 일부', (f.more || [[f.s, f.e]]).map(([s, e]) => f.rec.text.slice(s, e)).join(' … '), g.common ? '예' : '']))];
  const v = [['맞출 표기', '정한 기준', '글에 쓰인 표기'], ...variants.map(x => [x.pick, x.reg ? '등록한 이름' : '더 많이 쓴 표기', x.forms.map(([f, n]) => `${f} (${n}번)`).join(', ')])];
  return writeXlsx([{ name: '검토 결과', rows: a, widths: [11, 6, 7, 18, 6, 7, 11, 20, 42, 46, 26, 24, 10, 16] }, { name: '표현별 합계', rows: b, widths: [8, 12, 30, 34, 8] }, { name: '글자 수', rows: c, widths: [11, 6, 7, 22, 6, 9, 11, 11] }, { name: '같은 문장', rows: d, widths: [7, 11, 6, 20, 6, 11, 80, 18] }, { name: '표기 통일', rows: v, widths: [24, 18, 60] }]);
}
return { clubOf, readBook, parseBook, analyze, report, writeXlsx, bytes, sentences, splitWords, DEFAULT_WORDS, DEFAULT_ALLOW, DEFAULT_SET, LIMIT };
})();
if (typeof module !== 'undefined') module.exports = Core;
