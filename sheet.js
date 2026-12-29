/* 엑셀(.xlsx)·CSV·붙여넣은 표를 읽어 [{name, rows, links}] 로 돌려줍니다. rows는 글자 배열, links는 'r,c' -> 주소 */
(() => {
  const all = (n, t) => [...n.getElementsByTagNameNS('*', t)];
  const xml = t => new DOMParser().parseFromString(t, 'application/xml');
  const colOf = ref => [...ref.replace(/[^A-Z]/g, '')].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
  const rowOf = ref => +ref.replace(/\D/g, '') - 1;

  async function unzip(buf) {
    const d = new DataView(buf), n = buf.byteLength, files = {};
    let e = n - 22;
    while (e >= 0 && d.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('BROKEN');
    let p = d.getUint32(e + 16, true);
    for (let i = d.getUint16(e + 10, true); i > 0; i--) {
      if (d.getUint32(p, true) !== 0x02014b50) throw new Error('BROKEN');
      const nl = d.getUint16(p + 28, true);
      files[new TextDecoder().decode(new Uint8Array(buf, p + 46, nl)).replace(/\\/g, '/')] =
        { how: d.getUint16(p + 10, true), size: d.getUint32(p + 20, true), at: d.getUint32(p + 42, true) };
      p += 46 + nl + d.getUint16(p + 30, true) + d.getUint16(p + 32, true);
    }
    return async name => {
      const f = files[name.replace(/^\//, '')];
      if (!f) return null;
      const s = f.at + 30 + d.getUint16(f.at + 26, true) + d.getUint16(f.at + 28, true);
      const raw = new Blob([new Uint8Array(buf, s, f.size)]);
      return new Response(f.how === 0 ? raw : raw.stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
    };
  }

  const two = n => String(n).padStart(2, '0');
  function dated(v, base) {
    const min = Math.round((v % 1) * 1440);
    if (v < 1 || base === 'span') {
      const m = Math.round(v * 1440), h = Math.floor(m / 60);
      return [h && h + '시간', m % 60 && m % 60 + '분'].filter(Boolean).join(' ') || '0분';
    }
    const t = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 864e5);
    return t.getUTCFullYear() + '-' + two(t.getUTCMonth() + 1) + '-' + two(t.getUTCDate()) + (min ? ' ' + two(Math.floor(min / 60)) + ':' + two(min % 60) : '');
  }

  async function xlsx(buf) {
    const get = await unzip(buf), book = await get('xl/workbook.xml');
    if (!book) throw new Error('BROKEN');
    const wb = xml(book), rels = async path => {
      const t = await get(path), m = {};
      if (t) for (const r of all(xml(t), 'Relationship')) m[r.getAttribute('Id')] = r.getAttribute('Target');
      return m;
    };
    const rid = el => [...el.attributes].find(a => a.localName === 'id' && a.name !== 'id')?.value;
    const files = await rels('xl/_rels/workbook.xml.rels');
    const shift = /^(1|true)$/.test(all(wb, 'workbookPr')[0]?.getAttribute('date1904') || '') ? 1462 : 0;
    const ss = await get('xl/sharedStrings.xml');
    const textOf = n => all(n, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
    const words = ss ? all(xml(ss), 'si').map(textOf) : [];
    const st = await get('xl/styles.xml'), kinds = [];
    if (st) {
      const x = xml(st), custom = {};
      for (const f of all(x, 'numFmt')) custom[f.getAttribute('numFmtId')] = f.getAttribute('formatCode') || '';
      const cx = all(x, 'cellXfs')[0];
      if (cx) for (const f of all(cx, 'xf')) {
        const id = +f.getAttribute('numFmtId'), code = (custom[id] || '').replace(/"[^"]*"|\\.|\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, '');
        kinds.push(id === 46 || /\[[hm]+\]/i.test(code) ? 'span' : (id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58) || /[ymdhs]/i.test(code.replace(/general/i, '')) ? 'date' : '');
      }
    }
    const out = [];
    for (const s of all(wb, 'sheet')) {
      if (/hidden/i.test(s.getAttribute('state') || '')) continue;
      let target = files[rid(s)];
      if (!target) continue;
      target = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
      const body = await get(target);
      if (!body || !/worksheets\//.test(target)) continue;
      const x = xml(body), rows = [], links = {};
      let auto = -1;
      for (const r of all(x, 'row')) {
        const ri = r.getAttribute('r') ? +r.getAttribute('r') - 1 : auto + 1;
        auto = ri;
        if (ri > 5000) break;
        let ci = -1;
        for (const c of all(r, 'c')) {
          const ref = c.getAttribute('r');
          ci = ref ? colOf(ref) : ci + 1;
          if (ci > 60) break;
          const t = c.getAttribute('t'), v = all(c, 'v')[0]?.textContent ?? '';
          const f = all(c, 'f')[0]?.textContent || '', hy = f.match(/^\s*HYPERLINK\(\s*"([^"]+)"/i);
          if (hy) links[ri + ',' + ci] = hy[1];
          let val = v;
          if (t === 's') val = words[+v] ?? '';
          else if (t === 'inlineStr') val = textOf(c);
          else if (t === 'b') val = v === '1' ? 'TRUE' : 'FALSE';
          else if (t === 'e') val = '';
          else if (t !== 'str' && v !== '' && isFinite(v)) {
            const k = kinds[+c.getAttribute('s') || 0];
            val = k && +v >= 0 ? dated(+v + (k === 'date' && +v >= 1 ? shift : 0), k) : String(+(+v).toPrecision(12));
          }
          (rows[ri] ||= [])[ci] = String(val).trim();
        }
      }
      for (const m of all(x, 'mergeCell')) {
        const [a, b] = (m.getAttribute('ref') || '').split(':');
        if (!b || rowOf(b) - rowOf(a) > 5000) continue;
        const c = colOf(a), v = rows[rowOf(a)]?.[c];
        if (v) for (let i = rowOf(a) + 1; i <= rowOf(b) && i <= 5000; i++) (rows[i] ||= [])[c] ||= v;
      }
      const lr = await rels(target.replace(/([^/]+)$/, '_rels/$1.rels'));
      for (const h of all(x, 'hyperlink')) {
        const a = (h.getAttribute('ref') || '').split(':')[0], to = lr[rid(h)];
        if (a && to) links[rowOf(a) + ',' + colOf(a)] = to;
      }
      out.push({ name: s.getAttribute('name') || '시트', rows: Array.from(rows, r => Array.from(r || [], v => v || '')), links });
    }
    return out;
  }

  function table(text) {
    text = text.replace(/^\uFEFF/, '');
    const first = text.split(/\r?\n/, 1)[0], sep = first.includes('\t') || !/[,;]/.test(first) ? '\t' : (first.split(';').length > first.split(',').length ? ';' : ',');
    const rows = [[]];
    let v = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) { if (c !== '"') v += c; else if (text[i + 1] === '"') { v += '"'; i++; } else q = false; }
      else if (c === '"' && v === '') q = true;
      else if (c === sep) { rows.at(-1).push(v.trim()); v = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; rows.at(-1).push(v.trim()); v = ''; rows.push([]); }
      else v += c;
    }
    rows.at(-1).push(v.trim());
    return [{ name: '표', rows, links: {} }];
  }

  window.readTable = table;
  window.readSheet = async file => {
    const buf = await file.arrayBuffer(), h = new Uint8Array(buf, 0, Math.min(4, buf.byteLength));
    if (h[0] === 0xd0 && h[1] === 0xcf) throw new Error('OLD');
    if (h[0] === 0x50 && h[1] === 0x4b) return xlsx(buf);
    let t;
    try { t = new TextDecoder(h[0] === 0xff && h[1] === 0xfe ? 'utf-16le' : 'utf-8', { fatal: true }).decode(buf); } catch { t = new TextDecoder('euc-kr').decode(buf); }
    if (t.includes('\u0000')) throw new Error('BROKEN');
    return table(t);
  };
})();
