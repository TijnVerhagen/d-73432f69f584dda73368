// Renders the first sheet of an .xlsx file as an HTML table, keeping Excel's own
// fonts, fills, borders, number formats, column widths and row heights.
// Values are Excel's own cached results, so the table shows what Excel shows.
(function (root) {
  const attr = (s, name) => { const m = s.match(new RegExp('\\b' + name + '="([^"]*)"')); return m ? m[1] : null; };
  const block = (xml, tag) => { const m = xml.match(new RegExp('<' + tag + '\\b[^>]*>([\\s\\S]*?)</' + tag + '>')); return m ? m[1] : ''; };
  const items = (xml, tag) => [...xml.matchAll(new RegExp('<' + tag + '\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + tag + '>)', 'g'))].map(m => ({ a: m[1] || '', b: m[2] || '' }));
  const unxml = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const argb = v => v && v.length === 8 ? '#' + v.slice(2) : null;
  const colIndex = ref => ref.replace(/\d+/g, '').split('').reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);

  function parseStyles(xml) {
    const numFmts = {};
    items(block(xml, 'numFmts'), 'numFmt').forEach(n => { numFmts[attr(n.a, 'numFmtId')] = unxml(attr(n.a, 'formatCode') || ''); });
    const fonts = items(block(xml, 'fonts'), 'font').map(f => ({
      b: /<b\/>|<b /.test(f.b), i: /<i\/>|<i /.test(f.b),
      sz: parseFloat(attr((f.b.match(/<sz [^>]*>/) || [''])[0], 'val') || '11'),
      color: argb(attr((f.b.match(/<color [^>]*>/) || [''])[0], 'rgb')) || '#000000'
    }));
    const fills = items(block(xml, 'fills'), 'fill').map(f => /patternType="solid"/.test(f.b) ? argb(attr((f.b.match(/<fgColor [^>]*>/) || [''])[0], 'rgb')) : null);
    const borders = items(block(xml, 'borders'), 'border').map(b => {
      const c = b.b.match(/<left style="[^"]+">\s*<color rgb="([^"]+)"/);
      return c ? argb(c[1]) : null;
    });
    const xfs = items(block(xml, 'cellXfs'), 'xf').map(x => {
      const al = (x.b.match(/<alignment [^>]*>/) || [''])[0];
      return {
        numFmt: attr(x.a, 'numFmtId') || '0', font: +(attr(x.a, 'fontId') || 0), fill: +(attr(x.a, 'fillId') || 0), border: +(attr(x.a, 'borderId') || 0),
        h: attr(al, 'horizontal'), v: attr(al, 'vertical'), wrap: attr(al, 'wrapText') === '1'
      };
    });
    return { numFmts, fonts, fills, borders, xfs };
  }

  const nl = (n, dec) => n.toLocaleString('nl-NL', { minimumFractionDigits: dec, maximumFractionDigits: dec });
  function formatNumber(v, id, code) {
    const n = Number(v);
    if (id === '9') return nl(Math.round(n * 100), 0) + '%';
    if (id === '10') return nl(n * 100, 2) + '%';
    if (id === '1') return nl(Math.round(n), 0);
    if (id === '2') return nl(n, 2);
    if (code) {
      const euro = code.includes('€');
      const dec = (code.split('.')[1] || '').replace(/[^0]/g, '').length;
      return (euro ? '€ ' : '') + nl(n, dec);
    }
    return Number.isInteger(n) ? nl(n, 0) : nl(n, Math.min(4, (String(n).split('.')[1] || '').length));
  }

  async function render(target, url, opts) {
    if (!root.JSZip) throw new Error('JSZip ontbreekt');
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error('Bestand niet gevonden (' + res.status + ')');
    const zip = await root.JSZip.loadAsync(await res.arrayBuffer());
    const read = p => zip.file(p) ? zip.file(p).async('string') : Promise.resolve('');
    const [stylesXml, sstXml, sheetXml, coreXml] = await Promise.all([read('xl/styles.xml'), read('xl/sharedStrings.xml'), read('xl/worksheets/sheet1.xml'), read('docProps/core.xml')]);
    const st = parseStyles(stylesXml);
    const strings = items(sstXml, 'si').map(s => unxml([...s.b.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(t => t[1]).join('')));

    const widths = [];
    items(block(sheetXml, 'cols'), 'col').forEach(c => {
      for (let i = +attr(c.a, 'min'); i <= +attr(c.a, 'max'); i++) widths[i] = parseFloat(attr(c.a, 'width'));
    });
    const rows = {};
    let maxRow = 0, maxCol = widths.length - 1;
    for (const r of sheetXml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const n = +attr(r[1], 'r');
      maxRow = Math.max(maxRow, n);
      const cells = {};
      for (const c of (r[2] || '').matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ref = attr(c[1], 'r'), ci = colIndex(ref);
        maxCol = Math.max(maxCol, ci);
        const inner = c[2] || '';
        const v = (inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        const isT = (inner.match(/<is>([\s\S]*?)<\/is>/) || [])[1];
        cells[ci] = { s: +(attr(c[1], 's') || 0), t: attr(c[1], 't'), v: v === undefined ? null : unxml(v), is: isT ? unxml(isT.replace(/<[^>]+>/g, '')) : null };
      }
      rows[n] = { ht: attr(r[1], 'ht') ? parseFloat(attr(r[1], 'ht')) : null, cells };
    }

    const css = st.xfs.map((x, i) => {
      const f = st.fonts[x.font] || st.fonts[0];
      const parts = [
        'font-size:' + (f.sz * 4 / 3).toFixed(1) + 'px', 'color:' + f.color,
        f.b ? 'font-weight:700' : '', f.i ? 'font-style:italic' : '',
        st.fills[x.fill] ? 'background:' + st.fills[x.fill] : '',
        st.borders[x.border] ? 'border:1px solid ' + st.borders[x.border] : '',
        'text-align:' + (x.h || 'left'), 'vertical-align:' + (x.v === 'center' ? 'middle' : x.v || 'bottom'),
        x.wrap ? 'white-space:normal' : 'white-space:nowrap'
      ].filter(Boolean).join(';');
      return '.xv .x' + i + '{' + parts + '}';
    }).join('\n');

    const px = [];
    for (let c = 1; c <= maxCol; c++) px.push(Math.round((widths[c] || 8.43) * 7 + 5));
    let html = '<style>' + css + '</style><table class="xv" style="width:' + px.reduce((a, b) => a + b, 0) + 'px"><colgroup>';
    px.forEach(w => { html += '<col style="width:' + w + 'px">'; });
    html += '</colgroup><tbody>';
    for (let r = 1; r <= maxRow; r++) {
      const row = rows[r] || { ht: null, cells: {} };
      html += '<tr style="height:' + Math.round((row.ht || 15) * 4 / 3) + 'px">';
      for (let c = 1; c <= maxCol; c++) {
        const cell = row.cells[c];
        if (!cell) { html += '<td class="x0"></td>'; continue; }
        const x = st.xfs[cell.s] || st.xfs[0];
        let text = '';
        if (cell.t === 's') text = strings[+cell.v] || '';
        else if (cell.t === 'inlineStr') text = cell.is || '';
        else if (cell.t === 'str' || cell.t === 'e') text = cell.v || '';
        else if (cell.t === 'b') text = cell.v === '1' ? 'WAAR' : 'ONWAAR';
        else if (cell.v !== null && cell.v !== '') text = formatNumber(cell.v, x.numFmt, st.numFmts[x.numFmt]);
        html += '<td class="x' + cell.s + '">' + esc(text) + '</td>';
      }
      html += '</tr>';
    }
    html += '</tbody></table>';
    target.innerHTML = html;

    const modified = (coreXml.match(/<dcterms:modified[^>]*>([^<]+)</) || [])[1];
    return { modified: modified ? new Date(modified) : null };
  }

  root.XlsxView = { render };
})(window);
