/* Lifetracker – xlsx-engine
 * Leest en wijzigt een .xlsx chirurgisch op XML-niveau, zodat alles wat de app
 * niet aanraakt (dashboard, grafieken, opmaak, validatie, formules) intact blijft.
 * Werkt uitsluitend lokaal (JSZip, lokaal gebundeld).
 */
(function (global) {
  'use strict';

  const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

  // ---------- hulpfuncties ----------
  function colToNum(col) {
    let n = 0;
    for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }
  function numToCol(n) {
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function parseRef(ref) {
    const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref);
    return m ? { col: colToNum(m[1]), row: parseInt(m[2], 10) } : null;
  }
  function parseRange(range) {
    const [a, b] = range.split(':');
    const s = parseRef(a); const e = parseRef(b || a);
    return { c1: s.col, r1: s.row, c2: e.col, r2: e.row };
  }
  function fmtRange(r) { return numToCol(r.c1) + r.r1 + ':' + numToCol(r.c2) + r.r2; }
  function resolvePath(base, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/'); parts.pop();
    for (const p of target.split('/')) {
      if (p === '..') parts.pop(); else if (p !== '.') parts.push(p);
    }
    return parts.join('/');
  }
  function relsPathFor(path) {
    const i = path.lastIndexOf('/');
    return path.slice(0, i) + '/_rels/' + path.slice(i + 1) + '.rels';
  }
  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  function parseXml(text) { return parser.parseFromString(text, 'application/xml'); }
  function kids(el, name) {
    const out = [];
    if (!el) return out;
    for (let n = el.firstElementChild; n; n = n.nextElementSibling) if (n.localName === name) out.push(n);
    return out;
  }
  function kid(el, name) { return kids(el, name)[0] || null; }
  function textOf(el) { return el ? el.textContent : ''; }

  // ---------- datums ----------
  const MS_DAY = 86400000;
  function serialToDate(serial, date1904) {
    const base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    return new Date(base + Math.round(serial * MS_DAY));
  }
  function dateToSerial(y, m, d, date1904) {
    const base = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    return (Date.UTC(y, m - 1, d) - base) / MS_DAY;
  }
  const pad = (n) => String(n).padStart(2, '0');

  // Ingebouwde numFmt-ID's
  const BUILTIN_DATE = new Set([14, 15, 16, 17, 22, 27, 28, 29, 30, 31, 34, 35, 36, 50, 51, 52, 53, 54, 57, 58]);
  const BUILTIN_TIME = new Set([18, 19, 20, 21, 32, 33, 45, 46, 47, 55, 56]);

  function classifyFormat(code) {
    if (!code) return null;
    const clean = code.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '').replace(/\\./g, '').toLowerCase();
    const hasDate = /[dy]/.test(clean) || /(^|[^h])m{3,}/.test(clean);
    const hasTime = /[hs]/.test(clean);
    if (hasDate && hasTime) return 'datetime';
    if (hasDate) return 'date';
    if (hasTime) return 'time';
    return null;
  }

  // ---------- Werkmap ----------
  class Workbook {
    constructor(zip) {
      this.zip = zip;
      this.docs = new Map(); // pad -> XML-document (gewijzigd of gelezen)
      this.dirty = new Set();
      this._ri = new WeakMap(); // XML-doc -> Map(rijnummer -> <row>)
    }

    static async open(arrayBuffer) {
      const zip = await JSZip.loadAsync(arrayBuffer);
      const wb = new Workbook(zip);
      await wb._init();
      return wb;
    }

    async _doc(path) {
      if (this.docs.has(path)) return this.docs.get(path);
      const f = this.zip.file(path);
      if (!f) return null;
      const doc = parseXml(await f.async('string'));
      this.docs.set(path, doc);
      return doc;
    }

    async _rels(path) {
      const doc = await this._doc(relsPathFor(path));
      const map = {};
      if (!doc) return map;
      for (const r of kids(doc.documentElement, 'Relationship')) {
        map[r.getAttribute('Id')] = { type: r.getAttribute('Type'), target: resolvePath(path, r.getAttribute('Target')), mode: r.getAttribute('TargetMode') };
      }
      return map;
    }

    async _init() {
      const rootRels = await this._doc('_rels/.rels');
      let wbPath = 'xl/workbook.xml';
      if (rootRels) {
        for (const r of kids(rootRels.documentElement, 'Relationship')) {
          if (r.getAttribute('Type').endsWith('/officeDocument')) wbPath = resolvePath('', r.getAttribute('Target'));
        }
      }
      this.wbPath = wbPath;
      const wbDoc = await this._doc(wbPath);
      if (!wbDoc) throw new Error('Geen geldig .xlsx-bestand (workbook.xml ontbreekt).');
      const pr = kid(wbDoc.documentElement, 'workbookPr');
      this.date1904 = pr && (pr.getAttribute('date1904') === '1' || pr.getAttribute('date1904') === 'true');
      const rels = await this._rels(wbPath);

      // Gedeelde strings
      this.sharedStrings = [];
      const ssRel = Object.values(rels).find((r) => r.type.endsWith('/sharedStrings'));
      if (ssRel) {
        const ss = await this._doc(ssRel.target);
        for (const si of kids(ss.documentElement, 'si')) {
          let s = '';
          for (const t of si.getElementsByTagNameNS(NS_MAIN, 't')) {
            // fonetische hints (rPh) overslaan
            if (t.parentNode.localName === 'rPh') continue;
            s += t.textContent;
          }
          this.sharedStrings.push(s);
        }
      }

      // Stijlen -> welke celstijl is datum/tijd
      this.styleKind = [];
      this.styleFmt = [];
      const stRel = Object.values(rels).find((r) => r.type.endsWith('/styles'));
      if (stRel) {
        const st = await this._doc(stRel.target);
        const custom = {};
        const nf = kid(st.documentElement, 'numFmts');
        for (const f of kids(nf, 'numFmt')) custom[f.getAttribute('numFmtId')] = f.getAttribute('formatCode');
        const xfs = kid(st.documentElement, 'cellXfs');
        for (const xf of kids(xfs, 'xf')) {
          const id = parseInt(xf.getAttribute('numFmtId') || '0', 10);
          let kind = null;
          if (custom[id] !== undefined) kind = classifyFormat(custom[id]);
          else if (BUILTIN_DATE.has(id)) kind = id === 22 ? 'datetime' : 'date';
          else if (BUILTIN_TIME.has(id)) kind = 'time';
          this.styleKind.push(kind);
          this.styleFmt.push(custom[id] || id);
        }
      }

      // Bladen en tabellen
      this.sheets = [];
      const sheetsEl = kid(wbDoc.documentElement, 'sheets');
      for (const s of kids(sheetsEl, 'sheet')) {
        const rid = s.getAttributeNS(NS_REL, 'id');
        const rel = rels[rid];
        if (!rel || !rel.type.endsWith('/worksheet')) continue; // grafiekbladen e.d. overslaan
        this.sheets.push({ name: s.getAttribute('name'), path: rel.target, state: s.getAttribute('state') || 'visible' });
      }

      this.tables = [];
      for (const sh of this.sheets) {
        const sRels = await this._rels(sh.path);
        const doc = await this._doc(sh.path);
        const parts = kid(doc.documentElement, 'tableParts');
        for (const tp of kids(parts, 'tablePart')) {
          const rel = sRels[tp.getAttributeNS(NS_REL, 'id')];
          if (!rel) continue;
          const tDoc = await this._doc(rel.target);
          const t = tDoc.documentElement;
          const cols = kids(kid(t, 'tableColumns'), 'tableColumn').map((c) => ({
            name: c.getAttribute('name'),
            calcFormula: textOf(kid(c, 'calculatedColumnFormula')) || null,
          }));
          this.tables.push({
            id: t.getAttribute('displayName') || t.getAttribute('name'),
            name: t.getAttribute('displayName') || t.getAttribute('name'),
            sheet: sh.name,
            sheetPath: sh.path,
            tablePath: rel.target,
            headerRowCount: t.hasAttribute('headerRowCount') ? parseInt(t.getAttribute('headerRowCount'), 10) : 1,
            totalsRowCount: t.hasAttribute('totalsRowCount') ? parseInt(t.getAttribute('totalsRowCount'), 10) : 0,
            columnsRaw: cols,
          });
        }
      }

      // Geen Excel-tabellen? Dan elk zichtbaar blad met kopregel op rij 1 als tabel.
      this.usesSheetFallback = this.tables.length === 0;
      if (this.usesSheetFallback) {
        for (const sh of this.sheets) {
          const doc = await this._doc(sh.path);
          const headers = this._readRowValues(doc, 1);
          if (!headers.some((h) => h && h.value !== '' && h.value !== null)) continue;
          this.tables.push({ id: 'blad:' + sh.name, name: sh.name, sheet: sh.name, sheetPath: sh.path, tablePath: null, headerRowCount: 1, totalsRowCount: 0, columnsRaw: null });
        }
      }
    }

    // ---------- cellen lezen ----------
    _sheetData(doc) { return kid(doc.documentElement, 'sheetData'); }

    _rowEl(doc, r, create) {
      const sd = this._sheetData(doc);
      let idx = this._ri.get(doc);
      if (!idx) {
        idx = new Map();
        for (const row of kids(sd, 'row')) idx.set(parseInt(row.getAttribute('r'), 10), row);
        this._ri.set(doc, idx);
      }
      const hit = idx.get(r);
      if (hit || !create) return hit || null;
      let before = null;
      for (const row of kids(sd, 'row')) {
        if (parseInt(row.getAttribute('r'), 10) > r) { before = row; break; }
      }
      const row = doc.createElementNS(NS_MAIN, 'row');
      row.setAttribute('r', String(r));
      sd.insertBefore(row, before);
      idx.set(r, row);
      return row;
    }

    _cellEl(doc, ref, create) {
      const p = parseRef(ref);
      const row = this._rowEl(doc, p.row, create);
      if (!row) return null;
      let before = null;
      for (const c of kids(row, 'c')) {
        const cp = parseRef(c.getAttribute('r'));
        if (cp.col === p.col) return c;
        if (cp.col > p.col) { before = c; break; }
      }
      if (!create) return null;
      const c = doc.createElementNS(NS_MAIN, 'c');
      c.setAttribute('r', ref);
      row.insertBefore(c, before);
      // spans-attribuut kan na toevoegen onjuist zijn; Excel herberekent het
      if (row.hasAttribute('spans')) row.removeAttribute('spans');
      return c;
    }

    _cellValue(c) {
      if (!c) return { value: null, kind: 'empty' };
      const t = c.getAttribute('t') || 'n';
      const s = parseInt(c.getAttribute('s') || '0', 10);
      const f = kid(c, 'f');
      const v = kid(c, 'v');
      const out = { formula: f ? (f.textContent || '(gedeelde formule)') : null, style: s };
      if (t === 's') return { ...out, value: v ? this.sharedStrings[parseInt(v.textContent, 10)] : '', kind: 'text' };
      if (t === 'inlineStr') {
        const is = kid(c, 'is');
        let txt = '';
        if (is) for (const tt of is.getElementsByTagNameNS(NS_MAIN, 't')) txt += tt.textContent;
        return { ...out, value: txt, kind: 'text' };
      }
      if (t === 'str') return { ...out, value: v ? v.textContent : '', kind: 'text' };
      if (t === 'b') return { ...out, value: v ? v.textContent === '1' : null, kind: 'bool' };
      if (t === 'e') return { ...out, value: v ? v.textContent : '#FOUT', kind: 'error' };
      if (!v || v.textContent === '') return { ...out, value: null, kind: 'empty' };
      const num = parseFloat(v.textContent);
      const sk = this.styleKind[s] || null;
      if (sk === 'date') return { ...out, value: num, kind: 'date' };
      if (sk === 'time') return { ...out, value: num, kind: 'time' };
      if (sk === 'datetime') return { ...out, value: num, kind: 'datetime' };
      return { ...out, value: num, kind: 'number' };
    }

    _readRowValues(doc, r) {
      const row = this._rowEl(doc, r, false);
      const out = [];
      if (!row) return out;
      for (const c of kids(row, 'c')) out[parseRef(c.getAttribute('r')).col] = this._cellValue(c);
      return out;
    }

    async _range(t) {
      if (t.tablePath) {
        const tDoc = await this._doc(t.tablePath);
        return parseRange(tDoc.documentElement.getAttribute('ref'));
      }
      // bladmodus: kolommen tot laatste kop, rijen tot laatste niet-lege rij
      const doc = await this._doc(t.sheetPath);
      const headers = this._readRowValues(doc, 1);
      let c2 = 0;
      headers.forEach((h, i) => { if (h && h.value !== null && h.value !== '') c2 = i; });
      let r2 = 1;
      for (const row of kids(this._sheetData(doc), 'row')) {
        const rn = parseInt(row.getAttribute('r'), 10);
        for (const c of kids(row, 'c')) {
          const cp = parseRef(c.getAttribute('r'));
          if (cp.col <= c2 && this._cellValue(c).value !== null && this._cellValue(c).value !== '') { r2 = Math.max(r2, rn); break; }
        }
      }
      return { c1: 1, r1: 1, c2, r2 };
    }

    // ---------- validatie ----------
    async _validations(doc) {
      const dvs = kid(doc.documentElement, 'dataValidations');
      const out = [];
      const add = async (dv, f1, f2) => {
        const type = dv.getAttribute('type') || 'any';
        const sqref = (dv.getAttribute('sqref') || '').split(/\s+/).filter(Boolean).map(parseRange);
        let options = null;
        if (type === 'list' && f1) options = await this._listOptions(f1);
        out.push({ type, sqref, f1, f2, operator: dv.getAttribute('operator') || 'between', options, allowBlank: dv.getAttribute('allowBlank') === '1' });
      };
      for (const dv of kids(dvs, 'dataValidation')) {
        await add(dv, textOf(kid(dv, 'formula1')), textOf(kid(dv, 'formula2')));
      }
      // x14-validaties (verwijzingen naar andere bladen) in extLst
      const ext = kid(doc.documentElement, 'extLst');
      for (const el of ext ? ext.getElementsByTagName('*') : []) {
        if (el.localName !== 'dataValidation' || el.namespaceURI === NS_MAIN) continue;
        const f1 = el.getElementsByTagName('*');
        let a = null, b = null, sq = null;
        for (const x of f1) {
          if (x.localName === 'formula1') a = x.textContent;
          if (x.localName === 'formula2') b = x.textContent;
          if (x.localName === 'sqref') sq = x.textContent;
        }
        if (sq) { el.setAttribute('sqref', sq); await add(el, a, b); el.removeAttribute('sqref'); }
      }
      return out;
    }

    async _listOptions(formula) {
      formula = formula.trim();
      if (!this._lc) this._lc = new Map();
      if (this._lc.has(formula)) return this._lc.get(formula);
      const res = await this._listOptionsRaw(formula);
      this._lc.set(formula, res);
      return res;
    }

    async _listOptionsRaw(formula) {
      if (formula.startsWith('"')) {
        return formula.replace(/^"|"$/g, '').split(',').map((s) => s.trim());
      }
      // Gedefinieerde naam?
      let ref = formula.replace(/^=/, '');
      const wbDoc = await this._doc(this.wbPath);
      const dns = kid(wbDoc.documentElement, 'definedNames');
      for (const dn of kids(dns, 'definedName')) {
        if (dn.getAttribute('name') === ref) { ref = dn.textContent; break; }
      }
      // INDIRECT("tbl[kolom]") of tabel[kolom]
      const ind = /^INDIRECT\("(.+)"\)$/i.exec(ref);
      if (ind) ref = ind[1];
      const struct = /^([A-Za-z_][\w.]*)\[(?:#Data\],?\[)?([^\]]+)\]\]?$/.exec(ref);
      if (struct) {
        const t = this.tables.find((x) => x.name === struct[1]);
        if (t) {
          const data = await this.readTable(t.id);
          return data.rows.map((r) => r.values[struct[2]]).filter((v) => v !== null && v !== '').map(String);
        }
      }
      // Blad!$A$2:$A$10
      const m = /^(?:'?(.+?)'?!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.exec(ref);
      if (!m) return null;
      const sh = m[1] ? this.sheets.find((s) => s.name === m[1].replace(/''/g, "'")) : null;
      if (m[1] && !sh) return null;
      const doc = await this._doc((sh || this._currentSheet).path);
      const rg = parseRange(m[2].replace(/\$/g, ''));
      const vals = [];
      for (let r = rg.r1; r <= rg.r2; r++) {
        const row = this._readRowValues(doc, r);
        for (let c = rg.c1; c <= rg.c2; c++) {
          const cv = row[c];
          if (cv && cv.value !== null && cv.value !== '') vals.push(String(cv.value));
        }
      }
      return vals;
    }

    // ---------- publieke API ----------
    // Losse cel buiten een tabel (bv. dashboard!W3). value null = leegmaken.
    async setCell(sheetName, ref, value) {
      const sh = this.sheets.find((x) => x.name === sheetName);
      if (!sh) throw new Error('Blad niet gevonden: ' + sheetName);
      const doc = await this._doc(sh.path);
      this._writeCell(doc, ref, typeof value === 'number' ? 'number' : 'text', value, null);
      this.dirty.add(sh.path);
    }

    // Waarden van een benoemde lijst (bv. lst_referentie_geslacht)
    async namedList(name) { return (await this._listOptions(name)) || []; }

    findTable(name) { const t = this.tables.find((x) => x.name === name); return t ? t.id : null; }

    listTables() {
      return this.tables.map((t) => ({ id: t.id, name: t.name, sheet: t.sheet }));
    }

    async readTable(id) {
      const t = this.tables.find((x) => x.id === id);
      if (!t) throw new Error('Tabel niet gevonden: ' + id);
      const doc = await this._doc(t.sheetPath);
      this._currentSheet = this.sheets.find((s) => s.path === t.sheetPath);
      const rg = await this._range(t);
      const headerRow = rg.r1 + t.headerRowCount - 1;
      const headerVals = this._readRowValues(doc, headerRow);
      const columns = [];
      for (let c = rg.c1; c <= rg.c2; c++) {
        const raw = t.columnsRaw ? t.columnsRaw[c - rg.c1] : null;
        const name = raw ? raw.name : (headerVals[c] && headerVals[c].value !== null ? String(headerVals[c].value) : numToCol(c));
        columns.push({ name, col: c, letter: numToCol(c), calcFormula: raw ? raw.calcFormula : null, type: 'text', options: null, min: null, max: null });
      }
      const dataStart = rg.r1 + t.headerRowCount;
      const dataEnd = rg.r2 - t.totalsRowCount;
      const rows = [];
      for (let r = dataStart; r <= dataEnd; r++) {
        const vals = this._readRowValues(doc, r);
        const values = {}; const meta = {};
        let any = false;
        for (const col of columns) {
          const cv = vals[col.col] || { value: null, kind: 'empty', formula: null };
          values[col.name] = cv.value;
          meta[col.name] = cv;
          if (cv.value !== null && cv.value !== '' && !cv.formula) any = true;
        }
        rows.push({ row: r, values, meta, empty: !any });
      }

      // Kolomtype afleiden uit validatie, stijl en bestaande waarden
      const dvs = await this._validations(doc);
      for (const col of columns) {
        const metas = rows.map((r) => r.meta[col.name]);
        const kindSet = new Set(metas.filter((m) => m.kind !== 'empty').map((m) => m.kind));
        if (col.calcFormula || metas.some((m) => m.formula)) col.type = 'formula';
        else if (kindSet.size > 1) col.type = 'mixed'; // bv. tbl_instelling.waarde: type verschilt per rij
        else if (metas.some((m) => m.kind === 'datetime')) col.type = 'datetime';
        else if (metas.some((m) => m.kind === 'date')) col.type = 'date';
        else if (metas.some((m) => m.kind === 'time')) col.type = 'time';
        else if (metas.some((m) => m.kind === 'bool')) col.type = 'bool';
        else if (metas.some((m) => m.kind === 'number')) col.type = 'number';
        else {
          // lege kolom: stijl van eerste datarij gebruiken
          const c = this._cellEl(doc, col.letter + dataStart, false);
          const sk = c ? this.styleKind[parseInt(c.getAttribute('s') || '0', 10)] : null;
          if (sk) col.type = sk;
        }
        const dv = dvs.find((d) => d.sqref.some((q) => col.col >= q.c1 && col.col <= q.c2 && dataStart >= q.r1 && dataStart <= q.r2));
        if (dv && col.type !== 'formula' && col.type !== 'mixed') {
          if (dv.type === 'list' && dv.options) { col.type = 'list'; col.options = dv.options; }
          else if (dv.type === 'whole' || dv.type === 'decimal') {
            col.type = 'number'; col.step = dv.type === 'whole' ? 1 : 'any';
            if (dv.operator === 'between') { col.min = parseFloat(dv.f1); col.max = parseFloat(dv.f2); }
            else if (dv.operator === 'greaterThanOrEqual') col.min = parseFloat(dv.f1);
            else if (dv.operator === 'lessThanOrEqual') col.max = parseFloat(dv.f1);
          } else if (dv.type === 'date' && col.type !== 'datetime') col.type = 'date';
          else if (dv.type === 'time') col.type = 'time';
          else if (dv.type === 'textLength') { col.maxLength = parseInt(dv.f2 || dv.f1, 10) || null; }
          else if (dv.type === 'custom' && dv.f1) {
            // Uniek (COUNTIF($A:$A,A2)=1) en ID-patroon (LEFT(A2,4)="trx_",LEN(A2)=10) uit de validatieregel
            if (/COUNTIF\(\$?[A-Z]+:\$?[A-Z]+,/i.test(dv.f1)) col.unique = true;
            const pre = /LEFT\([A-Z]+\d+,(\d+)\)="([^"]+)"/i.exec(dv.f1);
            const len = /LEN\([A-Z]+\d+\)=(\d+)/i.exec(dv.f1);
            if (pre && len && col.type === 'text') { col.idPrefix = pre[2]; col.idDigits = parseInt(len[1], 10) - pre[2].length; }
          }
        }
      }
      for (const r of rows) {
        r.kinds = {};
        for (const k in r.meta) r.kinds[k] = r.meta[k].kind;
        delete r.meta;
      }
      return { id: t.id, name: t.name, sheet: t.sheet, columns, rows, date1904: this.date1904 };
    }

    // Waarde schrijven. value: null/'' = leeg; type bepaalt opslag.
    _writeCell(doc, ref, type, value, styleFrom) {
      const c = this._cellEl(doc, ref, true);
      if (kid(c, 'f')) throw new Error('Cel ' + ref + ' bevat een formule en wordt niet overschreven.');
      if (!c.hasAttribute('s') && styleFrom != null) c.setAttribute('s', String(styleFrom));
      while (c.firstChild) c.removeChild(c.firstChild);
      c.removeAttribute('t');
      if (value === null || value === undefined || value === '') return;
      if (type === 'number' || type === 'date' || type === 'time') {
        const v = doc.createElementNS(NS_MAIN, 'v');
        v.textContent = String(value);
        c.appendChild(v);
      } else if (type === 'bool') {
        c.setAttribute('t', 'b');
        const v = doc.createElementNS(NS_MAIN, 'v');
        v.textContent = value ? '1' : '0';
        c.appendChild(v);
      } else {
        c.setAttribute('t', 'inlineStr');
        const is = doc.createElementNS(NS_MAIN, 'is');
        const t = doc.createElementNS(NS_MAIN, 't');
        if (/^\s|\s$|\n/.test(value)) t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        t.textContent = String(value);
        is.appendChild(t); c.appendChild(is);
      }
    }

    // Formule uit rij `fromRow` verschuiven naar `toRow` (relatieve rijverwijzingen)
    _shiftFormula(formula, delta) {
      // strings en gestructureerde verwijzingen ongemoeid laten
      return formula.replace(/("[^"]*")|(\[[^\]]*\])|(\$?[A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, str, br, col, abs, row) => {
        if (str || br) return m;
        if (abs) return m;
        return col + (parseInt(row, 10) + delta);
      });
    }

    _formulaText(doc, c) {
      const f = kid(c, 'f');
      if (!f) return null;
      if (f.getAttribute('t') === 'shared' && !f.textContent) {
        const si = f.getAttribute('si');
        for (const m of doc.getElementsByTagNameNS(NS_MAIN, 'f')) {
          if (m.getAttribute('t') === 'shared' && m.getAttribute('si') === si && m.textContent) {
            const host = parseRef(m.parentNode.getAttribute('r'));
            const me = parseRef(c.getAttribute('r'));
            return this._shiftFormula(m.textContent, me.row - host.row);
          }
        }
        return null;
      }
      if (f.getAttribute('t') === 'array') return null;
      return f.textContent;
    }

    async updateRow(tableId, rowNum, values) {
      const data = await this.readTable(tableId);
      const t = this.tables.find((x) => x.id === tableId);
      const doc = await this._doc(t.sheetPath);
      const rg = await this._range(t);
      const dataStart = rg.r1 + t.headerRowCount;
      for (const col of data.columns) {
        if (col.type === 'formula' || !(col.name in values)) continue;
        // stijl alleen overnemen van een datarij erboven, nooit van de kopregel
        const above = rowNum - 1 >= dataStart && col.type !== 'mixed' ? this._cellEl(doc, col.letter + (rowNum - 1), false) : null;
        this._writeCell(doc, col.letter + rowNum, storeType(col.type, values[col.name]), values[col.name], above ? above.getAttribute('s') : null);
      }
      this.dirty.add(t.sheetPath);
      this._lc = null;
    }

    // Nieuwe rij: eerst een lege rij binnen de tabel gebruiken, anders tabel uitbreiden.
    async addRow(tableId, values) {
      const data = await this.readTable(tableId);
      const t = this.tables.find((x) => x.id === tableId);
      const doc = await this._doc(t.sheetPath);
      const free = data.rows.find((r) => r.empty);
      if (free) { await this.updateRow(tableId, free.row, values); return free.row; }
      if (t.totalsRowCount > 0) throw new Error('Deze tabel heeft een totaalrij; rij toevoegen wordt in deze versie niet ondersteund.');
      const rg = await this._range(t);
      const newRow = rg.r2 + 1;
      // Controleren dat de rij onder de tabel leeg is
      const below = this._readRowValues(doc, newRow);
      for (let c = rg.c1; c <= rg.c2; c++) {
        if (below[c] && below[c].value !== null && below[c].value !== '') throw new Error('Onder de tabel staat al data (rij ' + newRow + '); kan niet uitbreiden.');
      }
      const prevRow = rg.r2; // laatste datarij (of kopregel bij lege tabel)
      const prevRowEl = this._rowEl(doc, prevRow, false);
      for (const col of data.columns) {
        const ref = col.letter + newRow;
        const prev = this._cellEl(doc, col.letter + prevRow, false);
        const style = prev && prevRow > rg.r1 ? prev.getAttribute('s') : null;
        if (col.type === 'formula') {
          let ftxt = col.calcFormula || (prev ? this._formulaText(doc, prev) : null);
          if (ftxt && !col.calcFormula) ftxt = this._shiftFormula(ftxt, 1);
          if (!ftxt) continue;
          const c = this._cellEl(doc, ref, true);
          if (style) c.setAttribute('s', style);
          const f = doc.createElementNS(NS_MAIN, 'f');
          f.textContent = ftxt.replace(/^=/, '');
          c.appendChild(f);
        } else {
          const v = values[col.name];
          if ((v === null || v === undefined || v === '') && !style) continue;
          this._writeCell(doc, ref, storeType(col.type, v), v, style);
        }
      }
      // Rijopmaak (hoogte/stijl) overnemen
      const newRowEl = this._rowEl(doc, newRow, true);
      if (prevRowEl && prevRow > rg.r1) {
        for (const a of ['ht', 'customHeight', 's', 'customFormat']) if (prevRowEl.hasAttribute(a)) newRowEl.setAttribute(a, prevRowEl.getAttribute(a));
      }
      // Tabelbereik, autofilter, validatie en voorwaardelijke opmaak meegroeien
      if (t.tablePath) {
        const tDoc = await this._doc(t.tablePath);
        const nr = { ...rg, r2: newRow };
        tDoc.documentElement.setAttribute('ref', fmtRange(nr));
        const af = kid(tDoc.documentElement, 'autoFilter');
        if (af) af.setAttribute('ref', fmtRange(nr));
        this.dirty.add(t.tablePath);
      }
      this._growRanges(doc, rg, newRow);
      await this._growCharts(t.sheet, rg, newRow);
      const dim = kid(doc.documentElement, 'dimension');
      if (dim) {
        const d = parseRange(dim.getAttribute('ref'));
        if (newRow > d.r2) { d.r2 = newRow; dim.setAttribute('ref', fmtRange(d)); }
      }
      this.dirty.add(t.sheetPath);
      this._lc = null;
      return newRow;
    }

    _growRanges(doc, rg, newRow) {
      const grow = (sq) => sq.split(/\s+/).filter(Boolean).map((part) => {
        const p = parseRange(part);
        if (p.r2 === newRow - 1 && p.c1 >= rg.c1 && p.c2 <= rg.c2 && p.r1 > rg.r1 - 1) { p.r2 = newRow; return fmtRange(p); }
        return part;
      }).join(' ');
      for (const el of doc.getElementsByTagName('*')) {
        if ((el.localName === 'dataValidation' || el.localName === 'conditionalFormatting') && el.hasAttribute('sqref')) el.setAttribute('sqref', grow(el.getAttribute('sqref')));
        if (el.localName === 'sqref' && el.namespaceURI !== NS_MAIN) el.textContent = grow(el.textContent);
      }
    }

    // Grafiekreeksen met vaste bereiken (bv. 'blad'!$B$2:$B$4) die eindigen op de
    // oude laatste tabelrij meegroeien, zoals Excel doet als de tabel daar groeit.
    async _growCharts(sheetName, rg, newRow) {
      const paths = Object.keys(this.zip.files).filter((p) => /^xl\/charts\/chart[^/]*\.xml$/.test(p));
      const re = /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/;
      for (const p of paths) {
        const doc = await this._doc(p);
        let changed = false;
        for (const el of doc.getElementsByTagName('*')) {
          if (el.localName !== 'f') continue;
          const m = re.exec(el.textContent.trim());
          if (!m) continue;
          const sh = m[1] ? m[1].replace(/''/g, "'") : m[2];
          const c1 = colToNum(m[3]), r1 = +m[4], c2 = colToNum(m[5]), r2 = +m[6];
          if (sh !== sheetName || r2 !== newRow - 1 || c1 < rg.c1 || c2 > rg.c2 || r1 < rg.r1) continue;
          const q = /[^A-Za-z0-9_.]/.test(sh) ? "'" + sh.replace(/'/g, "''") + "'" : sh;
          el.textContent = q + '!$' + m[3] + '$' + r1 + ':$' + m[5] + '$' + newRow;
          changed = true;
        }
        if (changed) this.dirty.add(p);
      }
    }

    async toArrayBuffer() {
      // Excel laten herberekenen bij openen (formules in nieuwe rijen hebben nog geen waarde)
      const wbDoc = await this._doc(this.wbPath);
      let calc = kid(wbDoc.documentElement, 'calcPr');
      if (!calc) {
        calc = wbDoc.createElementNS(NS_MAIN, 'calcPr');
        // calcPr hoort na definedNames / sheets; vóór extensies
        const after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
        let before = null;
        for (let n = wbDoc.documentElement.firstElementChild; n; n = n.nextElementSibling) if (after.includes(n.localName)) { before = n; break; }
        wbDoc.documentElement.insertBefore(calc, before);
      }
      calc.setAttribute('fullCalcOnLoad', '1');
      this.dirty.add(this.wbPath);

      // calcChain verwijderen (Excel bouwt hem opnieuw op)
      const wbRelsPath = relsPathFor(this.wbPath);
      const wbRels = await this._doc(wbRelsPath);
      for (const r of kids(wbRels.documentElement, 'Relationship')) {
        if (r.getAttribute('Type').endsWith('/calcChain')) {
          this.zip.remove(resolvePath(this.wbPath, r.getAttribute('Target')));
          r.parentNode.removeChild(r);
          this.dirty.add(wbRelsPath);
        }
      }
      const ct = await this._doc('[Content_Types].xml');
      for (const o of kids(ct.documentElement, 'Override')) {
        if (/calcChain/.test(o.getAttribute('PartName'))) { o.parentNode.removeChild(o); this.dirty.add('[Content_Types].xml'); }
      }

      for (const p of this.dirty) {
        let xml = serializer.serializeToString(this.docs.get(p));
        if (!xml.startsWith('<?xml')) xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml;
        this.zip.file(p, xml);
      }
      this.dirty.clear();
      return this.zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    }
  }

  function storeType(colType, v) {
    if (colType === 'date' || colType === 'time' || colType === 'datetime' || colType === 'number') return typeof v === 'number' ? 'number' : 'text';
    if (colType === 'bool') return 'bool';
    if ((colType === 'list' || colType === 'mixed') && typeof v === 'number') return 'number';
    return 'text';
  }

  // Weergave- en invoerhulpen (NL-notatie)
  const Fmt = {
    date(serial, date1904) {
      if (serial === null || serial === '' || typeof serial !== 'number') return serial ?? '';
      const d = serialToDate(serial, date1904);
      return pad(d.getUTCDate()) + '-' + pad(d.getUTCMonth() + 1) + '-' + d.getUTCFullYear();
    },
    isoDate(serial, date1904) {
      if (typeof serial !== 'number') return '';
      const d = serialToDate(serial, date1904);
      return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate());
    },
    fromIsoDate(iso, date1904) {
      if (!iso) return null;
      const [y, m, d] = iso.split('-').map(Number);
      return dateToSerial(y, m, d, date1904);
    },
    time(serial) {
      if (typeof serial !== 'number') return serial ?? '';
      const mins = Math.round((serial % 1) * 1440) % 1440;
      return pad(Math.floor(mins / 60)) + ':' + pad(mins % 60);
    },
    datetime(serial, date1904) {
      if (typeof serial !== 'number') return serial ?? '';
      return Fmt.date(Math.floor(serial), date1904) + ' ' + Fmt.time(serial);
    },
    isoDatetime(serial, date1904) {
      if (typeof serial !== 'number') return '';
      return Fmt.isoDate(Math.floor(serial), date1904) + 'T' + Fmt.time(serial);
    },
    fromIsoDatetime(s, date1904) {
      if (!s) return null;
      const [d, t] = s.split('T');
      return Fmt.fromIsoDate(d, date1904) + (Fmt.fromTime(t) || 0);
    },
    nowSerial(date1904) {
      const n = new Date();
      return dateToSerial(n.getFullYear(), n.getMonth() + 1, n.getDate(), date1904) + (n.getHours() * 60 + n.getMinutes()) / 1440;
    },
    fromTime(hhmm) {
      if (!hhmm) return null;
      const [h, m] = hhmm.split(':').map(Number);
      return (h * 60 + m) / 1440;
    },
    number(n) {
      if (typeof n !== 'number') return n ?? '';
      return n.toLocaleString('nl-NL', { maximumFractionDigits: 4 });
    },
    parseNumber(s) {
      if (s === null || s === undefined) return null;
      s = String(s).trim().replace(/\s/g, '');
      if (s === '') return null;
      // NL: komma = decimaal; punt als duizendtal alleen bij komma aanwezig
      if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
      const n = Number(s);
      return Number.isFinite(n) ? n : NaN;
    },
    todaySerial(date1904) {
      const now = new Date();
      return dateToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate(), date1904);
    },
  };

  global.LT = { Workbook, Fmt, _internal: { parseRange, colToNum, numToCol, classifyFormat } };
})(typeof window !== 'undefined' ? window : globalThis);
