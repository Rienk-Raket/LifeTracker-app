/* Lifetracker – app-logica (minimale versie: openen, bewerken, check-in, exporteren) */
(function () {
  'use strict';
  const { Workbook, Fmt } = window.LT;
  const $app = document.getElementById('app');
  const KEY = 'actief';
  const M = window.LT_MODEL;
  const isAudit = (col) => col.name === M.auditKolom;
  const smallRange = (col) => col.type === 'number' && col.step === 1 && col.min != null && col.max != null && col.max - col.min <= 10;

  let rec = null; // { name, bytes, updated, dirty, checkinTable }
  let wb = null;

  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const pad = (n) => String(n).padStart(2, '0');
  function stamp(ms) {
    const d = new Date(ms);
    return pad(d.getDate()) + '-' + pad(d.getMonth() + 1) + '-' + d.getFullYear() + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes());
  }

  function toast(msg, isError) {
    const el = document.getElementById('toast');
    el.textContent = msg;
    el.className = 'toast show' + (isError ? ' error' : '');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => (el.className = 'toast'), isError ? 5000 : 2200);
  }

  // Kolom met wisselend type per rij (tbl_instelling.waarde): type uit de cel zelf
  function effCol(col, row) {
    if (col.type !== 'mixed') return col;
    const k = row && row.kinds ? row.kinds[col.name] : 'text';
    return { ...col, type: ['date', 'time', 'datetime', 'number', 'bool'].includes(k) ? k : 'text' };
  }

  function display(col, v, date1904) {
    if (v === null || v === undefined || v === '') return '';
    if (col.type === 'date' && typeof v === 'number') return Fmt.date(v, date1904);
    if (col.type === 'time' && typeof v === 'number') return Fmt.time(v);
    if (col.type === 'datetime' && typeof v === 'number') return Fmt.datetime(v, date1904);
    if (typeof v === 'number') return Fmt.number(v);
    if (typeof v === 'boolean') return v ? 'ja' : 'nee';
    return String(v);
  }

  // ---------- opslag ----------
  async function persist() {
    const bytes = await wb.toArrayBuffer();
    rec.bytes = bytes;
    rec.updated = Date.now();
    rec.dirty = true;
    await LTStore.set(KEY, rec);
  }

  // schema_versie uit tbl_instelling controleren
  async function schemaWarning(w) {
    const id = w.findTable(M.instelling.tabel);
    if (!id) return 'Tabel ' + M.instelling.tabel + ' ontbreekt; schema_versie kan niet worden gecontroleerd.';
    const d = await w.readTable(id);
    const r = d.rows.find((x) => x.values[M.instelling.sleutel] === 'schema_versie');
    const v = r ? Number(r.values[M.instelling.waarde]) : null;
    if (v !== M.schemaVersie) return 'schema_versie is ' + (v ?? 'onbekend') + '; deze app is gemaakt voor versie ' + M.schemaVersie + '. Controleer of kolommen kloppen.';
    return null;
  }

  async function loadFile(file) {
    try {
      const bytes = await file.arrayBuffer();
      const w = await Workbook.open(bytes);
      if (!w.tables.length) throw new Error('Geen tabellen of bladen met kolomkoppen gevonden.');
      wb = w;
      rec = { name: file.name, bytes, updated: Date.now(), dirty: false, checkinTable: null };
      await LTStore.set(KEY, rec);
      const warn = await schemaWarning(w);
      toast(warn || 'Bestand geopend', !!warn);
      home();
    } catch (e) {
      console.error(e);
      toast('Kon bestand niet openen: ' + e.message, true);
    }
  }

  async function exportFile() {
    const bytes = await wb.toArrayBuffer();
    const file = new File([bytes], rec.name, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    try {
      if (navigator.canShare && navigator.canShare({ files: [file] })) {
        await navigator.share({ files: [file] });
      } else {
        const a = document.createElement('a');
        a.href = URL.createObjectURL(file);
        a.download = rec.name;
        document.body.appendChild(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(a.href), 10000);
      }
      rec.dirty = false;
      await LTStore.set(KEY, rec);
      home();
    } catch (e) {
      if (e.name !== 'AbortError') toast('Exporteren mislukt: ' + e.message, true);
    }
  }

  function pickFile() {
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = '.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    inp.onchange = () => inp.files[0] && loadFile(inp.files[0]);
    inp.click();
  }

  // ---------- schermen ----------
  function header(title, back) {
    return `<header class="bar">${back ? `<button class="back" data-act="${back}" aria-label="Terug">‹</button>` : '<span class="spacer"></span>'}<h1>${esc(title)}</h1><span class="spacer"></span></header>`;
  }

  function home() {
    if (!wb) {
      $app.innerHTML = `
        <main class="center welcome">
          <img class="logo" src="icons/icon-192.png" alt="">
          <h1 class="hero">Lifetracker</h1>
          <p class="lead">Jouw logboek voor kwaliteit van leven. Alles blijft op deze iPhone.</p>
          <button class="btn primary big" data-act="intake">✨ Nieuw beginnen</button>
          <p class="muted small">Nog geen gevuld Excel-bestand? Je beantwoordt een paar vragen en doet je eerste check-in. Duurt ongeveer 5 minuten.</p>
          <button class="btn" data-act="pick">📂 Ik heb al een Lifetracker-bestand</button>
        </main>`;
      return;
    }
    if (rec.intakeStep !== null && rec.intakeStep !== undefined) { intake().go(rec.intakeStep); return; }
    if (wb.findTable(M.checkin.tabel)) { cockpit().cockpit(); return; }
    const tables = wb.listTables();
    const modelCheckin = wb.findTable(M.checkin.tabel);
    if (modelCheckin) rec.checkinTable = modelCheckin;
    else if (!rec.checkinTable || !tables.find((t) => t.id === rec.checkinTable)) rec.checkinTable = tables.length === 1 ? tables[0].id : null;
    const opts = tables.map((t) => `<option value="${esc(t.id)}" ${t.id === rec.checkinTable ? 'selected' : ''}>${esc(t.name)} (${esc(t.sheet)})</option>`).join('');
    $app.innerHTML = header('Lifetracker') + `
      <main>
        <section class="card file">
          <div class="fname">📄 ${esc(rec.name)}</div>
          <div class="muted">Laatst gewijzigd: ${stamp(rec.updated)}</div>
          ${rec.dirty ? '<div class="warn">Wijzigingen nog niet geëxporteerd</div>' : ''}
        </section>
        <button class="btn primary big" data-act="checkin" ${rec.checkinTable ? '' : 'disabled'}>✅ Check-in vandaag</button>
        ${modelCheckin ? '' : `<label class="field compact"><span>Tabel voor check-in</span>
          <select id="ci-table"><option value="">— kies —</option>${opts}</select></label>`}
        <button class="btn" data-act="tables">📋 Tabellen bekijken en bewerken</button>
        <button class="btn" data-act="export">⬇️ Exporteer .xlsx</button>
        <button class="btn ghost" data-act="pick">Ander bestand openen</button>
        ${wb.usesSheetFallback ? '<p class="muted small">Geen Excel-tabellen gevonden; elk blad met kopregel op rij 1 wordt als tabel gelezen.</p>' : ''}
      </main>`;
    const sel = document.getElementById('ci-table');
    if (sel) sel.onchange = async (e) => {
      rec.checkinTable = e.target.value || null;
      await LTStore.set(KEY, rec);
      home();
    };
  }

  function tablesList() {
    const items = wb.listTables().map((t) => `<button class="row-item" data-act="table" data-id="${esc(t.id)}"><b>${esc(t.name)}</b><span class="muted">blad ${esc(t.sheet)}</span></button>`).join('');
    $app.innerHTML = header('Tabellen', 'home') + `<main><div class="list">${items}</div></main>`;
  }

  async function tableView(id) {
    const data = await wb.readTable(id);
    const shown = data.columns.slice(0, 3);
    const rows = data.rows.filter((r) => !r.empty).slice().reverse();
    const items = rows.map((r) => `<button class="row-item" data-act="edit" data-id="${esc(id)}" data-row="${r.row}">
        ${shown.map((c, i) => `<span class="${i === 0 ? 'strong' : 'muted'}">${esc(display(effCol(c, r), r.values[c.name], data.date1904)) || '—'}</span>`).join('')}
      </button>`).join('') || '<p class="muted">Nog geen rijen.</p>';
    $app.innerHTML = header(data.name, 'tables') + `
      <main>
        <button class="btn primary" data-act="new" data-id="${esc(id)}">＋ Nieuwe rij</button>
        <p class="muted small">${rows.length} rij(en), nieuwste boven. Kolommen: ${data.columns.map((c) => esc(c.name)).join(', ')}</p>
        <div class="list">${items}</div>
      </main>`;
  }

  // Volgende vrije ID: voorvoegsel + (hoogste nummer + 1), vaste lengte
  function nextId(data, c) {
    let max = 0;
    for (const r of data.rows) {
      const m = new RegExp('^' + c.idPrefix + '(\\d+)$').exec(r.values[c.name] || '');
      if (m) max = Math.max(max, parseInt(m[1], 10));
    }
    return c.idPrefix + String(max + 1).padStart(c.idDigits, '0');
  }

  // ---------- formulier ----------
  function fieldHtml(col, v, date1904, autofocus) {
    const name = esc(col.name);
    const af = autofocus ? 'autofocus' : '';
    let input;
    if (isAudit(col)) {
      return `<div class="field"><span>${name}</span><div class="calc">${esc(display(col, v, date1904)) || '—'} <em>wordt automatisch ingevuld</em></div></div>`;
    }
    if (smallRange(col)) {
      const opts = [];
      for (let i = col.min; i <= col.max; i++) opts.push(i);
      return `<div class="field"><span>${name}</span><div class="chips nums">${opts.map((o) => `<label class="chip"><input type="radio" name="${name}" value="${o}" ${v === o ? 'checked' : ''}><span>${o}</span></label>`).join('')}
        <label class="chip clear"><input type="radio" name="${name}" value="" ${v === null || v === undefined || v === '' ? 'checked' : ''}><span>leeg</span></label></div></div>`;
    }
    switch (col.type) {
      case 'formula':
        return `<div class="field"><span>${name}</span><div class="calc">${esc(display({ type: 'number' }, v, date1904)) || '—'} <em>berekend in Excel</em></div></div>`;
      case 'date':
        input = `<input type="date" name="${name}" value="${typeof v === 'number' ? Fmt.isoDate(v, date1904) : ''}">`; break;
      case 'time':
        input = `<input type="time" name="${name}" value="${typeof v === 'number' ? Fmt.time(v) : ''}">`; break;
      case 'datetime':
        input = `<input type="datetime-local" name="${name}" value="${typeof v === 'number' ? Fmt.isoDatetime(v, date1904) : ''}">`; break;
      case 'number': {
        const hint = col.min != null || col.max != null ? `<small>${col.min != null ? Fmt.number(col.min) : '…'} – ${col.max != null ? Fmt.number(col.max) : '…'}</small>` : '';
        input = `<input type="text" inputmode="decimal" name="${name}" value="${typeof v === 'number' ? esc(String(v).replace('.', ',')) : esc(v)}" ${af}>${hint}`; break;
      }
      case 'bool':
        input = `<input type="checkbox" name="${name}" ${v ? 'checked' : ''}>`; break;
      case 'list':
        if (col.options.length <= 6) {
          input = `<div class="chips">${col.options.map((o) => `<label class="chip"><input type="radio" name="${name}" value="${esc(o)}" ${String(v) === o ? 'checked' : ''}><span>${esc(o)}</span></label>`).join('')}
            <label class="chip clear"><input type="radio" name="${name}" value="" ${v === null || v === '' ? 'checked' : ''}><span>leeg</span></label></div>`;
        } else {
          input = `<select name="${name}"><option value="">—</option>${col.options.map((o) => `<option ${String(v) === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`;
        }
        break;
      default:
        input = `<input type="text" name="${name}" value="${esc(v)}" ${col.maxLength ? `maxlength="${col.maxLength}"` : ''} ${af}>`;
    }
    return `<label class="field"><span>${name}</span>${input}</label>`;
  }

  function collect(form, columns, date1904) {
    const values = {};
    const errors = [];
    for (const col of columns) {
      if (col.type === 'formula' || isAudit(col)) continue;
      const els = form.elements[col.name];
      if (!els) continue;
      let raw;
      if (col.type === 'bool') raw = els.checked;
      else if (els instanceof RadioNodeList) raw = els.value;
      else raw = els.value;
      let v = raw;
      if (col.type === 'date') v = Fmt.fromIsoDate(raw, date1904);
      else if (col.type === 'time') v = Fmt.fromTime(raw);
      else if (col.type === 'datetime') v = Fmt.fromIsoDatetime(raw, date1904);
      else if (col.type === 'number') {
        v = Fmt.parseNumber(raw);
        if (Number.isNaN(v)) errors.push(col.name + ': geen geldig getal');
        else if (v !== null && ((col.min != null && v < col.min) || (col.max != null && v > col.max))) errors.push(col.name + ': buiten bereik');
        else if (v !== null && col.step === 1 && !Number.isInteger(v)) errors.push(col.name + ': moet een geheel getal zijn');
      } else if (col.type === 'list') {
        // getallen in keuzelijst als getal opslaan
        v = raw === '' ? null : (/^-?\d+([.,]\d+)?$/.test(raw) ? Fmt.parseNumber(raw) : raw);
      } else if (col.type !== 'bool') v = raw === '' ? null : raw;
      if (col.idPrefix && v && !(new RegExp('^' + col.idPrefix + '\\d{' + col.idDigits + '}$').test(v))) errors.push(col.name + ': verwacht ' + col.idPrefix + '0'.repeat(col.idDigits));
      values[col.name] = v;
    }
    return { values, errors };
  }

  async function formView(id, rowNum, opts = {}) {
    const data0 = await wb.readTable(id);
    const row = rowNum ? data0.rows.find((r) => r.row === rowNum) : null;
    const data = { ...data0, columns: data0.columns.map((c) => effCol(c, row)) };
    const values = row ? { ...row.values } : {};
    if (opts.prefill) Object.assign(values, opts.prefill);
    if (!row) {
      // Eerste datumkolom standaard op vandaag
      const dc = data.columns.find((c) => c.type === 'date');
      if (dc && values[dc.name] == null) values[dc.name] = Fmt.todaySerial(data.date1904);
      // Volgende vrije ID: voorvoegsel + (hoogste nummer + 1), vaste lengte
      for (const c of data.columns.filter((x) => x.idPrefix)) values[c.name] = nextId(data, c);
    }
    const firstEditable = data.columns.find((c) => c.type !== 'formula' && c.type !== 'date' && !isAudit(c) && !c.idPrefix && !(opts.prefill && c.name in opts.prefill));
    const title = opts.title || (row ? 'Rij bewerken' : 'Nieuwe rij');
    $app.innerHTML = header(title, opts.back === null ? null : (opts.back || 'table:' + id)) + `
      <main>
        ${opts.note ? `<p class="note">${esc(opts.note)}</p>` : ''}
        <form id="f" autocomplete="off">
          ${data.columns.map((c) => fieldHtml(c, values[c.name], data.date1904, c === firstEditable)).join('')}
          ${opts.extraHtml || ''}
          <div class="actions sticky">
            <button type="submit" class="btn primary big">Opslaan</button>
          </div>
        </form>
      </main>`;
    const form = document.getElementById('f');
    let busy = false;
    form.onsubmit = async (e) => {
      e.preventDefault();
      if (busy) return; // dubbel tikken op Opslaan voorkomen
      busy = true;
      const btn = form.querySelector('button[type=submit]');
      btn.disabled = true;
      try { await doSave(); } finally { busy = false; btn.disabled = false; }
    };
    const doSave = async () => {
      const { values: v, errors } = collect(form, data.columns, data.date1904);
      for (const c of data.columns.filter((x) => x.unique)) {
        if (v[c.name] === null || v[c.name] === undefined) continue;
        if (data.rows.some((r) => r !== row && r.values[c.name] === v[c.name])) errors.push(c.name + ': waarde bestaat al');
      }
      if (errors.length) { toast(errors.join(' · '), true); return; }
      const audit = data.columns.find(isAudit);
      if (audit && (!row || row.values[audit.name] === null)) v[audit.name] = Fmt.nowSerial(data.date1904);
      try {
        if (row) await wb.updateRow(id, row.row, v);
        else await wb.addRow(id, v);
        if (opts.extraSave) await opts.extraSave(form);
        await persist();
        toast('Opgeslagen');
        if (opts.afterSave) opts.afterSave(); else tableView(id);
      } catch (err) {
        console.error(err);
        toast(err.message, true);
      }
    };
  }

  async function checkin(o = {}) {
    if (!rec.checkinTable) rec.checkinTable = wb.findTable(M.checkin.tabel);
    const id = rec.checkinTable;
    const data = await wb.readTable(id);
    const dateCol = data.columns.find((c) => c.type === 'date');
    const today = Fmt.todaySerial(data.date1904);
    let existing = null;
    if (dateCol) existing = data.rows.find((r) => r.values[dateCol.name] === today);
    const prefill = dateCol && !existing ? { [dateCol.name]: today } : null;
    const habits = await habitSection(today);
    formView(id, existing ? existing.row : null, {
      extraHtml: habits ? habits.html : '',
      extraSave: habits ? habits.save : null,
      title: 'Check-in ' + Fmt.date(today, data.date1904),
      back: o.back === null ? null : 'home',
      prefill,
      note: existing ? 'Vandaag is al ingevuld; je past die rij aan.' : (dateCol ? null : 'Deze tabel heeft geen datumkolom; er wordt een nieuwe rij toegevoegd.'),
      afterSave: o.afterSave || home,
    });
  }

  // Gewoontes van vandaag als data (voor de kaarten-check-in)
  async function habitData(today) {
    const G = M.gewoontes;
    const gId = wb.findTable(G.tabel); const lId = wb.findTable(G.log);
    if (!gId || !lId) return null;
    const g = await wb.readTable(gId);
    const log = await wb.readTable(lId);
    const statusCol = log.columns.find((c) => c.name === G.logStatus);
    if (!statusCol || !statusCol.options) return null;
    const active = g.rows.filter((r) => !r.empty && r.values[G.actief] === G.actiefWaarde).map((h) => {
      const id = h.values[G.id];
      const ex = log.rows.find((r) => r.values[G.logDatum] === today && r.values[G.logId] === id);
      return { id, naam: h.values[G.naam] || id, cur: ex ? ex.values[G.logStatus] : null };
    });
    const save = async (hv) => {
      const fresh = await wb.readTable(lId);
      for (const h of active) {
        const val = hv[h.id];
        if (!val) continue;
        const ex = fresh.rows.find((r) => r.values[G.logDatum] === today && r.values[G.logId] === h.id);
        if (ex) { if (ex.values[G.logStatus] !== val) await wb.updateRow(lId, ex.row, { [G.logStatus]: val }); }
        else await wb.addRow(lId, { [G.logDatum]: today, [G.logId]: h.id, [G.logStatus]: val });
      }
    };
    return { active, options: statusCol.options, save };
  }

  let cockpitCtl = null;
  function cockpit() {
    if (!cockpitCtl) {
      cockpitCtl = window.LTCockpit({
        app: $app, esc, toast, getWb: () => wb, rec: () => rec, persist, exportFile, pickFile, smallRange, isAudit, habitData,
        tablesList: () => tablesList(),
        formView: (id, row, o) => formView(id, row, { ...o, afterSave: home }),
      });
    }
    return cockpitCtl;
  }

  // Gewoontes van vandaag: één rij per actieve gewoonte in de gewoonte-log
  async function habitSection(today) {
    const G = M.gewoontes;
    const gId = wb.findTable(G.tabel); const lId = wb.findTable(G.log);
    if (!gId || !lId) return null;
    const g = await wb.readTable(gId);
    const log = await wb.readTable(lId);
    const statusCol = log.columns.find((c) => c.name === G.logStatus);
    if (!statusCol || !statusCol.options) return null;
    const active = g.rows.filter((r) => !r.empty && r.values[G.actief] === G.actiefWaarde);
    if (!active.length) return null;
    const html = `<h2 class="sect">Gewoontes</h2>` + active.map((h) => {
      const hid = h.values[G.id];
      const ex = log.rows.find((r) => r.values[G.logDatum] === today && r.values[G.logId] === hid);
      const cur = ex ? ex.values[G.logStatus] : null;
      return `<div class="field"><span>${esc(h.values[G.naam] || hid)}</span><div class="chips">${statusCol.options.map((o) => `<label class="chip"><input type="radio" name="gw__${esc(hid)}" value="${esc(o)}" ${cur === o ? 'checked' : ''}><span>${esc(o)}</span></label>`).join('')}</div></div>`;
    }).join('');
    const save = async (form) => {
      const fresh = await wb.readTable(lId);
      for (const h of active) {
        const hid = h.values[G.id];
        const el = form.elements['gw__' + hid];
        const val = el ? el.value : '';
        if (!val) continue;
        const ex = fresh.rows.find((r) => r.values[G.logDatum] === today && r.values[G.logId] === hid);
        if (ex) { if (ex.values[G.logStatus] !== val) await wb.updateRow(lId, ex.row, { [G.logStatus]: val }); }
        else await wb.addRow(lId, { [G.logDatum]: today, [G.logId]: hid, [G.logStatus]: val });
      }
    };
    return { html, save };
  }

  let intakeCtl = null;
  function intake() {
    if (!intakeCtl) {
      intakeCtl = window.LTIntake({
        app: $app, esc, toast, fieldHtml, collect, nextId,
        getWb: () => wb, rec: () => rec, persist, exportFile, home,
        checkin: () => (wb.findTable(M.checkin.tabel) ? cockpit().checkin() : checkin()),
        saveRec: () => LTStore.set(KEY, rec),
      });
    }
    return intakeCtl;
  }

  async function startIntake() {
    try {
      const res = await fetch('templates/lifetracker_leeg.xlsx');
      if (!res.ok) throw new Error('sjabloon niet gevonden');
      const bytes = await res.arrayBuffer();
      wb = await Workbook.open(bytes);
      await wb.setCell('dashboard', 'W3', null); // peildatum leeg = vandaag
      rec = { name: 'lifetracker.xlsx', bytes, updated: Date.now(), dirty: true, checkinTable: null, intakeStep: 0 };
      await persist();
      intake().go(0);
    } catch (e) {
      console.error(e);
      toast('Intake kon niet starten: ' + e.message, true);
    }
  }

  // ---------- navigatie ----------
  $app.addEventListener('click', (e) => {
    if (e.target.closest('[data-intake]') && $app.onclickIntake) { $app.onclickIntake(e); return; }
    if (e.target.closest('[data-ck]') && cockpitCtl) { cockpitCtl.onClick(e); return; }
    const b = e.target.closest('[data-act]');
    if (!b || b.disabled) return;
    const act = b.dataset.act;
    if (act === 'pick') pickFile();
    else if (act === 'home') home();
    else if (act === 'tables') tablesList();
    else if (act === 'export') exportFile();
    else if (act === 'checkin') checkin();
    else if (act === 'intake') startIntake();
    else if (act === 'table') tableView(b.dataset.id);
    else if (act === 'new') formView(b.dataset.id, null);
    else if (act === 'edit') formView(b.dataset.id, parseInt(b.dataset.row, 10));
    else if (act.startsWith('table:')) tableView(act.slice(6));
  });

  // ---------- start ----------
  (async function start() {
    try {
      rec = await LTStore.get(KEY);
      if (rec && rec.bytes) {
        wb = await Workbook.open(rec.bytes);
        const warn = await schemaWarning(wb);
        if (warn) toast(warn, true);
      }
    } catch (e) {
      console.error(e);
      toast('Opgeslagen bestand kon niet worden geladen: ' + e.message, true);
      rec = null; wb = null;
    }
    home();
  })();

  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).catch(() => {});
    // nieuwe versie actief geworden: één keer herladen
    let herladen = false;
    navigator.serviceWorker.addEventListener('controllerchange', () => { if (!herladen && navigator.serviceWorker.controller) { herladen = true; location.reload(); } });
  }
})();
