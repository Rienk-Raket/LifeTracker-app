/* Lifetracker – intake bij eerste gebruik zonder gevuld Excel-bestand.
 * Start vanuit het lege sjabloon (fase 2-bouwscript, zonder voorbeelddata) en vult
 * dezelfde tabellen en kolommen. Vragen volgen de open vragen uit kennisdocument hoofdstuk 15.
 */
(function () {
  'use strict';
  const { Fmt } = window.LT;

  const STAPPEN = ['Over jou', 'Pijlers', 'Leefstijl', 'Geld', 'Gewoontes', 'Eerste check-in'];

  window.LTIntake = function (ctx) {
    // ctx: { app, esc, toast, header, fieldHtml, collect, nextId, getWb, persist, checkin, exportFile, home, rec, saveRec }
    const { app, esc, toast, fieldHtml, collect } = ctx;
    const wb = () => ctx.getWb();

    function shell(stap, body, opts = {}) {
      const pct = Math.round(((stap) / STAPPEN.length) * 100);
      app.innerHTML = `
        <header class="bar">${stap > 0 ? '<button class="back" data-intake="terug" aria-label="Terug">‹</button>' : '<span class="spacer"></span>'}
          <h1>${esc(STAPPEN[stap])}</h1><span class="muted small step">${stap + 1}/${STAPPEN.length}</span></header>
        <div class="progress"><div data-w="${pct}"></div></div>
        <main>${body}
          ${opts.noNext ? '' : `<div class="actions sticky"><button class="btn primary big" data-intake="volgende">${opts.nextLabel || 'Volgende'}</button></div>`}
        </main>`;
      // inline-stijlen mogen niet (CSP); via CSSOM zetten
      requestAnimationFrame(() => {
        app.querySelectorAll('[data-w]').forEach((el) => { el.style.width = el.dataset.w + '%'; });
      });
    }
    function applyColors() {
      app.querySelectorAll('[data-pk]').forEach((el) => el.style.setProperty('--pk', el.dataset.pk));
    }

    // ---------- helpers voor schrijven ----------
    async function rowsBy(tableName, keyCol) {
      const id = wb().findTable(tableName);
      const d = await wb().readTable(id);
      const map = {};
      for (const r of d.rows) if (!r.empty) map[r.values[keyCol]] = r;
      return { id, d, map };
    }
    async function setInstelling(key, value) {
      const { id, map } = await rowsBy('tbl_instelling', 'sleutel');
      if (!map[key]) return;
      const upd = { waarde: value };
      // eigen waarde ingevuld: markering VOORBEELD uit de toelichting halen
      const t = String(map[key].values.toelichting || '');
      if (value !== null && /VOORBEELD/.test(t)) upd.toelichting = t.replace(/\s*VOORBEELD(\s*\([^)]*\))?[.:]?(\s*pas aan\.)?\s*/i, ' ').trim() || null;
      await wb().updateRow(id, map[key].row, upd);
    }
    async function setIndicatorActief(indId, actief) {
      const { id, map } = await rowsBy('tbl_indicator', 'indicator_id');
      if (!map[indId]) return;
      await wb().updateRow(id, map[indId].row, { actief });
    }
    async function instelling(key) {
      const { map } = await rowsBy('tbl_instelling', 'sleutel');
      return map[key] ? map[key].values.waarde : null;
    }
    async function indicatorActief(indId) {
      const { map } = await rowsBy('tbl_indicator', 'indicator_id');
      return map[indId] ? map[indId].values.actief : null;
    }
    const chips = (name, opts, cur) => `<div class="chips">${opts.map((o) => {
      const [v, l] = Array.isArray(o) ? o : [o, o];
      return `<label class="chip"><input type="radio" name="${esc(name)}" value="${esc(v)}" ${String(cur) === String(v) ? 'checked' : ''}><span>${esc(l)}</span></label>`;
    }).join('')}</div>`;
    const radio = (form, name) => { const el = form.elements[name]; return el ? el.value : ''; };
    const isVoorbeeld = (r) => /VOORBEELD/.test(String(r.values.toelichting || ''));

    // ---------- stap 1: over jou (open vraag 2) ----------
    async function stap1() {
      const { map } = await rowsBy('tbl_instelling', 'sleutel');
      const val = (k) => (map[k] && !isVoorbeeld(map[k]) ? map[k].values.waarde : null);
      const geslachten = await wb().namedList('lst_referentie_geslacht');
      const start = val('startdatum_logboek') ?? Fmt.todaySerial(false);
      shell(0, `
        <p class="lead left">Een paar vragen om je logboek in te richten. Alles blijft op deze iPhone, in je eigen Excel-bestand.</p>
        <form id="f" autocomplete="off">
          <label class="field"><span>startdatum_logboek</span><input type="date" name="startdatum_logboek" value="${Fmt.isoDate(start)}"><small>De eerste 4 weken zijn je nulmeting.</small></label>
          <label class="field"><span>lengte_cm</span><input type="text" inputmode="numeric" name="lengte_cm" value="${esc(val('lengte_cm') ?? '')}" placeholder="bijv. 178"><small>Nodig voor BMI.</small></label>
          <label class="field"><span>geboortejaar</span><input type="text" inputmode="numeric" name="geboortejaar" value="${esc(val('geboortejaar') ?? '')}" placeholder="bijv. 1994"></label>
          <div class="field"><span>referentie_geslacht</span>${chips('referentie_geslacht', geslachten, val('referentie_geslacht'))}
            <small>Bepaalt de grenzen voor middelomtrek en zwaar drinken (Trimbos: 6 glazen man, 4 vrouw).</small></div>
        </form>`);
      return async () => {
        const f = document.getElementById('f');
        const lengte = Fmt.parseNumber(f.elements.lengte_cm.value);
        const jaar = Fmt.parseNumber(f.elements.geboortejaar.value);
        const g = radio(f, 'referentie_geslacht');
        const nu = new Date().getFullYear();
        if (lengte !== null && (Number.isNaN(lengte) || lengte < 100 || lengte > 250)) return 'lengte_cm: tussen 100 en 250';
        if (jaar !== null && (Number.isNaN(jaar) || jaar < nu - 110 || jaar > nu - 10)) return 'geboortejaar klopt niet';
        await setInstelling('startdatum_logboek', Fmt.fromIsoDate(f.elements.startdatum_logboek.value) ?? Fmt.todaySerial(false));
        await setInstelling('lengte_cm', lengte);
        await setInstelling('geboortejaar', jaar);
        if (g) {
          await setInstelling('referentie_geslacht', g);
          await setInstelling('zwaar_drinken_glazen', g === 'vrouw' ? 4 : 6);
        } else await setInstelling('referentie_geslacht', null);
        return null;
      };
    }

    // ---------- stap 2: pijlers en weging (open vraag 1) ----------
    async function stap2() {
      const { d } = await rowsBy('tbl_pijler', 'pijler_id');
      const rows = d.rows.filter((r) => !r.empty);
      shell(1, `
        <p class="lead left">Het systeem meet zes pijlers met gelijke weging. Zet een pijler uit als je hem niet wilt meten, of geef hem meer gewicht.</p>
        <form id="f">${rows.map((r) => `
          <div class="card pijler" data-pk="${esc(r.values.kleur_hex || '#4f8cff')}">
            <div class="pk-head"><b>${esc(r.values.naam)}</b>
              <label class="switch"><input type="checkbox" name="actief__${esc(r.values.pijler_id)}" ${r.values.actief !== 'nee' ? 'checked' : ''}><span></span></label></div>
            <div class="field"><span>gewicht</span>${chips('gewicht__' + r.values.pijler_id, [[0.5, '0,5'], [1, '1'], [1.5, '1,5'], [2, '2']], r.values.gewicht ?? 1)}</div>
          </div>`).join('')}
        </form>`);
      applyColors();
      return async () => {
        const f = document.getElementById('f');
        for (const r of rows) {
          const pid = r.values.pijler_id;
          const g = Fmt.parseNumber(radio(f, 'gewicht__' + pid));
          await wb().updateRow(d.id, r.row, { actief: f.elements['actief__' + pid].checked ? 'ja' : 'nee', gewicht: g ?? 1 });
        }
        if (!rows.some((r) => f.elements['actief__' + r.values.pijler_id].checked)) return 'Laat minstens één pijler aan.';
        return null;
      };
    }

    // ---------- stap 3: leefstijl (open vragen 3, 5, 9) ----------
    async function stap3() {
      const rook = await indicatorActief('fys_sigaretten');
      const werk = await indicatorActief('ont_werk_voldoening');
      const jrn = await indicatorActief('men_reflectie_dagen_pct');
      shell(2, `
        <form id="f">
          <div class="field"><span>Rook of vape je?</span>${chips('rookt', [['ja', 'Ja'], ['nee', 'Nee']], rook === 'ja' ? 'ja' : 'nee')}
            <small>Ja zet de indicator fys_sigaretten aan. Hulp bij stoppen: huisarts of de Stoplijn van Trimbos.</small></div>
          <div class="field"><span>Werk of studeer je?</span>${chips('werk', [['ja', 'Ja'], ['nee', 'Geen van beide']], werk === 'nee' ? 'nee' : 'ja')}
            <small>Nee zet werk_voldoening en UWES-3 uit.</small></div>
          <div class="field"><span>Wil je dankbaarheid en leerpunten in de app bijhouden?</span>${chips('journal', [['ja', 'Ja'], ['nee', 'Liever op papier']], jrn === 'nee' ? 'nee' : 'ja')}
            <small>Nee zet de indicator men_reflectie_dagen_pct uit.</small></div>
        </form>`);
      return async () => {
        const f = document.getElementById('f');
        await setIndicatorActief('fys_sigaretten', radio(f, 'rookt') === 'ja' ? 'ja' : 'nee');
        const w = radio(f, 'werk') === 'nee' ? 'nee' : 'ja';
        await setIndicatorActief('ont_werk_voldoening', w);
        await setIndicatorActief('ont_uwes3', w);
        await setIndicatorActief('men_reflectie_dagen_pct', radio(f, 'journal') === 'nee' ? 'nee' : 'ja');
        return null;
      };
    }

    // ---------- lijststap: rijen toevoegen aan een tabel ----------
    async function listBlock(tableName, cols, label, defaults) {
      const id = wb().findTable(tableName);
      const d = await wb().readTable(id);
      const rows = d.rows.filter((r) => !r.empty);
      const columns = d.columns.filter((c) => cols.includes(c.name));
      const html = `
        <section class="card">
          <h2 class="sect first">${esc(label)}</h2>
          <div class="list mini">${rows.map((r) => `<div class="row-item static"><b>${esc(r.values[cols[0]])}</b><span class="muted">${cols.slice(1).map((c) => esc(r.values[c] ?? '')).filter(Boolean).join(' · ')}</span></div>`).join('') || '<p class="muted small">Nog niets toegevoegd.</p>'}</div>
          <div class="subform" data-table="${esc(tableName)}">${columns.map((c) => fieldHtml(c, null, d.date1904, false)).join('')}
            <button type="button" class="btn" data-intake="add" data-table="${esc(tableName)}">＋ Toevoegen</button></div>
        </section>`;
      const add = async (container) => {
        const fake = { elements: {} };
        for (const c of columns) {
          const els = container.querySelectorAll(`[name="${CSS.escape(c.name)}"]`);
          if (!els.length) continue;
          if (els[0].type === 'radio') { const chk = [...els].find((e) => e.checked); fake.elements[c.name] = { value: chk ? chk.value : '' }; }
          else fake.elements[c.name] = els[0];
        }
        const { values, errors } = collect(fake, columns, d.date1904);
        if (values[cols[0]] === null || values[cols[0]] === undefined || values[cols[0]] === '') errors.push(cols[0] + ' is verplicht');
        if (errors.length) return errors.join(' · ');
        const extra = defaults ? defaults(values, d) : {};
        for (const c of d.columns.filter((x) => x.idPrefix)) if (!extra[c.name]) extra[c.name] = ctx.nextId(d, c);
        await wb().addRow(id, { ...extra, ...values });
        return null;
      };
      return { html, add };
    }

    // ---------- stap 4: geld (open vraag 8) ----------
    async function stap4() {
      const buf = await instelling('buffer_doel_eur');
      const { map } = await rowsBy('tbl_instelling', 'sleutel');
      const bufVal = map.buffer_doel_eur && !isVoorbeeld(map.buffer_doel_eur) ? buf : null;
      const rek = await listBlock('tbl_rekening', ['naam', 'type', 'telt_als_buffer'], 'Rekeningen', (v, d) => {
        const type = v.type || 'betaal';
        const n = d.rows.filter((r) => String(r.values.rekening_id || '').startsWith(type + '_')).length + 1;
        return { rekening_id: type + '_' + n, actief: 'ja' };
      });
      const spd = await listBlock('tbl_spaardoel', ['naam', 'doelbedrag', 'doeldatum'], 'Spaardoelen (optioneel)', () => ({ startdatum: Fmt.todaySerial(false), status: 'actief' }));
      shell(3, `
        <form id="f" autocomplete="off">
          <label class="field"><span>buffer_doel_eur</span><input type="text" inputmode="decimal" name="buffer_doel_eur" value="${bufVal != null ? esc(String(bufVal).replace('.', ',')) : ''}" placeholder="bijv. 6000">
            <small>Weet je het niet? Laat leeg en bereken het later met de Bufferberekenaar van het Nibud. Dit is geen financieel advies.</small></label>
        </form>
        ${rek.html}${spd.html}`);
      handlers.add = { tbl_rekening: rek.add, tbl_spaardoel: spd.add };
      return async () => {
        const v = Fmt.parseNumber(document.getElementById('f').elements.buffer_doel_eur.value);
        if (Number.isNaN(v) || (v !== null && v < 0)) return 'buffer_doel_eur: geen geldig bedrag';
        await setInstelling('buffer_doel_eur', v);
        return null;
      };
    }

    // ---------- stap 5: gewoontes (dagelijks in de check-in) ----------
    async function stap5() {
      const gw = await listBlock('tbl_gewoonte', ['naam', 'pijler_id', 'soort', 'doel_per_week'], 'Gewoontes', () => ({ startdatum: Fmt.todaySerial(false), actief: 'ja' }));
      shell(4, `<p class="lead left">Gewoontes komen elke dag terug in je check-in. Begin klein: twee of drie is genoeg.</p>${gw.html}`);
      handlers.add = { tbl_gewoonte: gw.add };
      return async () => null;
    }

    // ---------- stap 6: eerste check-in ----------
    function stap6() {
      shell(5, `
        <div class="center-card">
          <div class="big-emoji">✅</div>
          <h2>Klaar om te beginnen</h2>
          <p class="muted">Doe nu je eerste check-in. Daarna exporteer je het bestand naar Bestanden; dat is je back-up en opent in Excel met je dashboard.</p>
        </div>`, { nextLabel: 'Start eerste check-in' });
      return async () => { await finish(); return 'STOP'; };
    }

    async function finish() {
      ctx.rec().intakeStep = null;
      await ctx.persist();
      ctx.checkin({ afterSave: done, back: null });
    }

    function done() {
      app.innerHTML = `
        <header class="bar"><span class="spacer"></span><h1>Intake klaar</h1><span class="spacer"></span></header>
        <main class="center">
          <div class="big-emoji">🎉</div>
          <p class="lead">Je logboek is ingericht en je eerste check-in staat erin.</p>
          <button class="btn primary big" data-intake="export">⬇️ Exporteer naar Bestanden</button>
          <button class="btn ghost" data-intake="home">Naar start</button>
        </main>`;
    }

    // ---------- besturing ----------
    const steps = [stap1, stap2, stap3, stap4, stap5, stap6];
    const handlers = { submit: null, add: {} };
    let busy = false;

    async function go(i) {
      ctx.rec().intakeStep = i;
      await ctx.saveRec();
      handlers.add = {};
      handlers.submit = await steps[i]();
      handlers.i = i;
      window.scrollTo(0, 0);
    }

    app.onclickIntake = async (e) => {
      const b = e.target.closest('[data-intake]');
      if (!b || busy) return false;
      const act = b.dataset.intake;
      busy = true;
      try {
        if (act === 'volgende') {
          const err = await handlers.submit();
          if (err === 'STOP') return true;
          if (err) { toast(err, true); return true; }
          await ctx.persist();
          await go(handlers.i + 1);
        } else if (act === 'terug') {
          await go(Math.max(0, handlers.i - 1));
        } else if (act === 'add') {
          // eerst de rest van de stap bewaren, anders gaat ingevulde invoer verloren
          const pre = await handlers.submit();
          if (pre && pre !== 'STOP') { toast(pre, true); return true; }
          const fn = handlers.add[b.dataset.table];
          const err = fn ? await fn(b.closest('.subform')) : null;
          if (err) { toast(err, true); return true; }
          await ctx.persist();
          toast('Toegevoegd');
          await go(handlers.i);
        } else if (act === 'export') ctx.exportFile();
        else if (act === 'home') ctx.home();
      } catch (err) {
        console.error(err);
        toast(err.message, true);
      } finally { busy = false; }
      return true;
    };

    return { go };
  };
})();
