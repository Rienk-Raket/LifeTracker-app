/* Lifetracker – cockpit (startscherm met pijlerringen), check-in als kaarten en afronding.
 * Scores komen uit js/score.js (zelfde model als het Excel-dashboard).
 */
(function () {
  'use strict';
  const { Fmt } = window.LT;
  const M = window.LT_MODEL;
  const DAGEN = ['zondag', 'maandag', 'dinsdag', 'woensdag', 'donderdag', 'vrijdag', 'zaterdag'];
  const MAANDEN = ['januari', 'februari', 'maart', 'april', 'mei', 'juni', 'juli', 'augustus', 'september', 'oktober', 'november', 'december'];
  const isNum = (v) => typeof v === 'number' && Number.isFinite(v);
  const rnd = (v) => (isNum(v) ? Math.round(v) : '–');
  const reduceMotion = () => window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;

  // Schermwissel met View Transitions (iOS 18+); anders direct
  async function transition(fn) {
    if (document.startViewTransition && !reduceMotion()) {
      const vt = document.startViewTransition(fn);
      try { await vt.updateCallbackDone; } catch (e) { /* render zelf faalde */ }
      return;
    }
    fn();
  }

  window.LTCockpit = function (ctx) {
    // ctx: { app, esc, toast, getWb, rec, persist, exportFile, tablesList, formView, pickFile, smallRange, isAudit }
    const { app, esc, toast } = ctx;
    const wb = () => ctx.getWb();

    // ---------- ringen ----------
    function ringsSvg(pijlers, size, opts = {}) {
      const ids = Object.keys(pijlers);
      const stroke = size > 200 ? 10 : 8, gap = size > 200 ? 13 : 10;
      let h = `<svg class="rings" width="${size}" height="${size}" viewBox="0 0 ${size} ${size}" aria-hidden="true">`;
      ids.forEach((pid, i) => {
        const p = pijlers[pid];
        const r = size / 2 - stroke / 2 - 2 - i * gap;
        if (r < stroke * 2) return;
        const C = 2 * Math.PI * r;
        // niet geldig (dekking < 60%): voorlopige score half doorzichtig tonen
        const prov = !isNum(p.toon) && isNum(p.score);
        const sv = isNum(p.toon) ? p.toon : prov ? p.score : 0;
        const v = Math.max(0, Math.min(100, sv)) / 100;
        const from = opts.from && isNum(opts.from[pid]) ? Math.max(0, Math.min(100, opts.from[pid])) / 100 : 0;
        h += `<circle cx="${size / 2}" cy="${size / 2}" r="${r}" fill="none" stroke="currentColor" stroke-opacity=".13" stroke-width="${stroke}" data-c="${esc(p.kleur_hex || '#888')}"/>`;
        h += `<circle class="arc" cx="${size / 2}" cy="${size / 2}" r="${r}" fill="none" stroke-width="${stroke}" stroke-linecap="round"
          data-c="${esc(p.kleur_hex || '#888')}" data-prov="${prov ? 1 : 0}" data-len="${C}" data-v="${v}" data-from="${from}" transform="rotate(-90 ${size / 2} ${size / 2})"/>`;
      });
      return h + '</svg>';
    }
    // kleuren en animatie via CSSOM (CSP staat geen inline style toe)
    function animateRings(root) {
      root.querySelectorAll('svg.rings circle').forEach((c) => {
        const col = c.dataset.c; c.style.color = col; c.style.stroke = col;
        if (!c.classList.contains('arc')) return;
        const len = +c.dataset.len, v = +c.dataset.v, from = +c.dataset.from;
        c.style.strokeDasharray = `${len} ${len}`;
        c.style.strokeDashoffset = String(len * (1 - from));
        c.style.filter = c.dataset.prov === '1' ? 'none' : `drop-shadow(0 0 5px ${col})`;
        if (c.dataset.prov === '1') c.style.opacity = '.4';
        if (reduceMotion()) { c.style.strokeDashoffset = String(len * (1 - v)); return; }
        requestAnimationFrame(() => requestAnimationFrame(() => {
          c.style.transition = 'stroke-dashoffset 1.2s cubic-bezier(.2,.8,.2,1)';
          c.style.strokeDashoffset = String(len * (1 - v));
        }));
      });
      root.querySelectorAll('[data-dot]').forEach((el) => { el.style.background = el.dataset.dot; });
      root.querySelectorAll('[data-w]').forEach((el) => { el.style.width = el.dataset.w + '%'; });
    }
    function countUp(el, to) {
      if (!el || !isNum(to) || reduceMotion()) return;
      const t0 = performance.now(), dur = 900;
      const step = (t) => { const k = Math.min(1, (t - t0) / dur); el.textContent = Math.round(to * (1 - Math.pow(1 - k, 3))); if (k < 1) requestAnimationFrame(step); };
      requestAnimationFrame(step);
    }

    // ---------- gegevens ----------
    async function dagLog() {
      const id = wb().findTable(M.checkin.tabel);
      return id ? wb().readTable(id) : null;
    }
    function streak(rows, today) {
      const set = new Set(rows.filter((r) => !r.empty && isNum(r.values.datum)).map((r) => Math.floor(r.values.datum)));
      let d = set.has(today) ? today : today - 1, n = 0;
      while (set.has(d)) { n++; d--; }
      return { n, vandaag: set.has(today) };
    }
    function groet() {
      const h = new Date().getHours();
      return h < 6 ? 'Goedenacht' : h < 12 ? 'Goedemorgen' : h < 18 ? 'Goedemiddag' : 'Goedenavond';
    }

    // ---------- 1. cockpit ----------
    async function cockpit() {
      const today = Fmt.todaySerial(false);
      const [sc, dl] = await Promise.all([LTScore.bereken(wb(), today), dagLog()]);
      const st = dl ? streak(dl.rows, today) : { n: 0, vandaag: false };
      const nu = sc.nu, delta = isNum(nu.totaal_toon) && isNum(sc.vorige.totaal_toon) ? nu.totaal_toon - sc.vorige.totaal_toon : null;
      const d = new Date();
      const nVragen = dl ? checkinCols(dl).length : 0;
      const quick = [['tbl_activiteit', '🏃', 'Activiteit'], ['tbl_transactie', '💶', 'Transactie'], ['tbl_journal', '✍️', 'Journal']]
        .filter(([t]) => wb().findTable(t));
      const pij = Object.entries(nu.pijlers);
      await transition(() => {
        app.innerHTML = `
        <div class="ck">
          <div class="ck-glow"></div>
          <header class="ck-head">
            <div class="h-date">${DAGEN[d.getDay()]} ${d.getDate()} ${MAANDEN[d.getMonth()]} · ${esc(nu.week_id.replace('-W', ' week '))}</div>
            <div class="h-title">${groet()}</div>
            ${ctx.rec().dirty ? '<button class="dirty" data-ck="export" aria-label="Niet geëxporteerd">● niet geëxporteerd</button>' : ''}
          </header>
          <section class="ck-rings" data-ck="uitleg">
            ${ringsSvg(nu.pijlers, 230)}
            <div class="ck-center"><b id="ck-tot">${rnd(nu.totaal_toon)}</b><span>totaal</span>
              ${delta !== null ? `<span class="${delta >= 0 ? 'up' : 'dn'}">${delta >= 0 ? '▲' : '▼'} ${Math.abs(Math.round(delta))}</span>` : ''}</div>
          </section>
          ${sc.nulmeting ? '<p class="ck-note">Nulmeting: de eerste 4 weken zijn je basislijn.</p>' : (!isNum(nu.totaal_toon) ? '<p class="ck-note">Totaalscore verschijnt zodra 4 pijlers genoeg data hebben deze week.</p>' : '')}
          <div class="ck-legend">${pij.map(([pid, p]) => `
            <button class="leg" data-ck="pijler" data-id="${esc(pid)}"><span><i data-dot="${esc(p.kleur_hex || '#888')}"></i>${esc(p.naam || pid)}</span>
              ${isNum(p.toon) ? `<b class="k-${p.kleur}">${rnd(p.toon)}</b>` : isNum(p.score) ? `<b class="prov">${rnd(p.score)}<em>voorlopig</em></b>` : '<b class="k-grijs">–</b>'}<small>${isNum(p.dekking) ? Math.round(p.dekking * 100) + '% data' : ''}</small></button>`).join('')}
          </div>
          <button class="ck-cta ${st.vandaag ? 'done' : ''}" data-ck="checkin">
            <div><b>${st.vandaag ? 'Check-in aanpassen' : 'Check-in vandaag'}</b><small>${st.vandaag ? 'vandaag al ingevuld ✓' : nVragen + ' kaarten · onder een minuut'}</small></div><span class="go">→</span></button>
          <div class="ck-quick">
            ${quick.map(([t, ic, l]) => `<button class="q" data-ck="nieuw" data-t="${t}"><div>${ic}</div>${l}</button>`).join('')}
            <div class="q streak"><div>🔥</div>${st.n} ${st.n === 1 ? 'dag' : 'dagen'}</div>
          </div>
        </div>
        ${tabbar('cockpit')}`;
        animateRings(app);
        countUp(document.getElementById('ck-tot'), nu.totaal_toon);
      });
      state.lastScore = sc;
    }

    function tabbar(on) {
      return `<nav class="tabbar">
        <button data-ck="home" class="${on === 'cockpit' ? 'on' : ''}"><span>◎</span>Cockpit</button>
        <button data-ck="tabellen" class="${on === 'tabellen' ? 'on' : ''}"><span>☰</span>Tabellen</button>
        <button data-ck="export"><span>⇪</span>Export</button>
        <button data-ck="bestand"><span>⋯</span>Bestand</button></nav>`;
    }

    // Pijlerdetail als sheet
    function pijlerSheet(pid) {
      const sc = state.lastScore; if (!sc) return;
      const p = sc.nu.pijlers[pid];
      const inds = Object.entries(sc.nu.indicatoren).filter(([, i]) => i.pijler === pid && i.O > 0);
      const IND = {}; // namen
      const sheet = document.createElement('div');
      sheet.className = 'sheet-wrap';
      sheet.innerHTML = `<div class="sheet" role="dialog" aria-label="${esc(p.naam)}">
        <div class="grab"></div>
        <h2><i data-dot="${esc(p.kleur_hex)}"></i>${esc(p.naam)} <b class="k-${p.kleur}">${rnd(p.toon)}</b></h2>
        <p class="muted small">Week ${esc(sc.nu.week_id)} · dekking ${Math.round((p.dekking || 0) * 100)}% ${p.geldig ? '' : '(onder 60%: telt nog niet mee)'}</p>
        <div class="ind-list">${inds.map(([id, i]) => `
          <div class="ind"><span>${esc(i.naam || id)}</span><span class="muted">${isNum(i.waarde) ? Fmt.number(Math.round(i.waarde * 10) / 10) : '–'}</span>
            <span class="bar"><span class="k-bg-${i.kleur}" data-w="${isNum(i.score) ? Math.round(i.score) : 0}"></span></span><b class="k-${i.kleur}">${rnd(i.score)}</b></div>`).join('')}</div>
        <button class="btn" data-ck="sluit">Sluiten</button></div>`;
      document.body.appendChild(sheet);
      animateRings(sheet);
      requestAnimationFrame(() => sheet.classList.add('open'));
      sheet.addEventListener('click', (e) => {
        if (e.target === sheet || e.target.closest('[data-ck=sluit]')) { sheet.classList.remove('open'); setTimeout(() => sheet.remove(), 300); }
      });
      void IND;
    }

    // ---------- 2. check-in als kaarten ----------
    const LABELS = { opstaantijd: 'Hoe laat stond ik op?', notitie: 'Notitie bij vandaag', datum: 'Datum' };
    function checkinCols(dl) {
      const inactive = state.inactiveCols || new Set();
      return dl.columns.filter((c) => c.type !== 'formula' && !ctx.isAudit(c) && c.type !== 'date' && !inactive.has(c.name));
    }

    async function prepCheckin() {
      // vragen en pijler per kolom uit tbl_indicator (bron_tabel = check-in-tabel)
      const iid = wb().findTable('tbl_indicator');
      const q = {}; const inactive = new Set();
      if (iid) {
        const ind = await wb().readTable(iid);
        for (const r of ind.rows) {
          const v = r.values;
          if (v.bron_tabel !== M.checkin.tabel || !v.bron_kolom) continue;
          if (!q[v.bron_kolom]) q[v.bron_kolom] = { vraag: v.vraag, pijler: v.pijler_id, eenheid: v.eenheid };
          if (v.actief === 'nee') inactive.add(v.bron_kolom);
        }
      }
      state.vragen = q; state.inactiveCols = inactive;
      const pid = wb().findTable('tbl_pijler');
      state.pkleur = {};
      if (pid) for (const r of (await wb().readTable(pid)).rows) if (!r.empty) state.pkleur[r.values.pijler_id] = r.values.kleur_hex;
    }

    async function checkin() {
      await prepCheckin();
      const dl = await dagLog();
      const today = Fmt.todaySerial(false);
      const bestaand = dl.rows.find((r) => r.values.datum === today) || null;
      const gisteren = dl.rows.find((r) => r.values.datum === today - 1) || null;
      const cols = checkinCols(dl);
      const habits = await ctx.habitData(today);
      const cards = cols.map((c) => ({ kind: 'veld', col: c }));
      if (habits && habits.active.length) cards.push({ kind: 'gewoontes' });
      const vals = {};
      for (const c of cols) vals[c.name] = bestaand ? bestaand.values[c.name] : null;
      const hv = {}; if (habits) for (const h of habits.active) hv[h.id] = h.cur;
      state.ci = { dl, today, bestaand, gisteren, cols, cards, vals, hv, habits, i: 0, t0: Date.now(), before: state.lastScore };
      await renderShell();
      showCard(0, 0);
    }

    async function renderShell() {
      const ci = state.ci;
      await transition(() => {
        app.innerHTML = `
        <div class="ci">
          <header class="ci-top"><button class="x" data-ck="stop" aria-label="Stoppen">✕</button>
            <div class="muted small" id="ci-count"></div><span class="x ghost"></span></header>
          <div class="ci-dots">${ci.cards.map(() => '<i></i>').join('')}</div>
          ${ci.bestaand ? '<p class="ci-note">Vandaag is al ingevuld; je past die rij aan.</p>' : ''}
          <div class="ci-stack" id="stack"><div class="card-bg b2"></div><div class="card-bg b1"></div></div>
          <div class="ci-bottom">
            <button class="btn" data-ck="gisteren" id="btn-gis">↩︎ Zelfde als gisteren</button>
            <button class="btn p" data-ck="volgende" id="btn-next">Volgende →</button>
          </div>
        </div>`;
      });
      clearInterval(state.timer);
      state.timer = setInterval(() => {
        const el = document.getElementById('ci-count');
        if (!el || !state.ci) { clearInterval(state.timer); return; }
        el.textContent = `${state.ci.i + 1} van ${state.ci.cards.length} · ${Math.round((Date.now() - state.ci.t0) / 1000)} s`;
      }, 250);
    }

    function cardHtml(card) {
      const ci = state.ci;
      if (card.kind === 'gewoontes') {
        return `<span class="pill">Gewoontes</span><div class="q-t">Wat deed je vandaag?</div>
          <div class="habits">${ci.habits.active.map((h) => `<div class="habit"><span>${esc(h.naam)}</span>
            <div class="chips">${ci.habits.options.map((o) => `<label class="chip"><input type="radio" name="gw__${esc(h.id)}" value="${esc(o)}" ${ci.hv[h.id] === o ? 'checked' : ''}><span>${esc(o.replace(/_/g, ' '))}</span></label>`).join('')}</div></div>`).join('')}</div>`;
      }
      const c = card.col, v = ci.vals[c.name];
      const meta = (state.vragen || {})[c.name] || {};
      const vraag = meta.vraag || LABELS[c.name] || c.name.replace(/_/g, ' ');
      const pk = meta.pijler ? `<span class="pill" data-pk="${esc(state.pkleur[meta.pijler] || '#888')}">${esc(meta.pijler)} · ${esc(c.name)}</span>` : `<span class="pill">${esc(c.name)}</span>`;
      const gis = ci.gisteren ? ci.gisteren.values[c.name] : null;
      const fmtv = (x) => (x === null || x === undefined || x === '' ? '–' : c.type === 'time' ? Fmt.time(x) : isNum(x) ? Fmt.number(x) : String(x));
      let input;
      if (c.name === M.batterijKolom && ctx.smallRange(c)) {
        const pct = isNum(v) ? (v - c.min) / (c.max - c.min) : 0.5;
        input = `<div class="battery" id="bat" data-min="${c.min}" data-max="${c.max}" tabindex="0" role="slider" aria-valuemin="${c.min}" aria-valuemax="${c.max}" aria-valuenow="${isNum(v) ? v : ''}">
          <div class="fill" data-h="${Math.round(pct * 100)}"></div><div class="val">${isNum(v) ? v : '?'}</div></div>
          <p class="muted small center">Sleep omhoog of omlaag</p>`;
      } else if (ctx.smallRange(c)) {
        const opts = []; for (let k = c.min; k <= c.max; k++) opts.push(k);
        input = `<div class="numgrid n${opts.length}">${opts.map((o) => `<button class="num ${v === o ? 'on' : ''}" data-ck="kies" data-v="${o}">${o}</button>`).join('')}</div>`;
      } else if (c.type === 'list' && c.options.length <= 6) {
        input = `<div class="bigchoice">${c.options.map((o) => `<button class="choice ${String(v) === o ? 'on' : ''}" data-ck="kies" data-v="${esc(o)}">${esc(o)}</button>`).join('')}</div>`;
      } else if (c.type === 'time') {
        input = `<input class="big-in" type="time" id="ci-in" value="${isNum(v) ? Fmt.time(v) : ''}">`;
      } else if (c.type === 'number') {
        input = `<input class="big-in" type="text" inputmode="decimal" id="ci-in" placeholder="${c.min != null ? Fmt.number(c.min) + ' – ' + Fmt.number(c.max) : ''}" value="${isNum(v) ? String(v).replace('.', ',') : ''}">`;
      } else {
        input = `<textarea class="big-in" id="ci-in" rows="3" maxlength="${c.maxLength || 500}" placeholder="optioneel">${esc(v ?? '')}</textarea>`;
      }
      return `${pk}<div class="q-t">${esc(vraag)}</div>${input}
        <div class="hint"><span>Gisteren: ${esc(fmtv(gis))}</span><button class="skip" data-ck="leeg">Overslaan</button></div>`;
    }

    function showCard(i, dir) {
      const ci = state.ci;
      ci.i = i;
      const stack = document.getElementById('stack');
      if (!stack) return;
      const old = stack.querySelector('.card.main');
      if (old) {
        old.classList.add(dir >= 0 ? 'out-left' : 'out-right');
        setTimeout(() => old.remove(), 320);
      }
      const card = document.createElement('div');
      card.className = 'card main ' + (dir === 0 ? 'in-fade' : dir > 0 ? 'in-right' : 'in-left');
      card.innerHTML = cardHtml(ci.cards[i]);
      stack.appendChild(card);
      card.querySelectorAll('[data-pk]').forEach((el) => { el.style.color = el.dataset.pk; el.style.borderColor = el.dataset.pk; });
      card.querySelectorAll('[data-h]').forEach((el) => { el.style.height = el.dataset.h + '%'; });
      document.querySelectorAll('.ci-dots i').forEach((d, k) => { d.className = k < i ? 'd' : k === i ? 'c' : ''; });
      const c = ci.cards[i];
      const gis = document.getElementById('btn-gis');
      if (gis) gis.disabled = c.kind !== 'veld' || !ci.gisteren || ci.gisteren.values[c.col.name] == null;
      const next = document.getElementById('btn-next');
      if (next) next.textContent = i === ci.cards.length - 1 ? 'Opslaan ✓' : 'Volgende →';
      const inp = card.querySelector('#ci-in');
      if (inp && inp.tagName === 'INPUT' && inp.type === 'text') setTimeout(() => inp.focus({ preventScroll: true }), 50);
      bindBattery(card);
      bindSwipe(card);
    }

    function readCard() {
      const ci = state.ci; const c = ci.cards[ci.i];
      const card = document.querySelector('.card.main:not(.out-left):not(.out-right)');
      if (!card) return null;
      if (c.kind === 'gewoontes') {
        for (const h of ci.habits.active) { const el = card.querySelector(`input[name="gw__${CSS.escape(h.id)}"]:checked`); ci.hv[h.id] = el ? el.value : null; }
        return null;
      }
      const col = c.col; const inp = card.querySelector('#ci-in');
      if (!inp) return null; // keuzes worden direct opgeslagen
      if (col.type === 'time') { ci.vals[col.name] = inp.value ? Fmt.fromTime(inp.value) : null; return null; }
      if (col.type === 'number') {
        const n = Fmt.parseNumber(inp.value);
        if (Number.isNaN(n)) return col.name + ': geen geldig getal';
        if (n !== null && ((col.min != null && n < col.min) || (col.max != null && n > col.max))) return col.name + ': tussen ' + Fmt.number(col.min) + ' en ' + Fmt.number(col.max);
        if (n !== null && col.step === 1 && !Number.isInteger(n)) return col.name + ': geheel getal';
        ci.vals[col.name] = n; return null;
      }
      ci.vals[col.name] = inp.value.trim() === '' ? null : inp.value;
      return null;
    }

    async function next(dir = 1) {
      const ci = state.ci; if (!ci || state.busy) return;
      const err = readCard();
      if (err && dir > 0) { toast(err, true); shake(); return; }
      const ni = ci.i + dir;
      if (ni < 0) return;
      if (ni >= ci.cards.length) { await save(); return; }
      showCard(ni, dir);
    }
    function shake() {
      const card = document.querySelector('.card.main'); if (!card) return;
      card.classList.remove('shake'); void card.offsetWidth; card.classList.add('shake');
    }

    // Swipe: rechts = volgende, links = terug
    function bindSwipe(card) {
      let x0 = null, y0 = 0, dx = 0;
      card.addEventListener('pointerdown', (e) => {
        if (e.target.closest('input,textarea,#bat,button,label')) return;
        x0 = e.clientX; y0 = e.clientY; dx = 0; card.setPointerCapture(e.pointerId); card.style.transition = 'none';
      });
      card.addEventListener('pointermove', (e) => {
        if (x0 === null) return;
        dx = e.clientX - x0;
        if (Math.abs(e.clientY - y0) > Math.abs(dx)) return;
        card.style.transform = `translateX(${dx}px) rotate(${dx / 25}deg)`;
      });
      const end = () => {
        if (x0 === null) return; x0 = null;
        card.style.transition = ''; card.style.transform = '';
        if (dx > 90) next(1); else if (dx < -90) next(-1);
      };
      card.addEventListener('pointerup', end); card.addEventListener('pointercancel', end);
    }

    // Batterij: sleep verticaal, waarde min..max
    function bindBattery(card) {
      const bat = card.querySelector('#bat'); if (!bat) return;
      const col = state.ci.cards[state.ci.i].col;
      const min = +bat.dataset.min, max = +bat.dataset.max;
      const fill = bat.querySelector('.fill'), val = bat.querySelector('.val');
      const set = (v) => {
        v = Math.max(min, Math.min(max, Math.round(v)));
        state.ci.vals[col.name] = v;
        fill.style.height = ((v - min) / (max - min)) * 100 + '%';
        val.textContent = v; bat.setAttribute('aria-valuenow', v);
      };
      const fromY = (y) => { const r = bat.getBoundingClientRect(); return min + (1 - (y - r.top) / r.height) * (max - min); };
      let drag = false;
      bat.addEventListener('pointerdown', (e) => { drag = true; bat.setPointerCapture(e.pointerId); fill.style.transition = 'none'; set(fromY(e.clientY)); });
      bat.addEventListener('pointermove', (e) => { if (drag) set(fromY(e.clientY)); });
      bat.addEventListener('pointerup', () => { drag = false; fill.style.transition = ''; });
      bat.addEventListener('keydown', (e) => {
        const cur = isNum(state.ci.vals[col.name]) ? state.ci.vals[col.name] : Math.round((min + max) / 2);
        if (e.key === 'ArrowUp') set(cur + 1); if (e.key === 'ArrowDown') set(cur - 1);
      });
    }

    async function save() {
      const ci = state.ci; state.busy = true;
      const btn = document.getElementById('btn-next'); if (btn) btn.disabled = true;
      try {
        const id = wb().findTable(M.checkin.tabel);
        const fresh = await wb().readTable(id);
        const bestaand = fresh.rows.find((r) => r.values.datum === ci.today) || null;
        const v = { ...ci.vals };
        const audit = fresh.columns.find(ctx.isAudit);
        if (audit && (!bestaand || bestaand.values[audit.name] == null)) v[audit.name] = Fmt.nowSerial(false);
        if (bestaand) await wb().updateRow(id, bestaand.row, v);
        else { const dc = fresh.columns.find((c) => c.type === 'date'); if (dc) v[dc.name] = ci.today; await wb().addRow(id, v); }
        if (ci.habits) await ci.habits.save(ci.hv);
        await ctx.persist();
        clearInterval(state.timer);
        const secs = Math.round((Date.now() - ci.t0) / 1000);
        await done(secs);
      } catch (e) {
        console.error(e); toast(e.message, true);
      } finally { state.busy = false; if (btn) btn.disabled = false; }
    }

    // ---------- 3. afronding ----------
    async function done(secs) {
      const ci = state.ci; state.ci = null;
      const today = Fmt.todaySerial(false);
      const sc = await LTScore.bereken(wb(), today);
      const from = {}; if (ci.before) for (const [pid, p] of Object.entries(ci.before.nu.pijlers)) from[pid] = p.toon;
      const dl = await dagLog();
      const st = streak(dl.rows, today);
      const last7 = new Set(dl.rows.filter((r) => isNum(r.values.datum) && r.values.datum > today - 7 && r.values.datum <= today).map((r) => Math.floor(r.values.datum))).size;
      const diffs = ci.cols.filter((c) => isNum(ci.vals[c.name]) && ci.gisteren && isNum(ci.gisteren.values[c.name]) && c.type !== 'time')
        .slice(0, 5).map((c) => { const d = ci.vals[c.name] - ci.gisteren.values[c.name]; return { c, v: ci.vals[c.name], d }; });
      const gwDone = ci.habits ? Object.values(ci.hv).filter((x) => x === 'gedaan').length : 0;
      state.lastScore = sc;
      await transition(() => {
        app.innerHTML = `
        <div class="dn-scr">
          <div class="ck-glow green"></div>
          <div class="burst" id="burst"></div>
          <section class="ck-rings small">${ringsSvg(sc.nu.pijlers, 210, { from })}<div class="ck-center"><b class="check">✓</b></div></section>
          <div class="done-t"><b>Check-in klaar</b><div class="timer">in ${secs} seconden</div></div>
          <div class="dn-list">
            ${diffs.map(({ c, v, d }) => `<div class="row"><span>${esc(c.name.replace(/_/g, ' '))}</span><span>${Fmt.number(v)} ${d === 0 ? '<span class="muted">=</span>' : `<span class="${d > 0 ? 'up' : 'dn'}">${d > 0 ? '▲' : '▼'} ${Fmt.number(Math.abs(Math.round(d * 10) / 10))}</span>`}</span></div>`).join('')}
            ${ci.habits ? `<div class="row"><span>gewoontes</span><span>${gwDone} / ${ci.habits.active.length} gedaan</span></div>` : ''}
          </div>
          <div class="dn-stats"><div class="st"><b>🔥 ${st.n}</b><small>dagen op rij</small></div><div class="st"><b>${Math.round(last7 / 7 * 100)}%</b><small>ingevuld, 7 dagen</small></div></div>
          <div class="dn-actions"><button class="btn p" data-ck="export">⇪ Exporteer naar Bestanden</button><button class="btn ghost" data-ck="home">Naar cockpit</button></div>
        </div>`;
        animateRings(app);
        confetti(document.getElementById('burst'));
      });
    }
    function confetti(el) {
      if (!el || reduceMotion()) return;
      const cols = ['#38BDF8', '#A78BFA', '#F472B6', '#FBBF24', '#34D399', '#FB923C'];
      for (let i = 0; i < 48; i++) {
        const s = document.createElement('i');
        const a = Math.random() * Math.PI * 2, dist = 90 + Math.random() * 120;
        s.style.background = cols[i % 6];
        s.style.setProperty('--tx', Math.cos(a) * dist + 'px');
        s.style.setProperty('--ty', Math.sin(a) * dist * 0.7 + 'px');
        s.style.setProperty('--r', Math.random() * 720 + 'deg');
        s.style.animationDelay = Math.random() * 0.15 + 's';
        el.appendChild(s);
      }
    }

    // ---------- klikken ----------
    const state = {};
    async function onClick(e) {
      const b = e.target.closest('[data-ck]'); if (!b) return false;
      const a = b.dataset.ck;
      try {
        if (a === 'home') { state.ci = null; await cockpit(); }
        else if (a === 'checkin') await checkin();
        else if (a === 'tabellen') ctx.tablesList();
        else if (a === 'export') ctx.exportFile();
        else if (a === 'bestand') ctx.pickFile();
        else if (a === 'nieuw') ctx.formView(wb().findTable(b.dataset.t), null, { back: 'home' });
        else if (a === 'pijler') pijlerSheet(b.dataset.id);
        else if (a === 'stop') { clearInterval(state.timer); state.ci = null; await cockpit(); }
        else if (a === 'volgende') await next(1);
        else if (a === 'leeg') { const c = state.ci.cards[state.ci.i]; if (c.kind === 'veld') { state.ci.vals[c.col.name] = null; const inp = document.getElementById('ci-in'); if (inp) inp.value = ''; } await next(1); }
        else if (a === 'gisteren') {
          const c = state.ci.cards[state.ci.i];
          if (c.kind === 'veld' && state.ci.gisteren) { state.ci.vals[c.col.name] = state.ci.gisteren.values[c.col.name]; showCard(state.ci.i, 0); setTimeout(() => next(1), 180); }
        } else if (a === 'kies') {
          const c = state.ci.cards[state.ci.i];
          const raw = b.dataset.v;
          state.ci.vals[c.col.name] = /^-?\d+([.,]\d+)?$/.test(raw) && c.col.type !== 'list' ? Number(raw) : (/^-?\d+$/.test(raw) && c.col.type === 'list' ? Number(raw) : raw);
          b.parentElement.querySelectorAll('.on').forEach((x) => x.classList.remove('on')); b.classList.add('on');
          setTimeout(() => next(1), 160); // tik = volgende kaart
        } else return false;
      } catch (err) { console.error(err); toast(err.message, true); }
      return true;
    }

    return { cockpit, checkin, onClick, ringsSvg };
  };
})();
