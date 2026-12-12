/* Lifetracker – scoremodel (kennisdocument hst 9) in JavaScript.
 * 1-op-1 nagebouwd van de calc-bladen in lifetracker.xlsx (calc_dag, calc_indicator, calc_week, calc_fin),
 * zodat de app dezelfde scores toont als het dashboard in Excel.
 */
(function () {
  'use strict';
  const E = ''; // Excel-lege waarde

  // ---------- datumhulp (Excel-serienummers, 1900-systeem) ----------
  const MS = 86400000, BASE = Date.UTC(1899, 11, 30);
  const toDate = (s) => new Date(BASE + Math.round(s * MS));
  const toSerial = (y, m, d) => (Date.UTC(y, m - 1, d) - BASE) / MS; // Date.UTC rolt over zoals Excel DATE
  const ymd = (s) => { const d = toDate(s); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; };
  const eomonth = (s, k) => { const [y, m] = ymd(s); return toSerial(y, m + k + 1, 0); };
  const weekday2 = (s) => { const w = toDate(s).getUTCDay(); return w === 0 ? 7 : w; }; // ma=1
  function isoWeekId(monday) {
    const thu = monday + 3; const [y] = ymd(thu);
    const jan4 = toSerial(y, 1, 4); const wk1 = jan4 - weekday2(jan4) + 1;
    return y + '-W' + String(Math.floor((monday - wk1) / 7) + 1).padStart(2, '0');
  }
  const monthId = (s) => { const [y, m] = ymd(s); return y + '-' + String(m).padStart(2, '0'); };
  const isNum = (v) => typeof v === 'number' && Number.isFinite(v);
  const day = (s) => Math.floor(s);

  // Excel-vergelijking met lege tekst: tekst is altijd groter dan een getal
  const ge = (x, t) => (t === E ? false : x >= t);
  const gt = (x, t) => (t === E ? false : x > t);
  const le = (x, t) => (t === E ? true : x <= t);
  const lt = (x, t) => (t === E ? true : x < t);
  function num(v) { if (!isNum(v)) throw new Error('#WAARDE'); return v; }
  function div(a, b) { if (num(b) === 0) throw new Error('#DEEL/0'); return num(a) / b; }

  function HB(x, g, r, z) {
    if (ge(x, g)) return 100;
    if (ge(x, r)) return 50 + 50 * div(x - num(r), num(g) - r);
    if (gt(x, z)) return 50 * div(x - num(z), num(r) - z);
    return 0;
  }
  function LB(x, g, r, z) {
    if (le(x, g)) return 100;
    if (le(x, r)) return 50 + 50 * div(num(r) - x, num(r) - num(g));
    if (lt(x, z)) return 50 * div(num(z) - x, num(z) - num(r));
    return 0;
  }

  // ---------- gegevens ophalen ----------
  async function load(wb) {
    const T = {};
    const names = ['instelling', 'pijler', 'indicator', 'dag_log', 'week_log', 'maand_log', 'activiteit', 'journal', 'gewoonte', 'gewoonte_log',
      'transactie', 'saldo', 'oefensessie', 'gebeurtenis', 'skill', 'doel', 'preventie', 'categorie', 'rekening'];
    for (const n of names) {
      const id = wb.findTable('tbl_' + n);
      T[n] = id ? (await wb.readTable(id)).rows.filter((r) => !r.empty).map((r) => r.values) : [];
    }
    return T;
  }
  const blank = (v) => (v === null || v === undefined ? E : v);

  // ---------- model ----------
  function model(T) {
    const inst = (k, dflt) => { const r = T.instelling.find((x) => x.sleutel === k); return r ? blank(r.waarde) : dflt; };
    const P = {
      lengte: inst('lengte_cm', E), geslacht: inst('referentie_geslacht', 'man'), spaardoel: inst('spaarquote_doel_pct', 10),
      buffer: inst('buffer_doel_eur', E), impuls: inst('drempel_impuls_eur', 50), start: inst('startdatum_logboek', E),
    };
    const dagBy = new Map(); for (const r of T.dag_log) if (isNum(r.datum) && !dagBy.has(day(r.datum))) dagBy.set(day(r.datum), r);
    const weekBy = new Map(); for (const r of T.week_log) if (r.week_id != null && !weekBy.has(String(r.week_id))) weekBy.set(String(r.week_id), r);
    const maandBy = new Map(); for (const r of T.maand_log) if (r.maand_id != null && !maandBy.has(String(r.maand_id))) maandBy.set(String(r.maand_id), r);
    const catGroep = {}; for (const c of T.categorie) if (c.categorie_id != null && !(c.categorie_id in catGroep)) catGroep[c.categorie_id] = c.groep;
    const isVar = (t) => T.categorie.some((c) => c.categorie_id === t.categorie_id && c.groep === 'variabel');
    const gwPijler = {}; for (const g of T.gewoonte) if (!(g.gewoonte_id in gwPijler)) gwPijler[g.gewoonte_id] = g.pijler_id;
    const uitgesloten = (d) => T.gebeurtenis.some((g) => g.uitsluiten_van_score === 'ja' && isNum(g.startdatum) && g.startdatum <= d &&
      ((isNum(g.einddatum) ? g.einddatum : g.startdatum) >= d));

    // calc_dag: één dag
    const dagCache = new Map();
    function dag(d) {
      if (dagCache.has(d)) return dagCache.get(d);
      const ex = uitgesloten(d);
      const row = dagBy.get(d);
      const o = { uitgesloten: ex };
      const ok = !row || ex;
      const raw = (c) => (ok ? E : (row[c] === null || row[c] === undefined || row[c] === '' ? E : row[c]));
      for (const [n, c] of Object.entries({ slaap_uren: 'slaap_uren', slaap_kwaliteit: 'slaap_kwaliteit', stappen: 'stappen', stemming: 'stemming', energie: 'energie',
        stress: 'stress', buiten_schijf: 'buiten_schijf_aantal', alcohol: 'alcohol_glazen', sigaretten: 'sigaretten_aantal' })) o[n] = raw(c);
      for (const [n, c] of Object.entries({ groente: 'groente_250g', fruit: 'fruit_2_porties', contact: 'sociaal_contact' })) {
        const v = raw(c); o[n] = v === 'ja' ? 1 : v === 'nee' ? 0 : E;
      }
      const bt = raw('bedtijd');
      o.bedtijd_min = isNum(bt) ? (((bt * 1440 - 720) % 1440) + 1440) % 1440 : E;
      o.bedtijd_kw = isNum(o.bedtijd_min) ? o.bedtijd_min ** 2 : E;
      o.reflectie = ex ? E : (T.journal.some((j) => isNum(j.datum) && day(j.datum) === d && (j.type === 'dankbaarheid' || j.type === 'leerpunt')) ? 1 : 0);
      dagCache.set(d, o);
      return o;
    }

    function spend(a, b) {
      let s = 0;
      for (const t of T.transactie) if (isNum(t.datum) && t.datum >= a && t.datum <= b && t.richting === 'uit' && isVar(t) && isNum(t.bedrag)) s += t.bedrag;
      return s;
    }
    function sumTrx(richting, a, b) {
      let s = 0;
      for (const t of T.transactie) if (t.richting === richting && isNum(t.datum) && t.datum >= a && t.datum <= b && isNum(t.bedrag)) s += t.bedrag;
      return s;
    }
    function bufferOp(d) {
      let tot = 0;
      for (const rk of T.rekening.slice(0, 20)) {
        if (rk.rekening_id == null || rk.rekening_id === '' || rk.telt_als_buffer !== 'ja') continue;
        let maxd = 0;
        for (const s of T.saldo) if (s.rekening_id === rk.rekening_id && isNum(s.datum) && s.datum <= d && s.datum > maxd) maxd = s.datum;
        for (const s of T.saldo) if (s.rekening_id === rk.rekening_id && s.datum === maxd && isNum(s.saldo)) tot += s.saldo;
      }
      return tot;
    }

    // calc_indicator: grenzen en effectief gewicht
    const IND = {};
    for (const r of T.indicator) {
      if (!r.indicator_id || IND[r.indicator_id]) continue;
      const b = (k) => blank(r[k]);
      const o = { id: r.indicator_id, pijler: b('pijler_id'), naam: b('naam'), eenheid: b('eenheid'), richting: b('richting'),
        G: b('grens_groen'), R: b('grens_rood'), Z: b('nulpunt'), Gh: b('grens_groen_hoog'), Rh: b('grens_rood_hoog'), Zh: b('nulpunt_hoog') };
      if (o.id === 'fys_middelomtrek_cm' && P.geslacht === 'vrouw') { o.G = 80; o.R = 88; o.Z = 105; }
      if (o.id === 'fin_spaarquote_pct') o.G = P.spaardoel;
      const gw = isNum(r.gewicht) ? r.gewicht : 0;
      o.O = b('in_score') === 'ja' && b('actief') === 'ja' && o.richting !== 'geen' ? gw : 0;
      IND[o.id] = o;
    }

    // calc_week: één week
    function week(A, peil) {
      const B = A + 6; const d = Math.min(B, peil);
      const days = []; for (let x = A; x <= Math.min(B, peil); x++) days.push(dag(x));
      const vals = (c) => days.map((o) => o[c]).filter(isNum);
      const gem = (c, mult = 1) => { const v = vals(c); return v.length >= 4 ? (v.reduce((a, b) => a + b, 0) / v.length) * mult : E; };
      const wid = isoWeekId(A); const wr = weekBy.get(wid);
      const [by, bm] = ymd(B);
      const mr = maandBy.get(monthId(B)) || maandBy.get(monthId(toSerial(by, bm - 1, 1)));
      const wk = (c) => (wr && isNum(wr[c]) ? wr[c] : (wr && wr[c] != null && wr[c] !== '' ? wr[c] : E));
      const mk = (c) => (mr && mr[c] != null && mr[c] !== '' ? mr[c] : E);
      const act = T.activiteit.filter((a) => isNum(a.datum) && a.datum >= A && a.datum <= B);
      const [dy, dm, dd] = ymd(d);
      const bv = T.categorie.filter((c) => c.groep === 'variabel' && c.actief === 'ja' && isNum(c.budget_maand)).reduce((a, c) => a + c.budget_maand, 0);
      const um = spend(toSerial(dy, dm, 1), d), uv = spend(toSerial(dy, dm - 1, 1), eomonth(d, -1));
      const iv = sumTrx('in', toSerial(dy, dm - 1, 1), eomonth(d, -1)), ua = sumTrx('uit', toSerial(dy, dm - 1, 1), eomonth(d, -1));
      const bmx = vals('bedtijd_min'), bkw = vals('bedtijd_kw');
      const who = wr ? [1, 2, 3, 4, 5].map((i) => wr['who5_' + i]) : [];
      const mlq = mr ? [1, 2, 3, 4, 5].map((i) => mr['mlq_' + i]) : [];
      const uw = mr ? [1, 2, 3].map((i) => mr['uwes_' + i]) : [];
      const djg = mr ? [1, 2, 3, 4, 5, 6].map((i) => blank(mr['djg_' + i])) : [];
      const actSk = T.skill.filter((s) => s.status === 'actief');
      const weekdoel = actSk.reduce((a, s) => a + (isNum(s.weekdoel_min) ? s.weekdoel_min : 0), 0);
      const doelAct = T.doel.filter((x) => x.status === 'actief');
      const reg = T.gewoonte_log.filter((g) => isNum(g.datum) && g.datum > d - 30 && g.datum <= d && gwPijler[g.gewoonte_id] === 'financieel');
      const regN = reg.filter((g) => g.status === 'gedaan' || g.status === 'niet_gedaan').length;
      const prev = T.preventie.filter((p) => p.check_id != null && p.check_id !== '');
      const V = {
        fys_slaap_uren: gem('slaap_uren'),
        fys_slaap_kwaliteit: gem('slaap_kwaliteit'),
        fys_bedtijd_regelmaat: bmx.length >= 4 ? Math.sqrt(Math.max(0, (bkw.reduce((a, b) => a + b, 0) - bmx.reduce((a, b) => a + b, 0) ** 2 / bmx.length) / (bmx.length - 1))) : E,
        fys_stappen: gem('stappen'),
        fys_beweeg_matig_min: act.reduce((a, x) => a + (isNum(x.minuten) ? (x.intensiteit === 'matig' ? x.minuten : x.intensiteit === 'zwaar' ? 2 * x.minuten : 0) : 0), 0),
        fys_kracht_sessies: act.filter((x) => x.spierversterkend === 'ja').length,
        fys_groente_dagen_pct: gem('groente', 100),
        fys_fruit_dagen_pct: gem('fruit', 100),
        fys_buiten_schijf: gem('buiten_schijf'),
        fys_alcohol_glazen: gem('alcohol', 7),
        fys_sigaretten: gem('sigaretten', 7),
        fys_bmi: wk('gewicht_kg') === E || !isNum(P.lengte) ? E : wk('gewicht_kg') / (P.lengte / 100) ** 2,
        fys_middelomtrek_cm: mk('middelomtrek_cm'),
        fys_gewicht_kg: wk('gewicht_kg'),
        fys_preventie_actueel_pct: prev.length === 0 ? E : (prev.filter((p) => isNum(p.laatste_datum) && (() => { const [y, m, dd2] = ymd(p.laatste_datum); return toSerial(y, m + (isNum(p.interval_maanden) ? p.interval_maanden : 0), dd2) >= d; })()).length / prev.length) * 100,
        men_stemming: gem('stemming'),
        men_energie: gem('energie'),
        men_stress: gem('stress'),
        men_who5: !wr ? E : (who.every(isNum) ? who.reduce((a, b) => a + b, 0) * 4 : E),
        men_reflectie_dagen_pct: (() => { const v = vals('reflectie'); return v.length === 0 ? E : (v.reduce((a, b) => a + b, 0) / v.length) * 100; })(),
        soc_contact_dagen_pct: gem('contact', 100),
        soc_verbondenheid: wk('verbondenheid'),
        soc_eenzaamheid_djg: !mr ? E : (djg.filter((x) => x !== E).length === 6
          ? djg.slice(0, 3).filter((x) => x === 'ja' || x === 'min_of_meer').length + djg.slice(3).filter((x) => x === 'nee' || x === 'min_of_meer').length : E),
        fin_budget_naleving_pct: bv <= 0 ? E : (dd >= 7 ? um / (bv * dd / ymd(eomonth(d, 0))[2]) * 100 : uv / bv * 100),
        fin_spaarquote_pct: iv > 0 ? (iv - ua) / iv * 100 : E,
        fin_buffer_dekking_pct: isNum(P.buffer) && P.buffer > 0 ? bufferOp(d) / P.buffer * 100 : E,
        fin_regels_naleving_pct: regN === 0 ? E : reg.filter((g) => g.status === 'gedaan').length / regN * 100,
        fin_rust: mk('fin_rust'),
        ont_oefen_plan_pct: weekdoel <= 0 ? E : T.oefensessie.filter((o) => isNum(o.datum) && o.datum >= A && o.datum <= B).reduce((a, o) => a + (isNum(o.minuten) ? o.minuten : 0), 0) / weekdoel * 100,
        ont_actieve_skills: actSk.length,
        ont_werk_voldoening: wk('werk_voldoening'),
        ont_uwes3: !mr ? E : (uw.every(isNum) ? uw.reduce((a, b) => a + b, 0) / 3 : E),
        zin_waarden_afstemming: wk('waarden_afstemming'),
        zin_doelen_op_schema_pct: doelAct.length === 0 ? E : doelAct.filter((x) => x.voortgang === 'op_schema').length / doelAct.length * 100,
        zin_mlq_aanwezig: !mr ? E : (mlq.every(isNum) ? mlq[0] + mlq[1] + mlq[2] + mlq[3] + (8 - mlq[4]) : E),
        zin_cantril_nu: mk('cantril_nu'),
        zin_cantril_5jr: mk('cantril_5jr'),
        zin_leefomgeving: mk('leefomgeving'),
      };

      const ind = {};
      for (const [id, o] of Object.entries(IND)) {
        const x = id in V ? V[id] : E;
        let s = E;
        if (!(x === E || o.richting === 'geen' || o.richting === E || o.G === E)) {
          try {
            if (!isNum(x)) throw new Error('#WAARDE');
            s = o.richting === 'hoger_beter' ? HB(x, o.G, o.R, o.Z) : o.richting === 'lager_beter' ? LB(x, o.G, o.R, o.Z)
              : Math.min(HB(x, o.G, o.R, o.Z), LB(x, o.Gh, o.Rh, o.Zh));
          } catch (e) { s = E; }
        }
        ind[id] = { naam: o.naam, eenheid: o.eenheid, waarde: x, score: s, kleur: s === E ? 'grijs' : s >= 99.999 ? 'groen' : s >= 50 ? 'oranje' : 'rood', pijler: o.pijler, O: o.O };
      }

      const pijlers = {};
      let num2 = 0, den2 = 0, nGeldig = 0, laagste = null;
      for (const p of T.pijler) {
        const pid = p.pijler_id; if (!pid || pijlers[pid]) continue;
        let ws = 0, wv = 0, all = 0;
        for (const i of Object.values(ind)) {
          if (i.pijler !== pid) continue;
          all += i.O;
          if (i.score !== E) { ws += i.O * i.score; wv += i.O; }
        }
        const sc = wv === 0 ? E : ws / wv;
        const dk = all === 0 ? 0 : wv / all;
        const geldig = sc !== E && dk >= 0.6 && p.actief === 'ja' ? 1 : 0;
        const toon = geldig ? sc : E;
        pijlers[pid] = { naam: p.naam, kleur_hex: p.kleur_hex, score: sc, dekking: dk, geldig, toon,
          kleur: toon === E ? 'grijs' : toon >= 80 ? 'groen' : toon >= 50 ? 'oranje' : 'rood' };
        nGeldig += geldig;
        const w = isNum(p.gewicht) ? p.gewicht : 0;
        if (toon !== E) { num2 += w * toon; den2 += w; if (laagste === null || toon < pijlers[laagste].toon) laagste = pid; }
      }
      const totaal = den2 === 0 ? E : num2 / den2;
      return { week_id: wid, week_start: A, week_eind: B, indicatoren: ind, pijlers, totaal, n_geldig: nGeldig,
        totaal_toon: nGeldig >= 4 && totaal !== E ? totaal : E, laagste_pijler: laagste };
    }
    return { week, P, IND };
  }

  // Publiek: scores van de scoreweek (ISO-week van peildatum) en de week ervoor
  async function bereken(wb, peil) {
    const T = await load(wb);
    const M = model(T);
    peil = Math.floor(peil);
    const ws = peil - weekday2(peil) + 1;
    const nu = M.week(ws, peil);
    const vorige = M.week(ws - 7, peil);
    const nulmeting = isNum(M.P.start) && peil < M.P.start + 28;
    return { peil, nu, vorige, nulmeting };
  }

  window.LTScore = { bereken, _model: model, _load: load, _isoWeekId: isoWeekId };
})();
