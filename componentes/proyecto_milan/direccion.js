// Vista de Dirección: programación teórica (PPTO) contra fechas reales que registra la directora de obra.
// Usa la API `dash` del puente (calc / draw / data / onData). Escribe en la hoja `programacion_real`
// a través de un Apps Script (ver apps_script_programacion.gs). Sin ese enlace guarda solo en este navegador.
{
  const MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  const NOMF = { T20: 'Torre 20', EQ: 'Equipamiento', URB6: 'Urbanismo 6' };
  const FRMO = { T20: 'Torre 20', EQ: 'Equipamiento', URB6: 'Urbanismo etapa 6' };
  const DIA = 864e5;
  const LS_REAL = 'milan_real_v1', LS_CLAVE = 'milan_clave_dir', LS_POR = 'milan_registra';

  const num = (v) => +v || 0;
  const fN = (v) => Number(v).toLocaleString('es-CO');
  const fM = (v) => '$' + (v / 1e6).toLocaleString('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + ' M';
  const dn = (s) => {
    if (!s) return null;
    const [y, m, d] = String(s).slice(0, 10).split('-').map(Number);
    return y && m && d ? Date.UTC(y, m - 1, d) / DIA : null;
  };
  const fT = (n) => {
    if (n == null) return '';
    const d = new Date(n * DIA);
    return `${d.getUTCDate()} ${MES[d.getUTCMonth()]} ${String(d.getUTCFullYear()).slice(2)}`;
  };
  const hoy = () => { const t = new Date(); return Math.floor(Date.UTC(t.getFullYear(), t.getMonth(), t.getDate()) / DIA); };
  const mk = (n) => { const d = new Date(n * DIA); return d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0'); };
  const mesTxt = (k) => { const [y, m] = k.split('-'); return MES[+m - 1] + ' ' + y.slice(2); };
  const el = (tag, cls, txt) => { const e = document.createElement(tag); if (cls) e.className = cls; if (txt != null) e.textContent = txt; return e; };
  const ls = (k, v) => { try { if (v === undefined) return localStorage.getItem(k); localStorage.setItem(k, v); } catch (e) { return null; } };
  const dTxt = (d) => (d === 0 ? 'A tiempo' : (d > 0 ? '+' : '-') + Math.abs(d) + ' d');
  const sem = (d) => (d <= 0 ? 'ok' : d <= 7 ? 'warn' : 'bad');

  const D = { fr: 'T20', real: {}, pend: 0, sucio: new Set(), msg: '', msgMal: false, cargado: false, rebuild: true };
  const key = (cod, cap) => cod + '|' + cap;
  const CAMPO = { inicio_real: 'i', fin_real: 'f', inicio_prog: 'pi', fin_prog: 'pf', nota: 'n' };
  const cfg = () => window.CO_config || {};

  // Mapa {codfrente|capitulo: {i, f}} desde filas con columnas codfrente, capitulo, inicio_real, fin_real.
  const mapa = (filas) => {
    const m = {};
    (filas || []).forEach((r) => {
      const t = (c) => String(r[c] || '').slice(0, 10);
      const o = { i: t('inicio_real'), f: t('fin_real'), pi: t('inicio_prog'), pf: t('fin_prog'), n: String(r.nota || '') };
      if (r.codfrente && r.capitulo && (o.i || o.f || o.pi || o.pf || o.n)) m[key(r.codfrente, r.capitulo)] = o;
    });
    return m;
  };

  // Regla de proyección. Duración planeada se conserva; lo ya vencido sin registro se asume que arranca hoy.
  function proyectar(r, real, h) {
    let ri = dn(real && real.i), rf = dn(real && real.f), invalido = false;
    if (ri != null && rf != null && rf < ri) { invalido = true; rf = null; }
    // Fechas reprogramadas por la directora: reemplazan al PPTO para proyectar; el desvío se mide contra el PPTO original.
    let ppi = dn(real && real.pi), ppf = dn(real && real.pf), progMal = false;
    if (ppi != null && ppf != null && ppf < ppi) { progMal = true; ppi = null; ppf = null; }
    const reprog = ppi != null || ppf != null;
    if (ppi == null) ppi = r.pi;
    if (ppf == null) ppf = Math.max(r.pf, ppi);
    const dur = ppf - ppi;
    let qi, qf, estado;
    if (rf != null) { qi = ri != null ? ri : ppi; qf = rf; estado = 'Terminado'; }
    else if (ri != null) { qi = ri; qf = ri + dur; estado = 'En curso'; if (qf < h) { qf = h; estado = 'En curso, pasado de fecha'; } }
    else if (ppi < h) { qi = h; qf = h + dur; estado = 'Sin iniciar, atrasado'; }
    else { qi = ppi; qf = ppf; estado = 'Por iniciar'; }
    return { qi, qf, ri, rf, ppi, ppf, reprog, progMal, dur, invalido, estado, desvio: qf - r.pf, desvioIni: qi - r.pi };
  }

  function filas() {
    const d = dash.data('capitulos');
    if (d.status !== 'ok') return [];
    const mf = dash.data('mo_frente'), moF = {};
    if (mf.status === 'ok') mf.data.forEach((r) => { moF[r.frente] = num(r.moPresupuestada); });
    const sumVal = {}, sumMo = {};
    d.data.forEach((r) => { sumVal[r.codfrente] = (sumVal[r.codfrente] || 0) + num(r.valorPpto); sumMo[r.codfrente] = (sumMo[r.codfrente] || 0) + num(r.moPpto); });
    const h = hoy();
    return d.data.filter((r) => NOMF[r.codfrente] && dn(r.inicio) != null && dn(r.fin) != null).map((r) => {
      const cod = r.codfrente;
      const prop = !(sumMo[cod] > 0);   // sin MO por capítulo: se reparte la MO del frente según el presupuesto
      const mo = prop ? (sumVal[cod] ? (moF[FRMO[cod]] || 0) * num(r.valorPpto) / sumVal[cod] : 0) : num(r.moPpto);
      const o = { cod, cap: r.capitulo, pi: dn(r.inicio), pf: dn(r.fin), val: num(r.valorPpto), mo, moEst: prop };
      o.p = proyectar(o, D.real[key(cod, r.capitulo)], h);
      return o;
    });
  }
  const visibles = () => filas().filter((r) => D.fr === 'TODOS' || r.cod === D.fr);

  function agg(rows) {
    if (!rows.length) return null;
    const pf = Math.max(...rows.map((r) => r.pf)), qf = Math.max(...rows.map((r) => r.p.qf));
    return { pi: Math.min(...rows.map((r) => r.pi)), pf, qf, desvio: qf - pf, reales: rows.filter((r) => r.p.ri != null || r.p.rf != null).length, n: rows.length };
  }

  // Reparte la MO del capítulo por día entre dos fechas y la acumula por mes.
  function porMes(rows, teorico) {
    const acc = {};
    rows.forEach((r) => {
      const a = teorico ? r.pi : r.p.qi, b = teorico ? r.pf : r.p.qf;
      const n = Math.max(1, b - a + 1);
      for (let x = a; x <= b; x++) { const k = mk(x); acc[k] = (acc[k] || 0) + r.mo / n; }
    });
    return acc;
  }

  // ---------- estado de guardado ----------
  function mensaje(t, mal) {
    D.msg = t; D.msgMal = !!mal;
    document.querySelectorAll('[data-draw="d-estado"]').forEach((e) => { e.textContent = t; e.className = 'estado' + (mal ? ' mal' : ''); });
  }
  const hora = () => new Date().toLocaleTimeString('es-CO', { hour: '2-digit', minute: '2-digit' });

  const post = async (body) => {
    const c = cfg();
    await fetch(c.endpoint, { method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body) });
  };

  async function leerHoja() {
    const c = cfg();
    if (!c.endpoint) return null;
    const r = await fetch(c.endpoint + (c.endpoint.includes('?') ? '&' : '?') + 'accion=leer&_=' + Date.now());
    const j = await r.json();
    return j && j.ok && Array.isArray(j.filas) ? mapa(j.filas) : null;
  }

  async function sincronizar(verifica) {
    if (!cfg().endpoint || D.pend > 0) return;
    try {
      const m = await leerHoja();
      if (!m || D.pend > 0) return;
      if (verifica) {
        const k = key(verifica.cod, verifica.cap), v = m[k] || { i: '', f: '' };
        if ((v[verifica.campo] || '') !== (verifica.valor || '')) {
          mensaje('No se pudo confirmar el guardado. Revise la clave en «Conexión».', true);
          return;
        }
      }
      D.real = m; D.sucio.clear();
      mensaje('Guardado y sincronizado a las ' + hora());
      todo(true);
    } catch (e) { mensaje('Sin conexión con la hoja. Se muestran los últimos datos.', true); }
  }

  async function guardar(cod, cap, campo, valor) {
    const k = key(cod, cap), v = D.real[k] || { i: '', f: '', pi: '', pf: '', n: '' };
    v[CAMPO[campo]] = valor || '';
    D.real[k] = v;
    const c = cfg();
    if (!c.endpoint) {
      const solo = {}; Object.keys(D.real).forEach((x) => { solo[x] = D.real[x]; });
      ls(LS_REAL, JSON.stringify(solo));
      mensaje('Guardado solo en este navegador: falta el enlace a la hoja (ver «Conexión»).', true);
      return;
    }
    const clave = ls(LS_CLAVE) || c.clave || '';
    if (!clave) { D.sucio.add(k); mensaje(D.sucio.size + ' cambio(s) sin guardar. Escriba la clave en «Conexión».', true); return; }
    mensaje('Guardando…');
    D.pend++;
    try {
      await post({ accion: 'guardar', clave, cod, cap, campo, valor: valor || '', por: ls(LS_POR) || '' });
      await new Promise((ok) => setTimeout(ok, 1600));
    } catch (e) { D.pend--; mensaje('No se pudo enviar. Revise la conexión.', true); return; }
    D.pend--;
    await sincronizar({ cod, cap, campo: CAMPO[campo], valor });
  }

  // ---------- dibujos ----------
  const SEM = { ok: '#1A5632', warn: '#C98A12', bad: '#B3261E' };

  dash.draw('d-titular', (e) => {
    e.classList.remove('dash-skeleton');
    const rows = visibles(), a = agg(rows);
    if (!a) { e.textContent = 'Sin fechas del PPTO para este frente.'; return; }
    const nom = D.fr === 'TODOS' ? 'La obra' : NOMF[D.fr];
    e.replaceChildren(document.createTextNode(nom + ' terminaría el '));
    const b = el('b', null, fT(a.qf)); b.style.color = { ok: 'var(--verde)', warn: 'var(--ambar-txt)', bad: 'var(--rojo-txt)' }[sem(a.desvio)];
    e.append(b, document.createTextNode(a.desvio === 0 ? ', en la fecha programada' : `, ${Math.abs(a.desvio)} días ${a.desvio > 0 ? 'después' : 'antes'} de lo programado`));
  });

  dash.draw('d-kpis', (e) => {
    const todas = filas(); e.replaceChildren();
    Object.keys(NOMF).forEach((cod) => {
      const rows = todas.filter((r) => r.cod === cod), a = agg(rows);
      if (!a) return;
      const k = el('div', 'kpi ' + sem(a.desvio)); k.tabIndex = 0; k.setAttribute('role', 'button'); k.style.cursor = 'pointer';
      k.append(el('div', 'l', NOMF[cod]), el('div', 'v', dTxt(a.desvio)),
        el('div', 's', `Fin teórico ${fT(a.pf)} · proyectado ${fT(a.qf)}`),
        el('div', 's', `Con fecha real: ${a.reales} de ${a.n} capítulos`));
      const ir = () => cambiarFrente(cod);
      k.addEventListener('click', ir); k.addEventListener('keydown', (ev) => { if (ev.key === 'Enter') ir(); });
      e.append(k);
    });
  });

  // Tabla editable: se construye una vez por frente; los cambios solo actualizan las celdas calculadas.
  let refs = [];
  dash.draw('d-tabla', (tb) => {
    const d = dash.data('capitulos');
    // Un cambio de tamaño (por ejemplo el teclado del celular) no debe borrar lo que se está escribiendo.
    if (!D.rebuild && refs.length) { calculos(); return; }
    tb.replaceChildren(); refs = [];
    if (d.status !== 'ok') return;
    D.rebuild = false;
    const rows = visibles();
    if (!rows.length) { const tr = tb.insertRow(); const td = tr.insertCell(); td.colSpan = 8; td.textContent = 'Sin fechas del PPTO.'; return; }
    rows.forEach((r) => {
      const tr = tb.insertRow(); const k = key(r.cod, r.cap), real = D.real[k] || {};
      const cell = (n, cls) => { const td = tr.insertCell(); if (cls) td.className = cls; if (n != null) td.textContent = n; return td; };
      cell((D.fr === 'TODOS' ? NOMF[r.cod] + ' · ' : '') + r.cap);
      // Programado: lo del PPTO, con la opción de reprogramarlo.
      const tProg = cell(), vProg = el('div', 'prog'), bProg = el('button', 'mini', 'Reprogramar'); bProg.type = 'button';
      const caja = el('div', 'prog-edit'); caja.hidden = true;
      const mkIn = (campo, v, etq, extra) => {
        const i = document.createElement('input'); i.type = 'date'; i.className = 'fecha'; i.value = v || '';
        i.setAttribute('aria-label', `${etq} de ${r.cap}`);
        i.addEventListener('change', () => cambio(r, campo, i.value, i));
        return i;
      };
      const mkHoy = (inp) => { const b = el('button', 'mini hoy', 'Hoy'); b.type = 'button'; b.title = 'Poner la fecha de hoy'; b.addEventListener('click', () => { inp.value = new Date(hoy() * DIA).toISOString().slice(0, 10); inp.dispatchEvent(new Event('change')); }); return b; };
      const p1 = mkIn('inicio_prog', real.pi, 'Nuevo inicio programado'), p2 = mkIn('fin_prog', real.pf, 'Nuevo fin programado');
      const bVolver = el('button', 'mini', 'Volver al PPTO'); bVolver.type = 'button';
      bVolver.addEventListener('click', () => { p1.value = ''; p2.value = ''; cambio(r, 'inicio_prog', '', p1); cambio(r, 'fin_prog', '', p2); caja.hidden = true; });
      const l1 = el('label', null, 'Nuevo inicio'), l2 = el('label', null, 'Nuevo fin'); l1.append(p1); l2.append(p2);
      caja.append(l1, l2, bVolver);
      bProg.addEventListener('click', () => { caja.hidden = !caja.hidden; if (!caja.hidden) p1.focus(); });
      tProg.append(vProg, bProg, caja);
      const i1 = mkIn('inicio_real', real.i, 'Inicio real'), i2 = mkIn('fin_real', real.f, 'Fin real');
      const c1 = cell(), c2 = cell();
      const w1 = el('div', 'con-hoy'); w1.append(i1, mkHoy(i1)); c1.append(w1);
      const w2 = el('div', 'con-hoy'); w2.append(i2, mkHoy(i2)); c2.append(w2);
      const tEst = cell(), tFin = cell(null, 'n'), tDes = cell(null, 'n');
      const nt = document.createElement('input'); nt.type = 'text'; nt.className = 'nota'; nt.maxLength = 300; nt.value = real.n || '';
      nt.placeholder = 'Motivo o comentario'; nt.setAttribute('aria-label', `Nota de ${r.cap}`);
      nt.addEventListener('change', () => guardar(r.cod, r.cap, 'nota', nt.value.trim()));
      cell().append(nt);
      refs.push({ r, i1, i2, tEst, tFin, tDes, vProg, bProg, caja });
    });
    calculos();
  });

  function calculos() {
    const h = hoy();
    refs.forEach((x) => {
      const p = proyectar(x.r, D.real[key(x.r.cod, x.r.cap)], h); x.r.p = p;
      const debe = p.ri == null && p.rf == null && p.ppi <= h;
      x.vProg.replaceChildren();
      if (p.reprog) {
        const o = el('span', 'tachado', `${fT(x.r.pi)} → ${fT(x.r.pf)}`);
        const n = el('b', null, `${fT(p.ppi)} → ${fT(p.ppf)}`);
        x.vProg.append(o, document.createElement('br'), n, document.createTextNode(' '), el('span', 'pill info', 'Reprogramado'));
        x.bProg.textContent = 'Cambiar';
      } else { x.vProg.append(document.createTextNode(`${fT(x.r.pi)} → ${fT(x.r.pf)}`)); x.bProg.textContent = 'Reprogramar'; }
      x.tEst.replaceChildren(el('span', 'pill ' + (p.invalido || p.progMal ? 'bad' : p.estado === 'Terminado' ? 'ok' : /atrasado|pasado/.test(p.estado) ? 'bad' : 'info'), p.invalido ? 'Fin antes del inicio' : p.progMal ? 'Fechas programadas invertidas' : p.estado));
      x.i1.toggleAttribute('data-falta', debe);
      x.i2.setAttribute('aria-invalid', String(p.invalido));
      x.tFin.textContent = fT(p.qf);
      x.tDes.replaceChildren(el('span', 'pill ' + sem(p.desvio), dTxt(p.desvio)));
    });
  }

  function cambio(r, campo, valor, input) {
    const k = key(r.cod, r.cap), v = D.real[k] || { i: '', f: '', pi: '', pf: '', n: '' };
    const par = { inicio_real: ['i', 'f', 'El fin real no puede ser anterior al inicio real.'], fin_real: ['i', 'f', 'El fin real no puede ser anterior al inicio real.'],
                  inicio_prog: ['pi', 'pf', 'El nuevo fin programado no puede ser anterior al nuevo inicio.'], fin_prog: ['pi', 'pf', 'El nuevo fin programado no puede ser anterior al nuevo inicio.'] }[campo];
    const c = CAMPO[campo], ini = c === par[0] ? valor : v[par[0]], fin = c === par[1] ? valor : v[par[1]];
    if (ini && fin && dn(fin) < dn(ini)) {
      v[c] = valor; D.real[k] = v; calculos();
      mensaje(par[2] + ' No se guardó.', true);
      todo(false); return;
    }
    guardar(r.cod, r.cap, campo, valor);
    calculos(); todo(false);
  }

  // Refresca lo que depende de las fechas; con `tabla` true reconstruye también las filas.
  function todo(tabla) {
    ['d-titular', 'd-kpis', 'd-gantt', 'd-mo', 'd-decide'].forEach((n) => dash.draw(n));
    if (tabla) { D.rebuild = true; dash.draw('d-tabla'); }
  }

  dash.draw('d-gantt', (e) => {
    const rows = visibles(); e.replaceChildren();
    if (!rows.length) { e.textContent = 'Sin fechas del PPTO.'; return; }
    const W = e.clientWidth || 600, lw = Math.min(210, W * .3), rh = 36, H = rows.length * rh + 44, m = { t: 30, r: 54, b: 10, l: lw };
    const h = hoy();
    const lo = Math.min(...rows.map((r) => Math.min(r.pi, r.p.qi))), hi = Math.max(...rows.map((r) => Math.max(r.pf, r.p.qf)), h);
    const x = d3.scaleUtc().domain([new Date(lo * DIA), new Date(hi * DIA)]).nice(d3.utcMonth).range([m.l, W - m.r]);
    const X = (n) => x(new Date(n * DIA));
    const svg = d3.select(e).append('svg').attr('height', H).attr('viewBox', `0 0 ${W} ${H}`).attr('role', 'img').attr('aria-label', 'Programación teórica contra proyección');
    svg.append('g').attr('transform', `translate(0,${m.t - 8})`).call(d3.axisTop(x).ticks(W < 520 ? 4 : 8).tickFormat((d) => MES[d.getUTCMonth()] + ' ' + String(d.getUTCFullYear()).slice(2)).tickSize(0)).call((g) => g.select('.domain').remove());
    const g = svg.append('g').selectAll('g').data(rows).join('g').attr('transform', (r, i) => `translate(0,${m.t + i * rh})`);
    g.append('text').attr('x', 0).attr('y', rh / 2 + 4).style('fill', '#3E4A42').text((r) => { const t = (D.fr === 'TODOS' ? NOMF[r.cod] + ': ' : '') + r.cap; return t.length > 30 && W < 640 ? t.slice(0, 28) + '…' : t; });
    g.append('rect').attr('x', (r) => X(r.pi)).attr('y', 6).attr('height', 8).attr('rx', 3).attr('width', (r) => Math.max(3, X(r.pf) - X(r.pi))).style('fill', '#C9D3CB');
    g.append('rect').attr('x', (r) => X(r.p.qi)).attr('y', 17).attr('height', 12).attr('rx', 3).attr('width', (r) => Math.max(3, X(r.p.qf) - X(r.p.qi)))
      .style('fill', (r) => SEM[sem(r.p.desvio)]).style('opacity', (r) => (r.p.rf != null ? 1 : .75));
    g.append('text').attr('x', (r) => Math.max(X(r.p.qf), X(r.pf)) + 6).attr('y', 28).style('font-weight', 600).style('fill', (r) => SEM[sem(r.p.desvio)]).text((r) => dTxt(r.p.desvio));
    g.append('title').text((r) => `${r.cap}\nTeórico: ${fT(r.pi)} a ${fT(r.pf)}\nProyectado: ${fT(r.p.qi)} a ${fT(r.p.qf)}\n${r.p.estado}`);
    svg.append('line').attr('x1', X(h)).attr('x2', X(h)).attr('y1', m.t - 6).attr('y2', H - m.b).style('stroke', '#16201A').attr('stroke-dasharray', '3 3');
    svg.append('text').attr('x', X(h) + 4).attr('y', H - m.b - 2).style('fill', '#16201A').style('font-size', '11px').text('hoy');
  });

  dash.draw('d-mo', (e) => {
    const rows = visibles(); e.replaceChildren();
    const conMo = rows.filter((r) => r.mo > 0);
    if (!conMo.length) { e.textContent = 'Sin mano de obra presupuestada para este frente.'; return; }
    const todos = D.fr === 'TODOS';
    const t = porMes(conMo, true), q = porMes(conMo, false), re = {}, tipo = {};
    const mm = dash.data('mo_mensual');
    if (todos && mm.status === 'ok') {
      mm.data.forEach((r) => {
        const otros = num(r.proyT19) + num(r.proyURB5);   // frentes sin capítulos en el PPTO
        t[r.mes] = (t[r.mes] || 0) + otros; q[r.mes] = (q[r.mes] || 0) + otros;
        if (r.tipoReal === 'Mes cerrado' || r.tipoReal === 'Mes en curso') { re[r.mes] = num(r.realCivil) + num(r.realElectrico); tipo[r.mes] = r.tipoReal; }
      });
    }
    const leg = document.getElementById('d-leg-real'); if (leg) leg.hidden = !todos;
    const ks = [...new Set([...Object.keys(t), ...Object.keys(q), ...Object.keys(re)])].sort();
    const series = todos ? ['t', 'q', 'r'] : ['t', 'q'], val = { t, q, r: re };
    const NOM = { t: 'Teórica', q: 'Proyectada', r: 'Real (nómina)' }, COL = { t: '#A9BBC6', q: '#1A5632', r: '#C98A12' };
    const W = e.clientWidth || 520, H = 300, m = { t: 16, r: 8, b: 30, l: 50 };
    const x0 = d3.scaleBand().domain(ks).range([m.l, W - m.r]).padding(.2), x1 = d3.scaleBand().domain(series).range([0, x0.bandwidth()]).padding(.06);
    const y = d3.scaleLinear().domain([0, Math.max(1, ...ks.map((k) => Math.max(t[k] || 0, q[k] || 0, re[k] || 0))) * 1.1]).nice().range([H - m.b, m.t]);
    const svg = d3.select(e).append('svg').attr('height', H).attr('viewBox', `0 0 ${W} ${H}`).attr('role', 'img').attr('aria-label', 'Mano de obra por mes: teórica, proyectada y real');
    svg.append('g').attr('transform', `translate(${m.l},0)`).call(d3.axisLeft(y).ticks(5).tickSize(-(W - m.l - m.r)).tickFormat((v) => (v / 1e6).toLocaleString('es-CO') + ' M')).call((g) => { g.select('.domain').remove(); g.selectAll('line').style('stroke', '#EDF0EA'); });
    svg.append('g').attr('transform', `translate(0,${H - m.b})`).call(d3.axisBottom(x0).tickFormat((k) => (W < 440 || ks.length > 9 ? MES[+k.split('-')[1] - 1] : mesTxt(k))).tickSize(0).tickPadding(6)).call((g) => g.select('.domain').style('stroke', '#DDE2DA'));
    const g = svg.append('g').selectAll('g').data(ks).join('g').attr('transform', (k) => `translate(${x0(k)},0)`);
    g.selectAll('rect').data((k) => series.filter((c) => c !== 'r' || re[k] != null).map((c) => [c, val[c][k] || 0, k])).join('rect')
      .attr('x', (v) => x1(v[0])).attr('width', x1.bandwidth()).attr('y', (v) => y(v[1])).attr('height', (v) => y(0) - y(v[1])).attr('rx', 2)
      .style('fill', (v) => COL[v[0]])
      .append('title').text((v) => `${mesTxt(v[2])} · ${NOM[v[0]]}: ${fM(v[1])}${v[0] === 'r' && tipo[v[2]] === 'Mes en curso' ? ' (mes en curso, parcial)' : ''}`);
    const nota = el('p', 'sub', todos
      ? 'Real: nómina de todo Milán (operativos y eléctricos), sin administrativos. Teórica y proyectada incluyen Torre 19 y Urbanismo 5 según la proyección de nómina. El mes en curso es parcial.'
      : 'La nómina real no se separa por frente. Elija «Todos» para compararla con la teórica y la proyectada.');
    nota.style.marginTop = '8px'; e.append(nota);
  });

  dash.draw('d-decide', (e) => {
    const todas = filas(), h = hoy(); e.replaceChildren();
    const nom = (r) => NOMF[r.cod] + ' · ' + r.cap;
    const grupos = [
      ['Deberían haber iniciado y no tienen inicio real', todas.filter((r) => r.p.ri == null && r.p.rf == null && r.p.ppi <= h).sort((a, b) => a.p.ppi - b.p.ppi), (r) => `plan ${fT(r.p.ppi)}`],
      ['Plazo teórico vencido sin fin real', todas.filter((r) => r.p.ri != null && r.p.rf == null && r.p.ppf < h).sort((a, b) => a.p.ppf - b.p.ppf), (r) => `plan ${fT(r.p.ppf)}`],
      ['Mayor atraso proyectado', todas.filter((r) => r.p.desvio > 0).sort((a, b) => b.p.desvio - a.p.desvio).slice(0, 5), (r) => dTxt(r.p.desvio)],
      ['Inician en los próximos 14 días', todas.filter((r) => r.p.ri == null && r.p.ppi > h && r.p.ppi <= h + 14).sort((a, b) => a.p.ppi - b.p.ppi), (r) => fT(r.p.ppi)],
    ];
    const caja = el('div', 'dec');
    grupos.forEach(([t, lista, f]) => {
      const c = el('div', 'dec-g'); c.append(el('h3', null, `${t} (${lista.length})`));
      if (!lista.length) c.append(el('p', 'vacio', 'Nada por ahora.'));
      else { const ul = el('ul'); lista.forEach((r) => { const li = el('li'); li.append(el('span', null, nom(r)), el('b', null, f(r))); ul.append(li); }); c.append(ul); }
      caja.append(c);
    });
    e.append(caja);
  });

  // ---------- controles ----------
  function cambiarFrente(f) {
    D.fr = f;
    document.querySelectorAll('.mc [data-dfr]').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.dfr === f)));
    todo(true);
  }
  document.querySelectorAll('.mc [data-dfr]').forEach((b) => b.addEventListener('click', () => cambiarFrente(b.dataset.dfr)));

  const inClave = document.getElementById('d-clave'), inPor = document.getElementById('d-por');
  if (inPor) { inPor.value = ls(LS_POR) || ''; inPor.addEventListener('change', () => ls(LS_POR, inPor.value.trim())); }
  if (inClave) {
    inClave.value = ls(LS_CLAVE) || '';
    inClave.addEventListener('change', async () => {
      ls(LS_CLAVE, inClave.value.trim());
      if (!inClave.value.trim()) return;
      const pendientes = [...D.sucio]; D.sucio.clear();
      for (const k of pendientes) { const [cod, cap] = k.split('|'); const v = D.real[k] || {}; for (const c of Object.keys(CAMPO)) { if (v[CAMPO[c]]) await guardar(cod, cap, c, v[CAMPO[c]]); } }
      if (!pendientes.length) mensaje('Clave guardada en este navegador.');
    });
  }
  const bCsv = document.getElementById('d-csv');
  if (bCsv) bCsv.addEventListener('click', () => {
    const rows = filas(), h = ['frente', 'capitulo', 'inicio_teorico', 'fin_teorico', 'inicio_reprogramado', 'fin_reprogramado', 'inicio_real', 'fin_real', 'estado', 'inicio_proyectado', 'fin_proyectado', 'desvio_dias', 'nota'];
    const q = (v) => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
    const lineas = [h.join(',')].concat(rows.map((r) => [NOMF[r.cod], r.cap, fD(r.pi), fD(r.pf), r.p.reprog ? fD(r.p.ppi) : '', r.p.reprog ? fD(r.p.ppf) : '', fD(r.p.ri), fD(r.p.rf), r.p.estado, fD(r.p.qi), fD(r.p.qf), r.p.desvio, (D.real[key(r.cod, r.cap)] || {}).n || ''].map(q).join(',')));
    function fD(n) { return n == null ? '' : new Date(n * DIA).toISOString().slice(0, 10); }
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['﻿' + lineas.join('\n')], { type: 'text/csv;charset=utf-8' }));
    a.download = 'proyeccion_milan_' + new Date().toISOString().slice(0, 10) + '.csv'; a.click();
  });

  // ---------- vistas ----------
  function verVista(v) {
    const dir = v === 'direccion';
    const i = document.getElementById('v-interno'), d = document.getElementById('v-direccion');
    if (i) i.hidden = dir; if (d) d.hidden = !dir;
    document.querySelectorAll('.mc [data-vista]').forEach((b) => b.setAttribute('aria-selected', String(b.dataset.vista === v)));
    if (dir) { todo(true); if (D.msg) mensaje(D.msg, D.msgMal); }
    else if (window.CO_irA) window.CO_irA(document.querySelector('.mc .subnav [aria-selected=true]')?.dataset.tab || 'resumen');
    try { history.replaceState(null, '', '#' + (dir ? 'direccion' : 'control')); } catch (e) {}
  }
  document.querySelectorAll('.mc [data-vista]').forEach((b) => b.addEventListener('click', () => verVista(b.dataset.vista)));

  // Carga: primero lo que traiga la hoja por Streamlit (puede tener hasta 10 min de atraso), luego la lectura directa.
  let primera = true;
  dash.onData(() => {
    if (!D.cargado && dash.data('capitulos').status === 'ok') {
      D.cargado = true;
      const hoja = dash.data('programacion_real');
      D.real = cfg().endpoint ? mapa(hoja.status === 'ok' ? hoja.data : []) : Object.assign(mapa(hoja.status === 'ok' ? hoja.data : []), JSON.parse(ls(LS_REAL) || '{}'));
      if (!cfg().endpoint) mensaje('Falta el enlace de guardado: los cambios quedan solo en este navegador.', true);
      todo(true);
      sincronizar();
    }
    if (primera) { primera = false; if ((location.hash || '') === '#direccion') verVista('direccion'); }
  });
  setInterval(() => { if (!document.hidden && !document.getElementById('v-direccion')?.hidden) sincronizar(); }, 90000);
}
