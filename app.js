/* Dashboard Granja Porcina — se alimenta de data.json, que GitHub Actions
   regenera desde los Excel de OneDrive. Todo cálculo con fechas se hace aquí,
   así "ayer" y "hoy" siempre son los de quien mira la página. */
(function () {
  const REPO = 'LauraKChinchilla/proyecto-porcino-dashboard';
  const WORKFLOW = 'actualizar-datos.yml';
  const GEST = 114, LACT = 28;
  const $ = id => document.getElementById(id);
  const L = n => 'L ' + Math.round(n || 0).toLocaleString('es-HN');
  const pct = n => (n * 100).toFixed(1).replace('.', ',') + '%';
  const dec = (n, d = 1) => Number(n || 0).toFixed(d).replace('.', ',');
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  const MESL = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
  const pad = n => String(n).padStart(2, '0');
  const todayISO = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
  const addDays = (d, n) => { const t = new Date(d + 'T12:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); };
  const diffDays = (a, b) => Math.round((new Date(b + 'T12:00:00Z') - new Date(a + 'T12:00:00Z')) / 864e5);
  const fmtD = d => d ? `${+d.slice(8)} ${MES[+d.slice(5, 7) - 1]} ${d.slice(0, 4)}` : '—';
  const fmtDs = d => d ? `${+d.slice(8)} ${MES[+d.slice(5, 7) - 1]}` : '—';
  const monthKey = d => d.slice(0, 7);
  const monthLabel = k => `${MESL[+k.slice(5) - 1]} ${k.slice(2, 4)}`;
  const nextMonth = k => { let y = +k.slice(0, 4), m = +k.slice(5) + 1; if (m > 12) { m = 1; y++; } return `${y}-${pad(m)}`; };
  function ago(ts) {
    const s = (Date.now() - new Date(ts)) / 1000;
    if (s < 90) return 'hace un momento';
    if (s < 3600) return `hace ${Math.round(s / 60)} min`;
    if (s < 86400) return `hace ${Math.round(s / 3600)} h`;
    return `hace ${Math.round(s / 86400)} días`;
  }
  const fmtTS = ts => { const d = new Date(ts); return `${d.getDate()} ${MES[d.getMonth()]} ${pad(d.getHours())}:${pad(d.getMinutes())}`; };

  let DATA = null, lastGen = null, S = {};

  /* ---------------- Cálculos ---------------- */
  function compute(D) {
    const T = todayISO(), Y = addDays(T, -1);
    const libro = D.libro;
    const fechas = libro.map(r => r.fecha).filter(Boolean).sort();
    const inicio = fechas[0] || Y;
    const dias = Math.max(1, diffDays(inicio, Y) + 1), meses = dias / 30.4;
    const ent = libro.reduce((a, r) => a + r.entrada, 0), sal = libro.reduce((a, r) => a + r.salida, 0);
    const ventas = libro.filter(r => r.cat === 'Ventas').reduce((a, r) => a + r.entrada, 0);

    // socios
    const soc = { Wilian: { especie: 0, efectivo: 0, igual: 0 }, Erick: { especie: 0, efectivo: 0, igual: 0 } };
    D.aportes.forEach(a => { if (!soc[a.socio]) return; if (a.tipo === 'Especie') soc[a.socio].especie += a.total; if (a.tipo === 'Efectivo') soc[a.socio].efectivo += a.total; });
    let igualSin = 0;
    const igualEnSocios = D.aportes.some(a => a.tipo === 'Igualación');
    D.aportes.forEach(a => { if (a.tipo === 'Igualación' && soc[a.socio]) soc[a.socio].igual += a.total; });
    if (!igualEnSocios) libro.filter(r => r.cat === 'Aporte de socio').forEach(r => {
      const t = r.concepto.toLowerCase();
      if (/eric/.test(t)) soc.Erick.igual += r.entrada; else if (/wili/.test(t)) soc.Wilian.igual += r.entrada; else igualSin += r.entrada;
    });
    Object.values(soc).forEach(s => s.total = s.especie + s.efectivo + s.igual);

    // partos y eventos
    const partos = D.partos.slice().sort((a, b) => a.fecha < b.fecha ? -1 : 1);
    const reales = partos.filter(p => p.fecha <= T);
    const conDatos = reales.filter(p => p.vivos != null);
    const prom = conDatos.length ? conDatos.reduce((a, p) => a + p.vivos, 0) / conDatos.length : 10;
    const destDe = p => p.destete && p.destete > p.fecha ? p.destete : addDays(p.fecha, LACT);
    const destetadas = conDatos.filter(p => destDe(p) < T);
    const vivDest = destetadas.reduce((a, p) => a + p.vivos, 0), bajDest = destetadas.reduce((a, p) => a + (p.bajas || 0), 0);
    let mortC = null, vivC = 0, bajC = 0;

    const ev = [];
    const near = (c, d, tol = 25) => ev.some(e => e.cerda === c && Math.abs(diffDays(e.parto, d)) <= tol);
    reales.forEach(p => ev.push({ cerda: p.cerda, parto: p.fecha, tipo: 'real', vivos: p.vivos, bajas: p.bajas, destete: destDe(p) }));
    partos.filter(p => p.fecha > T).forEach(p => { if (!near(p.cerda, p.fecha)) ev.push({ cerda: p.cerda, parto: p.fecha, tipo: 'esperado', destete: addDays(p.fecha, LACT) }); });
    D.celos.forEach(c => { if (c.partoEsperado && !near(c.cerda, c.partoEsperado)) ev.push({ cerda: c.cerda, parto: c.partoEsperado, tipo: c.partoEsperado < T ? 'sin registrar' : (c.monta > T ? 'planificado' : 'esperado'), destete: addDays(c.partoEsperado, LACT), monta: c.monta }); });
    [...D.partos, ...D.celos].forEach(p => { if (p.proximaMonta) { const pe = addDays(p.proximaMonta, GEST); if (!near(p.cerda, pe)) ev.push({ cerda: p.cerda, parto: pe, tipo: 'planificado', destete: addDays(pe, LACT), monta: p.proximaMonta }); } });
    ev.sort((a, b) => a.parto < b.parto ? -1 : 1);

    // inventario de lechones por camada (hoja Control de lechones)
    const lotes = (D.lechones || []).map(l => {
      const reg = partos.find(p => l.cerdas.includes(p.cerda) && Math.abs(diffDays(p.fecha, l.fecha)) <= 10);
      const destete = reg && reg.destete && reg.destete > l.fecha ? reg.destete : addDays(l.fecha, LACT);
      const stock = Math.max(0, l.vivos - l.muertes - l.ventas);
      const edad = diffDays(l.fecha, T);
      return { ...l, nombre: l.cerdas.join(' y ') || '—', destete, stock, edad, listo: destete <= T, reg };
    });
    const listosHoja = lotes.filter(l => l.listo).reduce((a, l) => a + l.stock, 0);
    // Lechones vendidos que están en Dinero pero no se restaron en la hoja Cerdas
    const vendDinero = libro.filter(r => r.cat === 'Ventas' && !/cerdo/i.test(r.tipo || '')).reduce((x, r) => { const mm = (r.concepto || '').toLowerCase().match(/(\d+)\s*(lech|cerdit)/); return x + (mm ? +mm[1] : 0); }, 0);
    const vendHoja = lotes.reduce((x, l) => x + (l.ventas || 0), 0);
    const sinRestar = Math.max(0, vendDinero - vendHoja);
    const listos = Math.max(0, listosHoja - sinRestar);
    const lactando = lotes.filter(l => !l.listo).reduce((a, l) => a + l.stock, 0);
    // mortalidad: preferir Control de lechones (se lleva al día); si no hay, usar el registro de partos
    const lDest = lotes.filter(l => l.listo && l.vivos);
    if (lDest.length) {
      const v = lDest.reduce((a, l) => a + l.vivos, 0), m = lDest.reduce((a, l) => a + l.muertes, 0);
      if (v) { mortC = m / v; vivC = v; bajC = m; }
    }

    // hato y engorde (Excel sencillo)
    const hato = (D.hato || []).map(h => {
      const ps = partos.filter(p => p.cerda === h.codigo && p.fecha <= T);
      const ult = ps.length ? ps[ps.length - 1] : null;
      const pend = ev.filter(e => e.cerda === h.codigo && e.parto > T && e.tipo !== 'real')[0];
      return { ...h, partos: ps.length, vivos: ps.reduce((a, p) => a + (p.vivos || 0), 0), ultimo: ult ? ult.fecha : null, proximo: pend ? pend.parto : null };
    });
    const lotesE = {};
    (D.engorde || []).forEach(m => {
      const l = lotesE[m.lote] = lotesE[m.lote] || { lote: m.lote, entraron: 0, vendidos: 0, muertos: 0, ventasL: 0, sinFecha: 0, precio: (D.engordePrecios || {})[m.lote] || null };
      const q = m.cantidad || 0, mv = (m.movimiento || '').toLowerCase();
      if (/compra|paso/.test(mv)) l.entraron += q; else if (/venta/.test(mv)) { l.vendidos += q; l.ventasL += m.monto || 0; } else if (/muerte/.test(mv)) l.muertos += q;
      if (!m.fecha) l.sinFecha++;
    });
    const engorde = Object.values(lotesE).map(l => ({ ...l, quedan: l.entraron - l.vendidos - l.muertos }));
    const engQuedan = engorde.reduce((a, l) => a + l.quedan, 0), engValor = engorde.reduce((a, l) => a + l.quedan * (l.precio || 0), 0);

    // inventario vacunas próximas
    const refuerzos = D.vacunas.filter(v => /^\d{4}-/.test(v.refuerzo || '') && v.refuerzo >= addDays(T, -3)).sort((a, b) => a.refuerzo < b.refuerzo ? -1 : 1);

    return { T, Y, inicio, dias, meses, ent, sal, saldo: ent - sal, ventas, gastoMes: sal / meses, ventaMes: ventas / meses, soc, igualSin,
      partos, reales, conDatos, prom, ev, refuerzos, lotes, listos, lactando, sinRestar, hato, engorde, engQuedan, engValor,
      mort: mortC != null ? mortC : (vivDest ? bajDest / vivDest : 0), vivDest: mortC != null ? vivC : vivDest, bajDest: mortC != null ? bajC : bajDest,
      mortFuente: mortC != null ? 'Control de lechones' : 'Registro de partos' };
  }

  /* ---------------- Render ---------------- */
  function bars(el, rows, color, total) {
    const max = Math.max(1, ...rows.map(r => Math.abs(r[1])));
    el.innerHTML = rows.map(r => `<div class="hbar" title="${esc(r[0])}: ${L(r[1])}${total ? ' (' + pct(r[1] / total) + ')' : ''}"><span class="n">${esc(r[0])}</span><span class="t"><span class="f" style="display:block;width:${(Math.abs(r[1]) / max * 100).toFixed(1)}%;background:${color}"></span></span><span class="v">${L(r[1])}${total ? ` <span class="muted">${Math.round(r[1] / total * 100)}%</span>` : ''}</span></div>`).join('') || '<p class="muted">Sin datos</p>';
  }
  const groupBy = (arr, key, val) => Object.entries(arr.reduce((m, r) => { const k = key(r), v = val(r); if (v) m[k] = (m[k] || 0) + v; return m; }, {})).sort((a, b) => b[1] - a[1]);

  // Último conteo (hoja Conteos) de un grupo: 'engorde' (filas con nombre de lote) o 'lechones' (filas "Camada de la …")
  function ultConteo(grupo) {
    const cs = (DATA.conteos || []).filter(c => c.fecha && (grupo === 'lechones' ? /^camada/i.test(c.que) : grupo === 'engorde' ? (DATA.engorde || []).some(m => m.lote === c.que) : true));
    return cs.sort((x, y) => x.fecha < y.fecha ? 1 : -1)[0] || null;
  }
  function render() {
    const D = DATA, C = S = compute(D);
    $('periodo').innerHTML = `Periodo del libro diario: <b>${fmtD(C.inicio)}</b> → <b>${fmtD(C.Y)}</b> · ${C.dias} días`;

    // KPIs
    const cap = C.soc.Wilian.total + C.soc.Erick.total, dif = C.soc.Wilian.total - C.soc.Erick.total;
    const def = C.gastoMes - C.ventaMes;
    const precio = (D.costo && D.costo.precio) || 2300;
    const costoU = D.costo && D.costo.lechones ? D.costo.total / D.costo.lechones : null;
    const costoCerdo = D.costo && D.costo.costoCerdo ? D.costo.costoCerdo : null;
    const kpis = [
      ['Capital total de socios', L(cap), `Wilian ${L(C.soc.Wilian.total)} · Erick ${L(C.soc.Erick.total)}`, Math.abs(dif) < 1 ? ['good', '✓ Igualados'] : ['warn', '! Diferencia ' + L(Math.abs(dif))]],
      ['Saldo en caja', L(C.saldo), `Entradas ${L(C.ent)} − salidas ${L(C.sal)}`, C.saldo < 0 ? ['bad', '▼ Negativo'] : null],
      ['Gasto promedio mensual', L(C.gastoMes), `${L(C.sal / C.dias)} por día`, null],
      ['Ventas promedio mensuales', L(C.ventaMes), `${L(C.ventas)} vendidos en el periodo`, null],
      ['Resultado operativo', L(C.ventas - C.sal), `Ventas − gastos en ${C.dias} días`, C.ventas - C.sal < 0 ? ['bad', '▼ Déficit'] : ['good', '▲ Superávit']],
      ['Cobertura de caja', def > 0 ? dec(C.saldo / def) + ' meses' : 'Sin déficit', 'Al ritmo actual de gasto y venta', def > 0 && C.saldo / def < 2 ? ['warn', '! Ajustado'] : null],
      ['Listos para vender', `${C.listos} lechones`, `≈ ${L(C.listos * precio)} a ${L(precio)} · ${C.lactando} más en lactancia`, C.listos ? ['good', '● Destetados'] : null],
      ...(C.engorde.length ? [['Cerdos de engorde', `${C.engQuedan} en granja`, C.engValor ? `≈ ${L(C.engValor)} a precio estimado` + (costoCerdo ? ` · ganancia ≈ ${L(C.engValor - C.engQuedan * costoCerdo)}` : '') : 'Sin precio estimado', ultConteo('engorde') ? ['good', `✓ Contados el ${fmtDs(ultConteo('engorde').fecha)}`] : ['warn', '! Confirmar conteo']]] : []),
      ['Mortalidad de lechones', pct(C.mort), `${C.bajDest} muertes de ${C.vivDest} vivos (camadas destetadas)`, C.mort > 0.2 ? ['bad', '▲ Alta'] : ['good', '✓ Aceptable']],
      ['Margen por lechón', costoU != null ? L(precio - costoU) : '—', costoU != null ? `Costo ${L(costoU)} · precio ${L(precio)}` : 'Sin hoja de costo', costoU != null && precio > costoU ? ['good', '✓ Positivo'] : null],
    ];
    $('kpiGrid').innerHTML = kpis.map(k => `<div class="card kpi"><div class="lbl">${k[0]}</div><div class="val">${k[1]}</div><div class="note">${k[2]}</div>${k[3] ? `<div style="margin-top:8px"><span class="badge ${k[3][0]}">${k[3][1]}</span></div>` : ''}</div>`).join('');

    // Flujo
    $('entTot').textContent = L(C.ent); $('salTot').textContent = L(C.sal);
    bars($('entBars'), groupBy(D.libro, r => r.cat, r => r.entrada), 'var(--s3)', C.ent);
    bars($('salBars'), groupBy(D.libro, r => r.cat, r => r.salida), 'var(--s2)', C.sal);
    ventasMes(D);
    $('libro').innerHTML = '<thead><tr><th>Fila</th><th>Fecha</th><th>Concepto</th><th>Categoría</th><th class="num">Entrada</th><th class="num">Salida</th></tr></thead><tbody>' +
      D.libro.map(r => `<tr><td class="muted">${r.fila}</td><td class="muted" style="white-space:nowrap">${r.fecha ? fmtDs(r.fecha) : '<span class="badge warn">sin fecha</span>'}</td><td>${esc(r.concepto)}</td><td class="muted">${esc(r.cat)}</td><td class="num">${r.entrada ? L(r.entrada) : ''}</td><td class="num">${r.salida ? L(r.salida) : ''}</td></tr>`).join('') +
      `<tr class="tot"><td></td><td></td><td>Total</td><td></td><td class="num">${L(C.ent)}</td><td class="num">${L(C.sal)}</td></tr><tr class="tot"><td></td><td></td><td>Saldo</td><td></td><td class="num" colspan="2">${L(C.saldo)}</td></tr></tbody>`;

    // Socios
    const socs = [['Wilian', C.soc.Wilian], ['Erick', C.soc.Erick]];
    $('socioSplit').innerHTML = socs.map((s, i) => `<div title="${s[0]}: ${L(s[1].total)}" style="width:${cap ? s[1].total / cap * 100 : 50}%;background:var(--s${i + 1})"></div>`).join('');
    $('socioLegend').innerHTML = socs.map((s, i) => `<span><i style="background:var(--s${i + 1})"></i>${s[0]} · ${L(s[1].total)} (${cap ? Math.round(s[1].total / cap * 100) : 0}%)</span>`).join('');
    $('socioTbl').innerHTML = '<thead><tr><th>Socio</th><th class="num">Especie</th><th class="num">Efectivo</th><th class="num">Igualación</th><th class="num">Total</th></tr></thead><tbody>' +
      socs.map(s => `<tr><td>${s[0]}</td><td class="num">${L(s[1].especie)}</td><td class="num">${L(s[1].efectivo)}</td><td class="num">${L(s[1].igual)}</td><td class="num"><b>${L(s[1].total)}</b></td></tr>`).join('') +
      `<tr class="tot"><td>Total</td><td class="num">${L(C.soc.Wilian.especie + C.soc.Erick.especie)}</td><td class="num">${L(C.soc.Wilian.efectivo + C.soc.Erick.efectivo)}</td><td class="num">${L(C.soc.Wilian.igual + C.soc.Erick.igual)}</td><td class="num">${L(cap)}</td></tr></tbody>`;
    const inv = D.aportes.filter(a => a.tipo !== 'Efectivo' && a.cat !== 'Ajuste');
    const cats = groupBy(inv, a => a.cat, a => a.total).map(c => c[0]);
    const invRows = cats.map(c => [c, inv.filter(a => a.cat === c && a.socio === 'Wilian').reduce((x, a) => x + a.total, 0), inv.filter(a => a.cat === c && a.socio === 'Erick').reduce((x, a) => x + a.total, 0)]);
    const invMax = Math.max(1, ...invRows.map(r => r[1] + r[2]));
    const ajuste = D.aportes.filter(a => a.cat === 'Ajuste').reduce((x, a) => x + a.total, 0);
    $('invBars').innerHTML = invRows.map(r => `<div class="hbar" title="${esc(r[0])}: Wilian ${L(r[1])} · Erick ${L(r[2])}"><span class="n">${esc(r[0])}</span><span class="t" style="display:flex;gap:2px;background:transparent">${r[1] ? `<span style="width:${r[1] / invMax * 100}%;background:var(--s1);border-radius:4px"></span>` : ''}${r[2] ? `<span style="width:${r[2] / invMax * 100}%;background:var(--s2);border-radius:4px"></span>` : ''}</span><span class="v">${L(r[1] + r[2])}</span></div>`).join('') +
      (ajuste ? `<p class="cap" style="margin:10px 0 0">Incluye un ajuste de ${L(ajuste)} registrado por Wilian (“efectivo restante”), ya descontado de su total.</p>` : '');

    // Producción
    const pMax = Math.max(1, ...C.reales.map(p => p.total || p.vivos || 0));
    $('partoBars').innerHTML = C.reales.map(p => {
      if (p.vivos == null) return `<div class="hbar"><span class="n">${esc(p.cerda)} · ${fmtDs(p.fecha)}</span><span class="t"></span><span class="v"><span class="badge warn">sin datos</span></span></div>`;
      const b = p.bajas || 0, sob = Math.max(0, p.vivos - b), m = p.muertos || 0;
      return `<div class="hbar" title="Cerda ${esc(p.cerda)} (${fmtD(p.fecha)}): ${p.total ?? p.vivos} nacidos, ${p.vivos} vivos, ${b} bajas"><span class="n">${esc(p.cerda)} · ${fmtDs(p.fecha)}</span><span class="t" style="display:flex;gap:2px;background:transparent">${sob ? `<span style="width:${sob / pMax * 100}%;background:var(--s3);border-radius:4px"></span>` : ''}${b ? `<span style="width:${b / pMax * 100}%;background:var(--s2);border-radius:4px"></span>` : ''}${m ? `<span style="width:${m / pMax * 100}%;background:var(--muted);border-radius:4px"></span>` : ''}</span><span class="v">${sob} de ${p.total ?? p.vivos}</span></div>`;
    }).join('') + `<p class="cap" style="margin:10px 0 0">${C.conDatos.reduce((a, p) => a + (p.total || p.vivos), 0)} nacidos · ${C.conDatos.reduce((a, p) => a + p.vivos, 0)} vivos · ${C.conDatos.reduce((a, p) => a + (p.bajas || 0), 0)} bajas · promedio ${dec(C.prom)} vivos por camada.</p>`;
    if (D.costo) {
      const k = D.costo;
      $('costoTbl').innerHTML = '<tbody>' + k.items.map(i => `<tr><td>${esc(i.concepto.charAt(0).toUpperCase() + i.concepto.slice(1))}</td><td class="num">${L(i.total)}</td></tr>`).join('') +
        `<tr class="tot"><td>Costo por camada</td><td class="num">${L(k.total)}</td></tr><tr><td>Costo por lechón (÷${k.lechones})</td><td class="num">${L(costoU)}</td></tr><tr><td>Precio de venta</td><td class="num">${L(precio)}</td></tr></tbody>`;
      const vend = C.prom * (1 - C.mort);
      $('margenCallout').innerHTML = `Cada lechón vendido deja <b>${L(precio - costoU)}</b> según el modelo. Con la mortalidad real (<b>${pct(C.mort)}</b>), una camada de ${dec(C.prom)} vivos termina en ~${dec(vend)} lechones vendibles, y el costo real sube a <b>${L(vend ? k.total / vend : 0)}</b> por lechón${vend && k.total / vend > precio ? ' — <b>por encima del precio de venta</b>' : ''}.`;
    }

    // Lechones en granja
    const lMax = Math.max(1, ...C.lotes.map(l => l.vivos));
    $('loteBars').innerHTML = C.lotes.length ? C.lotes.map(l => {
      const seg = (n, col, t) => n ? `<span title="${t}: ${n}" style="width:${n / lMax * 100}%;background:${col};border-radius:4px"></span>` : '';
      return `<div class="hbar" title="Cerda ${esc(l.nombre)} · parto ${fmtD(l.fecha)} · ${l.vivos} vivos, ${l.muertes} muertes, ${l.ventas} vendidos, ${l.stock} en granja"><span class="n">${esc(l.nombre)} · ${fmtDs(l.fecha)}</span><span class="t" style="display:flex;gap:2px;background:transparent">${seg(l.ventas, 'var(--s1)', 'Vendidos')}${seg(l.muertes, 'var(--s2)', 'Muertes')}${seg(l.stock, l.listo ? 'var(--s3)' : 'var(--s4)', l.listo ? 'Listos para vender' : 'En lactancia')}</span><span class="v">${l.stock ? `<b>${l.stock}</b> ${l.listo ? 'listos' : 'lactando'}` : '<span class="muted">0 en granja</span>'}</span></div>`;
    }).join('') : '<p class="muted">La hoja “Control de lechones” no tiene registros.</p>';
    $('loteTbl').innerHTML = '<thead><tr><th>Camada</th><th>Parto</th><th class="num">Edad</th><th class="num">En granja</th><th>Estado</th></tr></thead><tbody>' +
      C.lotes.filter(l => l.stock).map(l => `<tr><td>${esc(l.nombre)}</td><td>${fmtDs(l.fecha)}</td><td class="num">${l.edad} días</td><td class="num"><b>${l.stock}</b></td><td>${l.listo ? '<span class="badge good">Listo para vender</span>' : `<span class="badge warn">Destete ${fmtDs(l.destete)}</span>`}</td></tr>`).join('') +
      `<tr class="tot"><td>Total</td><td></td><td></td><td class="num">${C.listos + C.lactando}</td><td>${C.listos} listos · ${C.lactando} lactando</td></tr></tbody>`;
    const ucl = ultConteo('lechones');
    $('loteCallout').innerHTML = (C.listos ? `Hay <b>${C.listos} lechones destetados sin vender</b>: a ${L(precio)} son <b>${L(C.listos * precio)}</b>. La proyección los cuenta como venta en el mes actual.` : 'No hay lechones destetados pendientes de venta según la hoja Cerdas.') +
      (ucl ? ` Último conteo de lechones: <b>${fmtD(ucl.fecha)}</b>${ucl.quien ? ' por ' + esc(ucl.quien) : ''}.` : ' Todavía no se ha hecho un conteo de lechones desde la pantalla de registro.');

    // Animales: hato y engorde
    if ($('hatoTbl')) {
      const act = C.hato.filter(h => /^activ/i.test(h.estado));
      $('hatoCap').textContent = C.hato.length ? `${act.filter(h => !/verraco/i.test(h.tipo)).length} cerdas y ${act.filter(h => /verraco/i.test(h.tipo)).length} verraco(s) activos · ${C.hato.length - act.length} vendidos, muertos o descartados` : 'Sin registros en la hoja Hato';
      $('hatoTbl').innerHTML = '<thead><tr><th>Código</th><th>Tipo</th><th>Estado</th><th class="num">Partos</th><th class="num">Lechones vivos</th><th>Último parto</th><th>Próximo parto</th></tr></thead><tbody>' +
        C.hato.map(h => `<tr><td><b>${esc(h.codigo)}</b></td><td class="muted">${esc(h.tipo)}</td><td>${/^activ/i.test(h.estado) ? '<span class="badge good">' + esc(h.estado) + '</span>' : '<span class="badge bad">' + esc(h.estado) + (h.salida ? ' · ' + fmtDs(h.salida) : '') + '</span>'}</td><td class="num">${/verraco/i.test(h.tipo) ? '' : h.partos}</td><td class="num">${/verraco/i.test(h.tipo) ? '' : h.vivos}</td><td>${h.ultimo ? fmtDs(h.ultimo) : ''}</td><td>${h.proximo ? fmtDs(h.proximo) : ''}</td></tr>`).join('') + '</tbody>';
      const cc = (DATA.costo && DATA.costo.costoCerdo) || null;
      $('engTbl').innerHTML = C.engorde.length ? `<thead><tr><th>Lote</th><th class="num">Entraron</th><th class="num">Vendidos</th><th class="num">Muertos</th><th class="num">Quedan</th><th class="num">Valor estimado</th>${cc ? '<th class="num">Ganancia estimada</th>' : ''}</tr></thead><tbody>` +
        C.engorde.map(l => `<tr><td>${esc(l.lote)}</td><td class="num">${l.entraron}</td><td class="num">${l.vendidos}</td><td class="num">${l.muertos}</td><td class="num"><b>${l.quedan}</b></td><td class="num">${l.precio ? L(l.quedan * l.precio) : '—'}</td>${cc ? `<td class="num">${l.precio ? L(l.quedan * (l.precio - cc)) : '—'}</td>` : ''}</tr>`).join('') +
        `<tr class="tot"><td>Total</td><td></td><td></td><td></td><td class="num">${C.engQuedan}</td><td class="num">${C.engValor ? L(C.engValor) : '—'}</td>${cc ? `<td class="num">${C.engValor ? L(C.engValor - C.engQuedan * cc) : '—'}</td>` : ''}</tr></tbody>` : '<tbody><tr><td class="muted">Sin movimientos en la hoja Engorde.</td></tr></tbody>';
      const uc = ultConteo('engorde');
      const sinMuertes = !uc && C.engorde.some(l => !l.muertos);
      $('engCallout').innerHTML = C.engorde.length ? `Según la hoja Engorde quedan <b>${C.engQuedan} cerdos</b>${C.engValor ? `, unos <b>${L(C.engValor)}</b> al precio estimado` : ''}. ${sinMuertes ? 'Todavía no hay muertes anotadas, así que este número puede estar alto: confírmenlo con un conteo. ' : ''}${uc ? `Último conteo: <b>${fmtD(uc.fecha)}</b>${uc.quien ? ' por ' + esc(uc.quien) : ''}. ` : ''}No se incluyen en la proyección de caja porque no hay fecha de venta.` + (cc ? `<br><br>Criar un cerdo de engorde, desde que nace hasta que se vende, cuesta <b>${L(cc)} en total</b> (no por mes)${C.engorde.some(l => l.precio) ? `; vendiéndolo a ${L(C.engorde.find(l => l.precio).precio)} deja unos <b>${L(C.engorde.find(l => l.precio).precio - cc)} por cerdo</b>` : ''}.` : '') : '';
    }

    // Calendario
    const desde = monthKey(addDays(C.T, -100)), hasta = monthKey(addDays(C.T, 185));
    const meses = []; for (let k = desde; k <= hasta; k = nextMonth(k)) meses.push(k);
    const cls = { real: 'done', esperado: '', planificado: 'plan', 'sin registrar': 'late' };
    $('timeline').innerHTML = meses.map(k => {
      const es = C.ev.filter(e => monthKey(e.parto) === k);
      return `<div class="tl-row"><div class="tl-m">${monthLabel(k)}<div class="muted" style="font-weight:400;font-size:12px">${es.length} parto${es.length === 1 ? '' : 's'}</div></div><div class="chips">${es.length ? es.map(e => `<span class="chip ${cls[e.tipo]}" title="${e.tipo}${e.monta ? ' · monta ' + fmtD(e.monta) : ''}"><b>${esc(e.cerda)}</b> · ${+e.parto.slice(8)}</span>`).join('') : `<span class="muted" style="font-size:13px">Sin partos${k > monthKey(C.T) ? ': mes sin destetes al siguiente' : ''}</span>`}</div></div>`;
    }).join('');

    // Inventario
    $('medTbl').innerHTML = '<thead><tr><th>Producto</th><th>Tipo</th><th class="num">Frascos</th><th>Vence</th><th>Estado</th></tr></thead><tbody>' + D.medicamentos.map(m => {
      const v = /^\d{4}-\d{2}/.test(m.vence || '') ? m.vence : null;
      const st = !v ? ['', 'Sin fecha'] : v < C.T ? ['bad', 'Vencido'] : diffDays(C.T, v) <= 90 ? ['warn', 'Por vencer'] : ['good', 'Vigente'];
      const agot = m.cantidad === 0;
      return `<tr><td>${esc(m.nombre)}</td><td class="muted">${esc(m.tipo || '')}</td><td class="num">${m.cantidad ?? '—'}</td><td>${v ? MESL[+v.slice(5, 7) - 1] + ' ' + v.slice(0, 4) : '—'}</td><td>${agot ? '<span class="badge warn">Agotado</span> ' : ''}<span class="badge ${st[0]}">${st[1]}</span></td></tr>`;
    }).join('') + '</tbody>';
    $('concTbl').innerHTML = '<thead><tr><th>Concentrado</th><th class="num">Bolsas</th><th>Vence</th></tr></thead><tbody>' + D.concentrado.map(c => {
      const v = /^\d{4}-/.test(c.vence || '') ? c.vence : null;
      return `<tr><td>${esc(c.tipo)}</td><td class="num">${c.bolsas ?? '—'}${c.bolsas != null && c.bolsas <= 1 ? ' <span class="badge warn">bajo</span>' : ''}</td><td>${v ? fmtD(v) + (v < C.T ? ' <span class="badge bad">vencido</span>' : '') : '—'}</td></tr>`;
    }).join('') + '</tbody>';
    $('vacTbl').innerHTML = C.refuerzos.length ? '<thead><tr><th>Cerda</th><th>Vacuna</th><th>Refuerzo</th></tr></thead><tbody>' + C.refuerzos.map(v => `<tr><td>${esc(v.cerda)}</td><td>${esc(v.vacuna)}</td><td>${fmtD(v.refuerzo)}${v.refuerzo < C.T ? ' <span class="badge warn">¿aplicado?</span>' : ''}</td></tr>`).join('') + '</tbody>' : '<tbody><tr><td class="muted">No hay refuerzos con fecha próxima en el registro de vacunas.</td></tr></tbody>';

    // Notas automáticas
    const notas = [];
    const sinFecha = D.libro.filter(r => !r.fecha).length;
    if (sinFecha) notas.push(`${sinFecha} de ${D.libro.length} movimientos de la hoja Dinero no tienen fecha; por eso el gasto se calcula como promedio del periodo y no mes a mes.`);
    const sinDet = D.libro.filter(r => r.cat === 'Sin detalle' || /falta escribir/i.test(r.nota || ''));
    if (sinDet.length) notas.push(`${sinDet.length} gasto(s) sin descripción (${sinDet.map(r => L(r.salida)).join(', ')}).`);
    if (C.igualSin) notas.push(`Hay ${L(C.igualSin)} de ingreso de capital sin socio identificado.`);
    C.reales.filter(p => p.vivos == null).forEach(p => notas.push(`La cerda ${p.cerda} parió el ${fmtD(p.fecha)} pero no tiene nacidos ni vivos registrados.`));
    C.ev.filter(e => e.tipo === 'sin registrar').forEach(e => notas.push(`La cerda ${e.cerda} debía parir el ${fmtD(e.parto)} y no aparece en el registro de partos.`));
    C.partos.filter(p => p.fecha <= C.T && p.vivos != null && p.bajas == null && diffDays(p.fecha, C.T) > 7).forEach(p => notas.push(`Cerda ${p.cerda}: no se han anotado bajas desde el parto (${fmtD(p.fecha)}). Si no hubo, escribir 0.`));
    C.lotes.forEach(l => { if (l.reg && l.reg.vivos != null && l.cerdas.length === 1 && l.reg.vivos !== l.vivos) notas.push(`Cerda ${l.nombre}: ${l.vivos} vivos en “Control de lechones” pero ${l.reg.vivos} en “Registro de parto”. Se usa Control de lechones para el inventario.`); });
    const porConf = C.hato.filter(h => /confirmar/i.test(h.origen || ''));
    if (porConf.length) notas.push(`Hato: falta el origen de ${porConf.map(h => h.codigo).join(', ')}.`);
    C.engorde.filter(l => l.sinFecha).forEach(l => notas.push(`Engorde, ${l.lote}: ${l.sinFecha} movimiento(s) sin fecha.`));
    if (C.sinRestar) notas.push(`Hay ${C.sinRestar} lechones vendidos en la hoja Dinero que no se restaron en la columna Vendidos de la hoja Cerdas. El dashboard ya los descuenta de los "listos para vender", pero conviene anotarlos en su camada.`);
    if (Math.abs(dif) >= 1) notas.push(`Los aportes de los socios no están igualados: diferencia de ${L(Math.abs(dif))}.`);
    (D.avisos || []).forEach(a => notas.push(a));
    $('notasAuto').innerHTML = notas.length ? notas.map(n => `<li>${esc(n)}</li>`).join('') : '<li>Sin observaciones.</li>';

    // Proyección: sliders con defaults reales la primera vez
    const m = $('mort'), g = $('gasto'), p = $('precio');
    if (!m.dataset.touched) m.value = Math.round(C.mort * 100);
    if (!g.dataset.touched) g.value = Math.round(C.gastoMes / 500) * 500;
    if (!p.dataset.touched) p.value = precio;
    proj();
  }


  /* ---------- Ventas por mes ---------- */
  function ventasMes(D) {
    const T = todayISO();
    const esCerdo = r => /cerdo/i.test(r.tipo || '') || (r.entrada && r.cantidad == null && /cerdit|cerdo/i.test(r.concepto) && r.entrada / (parseInt((r.concepto.match(/\d+/) || [1])[0]) || 1) > 4000);
    const ventas = D.libro.filter(r => r.cat === 'Ventas' && r.entrada);
    const gastos = D.libro.filter(r => r.salida);
    const fechadas = D.libro.filter(r => r.fecha).map(r => r.fecha).sort();
    if (!fechadas.length) { $('vmChart').innerHTML = '<p class="muted">No hay movimientos con fecha.</p>'; return; }
    const meses = []; for (let k = monthKey(fechadas[0]); k <= monthKey(T); k = nextMonth(k)) meses.push(k);
    const fila = k => {
      const v = ventas.filter(r => k === 'sf' ? !r.fecha : r.fecha && monthKey(r.fecha) === k);
      return { k, lbl: k === 'sf' ? 'Sin fecha' : monthLabel(k), lech: v.filter(r => !esCerdo(r)).reduce((a, r) => a + r.entrada, 0), cerd: v.filter(esCerdo).reduce((a, r) => a + r.entrada, 0),
        gas: gastos.filter(r => k === 'sf' ? !r.fecha : r.fecha && monthKey(r.fecha) === k).reduce((a, r) => a + r.salida, 0), n: v.length };
    };
    const rows = [...(ventas.some(r => !r.fecha) || gastos.some(r => !r.fecha) ? [fila('sf')] : []), ...meses.map(fila)];
    const W = 900, H = 300, pl = 64, pr = 16, pt = 24, pb = 34, el = $('vmChart');
    const max = Math.max(1, ...rows.map(r => Math.max(r.lech + r.cerd, r.gas))) * 1.12;
    const y = v => pt + (1 - v / max) * (H - pt - pb), bw = (W - pl - pr) / rows.length, w = Math.min(30, bw * .3);
    const step = Math.pow(10, Math.floor(Math.log10(max / 4))), nice = Math.ceil(max / 4 / step) * step;
    let s = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Ventas y gastos por mes">`;
    for (let t = 0; t <= max; t += nice) s += `<line x1="${pl}" x2="${W - pr}" y1="${y(t)}" y2="${y(t)}" stroke="${t === 0 ? 'var(--muted)' : 'var(--line)'}"/><text x="${pl - 8}" y="${y(t) + 4}" text-anchor="end" font-size="11" fill="var(--muted)">${t === 0 ? '0' : Math.round(t / 1000).toLocaleString('es-HN') + 'k'}</text>`;
    rows.forEach((r, i) => {
      const x = pl + i * bw, cx = x + bw / 2, sf = r.k === 'sf', op = sf ? ' opacity=".45"' : '';
      if (r.lech) s += `<rect x="${cx - w - 1}" y="${y(r.lech)}" width="${w}" height="${y(0) - y(r.lech)}" rx="3" fill="var(--s3)"${op}/>`;
      if (r.cerd) s += `<rect x="${cx - w - 1}" y="${y(r.lech + r.cerd) + (r.lech ? 0 : 0)}" width="${w}" height="${y(r.lech) - y(r.lech + r.cerd) - (r.lech ? 2 : 0)}" rx="3" fill="var(--s1)"${op}/>`;
      if (r.gas) s += `<rect x="${cx + 1}" y="${y(r.gas)}" width="${w}" height="${y(0) - y(r.gas)}" rx="3" fill="var(--s2)"${op}/>`;
      const tot = r.lech + r.cerd;
      if (tot) s += `<text x="${cx - w / 2 - 1}" y="${y(tot) - 6}" text-anchor="middle" font-size="11" font-weight="600" fill="var(--text)">${Math.round(tot / 1000)}k</text>`;
      s += `<text x="${cx}" y="${H - 10}" text-anchor="middle" font-size="12" fill="${sf ? 'var(--muted)' : 'var(--text-2)'}"${sf ? ' font-style="italic"' : ''}>${r.lbl}</text>`;
      s += `<rect class="vmhit" data-i="${i}" x="${x}" y="${pt}" width="${bw}" height="${H - pt - pb}" fill="transparent"/>`;
    });
    s += '</svg>';
    const tip = $('vmTip'); el.querySelectorAll('svg').forEach(n => n.remove()); el.insertAdjacentHTML('beforeend', s);
    el.querySelectorAll('.vmhit').forEach(h => {
      h.addEventListener('mousemove', e => {
        const r = rows[+h.dataset.i], b = el.getBoundingClientRect();
        tip.innerHTML = `<b>${r.lbl}</b><br>Lechones ${L(r.lech)}${r.cerd ? '<br>Cerdos ' + L(r.cerd) : ''}<br>Total ventas <b>${L(r.lech + r.cerd)}</b><br>Gastos ${L(r.gas)}<br>Diferencia ${L(r.lech + r.cerd - r.gas)}`;
        tip.style.opacity = 1; let x = e.clientX - b.left + 12; if (x > b.width - 190) x -= 210; tip.style.left = x + 'px'; tip.style.top = (e.clientY - b.top - 10) + 'px';
      });
      h.addEventListener('mouseleave', () => tip.style.opacity = 0);
    });
    const sf = rows.find(r => r.k === 'sf');
    $('vmNota').innerHTML = sf ? `“Sin fecha” agrupa ${L(sf.lech + sf.cerd)} en ventas y ${L(sf.gas)} en gastos que están en la hoja Dinero sin fecha (casi todos de agosto a octubre). Si se les pone la fecha, pasan solos a su mes.` : '';
  }

  function proj() {
    const C = S; if (!C.T) return;
    const m = +$('mort').value / 100, p = +$('precio').value, g = +$('gasto').value;
    $('mV').textContent = Math.round(m * 100) + '%'; $('pV').textContent = L(p); $('gV').textContent = L(g);
    const actual = monthKey(C.T), D = DATA;

    // ---- Lo real: meses anteriores al actual, según la hoja Dinero ----
    const nLech = r => { const mm = (r.concepto || '').toLowerCase().match(/(\d+)\s*(lech|cerdit)/); return mm && !/cerdo/i.test(r.tipo || '') ? +mm[1] : 0; };
    const bucket = sel => {
      const rs = D.libro.filter(sel);
      return { ing: rs.filter(r => r.cat === 'Ventas').reduce((x, r) => x + r.entrada, 0), otros: rs.filter(r => r.cat !== 'Ventas').reduce((x, r) => x + r.entrada, 0),
        g: rs.reduce((x, r) => x + r.salida, 0), lech: rs.filter(r => r.cat === 'Ventas').reduce((x, r) => x + nLech(r), 0) };
    };
    const fechadas = D.libro.filter(r => r.fecha).map(r => r.fecha).sort();
    const reales = [];
    let caja = 0;
    // Los movimientos sin fecha son de agosto a octubre: van justo después del primer mes
    const ponerSF = () => { if (D.libro.some(r => !r.fecha)) { const b = bucket(r => !r.fecha); caja += b.ing + b.otros - b.g; reales.push({ mes: 'Sin fecha', real: true, sf: true, cam: null, ...b, caja }); } };
    if (fechadas.length) { let first = true; for (let k = monthKey(fechadas[0]); k < actual; k = nextMonth(k)) {
      const b = bucket(r => r.fecha && monthKey(r.fecha) === k); caja += b.ing + b.otros - b.g;
      reales.push({ mes: monthLabel(k), real: true, cam: null, ...b, caja });
      if (first) { ponerSF(); first = false; }
    } } else ponerSF();

    // ---- Proyección: mes actual y 5 más, partiendo del saldo real de hoy ----
    let k = actual; const meses = []; for (let i = 0; i < 6; i++) { meses.push(k); k = nextMonth(k); }
    caja = C.saldo;
    const proy = meses.map((mk, i) => {
      let lech = i === 0 ? C.listos : 0, cam = 0;
      C.ev.forEach(e => {
        if (monthKey(e.destete) !== mk || e.destete < C.T) return;
        cam++;
        const lote = e.tipo === 'real' && C.lotes.find(l => l.cerdas.includes(e.cerda) && Math.abs(diffDays(l.fecha, e.parto)) <= 10);
        if (lote) { const rest = Math.min(1, Math.max(0, diffDays(C.T, lote.destete)) / LACT); lech += (lote.cerdas.length > 1 ? lote.stock / lote.cerdas.length : lote.stock) * (1 - m * rest); }
        else if (e.tipo === 'real' && e.vivos != null) lech += Math.min(e.vivos - (e.bajas || 0), e.vivos * (1 - m));
        else lech += C.prom * (1 - m);
      });
      const ing = Math.max(0, lech) * p; caja += ing - g;
      return { mes: monthLabel(mk), real: false, cam, lech: Math.max(0, lech), ing, otros: 0, g, caja };
    });
    const rows = [...reales, ...proy];
    draw(rows, reales.length);

    $('projTbl').innerHTML = '<thead><tr><th>Mes</th><th></th><th class="num">Camadas al destete</th><th class="num">Lechones vendidos / a la venta</th><th class="num">Ventas</th><th class="num">Gastos</th><th class="num">Neto</th><th class="num">Caja acumulada</th></tr></thead><tbody>' +
      rows.map(r => `<tr${r.real ? '' : ' style="background:color-mix(in oklab,var(--surface-2) 60%,transparent)"'}><td>${r.sf ? '<i>Sin fecha</i>' : r.mes}</td><td>${r.real ? '<span class="badge good">Real</span>' : '<span class="badge">Proyección</span>'}</td><td class="num">${r.cam == null ? '—' : r.cam}</td><td class="num">${Math.round(r.lech) || (r.real ? '—' : 0)}</td><td class="num">${L(r.ing)}</td><td class="num">${L(r.g)}</td><td class="num" style="color:${r.ing - r.g < 0 ? 'var(--bad)' : 'var(--good)'}">${L(r.ing - r.g)}</td><td class="num"><b>${L(r.caja)}</b></td></tr>`).join('') + '</tbody>';

    const rv = reales.filter(r => !r.sf), sf = reales.find(r => r.sf);
    const totR = rv.reduce((x, r) => x + r.ing, 0), totRG = rv.reduce((x, r) => x + r.g, 0);
    const neg = proy.filter(r => r.caja < 0), fin = proy[proy.length - 1];
    const tot = proy.reduce((x, r) => x + r.ing, 0), totG = proy.reduce((x, r) => x + r.g, 0);
    const low = proy.reduce((x, r) => r.caja < x.caja ? r : x, proy[0]);
    $('projCallout').innerHTML =
      `<b>Lo real:</b> en ${rv.length ? rv[0].mes + '–' + rv[rv.length - 1].mes : 'los meses anteriores'} hubo <b>${L(totR)}</b> en ventas contra <b>${L(totRG)}</b> de gastos con fecha` +
      (sf ? `, más ${L(sf.ing)} en ventas y ${L(sf.g)} en gastos <b>sin fecha</b> (casi todo de agosto a octubre; si se les pone fecha en la hoja Dinero, pasan solos a su mes)` : '') + `. Caja hoy: <b>${L(C.saldo)}</b>.<br><br>` +
      `<b>Proyección:</b> ` + (neg.length ? `⚠ con estos supuestos la caja <b>queda en negativo en ${neg.map(r => r.mes).join(', ')}</b>; lo más bajo es ${low.mes} (${L(low.caja)}). Hay que cubrir ese hueco con aportes, venta de cerdos de engorde o recorte de gasto. ` : '✓ con estos supuestos la caja <b>no baja de cero</b> en los seis meses. ') +
      (C.listos ? `${proy[0].mes} incluye los ${C.listos} lechones ya destetados${C.sinRestar ? ` (ya se descontaron ${C.sinRestar} vendidos que están en Dinero pero no se restaron en la hoja Cerdas)` : ''}. ` : '') + (C.engQuedan ? `No incluye los ${C.engQuedan} cerdos de engorde. ` : '') + `En seis meses entrarían <b>${L(tot)}</b> por lechones contra <b>${L(totG)}</b> de gasto; caja al final: <b>${L(fin.caja)}</b>. Solo cuenta montas y partos que ya están en el Excel.`;
  }

  function draw(rows, nReal) {
    const W = 900, H = 340, pl = 64, pr = 16, pt = 30, pb = 34, el = $('projChart');
    const vals = rows.flatMap(r => [r.ing, r.g, r.caja]); const max = Math.max(...vals, 0) * 1.1 || 1, min = Math.min(...vals, 0) * 1.1;
    const y = v => pt + (max - v) / (max - min) * (H - pt - pb); const bw = (W - pl - pr) / rows.length;
    const step = Math.pow(10, Math.floor(Math.log10((max - min) / 4))); const nice = Math.ceil((max - min) / 4 / step) * step;
    let s = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Caja real y proyectada">`;
    for (let t = Math.ceil(min / nice) * nice; t <= max; t += nice) s += `<line x1="${pl}" x2="${W - pr}" y1="${y(t)}" y2="${y(t)}" stroke="${t === 0 ? 'var(--muted)' : 'var(--line)'}"/><text x="${pl - 8}" y="${y(t) + 4}" text-anchor="end" font-size="11" fill="var(--muted)">${t === 0 ? '0' : Math.round(t / 1000).toLocaleString('es-HN') + 'k'}</text>`;
    if (nReal > 0 && nReal < rows.length) {
      const xs = pl + nReal * bw;
      s += `<line x1="${xs}" x2="${xs}" y1="${pt - 18}" y2="${H - pb}" stroke="var(--muted)" stroke-dasharray="4 4"/>`;
      s += `<text x="${xs - 6}" y="${pt - 8}" text-anchor="end" font-size="11" font-weight="600" fill="var(--text-2)">◀ Real</text><text x="${xs + 6}" y="${pt - 8}" font-size="11" font-weight="600" fill="var(--text-2)">Proyección ▶</text>`;
    }
    rows.forEach((r, i) => {
      const x = pl + i * bw, w = Math.min(24, bw * .26), op = r.real ? '' : ' opacity=".5"';
      s += `<rect x="${x + bw / 2 - w - 1}" y="${y(Math.max(0, r.ing))}" width="${w}" height="${Math.max(0, y(0) - y(r.ing))}" rx="3" fill="var(--s3)"${op}/>`;
      s += `<rect x="${x + bw / 2 + 1}" y="${y(r.g)}" width="${w}" height="${Math.max(0, y(0) - y(r.g))}" rx="3" fill="var(--s2)"${op}/>`;
      s += `<text x="${x + bw / 2}" y="${H - 10}" text-anchor="middle" font-size="${rows.length > 10 ? 11 : 12}" fill="${r.real ? 'var(--text)' : 'var(--text-2)'}"${r.sf ? ' font-style="italic"' : ''}>${r.sf ? 'Sin fecha' : r.mes}</text>`;
      s += `<rect class="hit" data-i="${i}" x="${x}" y="${pt}" width="${bw}" height="${H - pt - pb}" fill="transparent"/>`;
    });
    const pts = rows.map((r, i) => [pl + i * bw + bw / 2, y(r.caja)]);
    const realPts = pts.slice(0, nReal), proyPts = pts.slice(Math.max(0, nReal - 1));
    if (realPts.length > 1) s += `<polyline points="${realPts.map(q => q.join(',')).join(' ')}" fill="none" stroke="var(--s1)" stroke-width="2.5" stroke-linejoin="round"/>`;
    // de la caja real de fin del último mes a la caja proyectada (parte del saldo de hoy)
    s += `<polyline points="${proyPts.map(q => q.join(',')).join(' ')}" fill="none" stroke="var(--s1)" stroke-width="2.5" stroke-dasharray="6 5" stroke-linejoin="round"/>`;
    pts.forEach((q, i) => { s += `<circle cx="${q[0]}" cy="${q[1]}" r="${rows[i].real ? 5 : 4.5}" fill="${rows[i].real ? 'var(--s1)' : 'var(--surface)'}" stroke="var(--s1)" stroke-width="2" pointer-events="none"/>`; });
    const last = pts[pts.length - 1]; s += `<text x="${last[0]}" y="${last[1] - 12}" text-anchor="middle" font-size="12" font-weight="600" fill="var(--text)">${L(rows[rows.length - 1].caja)}</text></svg>`;
    const tip = $('tip'); el.querySelectorAll('svg').forEach(n => n.remove()); el.insertAdjacentHTML('beforeend', s);
    el.querySelectorAll('.hit').forEach(h => {
      h.addEventListener('mousemove', e => {
        const r = rows[+h.dataset.i], b = el.getBoundingClientRect();
        tip.innerHTML = r.real
          ? `<b>${r.sf ? 'Sin fecha' : r.mes} · real</b><br>Ventas ${L(r.ing)}${r.lech ? ' (' + r.lech + ' lechones)' : ''}<br>Gastos ${L(r.g)}${r.otros ? '<br>Aportes / saldo inicial ' + L(r.otros) : ''}<br>Caja ${L(r.caja)}`
          : `<b>${r.mes} · proyección</b><br>${r.cam} camada(s) · ${Math.round(r.lech)} lechones<br>Ingresos ${L(r.ing)} · Gasto ${L(r.g)}<br>Caja ${L(r.caja)}`;
        tip.style.opacity = 1; let x = e.clientX - b.left + 12; if (x > b.width - 210) x -= 230; tip.style.left = x + 'px'; tip.style.top = (e.clientY - b.top - 10) + 'px';
      });
      h.addEventListener('mouseleave', () => tip.style.opacity = 0);
    });
  }

  /* ---------------- Frescura de datos ---------------- */
  let lastRun = null, live = false, liveSince = null, CAPS = [];
  function renderFresh() {
    if (!DATA) return;
    const mods = (DATA.archivos || []).map(a => a.modificado).filter(Boolean).sort();
    const lastMod = mods[mods.length - 1];
    if (live) $('fRead').innerHTML = `<b>hace menos de 2 min</b> <span class="muted">· lectura continua activa desde ${fmtTS(liveSince)}</span>`;
    else $('fRead').innerHTML = lastRun ? `<b>${ago(lastRun)}</b> <span class="muted">(${fmtTS(lastRun)})</span>` : '<span class="muted">consultando…</span>';
    const ultimo = (DATA.archivos || []).slice().sort((a, b) => a.modificado < b.modificado ? 1 : -1)[0];
    const cap = CAPS.find(c => c.estado === 'ok' && ultimo && Math.abs(new Date(c.aplicado) - new Date(ultimo.modificado)) < 5 * 60e3);
    const quien = p => cap && p === (ultimo && ultimo.por) ? `${cap.quien || 'sin nombre'} (desde la pantalla de registro)` : !p ? 'no se sabe quién' : /guest|invitado/i.test(p) ? 'alguien con el vínculo, sin iniciar sesión' : p;
    $('fMod').innerHTML = lastMod ? `<b>${ago(lastMod)}</b> <span class="muted">(${fmtTS(lastMod)})</span><br><span style="font-size:12.5px">por <b>${esc(quien(ultimo && ultimo.por))}</b></span>` : '—';
    $('fFiles').innerHTML = (DATA.archivos || []).map(a => `${esc(a.nombre)} · ${fmtTS(a.modificado)} · ${esc(quien(a.por))}`).join('<br>');
    const stale = !live && lastRun && (Date.now() - new Date(lastRun)) > 30 * 60e3;
    $('liveDot').className = 'dot ' + (stale ? 'stale' : 'live');
    $('liveTxt').textContent = stale ? 'Lectura atrasada' : 'En vivo';
  }
  async function checkRun() {
    try {
      const r = await fetch(`https://api.github.com/repos/${REPO}/actions/workflows/${WORKFLOW}/runs?per_page=10`, { cache: 'no-store' });
      if (r.ok) {
        const runs = (await r.json()).workflow_runs || [];
        const act = runs.find(x => x.status === 'in_progress');
        live = !!act; liveSince = act ? (act.run_started_at || act.created_at) : null;
        const ok = runs.find(x => x.status === 'completed' && x.conclusion === 'success');
        if (ok) lastRun = ok.updated_at;
      }
    } catch (e) { /* sin acceso a la API: se muestra la fecha de los datos */ }
    if (!lastRun && DATA) lastRun = DATA.generado;
    renderFresh();
  }
  async function load() {
    try {
      const r = await fetch('data.json?t=' + Date.now(), { cache: 'no-store' });
      if (!r.ok) throw new Error(r.status);
      const d = await r.json();
      try { const c = await fetch('capturas.json?t=' + Date.now(), { cache: 'no-store' }); if (c.ok) CAPS = await c.json(); } catch (e) { }
      if (d.generado !== lastGen) { DATA = d; lastGen = d.generado; render(); $('err').hidden = true; }
      renderFresh();
    } catch (e) { $('err').hidden = false; }
  }

  ['mort', 'precio', 'gasto'].forEach(id => $(id).addEventListener('input', e => { e.target.dataset.touched = 1; proj(); }));
  $('themeBtn').onclick = () => { const r = document.documentElement; const dark = r.dataset.theme ? r.dataset.theme === 'dark' : matchMedia('(prefers-color-scheme: dark)').matches; r.dataset.theme = dark ? 'light' : 'dark'; };
  load(); checkRun();
  setInterval(load, 60e3);          // revisa si hay datos nuevos cada minuto
  setInterval(checkRun, 5 * 60e3);  // hora de la última lectura cada 5 min
  setInterval(renderFresh, 30e3);   // refresca el "hace X min"
})();
