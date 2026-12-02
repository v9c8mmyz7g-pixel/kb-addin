/* Baut aus den gelesenen Excel-Bereichen die Berichtsdaten.
   R = { meta:{proj,bauherr,stand,kbdate,devnote}, kg:[[Cockpit B13:N20]], ov:[[_Übersicht A8:R220]], h1:[[_Cockpit B1:B11]],
         st:[[I20:O24]], path:[[A20:F143]], fut:[[Q20:T22]], ph:[[Y20:AA21]], dev:[[AD41:AJ56]], zl:[[Zahlungsliste A6:U155]] }
   (Werte so, wie Excel sie liefert: Zahlen, Texte, Datumsangaben als Seriennummer) */
function buildData(R) {
  const isErr = v => typeof v === "string" && v.startsWith("#");
  const val = v => (v === "" || v === null || v === undefined || isErr(v)) ? null : v;
  const num = v => (typeof v === "number" && isFinite(v)) ? v : null;
  const dat = v => {
    if (typeof v !== "number" || !isFinite(v) || v < 1) return val(v);
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5);
    return String(d.getUTCDate()).padStart(2, "0") + "." + String(d.getUTCMonth() + 1).padStart(2, "0") + "." + d.getUTCFullYear();
  };
  const D = { proj: val(R.meta.proj), bauherr: val(R.meta.bauherr), stand: val(R.meta.stand), kbdate: val(R.meta.kbdate),
              devnote: val(R.meta.devnote) };
  // Cockpit-Tabelle Kostengruppen (leere Zeilen weglassen)
  D.kg = R.kg.map(r => ({ label: val(r[0]), kr: val(r[3]), ks: val(r[4]), kb: val(r[5]), auftrag: val(r[6]), bezahlt: val(r[7]),
                          prognose: val(r[8]), abw: val(r[9]), pct: val(r[11]) })).filter(k => k.label);
  // Übersicht: Gewerke mit KG-Spalte, Summen je KG, Gesamt
  const rec = r => ({ nr: val(r[0]), gewerk: val(r[1]), firma: val(r[2]), kg: num(r[3]), kb: val(r[4]), lv: val(r[5]), auftrag: val(r[6]),
                      na: val(r[7]), ages: val(r[8]), bezahlt: val(r[9]), stand: val(r[10]), offen: val(r[11]), prognose: val(r[12]),
                      sr: val(r[13]), abw: val(r[14]), pct: val(r[15]), bem: val(r[17]) });
  const gew = [], sums = []; let tot = null;
  for (const r of R.ov) {
    const a = r[0], x = rec(r);
    if (typeof a === "string" && a.startsWith("Gesamtkosten")) { x.type = "tot"; tot = x; continue; }
    if (typeof a === "string" && a.startsWith("KG ") && x.kg) { x.type = "sub"; sums.push(x); continue; }
    if (!tot && x.gewerk) {
      x.type = "g";
      const i = num(x.ages) || 0, j = num(x.bezahlt) || 0;
      x.status = x.sr === "✓" ? "abgerechnet" : (i > 0 && j > i + 0.5) ? "über Auftrag" : j > 0 ? "laufend" : "–";
      gew.push(x);
    }
  }
  const rows = [];
  const kgs = [...new Set(gew.map(g => g.kg).filter(k => k))].sort((p, q) => p - q);
  for (const k of kgs) {
    const s = sums.find(x => x.kg === k);
    rows.push({ type: "sec", nr: s ? s.nr : "KG " + k });
    gew.filter(g => g.kg === k).forEach(g => rows.push(g));
    if (s) rows.push(Object.assign({}, s, { nr: "Summe " + "KG " + k }));
  }
  const ohne = gew.filter(g => !g.kg);
  if (ohne.length) { rows.push({ type: "sec", nr: "KG ???  ohne Kostengruppe" }); ohne.forEach(g => rows.push(g)); }
  if (tot) rows.push(tot);
  D.rows = rows;
  // Kostenstufen
  D.stages = R.st.map(r => ({ name: val(r[0]), x: num(r[1]), y: num(r[2]), open: num(r[3]), tol: num(r[4]), label: val(r[6]) }));
  D.path = R.path.filter(r => num(r[0]) !== null && num(r[1]) !== null).map(r => ({ x: r[0], y: r[1], tol: num(r[2]) || 0, stich: num(r[5]) !== null }));
  D.heute = { x: num(R.h1[7][0]), y: num(R.h1[8][0]), tol: num(R.h1[9][0]), label: val(R.h1[10][0]) };
  D.future = R.fut.filter(r => num(r[0]) !== null).map(r => ({ x: r[0], y: num(r[1]), o: num(r[2]), u: num(r[3]) }));
  D.phases = R.ph.map(r => ({ x: num(r[0]), label: val(r[2]) }));
  D.dev = R.dev.filter(r => val(r[2])).map(r => ({ type: r[2], name: val(r[3]), abw: num(r[4]), pct: num(r[5]), bem: val(r[6]) }));
  // Zahlungsliste (bereits nach KG und Datum sortiert)
  D.zl = (R.zl || []).filter(r => val(r[19]) !== null).map(r => ({
    kg: num(r[20]), za: num(r[1]), firma: val(r[2]), gewerk: val(r[3]), leistung: val(r[4]), renr: val(r[5]), redat: dat(r[6]), eingang: dat(r[7]),
    weiter: dat(r[8]), betrag: num(r[9]), skonto: num(r[10]), skontiert: num(r[11]), einbehalt: num(r[12]), zahl: num(r[13]), nzf: num(r[14]),
    zf: num(r[15]), antrag: val(r[16]), angew: dat(r[17]), sz: val(r[18]) }));
  return D;
}

/* Kostenrahmen: X = Werte, XT = Texte aus 'Kostenrahmen'!R1:Y37 (Export-Block) */
function buildKR(X, XT) {
  const v = x => (x === "" || x === null || x === undefined || (typeof x === "string" && x.startsWith("#"))) ? null : x;
  const n = x => (typeof x === "number" && isFinite(x)) ? x : null;
  const row = r => X[r - 1] || [];
  const sd = row(2)[1], toD = x => { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(x) * 864e5); return String(d.getUTCDate()).padStart(2, "0") + "." + String(d.getUTCMonth() + 1).padStart(2, "0") + "." + d.getUTCFullYear(); };
  const kr = { proj: v(row(2)[0]), stand: typeof sd === "number" ? toD(sd) : v((XT[1] || [])[1]), basis: v(row(2)[2]) || "brutto", mwst: n(row(2)[3]), bauherr: v(row(2)[4]) };
  kr.parts = []; for (let r = 4; r <= 8; r++) { const a = row(r); kr.parts.push({ teil: v(a[0]), name: v(a[1]), bri: n(a[2]), bgf: n(a[3]), nuf: n(a[4]), anteil: n(a[5]), kosten: n(a[6]), wf: n(a[7]) }); }
  const s = row(10); kr.sum = { bri: n(s[2]), bgf: n(s[3]), nuf: n(s[4]), kosten: n(s[6]), wf: n(s[7]) };
  kr.src = []; for (let r = 12; r <= 19; r++) { const a = row(r); kr.src.push({ teil: v(a[0]), name: v(a[1]), bri: n(a[2]), bgf: n(a[3]), nuf: n(a[4]), kosten: n(a[5]), nutzen: v(a[6]), wf: n(a[7]) }); }
  const a = row(22); kr.adj = { mean: n(a[0]), bpiA: n(a[1]), bpiB: n(a[2]), bpi: n(a[3]), region: n(a[4]), regf: n(a[5]), rnd: n(a[6]), result: n(a[7]) };
  kr.zus = []; for (let r = 24; r <= 31; r++) { const z = row(r); kr.zus.push({ pos: v(z[0]), zu: v(z[1]), pausch: n(z[2]), pct: n(z[3]), bem: v(z[4]), betrag: n(z[5]) }); }
  kr.res = []; for (let r = 34; r <= 37; r++) { const z = row(r); kr.res.push({ label: String(v(z[0]) || "").replace(/\s{2,}/g, "  "), netto: n(z[1]), brutto: n(z[2]), m2: n(z[3]) }); }
  return { mode: "kr", kr };
}
async function encodeData(D) {
  const bytes = new TextEncoder().encode(JSON.stringify(D));
  let out = bytes, kind = "j:";
  if (typeof CompressionStream !== "undefined") {
    try {
      const cs = new CompressionStream("deflate-raw");
      out = new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(cs)).arrayBuffer());
      kind = "z:";
    } catch (e) { out = bytes; kind = "j:"; }
  }
  let bin = ""; for (let i = 0; i < out.length; i += 0x8000) bin += String.fromCharCode.apply(null, out.subarray(i, i + 0x8000));
  return kind + btoa(bin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}
if (typeof module !== "undefined") module.exports = { buildData, buildKR, encodeData };
