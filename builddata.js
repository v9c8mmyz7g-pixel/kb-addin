/* Baut aus den gelesenen Excel-Bereichen die Berichtsdaten.
   R = { meta:{proj,bauherr,stand,kbdate,devnote}, kg:[[B13:V17]], ov:[[A8:R220]], h1:[[B1:B11]], st:[[I20:O24]],
         path:[[A20:F143]], fut:[[Q20:T22]], ph:[[Y20:AA21]], dev:[[AD41:AJ56]] }  (Werte wie Excel sie liefert) */
function buildData(R) {
  const isErr = v => typeof v === "string" && v.startsWith("#");
  const val = v => (v === "" || v === null || v === undefined || isErr(v)) ? null : v;
  const num = v => (typeof v === "number" && isFinite(v)) ? v : null;
  const D = { proj: val(R.meta.proj), bauherr: val(R.meta.bauherr), stand: val(R.meta.stand), kbdate: val(R.meta.kbdate),
              devnote: val(R.meta.devnote) };
  D.kg = R.kg.map(r => ({ label: val(r[0]), kr: val(r[5]), ks: val(r[7]), kb: val(r[9]), auftrag: val(r[11]), bezahlt: val(r[13]),
                          prognose: val(r[15]), abw: val(r[17]), pct: val(r[19]) }));
  const rows = [];
  for (const r of R.ov) {
    const a = r[0];
    const rec = { nr: val(a), gewerk: val(r[1]), firma: val(r[2]), kb: val(r[4]), lv: val(r[5]), auftrag: val(r[6]), na: val(r[7]),
                  ages: val(r[8]), bezahlt: val(r[9]), stand: val(r[10]), offen: val(r[11]), prognose: val(r[12]), sr: val(r[13]),
                  abw: val(r[14]), pct: val(r[15]), bem: val(r[17]) };
    if (typeof a === "string" && a.startsWith("KG ")) rec.type = "sec";
    else if (typeof a === "string" && a.startsWith("Summe")) rec.type = "sub";
    else if (typeof a === "string" && a.startsWith("Gesamtkosten")) rec.type = "tot";
    else if (rec.gewerk) rec.type = "g";
    else continue;
    if (rec.type === "g") {
      const i = num(rec.ages) || 0, j = num(rec.bezahlt) || 0;
      rec.status = rec.sr === "✓" ? "abgerechnet" : (i > 0 && j > i + 0.5) ? "über Auftrag" : j > 0 ? "laufend" : "–";
    }
    rows.push(rec);
    if (rec.type === "tot") break;
  }
  D.rows = rows;
  D.stages = R.st.map(r => ({ name: val(r[0]), x: num(r[1]), y: num(r[2]), open: num(r[3]), tol: num(r[4]), label: val(r[6]) }));
  D.path = R.path.filter(r => num(r[0]) !== null && num(r[1]) !== null).map(r => ({ x: r[0], y: r[1], tol: num(r[2]) || 0, stich: num(r[5]) !== null }));
  D.heute = { x: num(R.h1[7][0]), y: num(R.h1[8][0]), tol: num(R.h1[9][0]), label: val(R.h1[10][0]) };
  D.future = R.fut.filter(r => num(r[0]) !== null).map(r => ({ x: r[0], y: num(r[1]), o: num(r[2]), u: num(r[3]) }));
  D.phases = R.ph.map(r => ({ x: num(r[0]), label: val(r[2]) }));
  D.dev = R.dev.filter(r => val(r[2])).map(r => ({ type: r[2], name: val(r[3]), abw: num(r[4]), pct: num(r[5]), bem: val(r[6]) }));
  return D;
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
if (typeof module !== "undefined") module.exports = { buildData, encodeData };
