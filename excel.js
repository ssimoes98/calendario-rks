/* RKS_EXCEL_START */
function rksExcel(ExcelJS, stores, config, opts){
  opts = opts || {};
  const YEAR = 2027;
  const MESES = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
  const DOWL = ["Lunes","Martes","Miércoles","Jueves","Viernes","Sábado","Domingo"];
  const C = { ink:"16181D", muted:"626977", line:"D9DCE3", s2:"ECEEF2", calz:"1F4FD1", calzS:"DFE7FC", tex:"C2185B", texS:"FBE0EA",
    ok:"1B7F4B", okS:"D5F2E1", blk:"9AA1AE", blkS:"E6E8ED", warn:"B45309", warnS:"FDECC8", bad:"C62828", white:"FFFFFF", sel:"FFF4C2" };
  const EVC = { ret:["C2410C","FDE3CF"], bf:["5B21B6","E9DEFC"], reb:["0F766E","CDEEE9"], otro:["4B5563","E5E7EB"] };
  const EVK = { ret:"Retiradas", bf:"Black Friday", reb:"Rebajas", otro:"Otro" };
  const A = h => ({ argb: "FF" + h });
  const solid = h => ({ type:"pattern", pattern:"solid", fgColor:A(h), bgColor:A(h) });
  const FONT = "Arial";
  const f = (o) => Object.assign({ name:FONT, size:10, color:A(C.ink) }, o||{});
  const pad = n => String(n).padStart(2,"0");
  const parse = s => { const [y,m,d] = s.split("-").map(Number); return { y, m:m-1, d }; };
  const xd = s => { const p = parse(s); return new Date(Date.UTC(p.y, p.m, p.d)); };
  const inYear = s => typeof s === "string" && s.startsWith(YEAR + "-");
  const dmy = s => s.split("-").reverse().join("/");
  const wd = s => { const p = parse(s); return (new Date(Date.UTC(p.y,p.m,p.d)).getUTCDay() + 6) % 7; };
  const lab = id => "T" + id;
  // Las vacaciones del equipo (etiquetas con «vac.» o «vacaciones») no salen en el Excel que se manda a las tiendas.
  const priv = x => /\bvac(\.|aciones)/i.test(x.label || "");
  const blocks = (config.bloqueos||[]).filter(b => !priv(b)).sort((a,b)=>a.ini.localeCompare(b.ini));
  const events = (config.eventos||[]).filter(e => !priv(e)).sort((a,b)=>a.ini.localeCompare(b.ini));
  const blockOf = s => blocks.find(b => b.ini <= s && s <= b.fin);
  const evOf = s => events.find(e => e.ini <= s && s <= e.fin);

  // ---- filas de inventarios, ordenadas por fecha (las que no tienen fecha, al final) ----
  const all = [];
  for (const st of stores) for (const i of (st.inv||[])) all.push({ ...i, id:+st.tienda });
  const key = i => inYear(i.fecha) ? i.fecha : "9999";
  all.sort((a,b) => key(a).localeCompare(key(b)) || (a.tipo||"").localeCompare(b.tipo||"") || a.id - b.id);
  const nth = new Map();
  for (const i of all){ const k = (nth.get(i.id)||0) + 1; nth.set(i.id, k); i.k = k; }
  const maxN = Math.max(6, ...[...nth.values()]);

  const wb = new ExcelJS.Workbook();
  wb.creator = "Calendario RKS 2027"; wb.created = new Date();
  const P = wb.addWorksheet("Mi tienda", { views:[{ state:"frozen", ySplit:5, showGridLines:false, zoomScale:110 }],
    pageSetup:{ paperSize:9, orientation:"landscape", scale:72, horizontalCentered:true, margins:{left:.4,right:.4,top:.5,bottom:.5,header:.2,footer:.2} },
    properties:{ tabColor:A(C.calz) } });
  const I = wb.addWorksheet("Inventarios", { views:[{ state:"frozen", ySplit:1 }], properties:{ tabColor:A(C.ink) } });
  const T = wb.addWorksheet("Tiendas", { views:[{ state:"frozen", ySplit:1, xSplit:1 }], properties:{ tabColor:A(C.tex) } });
  const D = wb.addWorksheet("Listas", { state:"hidden" });

  // ---------- hoja Inventarios ----------
  I.columns = [
    { header:"Fecha", key:"f", width:12 }, { header:"Día", key:"d", width:11 }, { header:"Mes", key:"m", width:11 },
    { header:"Tienda", key:"t", width:9 }, { header:"Tipo", key:"tp", width:11 }, { header:"Ronda", key:"r", width:8 },
    { header:"Procesado", key:"h", width:11 }, { header:"Estado", key:"e", width:34 }, { header:"Nota", key:"n", width:34 },
    { header:"Clave", key:"k", width:10 } ];
  for (const i of all){
    const ok = inYear(i.fecha);
    I.addRow({ f: ok ? xd(i.fecha) : null, d: ok ? DOWL[wd(i.fecha)] : "", m: ok ? MESES[parse(i.fecha).m] : "", t: lab(i.id), tp: i.tipo||"",
      r: "R" + i.ronda, h: i.hecho ? "Sí" : "No",
      e: i.pendiente ? "Pendiente de nueva fecha" + (i.fechaAnterior ? " (antes " + dmy(i.fechaAnterior) + ")" : "") : (ok ? "" : (i.fecha ? "Fecha no válida: " + dmy(i.fecha) : "Sin fecha")),
      n: i.nota || "", k: lab(i.id) + "|" + i.k });
  }
  const last = Math.max(2, all.length + 1);
  I.getRow(1).eachCell(c => { c.font = f({ bold:true, color:A(C.white) }); c.fill = solid(C.ink); c.alignment = { vertical:"middle" }; });
  I.getRow(1).height = 20;
  I.getColumn("f").numFmt = "dd/mm/yyyy";
  I.getColumn("k").hidden = true;
  for (let r = 2; r <= last; r++) I.getRow(r).eachCell({ includeEmpty:true }, c => { c.font = f(); c.border = { bottom:{ style:"thin", color:A(C.line) } }; });
  I.autoFilter = { from:"A1", to:"I1" };
  I.addConditionalFormatting({ ref:`A2:I${last}`, rules:[
    { type:"expression", priority:1, formulae:['$G2="Sí"'], style:{ fill:solid(C.okS), font:{ color:A(C.ok) } } },
    { type:"expression", priority:2, formulae:['$E2="TEXTIL"'], style:{ fill:solid(C.texS), font:{ color:A(C.tex) } } },
    { type:"expression", priority:3, formulae:['$E2="CALZADO"'], style:{ fill:solid(C.calzS), font:{ color:A(C.calz) } } } ] });
  const nm = (col, name) => wb.definedNames.add(`Inventarios!$${col}$2:$${col}$${last}`, name);
  nm("A","INV_F"); nm("D","INV_T"); nm("E","INV_TIPO"); nm("G","INV_H"); nm("J","INV_K");

  // ---------- lista de tiendas (para el desplegable) ----------
  const ids = stores.map(s => +s.tienda).sort((a,b)=>a-b);
  ids.forEach((id, n) => D.getCell(n + 1, 1).value = lab(id));
  wb.definedNames.add(`Listas!$A$1:$A$${Math.max(1, ids.length)}`, "TIENDAS");

  // ---------- hoja Tiendas ----------
  T.columns = [{ header:"Tienda", width:9 }, { header:"Textil", width:8 },
    { header:"Ronda 1 · calzado", width:16 }, { header:"Ronda 1 · textil", width:16 },
    { header:"Ronda 2 · calzado", width:16 }, { header:"Ronda 2 · textil", width:16 },
    { header:"Ronda 3 · calzado", width:16 }, { header:"Ronda 3 · textil", width:16 }, { header:"Otros", width:24 }];
  T.getRow(1).eachCell(c => { c.font = f({ bold:true, color:A(C.white) }); c.fill = solid(C.ink); c.alignment = { vertical:"middle", wrapText:true }; });
  T.getRow(1).height = 30;
  for (const st of stores.slice().sort((a,b)=>a.tienda-b.tienda)){
    const inv = st.inv||[];
    const row = [lab(st.tienda), st.textil ? "Sí" : "No"];
    const cellOf = (r, tipo) => inv.filter(i => i.ronda===r && i.tipo===tipo);
    for (const r of [1,2,3]) for (const tipo of ["CALZADO","TEXTIL"]) row.push(cellOf(r,tipo)[0] || null);
    const extra = inv.filter(i => !(i.ronda>=1 && i.ronda<=3));
    const x = T.addRow(row.map((v,k) => k<2 ? v : (v ? (inYear(v.fecha) ? xd(v.fecha) : "Sin fecha") : "")).concat([extra.map(i => (inYear(i.fecha)?dmy(i.fecha):"sin fecha") + " " + (i.tipo||"").toLowerCase()).join(" · ")]));
    x.eachCell({ includeEmpty:true }, (c, col) => {
      c.font = f(col===1 ? { bold:true } : {}); c.border = { bottom:{ style:"thin", color:A(C.line) } };
      const v = row[col-1];
      if (col >= 3 && col <= 8 && v && typeof v === "object"){
        c.numFmt = "ddd dd/mm"; c.alignment = { horizontal:"center" };
        if (v.hecho){ c.fill = solid(C.okS); c.font = f({ color:A(C.ok), bold:true }); }
        else if (!inYear(v.fecha)){ c.fill = solid(C.warnS); c.font = f({ color:A(C.warn), bold:true }); }
        else c.font = f({ color:A(v.tipo==="TEXTIL" ? C.tex : C.calz), bold:true });
      }
    });
  }
  T.autoFilter = { from:"A1", to:"I1" };

  // ---------- hoja Mi tienda ----------
  // A = columna auxiliar oculta · B..AF = 4 meses de 7 días + separadores
  P.getColumn(1).width = 4; P.getColumn(1).hidden = true;
  for (let c = 2; c <= 32; c++) P.getColumn(c).width = ((c - 1) % 8 === 0) ? 1.8 : 5.4;
  const cell = (r, c) => P.getCell(r, c);
  const put = (r, c, v, font, extra) => { const x = cell(r, c); x.value = v; x.font = f(font); if (extra) Object.assign(x, extra); return x; };
  const merge = (r1, c1, r2, c2) => P.mergeCells(r1, c1, r2, c2);

  P.getRow(1).height = 34;
  merge(1, 2, 1, 20); put(1, 2, "Calendario RKS", { size:24, bold:true }, { alignment:{ vertical:"middle" } });
  merge(1, 21, 1, 32); put(1, 21, YEAR + " · INVENTARIOS", { size:11, bold:true, color:A(C.muted) }, { alignment:{ vertical:"middle", horizontal:"right" } });
  merge(2, 2, 2, 32);
  const now = new Date();
  put(2, 2, `Escribe o elige tu tienda en la casilla amarilla (ej. T57) y verás tus fechas de inventario. Datos del ${pad(now.getDate())}/${pad(now.getMonth()+1)}/${now.getFullYear()} a las ${pad(now.getHours())}:${pad(now.getMinutes())}.`, { color:A(C.muted) });
  P.getRow(3).height = 8;

  // selector de tienda
  P.getRow(4).height = 26; P.getRow(5).height = 16;
  merge(4, 2, 5, 4); put(4, 2, "TIENDA", { bold:true, size:11, color:A(C.muted) }, { alignment:{ vertical:"middle", horizontal:"right", indent:1 } });
  merge(4, 5, 5, 9);
  const sel = put(4, 5, opts.tienda || null, { bold:true, size:20, color:A(C.ink) }, { alignment:{ vertical:"middle", horizontal:"center" }, fill:solid(C.sel) });
  sel.border = { top:{ style:"medium", color:A(C.ink) }, left:{ style:"medium", color:A(C.ink) }, bottom:{ style:"medium", color:A(C.ink) }, right:{ style:"medium", color:A(C.ink) } };
  for (let r = 4; r <= 5; r++) for (let c = 5; c <= 9; c++) cell(r, c).border = sel.border;
  sel.dataValidation = { type:"list", allowBlank:true, formulae:["TIENDAS"], showErrorMessage:false, showInputMessage:true,
    promptTitle:"Tu tienda", prompt:"Elige tu tienda en la lista o escribe su número (57 o T57)." };
  cell(4, 1).value = { formula:'IF(E4="","",IF(ISNUMBER(E4),"T"&E4,UPPER(SUBSTITUTE(TRIM(E4)," ",""))))' };
  wb.definedNames.add("'Mi tienda'!$A$4", "SEL");

  // cifras de la tienda
  const stats = [
    ["Inventarios", 'IF(SEL="",COUNTA(INV_T),COUNTIF(INV_T,SEL))', C.ink],
    ["Calzado", 'IF(SEL="",COUNTIF(INV_TIPO,"CALZADO"),COUNTIFS(INV_T,SEL,INV_TIPO,"CALZADO"))', C.calz],
    ["Textil", 'IF(SEL="",COUNTIF(INV_TIPO,"TEXTIL"),COUNTIFS(INV_T,SEL,INV_TIPO,"TEXTIL"))', C.tex],
    ["Procesados", 'IF(SEL="",COUNTIF(INV_H,"Sí"),COUNTIFS(INV_T,SEL,INV_H,"Sí"))', C.ok] ];
  stats.forEach(([l, fx, col], n) => {
    const c0 = 11 + n * 4;
    merge(4, c0, 4, c0 + 2); put(4, c0, { formula:fx }, { size:18, bold:true, color:A(col) }, { alignment:{ vertical:"bottom" } });
    merge(5, c0, 5, c0 + 2); put(5, c0, l.toUpperCase(), { size:8, bold:true, color:A(C.muted) });
  });
  merge(4, 27, 5, 32);
  const nx = '_xlfn.MINIFS(INV_F,INV_T,SEL,INV_F,">="&TODAY())';
  put(4, 27, { formula:`IF(SEL="","Todas las tiendas",IF(COUNTIF(INV_T,SEL)=0,"No encuentro "&SEL&" en el calendario",IFERROR(IF(${nx}=0,SEL&": sin inventarios pendientes",SEL&" · próximo "&DAY(${nx})&"/"&MONTH(${nx})&"/"&YEAR(${nx})),SEL)))` },
    { bold:true, size:11, color:A(C.muted) }, { alignment:{ vertical:"middle", horizontal:"right", wrapText:true } });
  P.addConditionalFormatting({ ref:"AA4", rules:[{ type:"expression", priority:1, formulae:['AND(SEL<>"",COUNTIF(INV_T,SEL)=0)'], style:{ font:{ color:A(C.bad), bold:true } } }] });

  // lista de inventarios de la tienda
  const L0 = 7;
  const LC = [["Fecha",2,4,"A"],["Día",5,7,"B"],["Tipo",8,10,"E"],["Ronda",11,12,"F"],["Procesado",13,15,"G"],["Estado",16,23,"H"],["Nota",24,32,"I"]];
  P.getRow(L0).height = 18;
  for (const [h, c1, c2] of LC){ merge(L0, c1, L0, c2); put(L0, c1, h.toUpperCase(), { size:8, bold:true, color:A(C.muted) }, { alignment:{ vertical:"middle" }, border:{ bottom:{ style:"thin", color:A(C.ink) } } }); for (let c = c1; c <= c2; c++) cell(L0, c).border = { bottom:{ style:"thin", color:A(C.ink) } }; }
  for (let k = 1; k <= maxN; k++){
    const r = L0 + k;
    P.getRow(r).height = 17;
    cell(r, 1).value = { formula:`IF(SEL="","",IFERROR(MATCH(SEL&"|${k}",INV_K,0),""))` };
    for (const [h, c1, c2, col] of LC){
      merge(r, c1, r, c2);
      const x = put(r, c1, { formula:`IF($A${r}="","",INDEX(Inventarios!$${col}$2:$${col}$${last},$A${r}))` }, h==="Fecha" ? { bold:true } : {}, { alignment:{ vertical:"middle" } });
      if (h === "Fecha"){ x.numFmt = "dd/mm/yyyy;;"; }
      for (let c = c1; c <= c2; c++) cell(r, c).border = { bottom:{ style:"hair", color:A(C.line) } };
    }
  }
  const LR = `B${L0+1}:AF${L0+maxN}`;
  P.addConditionalFormatting({ ref:LR, rules:[
    { type:"expression", priority:1, formulae:[`$M${L0+1}="Sí"`], style:{ fill:solid(C.okS), font:{ color:A(C.ok) } } },
    { type:"expression", priority:2, formulae:[`$P${L0+1}<>""`], style:{ fill:solid(C.warnS), font:{ color:A(C.warn) } } },
    { type:"expression", priority:3, formulae:[`$H${L0+1}="TEXTIL"`], style:{ fill:solid(C.texS), font:{ color:A(C.tex) } } },
    { type:"expression", priority:4, formulae:[`$H${L0+1}="CALZADO"`], style:{ fill:solid(C.calzS), font:{ color:A(C.calz) } } } ] });
  const hint = L0 + maxN + 1;
  merge(hint, 2, hint, 32);
  put(hint, 2, { formula:'IF(SEL="","Elige una tienda arriba para ver aquí la lista de sus inventarios. Abajo se ve el calendario de todas.","")' }, { italic:true, color:A(C.muted) });

  // calendario: 3 filas de 4 meses
  const R0 = hint + 2;
  const BR = 10; // filas por bloque: cabecera, días de la semana, 6 semanas, hueco, hueco
  for (let m = 0; m < 12; m++){
    const br = Math.floor(m / 4), bc = m % 4;
    const r0 = R0 + br * BR, c0 = 2 + bc * 8;
    P.getRow(r0).height = 22;
    merge(r0, c0, r0, c0 + 3); put(r0, c0, MESES[m], { bold:true, size:12 }, { alignment:{ vertical:"middle" } });
    merge(r0, c0 + 4, r0, c0 + 6);
    const d1 = `DATE(${YEAR},${m+1},1)`, d2 = `DATE(${YEAR},${m+2},1)`;
    const cnt = `IF(SEL="",COUNTIFS(INV_F,">="&${d1},INV_F,"<"&${d2}),COUNTIFS(INV_T,SEL,INV_F,">="&${d1},INV_F,"<"&${d2}))`;
    put(r0, c0 + 4, { formula:`IF(${cnt}=0,"",${cnt}&" inv.")` }, { size:9, bold:true, color:A(C.calz) }, { alignment:{ vertical:"middle", horizontal:"right" } });
    ["L","M","X","J","V","S","D"].forEach((d, k) => put(r0 + 1, c0 + k, d, { size:8, color:A(C.muted) }, { alignment:{ horizontal:"center" } }));
    const nd = new Date(Date.UTC(YEAR, m + 1, 0)).getUTCDate();
    const off = (new Date(Date.UTC(YEAR, m, 1)).getUTCDay() + 6) % 7;
    for (let w = 0; w < 6; w++) P.getRow(r0 + 2 + w).height = 21;
    for (let d = 1; d <= nd; d++){
      const pos = off + d - 1, r = r0 + 2 + Math.floor(pos / 7), c = c0 + pos % 7;
      const s = `${YEAR}-${pad(m+1)}-${pad(d)}`, we = pos % 7 >= 5, b = blockOf(s), e = evOf(s);
      const x = put(r, c, xd(s), { size:9, color:A(we ? C.blk : C.ink) }, { numFmt:"d", alignment:{ horizontal:"center", vertical:"middle" } });
      const ec = e ? (EVC[e.tipo] || EVC.otro) : null;
      if (e && b) x.fill = { type:"pattern", pattern:"lightUp", fgColor:A(ec[0]), bgColor:A(ec[1]) };
      else if (e) x.fill = solid(ec[1]);
      else if (b) x.fill = { type:"pattern", pattern:"lightUp", fgColor:A(C.blk), bgColor:A(C.white) };
      else if (!we) x.fill = solid(C.s2);
      if (e) x.font = f({ size:9, color:A(ec[0]), bold:true });
      const wb2 = { style:"thin", color:A(C.white) };
      x.border = { left:wb2, right:wb2, bottom:wb2, top: e ? { style:"medium", color:A(ec[0]) } : wb2 };
    }
  }
  const RE = R0 + 3 * BR - 2, top = `B${R0}`;
  const day = `ISNUMBER(${top})`;
  P.addConditionalFormatting({ ref:`B${R0}:AF${RE}`, rules:[
    { type:"expression", priority:1, formulae:[`AND(${day},SEL<>"",COUNTIFS(INV_T,SEL,INV_F,${top},INV_H,"Sí")>0)`], style:{ fill:solid(C.ok), font:{ color:A(C.white), bold:true } } },
    { type:"expression", priority:2, formulae:[`AND(${day},SEL<>"",COUNTIFS(INV_T,SEL,INV_F,${top},INV_TIPO,"CALZADO")>0)`], style:{ fill:solid(C.calz), font:{ color:A(C.white), bold:true } } },
    { type:"expression", priority:3, formulae:[`AND(${day},SEL<>"",COUNTIFS(INV_T,SEL,INV_F,${top},INV_TIPO,"TEXTIL")>0)`], style:{ fill:solid(C.tex), font:{ color:A(C.white), bold:true } } },
    { type:"expression", priority:4, formulae:[`AND(${day},SEL="",COUNTIF(INV_F,${top})>0)`], style:{ fill:solid(C.calzS), font:{ color:A(C.calz), bold:true } } } ] });

  // leyenda
  let r = RE + 2;
  const sw = (c, fill, txt, span) => { const x = cell(r, c); x.fill = fill; x.border = { top:{style:"thin",color:A(C.white)}, bottom:{style:"thin",color:A(C.white)} }; merge(r, c + 1, r, c + span); put(r, c + 1, txt, { size:9, color:A(C.muted) }, { alignment:{ vertical:"middle", indent:0 } }); };
  sw(2, solid(C.calz), "Calzado (+compl., underwear…)", 6);
  sw(9, solid(C.tex), "Textil", 3);
  sw(13, solid(C.ok), "Procesado", 4);
  sw(18, { type:"pattern", pattern:"lightUp", fgColor:A(C.blk), bgColor:A(C.white) }, "Sin inventarios", 5);
  sw(24, solid(C.calzS), "Días con inventario (sin tienda elegida)", 8);
  r += 2;
  if (events.length){
    merge(r, 2, r, 32); put(r, 2, "EVENTOS CLAVE", { size:8, bold:true, color:A(C.muted) }); r++;
    for (const e of events){
      const ec = EVC[e.tipo] || EVC.otro;
      cell(r, 2).fill = solid(ec[0]);
      merge(r, 3, r, 8); put(r, 3, `${dmy(e.ini)} → ${dmy(e.fin)}`, { size:9, bold:true, color:A(ec[0]) });
      merge(r, 9, r, 32); put(r, 9, `${(EVK[e.tipo] && EVK[e.tipo] !== e.label) ? EVK[e.tipo] + " · " : ""}${e.label}${e.cap ? ` (máx. ${e.cap} al día)` : ""}`, { size:9 });
      r++;
    }
    r++;
  }
  if (blocks.length){
    merge(r, 2, r, 32); put(r, 2, "PERIODOS SIN INVENTARIOS", { size:8, bold:true, color:A(C.muted) }); r++;
    for (const b of blocks){
      cell(r, 2).fill = { type:"pattern", pattern:"lightUp", fgColor:A(C.blk), bgColor:A(C.white) };
      merge(r, 3, r, 8); put(r, 3, `${dmy(b.ini)} → ${dmy(b.fin)}`, { size:9, bold:true, color:A(C.muted) });
      merge(r, 9, r, 32); put(r, 9, b.label || "Sin inventarios", { size:9 });
      r++;
    }
  }
  P.pageSetup.printArea = `B1:AF${r}`;
  P.getRow(R0 + 2 * BR - 2).addPageBreak();
  wb.views = [{ activeTab:0, firstSheet:0 }];
  return wb;
}
/* RKS_EXCEL_END */
if (typeof module !== "undefined") module.exports = rksExcel;
