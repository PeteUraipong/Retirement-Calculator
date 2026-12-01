/* ---------- Excel cashflow projection (shared by index.html and pvd.html) ----------
   Builds a styled .xlsx in the browser from the result R of compute():
   1) สรุปแผน  2) Cashflow ก่อนเกษียณ  3) Cashflow หลังเกษียณ  4) PVD รายเดือน
   Balances are Excel formulas (with cached results) so the sheet can be checked and edited. */
function loadExcelJS(){
  if(window.ExcelJS) return Promise.resolve();
  return new Promise((res,rej)=>{ const sc=document.createElement("script"); sc.src="exceljs.min.js"; sc.onload=res; sc.onerror=()=>rej(new Error("load")); document.head.appendChild(sc); });
}

async function buildExcel(r){
  const wb = new ExcelJS.Workbook(); wb.creator = "แผนเกษียณ"; wb.created = new Date();
  const p = r.p, full = S.mode === "full", y0 = new Date().getFullYear(), be = yr => y0 + yr + 543;
  const TH_S = ["ม.ค.","ก.พ.","มี.ค.","เม.ย.","พ.ค.","มิ.ย.","ก.ค.","ส.ค.","ก.ย.","ต.ค.","พ.ย.","ธ.ค."];
  const today = new Date().toLocaleDateString("th-TH",{year:"numeric",month:"long",day:"numeric"});

  // ---- look ----
  const FN = "Tahoma";
  const K = {ink:"3B3552", muted:"7C7694", jade:"3F9B88", jadeSoft:"E0F4EE", mint:"BFE8DC", peach:"FFD9C7", lav:"E2D9FB", sky:"D3E8FB",
             butter:"FFF0C4", pink:"FDE5EA", red:"DC6478", zebra:"FAF8FD", line:"E3DCEE", white:"FFFFFF"};
  const MONEY = '#,##0;[Red]-#,##0', MONEY_S = '#,##0;[Red]-#,##0;"-"', PCT = "0.00%";
  const fill = c => ({type:"pattern", pattern:"solid", fgColor:{argb:"FF"+c}});
  const font = (o={}) => ({name:FN, color:{argb:"FF"+(o.c||K.ink)}, bold:!!o.b, italic:!!o.i, size:o.s||10});
  const hair = {style:"thin", color:{argb:"FF"+K.line}};
  const grid = {top:hair, left:hair, bottom:hair, right:hair};
  const setRow = (ws, rn, vals) => { const row = ws.getRow(rn); vals.forEach((v,i) => { if(v !== undefined && v !== "") row.getCell(i+1).value = v; }); return row; };
  const F = (formula, result) => ({formula, result});
  const colL = n => { let s=""; while(n>0){ const m=(n-1)%26; s=String.fromCharCode(65+m)+s; n=Math.floor((n-1)/26); } return s; };
  const sheet = (name, tab, frozen) => wb.addWorksheet(name, {properties:{tabColor:{argb:"FF"+tab}},
    views:[Object.assign({showGridLines:false}, frozen||{})],
    pageSetup:{paperSize:9, orientation:"landscape", fitToPage:true, fitToWidth:1, fitToHeight:0, margins:{left:0.4,right:0.4,top:0.5,bottom:0.5,header:0.2,footer:0.2}}});
  function banner(ws, span, title, sub){
    ws.mergeCells(1,1,1,span); ws.mergeCells(2,1,2,span);
    const t = ws.getCell(1,1); t.value = title; t.font = font({b:true, s:16, c:K.white}); t.fill = fill(K.jade); t.alignment = {vertical:"middle", indent:1};
    const s = ws.getCell(2,1); s.value = sub; s.font = font({i:true, c:K.muted}); s.fill = fill(K.jadeSoft); s.alignment = {vertical:"middle", indent:1, wrapText:true};
    ws.getRow(1).height = 32; ws.getRow(2).height = 22;
  }
  function heads(ws, rn, labels, colors){
    labels.forEach((l,i) => { const c = ws.getCell(rn, i+1); c.value = l; c.font = font({b:true}); c.fill = fill(colors[i]);
      c.alignment = {horizontal:"center", vertical:"middle", wrapText:true}; c.border = grid; });
    ws.getRow(rn).height = 34;
  }
  function groups(ws, rn, specs){
    specs.forEach(([a,b,label,color]) => { if(b>a) ws.mergeCells(rn,a,rn,b); const c = ws.getCell(rn,a); c.value = label;
      c.font = font({b:true}); c.fill = fill(color); c.alignment = {horizontal:"center", vertical:"middle"}; c.border = grid; });
    ws.getRow(rn).height = 22;
  }
  function body(ws, rn, ncol, i, fmts, opt={}){
    const row = ws.getRow(rn);
    for(let c=1;c<=ncol;c++){ const cell = row.getCell(c); cell.font = font(opt.bold?{b:true}:{}); cell.border = grid;
      if(fmts[c-1]) cell.numFmt = fmts[c-1]; cell.alignment = {horizontal: c<=opt.left ? "center" : "right", vertical:"middle"};
      if(opt.fill) cell.fill = fill(opt.fill); else if(i%2) cell.fill = fill(K.zebra); }
    if(opt.topLine) for(let c=1;c<=ncol;c++) row.getCell(c).border = Object.assign({}, grid, {top:{style:"medium", color:{argb:"FF"+K.jade}}});
    return row;
  }
  function totalRow(ws, rn, ncol, vals, fmts){
    setRow(ws, rn, vals);
    const row = ws.getRow(rn);
    for(let c=1;c<=ncol;c++){ const cell = row.getCell(c); cell.font = font({b:true}); cell.fill = fill(K.butter);
      cell.border = Object.assign({}, grid, {top:{style:"medium", color:{argb:"FF"+K.ink}}});
      if(fmts[c-1]) cell.numFmt = fmts[c-1]; cell.alignment = {horizontal: c===1 ? "center" : "right"}; }
    row.height = 20;
  }

  // =============== 1) Summary ===============
  const s1 = sheet("สรุปแผน", K.jade);
  s1.columns = [{width:3},{width:26},{width:22},{width:22},{width:40},{width:3}];
  banner(s1, 6, "แผนเกษียณ: สรุปผล", `จัดทำ ${today} • ${full ? "แบบละเอียด" : "แบบง่าย (ไม่นับข้อ 18–21)"} • อายุ ${p.age} → เกษียณ ${p.retAge} → ใช้เงินถึง ${p.lifeAge} ปี`);
  const ok = r.gap <= 0;
  const cards = [["A. ทุนที่ต้องมีวันเกษียณ", r.need, K.peach], ["B. ทุนที่มีแล้ว", r.have, K.mint],
                 [ok ? "เกินเป้าหมาย" : "ส่วนที่ขาด (A − B)", Math.abs(r.gap), ok ? K.jadeSoft : K.pink], ["ลงทุนเพิ่มต่อเดือน", r.pmt, K.lav]];
  cards.forEach(([label, v, col], i) => {
    const c1 = s1.getCell(4, i+2), c2 = s1.getCell(5, i+2), c3 = s1.getCell(6, i+2);
    c1.value = label; c1.font = font({b:true, c:K.muted}); c2.value = Math.round(v); c2.numFmt = '#,##0'; c2.font = font({b:true, s:18, c: i===2 && !ok ? K.red : K.ink});
    c3.value = i===3 ? "บาท/เดือน" : "บาท"; c3.font = font({c:K.muted});
    [c1,c2,c3].forEach(c => { c.fill = fill(col); c.alignment = {horizontal:"center", vertical:"middle"}; });
    c1.border = {top:{style:"medium", color:{argb:"FFFFFFFF"}}, left:{style:"medium", color:{argb:"FFFFFFFF"}}, right:{style:"medium", color:{argb:"FFFFFFFF"}}};
    c3.border = {bottom:{style:"medium", color:{argb:"FFFFFFFF"}}, left:{style:"medium", color:{argb:"FFFFFFFF"}}, right:{style:"medium", color:{argb:"FFFFFFFF"}}};
    c2.border = {left:{style:"medium", color:{argb:"FFFFFFFF"}}, right:{style:"medium", color:{argb:"FFFFFFFF"}}};
  });
  s1.getRow(4).height = 22; s1.getRow(5).height = 34; s1.getRow(6).height = 18;
  let rn = 8;
  const section = (title, color) => { s1.mergeCells(rn,2,rn,5); const c = s1.getCell(rn,2); c.value = title; c.font = font({b:true, s:11});
    c.fill = fill(color); c.alignment = {vertical:"middle", indent:1}; s1.getRow(rn).height = 22; rn++; };
  const line = (label, v, fmt, note, opt={}) => {
    s1.mergeCells(rn,2,rn,3);
    const a = s1.getCell(rn,2), b = s1.getCell(rn,4), c = s1.getCell(rn,5);
    a.value = label; b.value = v; c.value = note || "";
    a.font = font({b:opt.b, c:opt.c}); b.font = font({b:opt.b, c:opt.c, s:opt.s}); c.font = font({c:K.muted, s:9});
    b.numFmt = fmt || '#,##0'; b.alignment = {horizontal:"right"}; a.alignment = {indent: opt.indent ? 2 : 1, vertical:"middle"}; c.alignment = {indent:1, vertical:"middle", wrapText:true};
    [a,b,c].forEach(x => { x.border = {bottom:hair}; if(opt.fill) x.fill = fill(opt.fill); });
    if(opt.h) s1.getRow(rn).height = opt.h;
    rn++;
  };
  section("ข้อมูลที่ใช้คำนวณ", K.lav);
  line("ค่าใช้จ่ายหลังเกษียณต่อเดือน (ราคาวันนี้)", p.exp, null, "บาท");
  line("ค่าใช้จ่ายต่อเดือน ณ วันเกษียณ", r.mExpRet, null, `ปรับเงินเฟ้อ ${pct(p.inf)}/ปี × ${r.n} ปี`);
  line("เงินเดือนปัจจุบัน", p.salary, null, `ขึ้น ${pct(p.salInc)}/ปี${p.cap>0 ? ` • เพดาน ${fmt(p.cap)}` : ""}`);
  line("เงินกองทุนสำรองเลี้ยงชีพปัจจุบัน", p.fund0, null, "บาท");
  line("อัตราเงินสะสม / เงินสมทบเริ่มต้น", `${pct(p.empRate)} / ${pct(r.erStart*100)}`, "@", S.erMode === "fixed" ? "สมทบคงที่" : "สมทบตามอายุงาน");
  line("ผลตอบแทนก่อนเกษียณ (ข้อ 15)", p.rPre/100, PCT, "เงินลงทุนปัจจุบันและเงินลงทุนเพิ่ม");
  line("ผลตอบแทนกองทุนสำรองเลี้ยงชีพ (ข้อ 16)", p.rPvd/100, PCT);
  line("ผลตอบแทนหลังเกษียณ (ข้อ 17)", p.rPost/100, PCT, "ใช้คิดลดค่าใช้จ่ายและบำนาญ");
  if(full){
    line("เงินลงทุนเพื่อเกษียณปัจจุบัน (ข้อ 18)", p.invest0, null, "บาท");
    line("เงินก้อนวันเกษียณ (ข้อ 19)", p.lumpRet, null, "บำเหน็จ เงินชดเชย ฯลฯ");
    line("บำนาญต่อเดือน (ข้อ 20)", p.pension, null, "บาท/เดือน");
    line("เงินก้อนที่ต้องใช้วันเกษียณ (ข้อ 21)", r.car + r.house + r.med, null, `รถ ${fmt(r.car)} • บ้าน ${fmt(r.house)} • รักษา ${fmt(r.med)}`);
    line("ท่องเที่ยว (ข้อ 21.4)", r.travelYear, null, `บาท/ปี × ${r.ty} ปี`);
  }
  rn++;
  section("ผลการคำนวณ ณ วันเกษียณ", K.peach);
  line("1. เงินก้อนที่ต้องมีในวันเกษียณ", r.need, null, `พื้นฐาน ${fmt(r.needBasic)} + พิเศษ ${fmt(r.special)}`, {b:true});
  line("2. เงินจากกองทุนสำรองเลี้ยงชีพ", r.pvd, null, `เงินเข้ารวม ${fmt(r.cEmp + r.cEr)} ที่เหลือคือผลตอบแทน`, {indent:true});
  line("3. เงินจากเงินลงทุนปัจจุบัน", r.inv, null, "", {indent:true});
  line("4. มูลค่าบำนาญ ณ วันเกษียณ (NPV)", r.pensionPV, null, "", {indent:true});
  line("+ เงินก้อนวันเกษียณ (ข้อ 19)", r.lump, null, "", {indent:true});
  line(ok ? "5. เงินเกินเป้าหมาย" : "5. เงินที่ต้องการเพิ่ม", Math.abs(r.gap), null, "= 1 − (2 + 3 + 4 + เงินก้อน)", {b:true, c: ok ? K.jade : K.red, fill: ok ? K.jadeSoft : K.pink});
  line("6. เงินที่ควรลงทุนต่อเดือน", r.pmt, null, `${r.M} งวด ตั้งแต่${TH_M[r.sm-1]} ปีนี้ ถึง${TH_M[r.rmo-1]} ปีที่เกษียณ`, {b:true, s:12, fill:K.lav, h:22});
  line("7. ผลตอบแทนที่ใช้คิดข้อ 6", r.reqRet/100, PCT, "ทบต้นสิ้นปี");
  rn++;
  s1.mergeCells(rn,2,rn,5);
  const nt = s1.getCell(rn,2); nt.value = "ดูรายละเอียดรายปีในแผ่นงาน “Cashflow ก่อนเกษียณ” และ “Cashflow หลังเกษียณ” และรายเดือนใน “PVD รายเดือน” • ตัวเลขเป็นการประมาณการ ไม่ใช่คำแนะนำการลงทุน";
  nt.font = font({i:true, c:K.muted, s:9}); nt.alignment = {wrapText:true, vertical:"top"}; s1.getRow(rn).height = 30;

  // =============== 2) Before retirement (yearly) ===============
  const inv = full || p.invest0 > 0;
  const cols = [
    {k:"yr", h:"ปี (พ.ศ.)", w:9, g:0}, {k:"age", h:"อายุ", w:6, g:0}, {k:"per", h:"ช่วงเดือน", w:12, g:0},
    {k:"sal", h:"เงินเดือน (เดือนสุดท้าย)", w:13, g:0, f:MONEY}, {k:"rate", h:"อัตราสมทบ", w:9, g:0, f:"0.0%"},
    {k:"po", h:"ต้นปี", w:14, g:1, f:MONEY}, {k:"pe", h:"เงินสะสม", w:12, g:1, f:MONEY}, {k:"pr", h:"เงินสมทบ", w:12, g:1, f:MONEY},
    {k:"pi", h:"ผลตอบแทน", w:12, g:1, f:MONEY}, {k:"pc", h:"สิ้นปี", w:14, g:1, f:MONEY},
    ...(inv ? [{k:"io", h:"ต้นปี", w:13, g:2, f:MONEY}, {k:"ii", h:"ผลตอบแทน", w:12, g:2, f:MONEY}, {k:"ic", h:"สิ้นปี", w:13, g:2, f:MONEY}] : []),
    {k:"so", h:"ต้นปี", w:13, g:3, f:MONEY}, {k:"sd", h:"ลงทุนในปี", w:12, g:3, f:MONEY}, {k:"si", h:"ผลตอบแทน", w:12, g:3, f:MONEY}, {k:"sc", h:"สิ้นปี", w:14, g:3, f:MONEY},
    {k:"tot", h:"สินทรัพย์รวมสิ้นปี", w:15, g:4, f:MONEY}];
  const L = {}; cols.forEach((c,i) => L[c.k] = colL(i+1));
  const GC = [K.lav, K.mint, K.sky, K.peach, K.butter];
  const GN = ["ข้อมูลปี", "กองทุนสำรองเลี้ยงชีพ (PVD)", "เงินลงทุนปัจจุบัน (ข้อ 18)", "เงินลงทุนเพิ่มต่อเดือน (ข้อ 6)", "รวม"];
  const s2 = sheet("Cashflow ก่อนเกษียณ", "BFE8DC", {state:"frozen", xSplit:2, ySplit:4});
  s2.columns = cols.map(c => ({width:c.w}));
  banner(s2, cols.length, "Cashflow ช่วงสะสมเงิน (ก่อนเกษียณ) รายปี",
    `หน่วย: บาท • เงินเข้าทุกสิ้นเดือน ทบต้นทุก 31 ธ.ค. • ผลตอบแทน PVD ${pct(p.rPvd)}/ปี • เงินลงทุน ${pct(p.rPre)}/ปี • ลงทุนเพิ่ม ${fmt(r.pmt)} บาท/เดือน ที่ ${pct(r.reqRet)}/ปี`);
  const gspec = []; cols.forEach((c,i) => { const last = gspec[gspec.length-1]; if(last && last[4] === c.g) last[1] = i+1; else gspec.push([i+1, i+1, GN[c.g], GC[c.g], c.g]); });
  groups(s2, 3, gspec);
  heads(s2, 4, cols.map(c => c.h), cols.map(c => GC[c.g]));
  s2.pageSetup.printTitlesRow = "3:4";
  const first2 = 5;
  r.pvdRows.forEach((pv, i) => {
    const iv = r.invRows[i], sv = r.savRows[i], rn = first2 + i, prev = rn - 1;
    const ms = r.monthRows.filter(m => m.yr === pv.yr), lastM = ms[ms.length-1];
    const emp = ms.reduce((a,m) => a + m.emp, 0), er = ms.reduce((a,m) => a + m.er, 0);
    const v = {yr: be(pv.yr), age: p.age + pv.yr, per: `${TH_S[pv.from-1]}–${TH_S[pv.to-1]} (${pv.to-pv.from+1})`, sal: lastM ? lastM.sal : 0, rate: lastM ? lastM.erRate : 0,
      po: i ? F(`${L.pc}${prev}`, pv.open) : pv.open, pe: emp, pr: er, pi: pv.int, pc: F(`${L.po}${rn}+${L.pe}${rn}+${L.pr}${rn}+${L.pi}${rn}`, pv.close),
      io: i ? F(`${L.ic}${prev}`, iv.open) : iv.open, ii: iv.int, ic: F(`${L.io}${rn}+${L.ii}${rn}`, iv.close),
      so: i ? F(`${L.sc}${prev}`, sv.open) : sv.open, sd: sv.dep, si: sv.int, sc: F(`${L.so}${rn}+${L.sd}${rn}+${L.si}${rn}`, sv.close),
      tot: F(`${L.pc}${rn}+${inv ? L.ic + rn + "+" : ""}${L.sc}${rn}`, pv.close + (inv ? iv.close : 0) + sv.close)};
    setRow(s2, rn, cols.map(c => v[c.k]));
    const chg = r.tierChanges.some(t => t.age === p.age + pv.yr);
    const isLast = i === r.pvdRows.length - 1;
    body(s2, rn, cols.length, i, cols.map(c => c.f), {left:3, fill: isLast ? K.jadeSoft : chg ? K.peach : null, bold:isLast});
  });
  const last2 = first2 + r.pvdRows.length - 1, t2 = last2 + 1;
  const sum2 = k => F(`SUM(${L[k]}${first2}:${L[k]}${last2})`, undefined);
  totalRow(s2, t2, cols.length, cols.map(c => c.k === "yr" ? "รวม" : ["pe","pr","pi","ii","sd","si"].includes(c.k) ? sum2(c.k) : ""), cols.map(c => c.f));
  const n2r = t2 + 2;
  s2.mergeCells(n2r, 1, n2r, cols.length);
  s2.getCell(n2r,1).value = `แถวสีเขียว = ปีที่เกษียณ (สิ้น${TH_M[r.rmo-1]})${r.tierChanges.length ? " • แถวสีส้ม = ปีที่อัตราเงินสมทบเปลี่ยน" : ""} • ช่องต้นปี/สิ้นปี/รวม เป็นสูตร Excel`;
  s2.getCell(n2r,1).font = font({i:true, c:K.muted, s:9});

  // =============== 3) After retirement (yearly) ===============
  const pc = [{k:"t", h:"ปีที่", w:7}, {k:"age", h:"อายุ", w:9}, {k:"open", h:"เงินต้นปี", w:16, f:MONEY},
    {k:"ex", h:"ค่าใช้จ่ายพื้นฐาน", w:15, f:MONEY}, ...(full ? [{k:"tv", h:"ท่องเที่ยว", w:13, f:MONEY_S}, {k:"pen", h:"บำนาญรับ", w:13, f:MONEY_S}] : []),
    {k:"net", h:"ถอนสุทธิ", w:15, f:MONEY}, {k:"ret", h:"ผลตอบแทน", w:14, f:MONEY}, {k:"close", h:"เงินสิ้นปี", w:16, f:MONEY}];
  const P = {}; pc.forEach((c,i) => P[c.k] = colL(i+1));
  const s3 = sheet("Cashflow หลังเกษียณ", "E2D9FB");
  s3.columns = pc.map(c => ({width:c.w}));
  banner(s3, pc.length, "Cashflow ช่วงใช้เงิน (หลังเกษียณ) รายปี",
    `หน่วย: บาท • จ่ายค่าใช้จ่าย${full ? "และรับบำนาญ" : ""}ต้นปี เงินที่เหลือได้ผลตอบแทน ${pct(p.rPost)}/ปี • ค่าใช้จ่ายปรับเงินเฟ้อ ${pct(p.inf)}/ปี`);
  // starting money box
  const extra = r.car + r.house + r.med, dcaEnd = r.lumpStart - r.pvd - r.inv - r.lump;
  const boxItems = [["กองทุนสำรองเลี้ยงชีพ", r.pvd], ...(full ? [["เงินลงทุนปัจจุบัน", r.inv], ["เงินก้อน (บำเหน็จ ฯลฯ)", r.lump]] : []),
    ["เงินลงทุนเพิ่มสะสม", dcaEnd], ...(full ? [["หัก รถ + บ้าน + ค่ารักษา", -extra]] : [])];
  let br = 4;
  s3.mergeCells(br,1,br,3); const bh = s3.getCell(br,1); bh.value = "เงินตั้งต้น ณ วันเกษียณ"; bh.font = font({b:true}); bh.fill = fill(K.mint);
  s3.getCell(br,4).fill = fill(K.mint); br++;
  const boxFirst = br;
  boxItems.forEach(([l,v]) => { s3.mergeCells(br,1,br,3); s3.getCell(br,1).value = l; s3.getCell(br,1).alignment = {indent:1};
    const c = s3.getCell(br,4); c.value = v; c.numFmt = MONEY; [1,4].forEach(k => { s3.getCell(br,k).border = {bottom:hair}; s3.getCell(br,k).font = font(); }); br++; });
  const startCell = `$D$${br}`;
  s3.mergeCells(br,1,br,3); s3.getCell(br,1).value = "รวมเงินตั้งต้นหลังเกษียณ"; s3.getCell(br,1).font = font({b:true}); s3.getCell(br,1).alignment = {indent:1};
  const sc = s3.getCell(br,4); sc.value = F(`SUM(D${boxFirst}:D${br-1})`, r.lumpStart - extra); sc.numFmt = MONEY; sc.font = font({b:true, s:11});
  [1,4].forEach(k => { s3.getCell(br,k).fill = fill(K.jadeSoft); s3.getCell(br,k).border = {top:{style:"thin", color:{argb:"FF"+K.ink}}}; }); br++;
  s3.mergeCells(br,1,br,3); s3.getCell(br,1).value = "ผลตอบแทนหลังเกษียณ (ข้อ 17)"; s3.getCell(br,1).alignment = {indent:1}; s3.getCell(br,1).font = font();
  const rateCell = `$D$${br}`; s3.getCell(br,4).value = p.rPost/100; s3.getCell(br,4).numFmt = PCT; s3.getCell(br,4).font = font({b:true}); br += 2;
  const hr = br; heads(s3, hr, pc.map(c => c.h), pc.map(c => ["ex","tv","net"].includes(c.k) ? K.peach : c.k === "pen" ? K.sky : ["t","age"].includes(c.k) ? K.lav : K.mint));
  s3.views = [{showGridLines:false, state:"frozen", ySplit:hr, xSplit:2}];
  s3.pageSetup.printTitlesRow = `${hr}:${hr}`;
  const first3 = hr + 1;
  r.postRows.forEach((q, i) => {
    const rn = first3 + i, net = q.ex + q.tv - q.pen;
    const v = {t: i+1, age: `${q.age}–${q.age+1}`, open: F(i ? `${P.close}${rn-1}` : startCell, q.open), ex: q.ex, tv: q.tv, pen: q.pen,
      net: F(full ? `${P.ex}${rn}+${P.tv}${rn}-${P.pen}${rn}` : `${P.ex}${rn}`, full ? net : q.ex),
      ret: F(`(${P.open}${rn}-${P.net}${rn})*${rateCell}`, q.ret), close: F(`${P.open}${rn}-${P.net}${rn}+${P.ret}${rn}`, q.close)};
    setRow(s3, rn, pc.map(c => v[c.k]));
    body(s3, rn, pc.length, i, pc.map(c => c.f), {left:2, fill: q.close < 0 ? K.pink : null});
  });
  const last3 = first3 + r.postRows.length - 1, t3 = last3 + 1;
  totalRow(s3, t3, pc.length, pc.map(c => c.k === "t" ? "รวม" : ["ex","tv","pen","net","ret"].includes(c.k) ? F(`SUM(${P[c.k]}${first3}:${P[c.k]}${last3})`, undefined) : ""), pc.map(c => c.f));
  const endV = r.postRows.length ? r.postRows[r.postRows.length-1].close : 0;
  s3.mergeCells(t3+2, 1, t3+2, pc.length);
  const ev = s3.getCell(t3+2, 1);
  ev.value = endV > -1 ? `✓ เงินพอใช้ถึงอายุ ${p.lifeAge} ปี (เหลือ ${fmt(Math.max(0,endV))} บาท)` : `✗ เงินหมดก่อนอายุ ${p.lifeAge} ปี (ขาด ${fmt(-endV)} บาท ณ สิ้นแผน) แถวสีชมพู = ปีที่เงินติดลบ`;
  ev.font = font({b:true, s:11, c: endV > -1 ? K.jade : K.red}); ev.fill = fill(endV > -1 ? K.jadeSoft : K.pink); ev.alignment = {indent:1, vertical:"middle"}; s3.getRow(t3+2).height = 24;

  // =============== 4) PVD monthly ===============
  const mc = [{h:"งวดที่", w:7}, {h:"เดือน", w:11}, {h:"ปี (พ.ศ.)", w:9}, {h:"อายุ", w:6}, {h:"อายุงาน (ปีที่)", w:10},
    {h:"เงินเดือน", w:13, f:MONEY}, {h:"อัตราสะสม", w:9, f:PCT}, {h:"เงินสะสม", w:12, f:MONEY}, {h:"อัตราสมทบ", w:9, f:PCT}, {h:"เงินสมทบ", w:12, f:MONEY},
    {h:"รวมเข้ากองทุน", w:14, f:MONEY}, {h:"ลงทุนเพิ่ม (ข้อ 6)", w:14, f:MONEY}];
  const s4 = sheet("PVD รายเดือน", "D3E8FB", {state:"frozen", ySplit:3});
  s4.columns = mc.map(c => ({width:c.w}));
  banner(s4, mc.length, "เงินเข้ากองทุนสำรองเลี้ยงชีพรายเดือน", `หน่วย: บาท • เงินเดือนขึ้นทุกสิ้นเดือนธันวาคม • เส้นสีเขียวคั่นแต่ละปี • รวม ${r.monthRows.length} งวด`);
  heads(s4, 3, mc.map(c => c.h), mc.map((c,i) => i < 5 ? K.lav : i < 11 ? K.mint : K.peach));
  s4.pageSetup.printTitlesRow = "3:3";
  r.monthRows.forEach((m, i) => {
    const rn = 4 + i;
    setRow(s4, rn, [i+1, TH_M[m.cm-1], be(m.yr), p.age + m.yr, m.svcYear ?? "-", m.sal, p.empRate/100, m.emp, m.erRate, m.er, F(`H${rn}+J${rn}`, m.emp + m.er), r.pmt]);
    body(s4, rn, mc.length, i, mc.map(c => c.f), {left:5, topLine: i > 0 && m.cm === 1});
  });
  const lm = 3 + r.monthRows.length;
  totalRow(s4, lm + 1, mc.length, ["รวม","","","","","","",F(`SUM(H4:H${lm})`),"",F(`SUM(J4:J${lm})`),F(`SUM(K4:K${lm})`),F(`SUM(L4:L${lm})`)], mc.map(c => c.f));

  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], {type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
  a.download = `แผนเกษียณ-cashflow-${be(0)}.xlsx`; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
}

$("xlsBtn").addEventListener("click", async () => {
  readForm(); showResults(); if(!R) return;
  const b = $("xlsBtn"), t = b.textContent; b.disabled = true; b.textContent = "กำลังสร้างไฟล์…";
  try{ await loadExcelJS(); await buildExcel(R); }
  catch(e){ console.error(e); $("err").textContent = "สร้างไฟล์ Excel ไม่สำเร็จ ลองเชื่อมต่ออินเทอร์เน็ตแล้วกดใหม่"; }
  finally{ b.disabled = false; b.textContent = t; }
});
