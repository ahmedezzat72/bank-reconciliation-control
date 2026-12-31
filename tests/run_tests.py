#!/usr/bin/env python3
"""Tests for VaultRecon bank-reconciliation SAMPLE suite.

- Extracts pure JS logic from index.html, runs assertions under node
  (seed totals, matching rules, aging, filters, CSV round-trip, live entry).
- Responsive/CSS + honest-positioning markers, forbidden-claims scan.
- Workbook structure/formulas/fills/print via openpyxl.
- LibreOffice headless recalculation: adjusted balances, KPIs, aging,
  8 zero checks, formula-error scan.
Prints PASS/FAIL counts; exits non-zero on any failure.
"""
import csv
import datetime
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PASS = FAIL = 0
FAILURES = []


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"PASS  {name}")
    else:
        FAIL += 1
        FAILURES.append(name)
        print(f"FAIL  {name}  {detail}")


def approx(a, b, tol=0.01):
    return a is not None and abs(float(a) - b) <= tol


html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
preview = (ROOT / "preview.svg").read_text(encoding="utf-8")
m = re.search(r"/\*PURE_START\*/(.*?)/\*PURE_END\*/", html, re.S)
check("pure JS block extractable", bool(m))
head = html.split("<script>")[0]
allowed = head.replace("https://ahmedezzat72.github.io/", "").replace(
    "https://github.com/ahmedezzat72", "")
check("no external deps or CDN at all", "http" not in allowed
      and "jsdelivr" not in html.lower() and "exceljs" not in html.lower()
      and "<link" not in html.lower() and "src=" not in head)
check("SAMPLE marked in app", html.count("SAMPLE") >= 10)
check("RTL Arabic app", 'lang="ar" dir="rtl"' in html)
check("localStorage + SAMPLE + wipe type word",
      "localStorage" in html and "btnRestore" in html and "btnClear" in html
      and 'typed!=="مسح"' in html and "emptyState()" in html)
check("v4 note in app and README",
      "v4" in html and "31/12/2026" in html and "31/12/2026" in readme
      and "VaultRecon v4" in readme)
check("v4 features UI present",
      all(x in html for x in ["groupSuggestions", "acceptGroup", "unmatchGroup",
      "listGroups", "statementProof", "diagnoseDifference", "staleOutstanding",
      "setStaleDecision", "STALE_DECISIONS", "stmtOpening", "tblStale",
      "groupSuggestions", "fmtSigned", "signed-plus", "Group Matching",
      "Statement Proof"]))
check("v3 features UI present",
      all(x in html for x in ["scoredSuggestions", "acceptSuggestions",
      "followUpList", "signOff", "proposeWriteOff", "decideWriteOff",
      "applyRules", "entryHash", "periodProof", "btnBulk", "tblFollow",
      "signForm", "btnTheme", 'data-theme="dark"', "sTolerance"]))
check("no shadda in app UI", "ّ" not in html)
check("empty start + migration preserves existing data",
      "migrateState(JSON.parse(raw))" in html and "raw?migrateState" in html
      and "state=emptyState()" in html)
check("import Excel/CSV with mapping template saved",
      all(x in html for x in ["fileImport", ".xlsx,.xls,.csv", "detectMapping",
      "MAP_KEY", "mappingTemplate", "btnSaveTemplate", "importPreview",
      "rowsFromXlsx", "rowsFromSpreadsheetML", "parseCsvRows"]))
check("exceptions + diagnostic + suggestions UI",
      all(x in html for x in ["tblExceptions", "diagnosticReport",
      "classifyException", "amountSuggestions", "EX_CLASSES"]))
check("create missing + review status separate",
      "createMissingBook" in html and "data-review" in html and "REVIEW" in html)
check("month lock UI + documented unlock",
      all(x in html for x in ["btnLock", "btnUnlock", "lockedMonths",
      "isLockedMonth", "فك قفل شهر موثق"]))
check("local Excel export + JSON backup/restore + Arabic guide",
      all(x in html for x in ["btnExcel", "buildSpreadsheetML", "btnBackup",
      "fileRestore", "restoreBackup", "الدليل العربي"]))
check("CSV export present", "btnExport" in html and "toCsv" in html)
check("matching UI present", all(x in html for x in
      ["btnAuto", "btnManual", "autoMatch", "manualMatch", "unmatch"]))
check("print styles present", "@media print" in html and "btnPrint" in html)
check("viewport-fit=cover + safe-area",
      "viewport-fit=cover" in html and "safe-area-inset" in html)
for w in ("1440", "1280", "1024", "820", "768", "390", "320"):
    check(f"responsive breakpoint {w}px", f"max-width:{w}px" in html or w in html)
check("touch targets >=44px", "min-height:44px" in html)
check("inputs 16px (iOS zoom guard)", "font-size:16px" in html)
check("tables scroll in containers, no page overflow",
      "overflow-x:auto" in html and "overflow-x:hidden" in html)
check("honest positioning in app",
      "ذكاء اصطناعي" in html and "ليس نظاما بنكيا" in html)
check("live homepage linked, no placeholder wording",
      "https://ahmedezzat72.github.io/bank-reconciliation-control/" in html
      and "(placeholder" not in html and "placeholder" not in readme)
check("preview is labelled illustration with seed values",
      "ليس لقطة شاشة" in preview and "not a screenshot" in preview
      and "186,600" in preview and "SAMPLE" in preview)
check("README Arabic + English + v4 + honest scope",
      "English summary" in readme and "VaultRecon v4" in readme
      and "SAMPLE" in readme and "ذكاء اصطناعي" in readme)

forbidden = [r"\bPOS\b", r"\bOdoo\b", r"\bSAP\b", r"QuickBooks", r"\bXero\b",
             r"Power\s*BI", r"\bIFRS\b"]
for fname in ("index.html", "README.md", "preview.svg", "sample-data.csv",
              "build_workbook.py"):
    text = (ROOT / fname).read_text(encoding="utf-8")
    hits = [p for p in forbidden if re.search(p, text, re.I)]
    check(f"no forbidden claims in {fname}", not hits, str(hits))

# ---------- sample-data.csv (python side) ----------
with open(ROOT / "sample-data.csv", encoding="utf-8-sig") as f:
    rows = list(csv.DictReader(f))
check("CSV Arabic headers + DD/MM/YYYY dates",
      list(rows[0].keys())[0] == "الطرف"
      and all(re.fullmatch(r"\d\d/\d\d/\d\d\d\d", r["التاريخ"]) for r in rows))
check("CSV 26 rows (13 bank + 13 book)", len(rows) == 26
      and sum(r["الطرف"] == "كشف البنك" for r in rows) == 13
      and sum(r["الطرف"] == "دفتر النقدية" for r in rows) == 13)
check("CSV matched 16 / unmatched 10",
      sum(bool(r["رقم المطابقة"]) for r in rows) == 16)
check("CSV bank net 39,625 / book net 53,100",
      approx(sum(float(r["المبلغ"]) for r in rows if r["الطرف"] == "كشف البنك"), 39625)
      and approx(sum(float(r["المبلغ"]) for r in rows if r["الطرف"] == "دفتر النقدية"), 53100))

# ---------- JS logic under node ----------
node_test = r"""
const assert=(n,c)=>{if(!c){console.error("JSFAIL "+n);process.exitCode=1;}else console.log("JSPASS "+n);};
const s=seedData("2026-12-31"), c=compute(s.entries,s.settings);
assert("seed 26 entries", s.entries.length===26);
assert("matched 16 unmatched 10", c.matched.length===16&&c.unmatched.length===10);
assert("match rate 61.54", c.matchRate===61.54);
assert("matched abs bank 179000", c.matchedAbsBank===179000);
assert("unmatched abs 72925", c.unmatchedAbs===72925);
assert("DIT 28050", c.dit===28050);
assert("outstanding -26450", c.outstanding===-26450&&c.outstandingAbs===26450);
assert("charges -450 interest 1275", c.byType.charges===-450&&c.byType.interest===1275);
assert("direct -6200 nsf -8500 error 2000",
  c.byType.direct_debit===-6200&&c.byType.nsf===-8500&&c.bankError===2000);
assert("book adjustments -13875", c.bookAdj===-13875);
assert("adjusted bank 186600", c.adjBank===186600);
assert("adjusted book 186600", c.adjBook===186600);
assert("diff zero", c.diff===0);
assert("8 zero checks all zero", c.checks.length===8&&c.checks.every(x=>Math.abs(x.value)<0.005));
assert("bank net 39625 book net 53100", c.bankNet===39625&&c.bookNet===53100);
assert("aging counts 6/2/1/0/1",
  JSON.stringify(c.aging.map(a=>a.count))==="[6,2,1,0,1]");
assert("aging abs 49025/11650/7350/0/4900",
  JSON.stringify(c.aging.map(a=>a.abs))==="[49025,11650,7350,0,4900]");
assert("stale >30: 2 items 12250", c.staleCount===2&&c.staleAbs===12250);
assert("bucket boundaries", bucketOf(7).key==="0-7"&&bucketOf(8).key==="8-30"
  &&bucketOf(90).key==="61-90"&&bucketOf(91).key==="90+");
assert("normRef ignores dash/case", normRef("trf-101")===normRef("TRF 101"));
// matching rules
const un1=unmatch(s.entries,"M1");
const re1=autoMatch(un1,5);
assert("unmatch+auto by reference", re1.total===1&&re1.byRef===1
  &&compute(re1.entries,s.settings).diff===0);
let unAll=s.entries; for(let i=1;i<=8;i++) unAll=unmatch(unAll,"M"+i);
const reAll=autoMatch(unAll,5);
assert("auto-match all 8 by reference", reAll.total===8&&reAll.byRef===8);
assert("auto-match seed finds nothing new", autoMatch(s.entries,5).total===0);
const win=[{id:"E1",side:"bank",date:"2026-12-20",ref:"X1",desc:"a",type:"receipt",amount:5000,matchId:"",method:""},
           {id:"E2",side:"book",date:"2026-12-24",ref:"Y9",desc:"b",type:"receipt",amount:5000,matchId:"",method:""}];
assert("window rule matches within 5d", autoMatch(win,5).byWindow===1);
assert("window rule refuses outside 3d", autoMatch(win,3).total===0);
const close=[{id:"E1",side:"bank",date:"2026-12-20",ref:"X1",desc:"a",type:"receipt",amount:5000,matchId:"",method:""},
             {id:"E2",side:"book",date:"2026-12-24",ref:"Y1",desc:"far",type:"receipt",amount:5000,matchId:"",method:""},
             {id:"E3",side:"book",date:"2026-12-21",ref:"Y2",desc:"near",type:"receipt",amount:5000,matchId:"",method:""}];
const rc=autoMatch(close,5);
assert("window rule picks closest date",
  rc.entries.find(e=>e.id==="E3").matchId!==""&&rc.entries.find(e=>e.id==="E2").matchId==="");
assert("sign matters: +5000 never matches -5000",
  autoMatch([win[0],Object.assign({},win[1],{amount:-5000})],5).total===0);
const mm=manualMatch(win,"E1","E2");
assert("manual match ok", mm.ok&&mm.entries.every(e=>e.matchId===mm.matchId));
assert("manual mismatch refused",
  !manualMatch([win[0],Object.assign({},win[1],{amount:4999})],"E1","E2").ok);
assert("manual already-matched refused", !manualMatch(mm.entries,"E1","E2").ok);
// filters + kpis
const f90=filterEntries(s.entries,{bucket:"90+"},s.settings.asOf);
assert("filter bucket 90+ = old cheque only", f90.length===1&&f90[0].ref==="CHQ-1988");
assert("filter unmatched = 10",
  filterEntries(s.entries,{status:"unmatched"},s.settings.asOf).length===10);
assert("filter search CHQ = 7",
  filterEntries(s.entries,{search:"CHQ"},s.settings.asOf).length===7);
assert("filter side bank + type charges = 1",
  filterEntries(s.entries,{side:"bank",type:"charges"},s.settings.asOf).length===1);
const k=kpisFor(filterEntries(s.entries,{status:"unmatched"},s.settings.asOf),s.settings.asOf);
assert("kpis unmatched view", k.count===10&&k.unmatchedAbs===72925&&k.stale===2);
// CSV round-trip + validation
const back=parseCsv(toCsv(s.entries));
assert("csv round-trip 26 + adjusted 186600",
  back.length===26&&compute(back,s.settings).adjBank===186600
  &&compute(back,s.settings).diff===0);
let threw=false; try{parseCsv("side,date\nbank,2026-01-01\n");}catch(e){threw=true;}
assert("csv missing column throws", threw);
threw=false; try{parseCsv("side,date,ref,desc,type,amount\nbank,2026-01-01,X,d,receipt,0\n");}catch(e){threw=true;}
assert("csv zero amount throws", threw);
// live entry: new unmatched bank charge moves adjusted book only
const live=s.entries.concat([{id:"E99",side:"bank",date:"2026-12-31",ref:"FEE-2",
  desc:"extra charge SAMPLE",type:"charges",amount:-100,matchId:"",method:""}]);
const cl=compute(live,s.settings);
assert("live charge: adjBook 186500 diff +100", cl.adjBook===186500&&cl.diff===100);
// pending bank receipt (no book counterpart) stays visible as difference
const pend=s.entries.concat([{id:"E98",side:"bank",date:"2026-12-31",ref:"TRF-999",
  desc:"unrecorded receipt SAMPLE",type:"receipt",amount:3000,matchId:"",method:""}]);
const cp=compute(pend,s.settings);
assert("pending bank receipt flagged, not hidden",
  cp.pendingBankCount===1&&cp.pendingBankAbs===3000);
// ---- v2 real-use ----
const empty=emptyState("2026-12-31");
assert("empty start no entries zero balances",
  empty.entries.length===0&&empty.mode==="empty"&&empty.settings.statementBalance===0);
const legacy={settings:s.settings,entries:s.entries.map(e=>{const x=Object.assign({},e);delete x.review;delete x.exClass;return x;})};
const migrated=migrateState(JSON.parse(JSON.stringify(legacy)));
assert("migration preserves 26 entries + adds review",
  migrated.entries.length===26&&migrated.version===4
  &&migrated.entries.every(e=>REVIEW[e.review]));
assert("sample mode labelled", s.mode==="sample");
const ex=exceptionsList(s.entries,s.settings.asOf);
assert("exceptions 10 classified all classes present",
  ex.length===10&&["dit","outstanding","charges","interest","nsf","direct_debit","bank_error"]
    .every(k=>ex.some(e=>e.exClass===k)));
const diag=diagnosticReport(s.entries,s.settings,[]);
assert("diagnostic byClass dit2 out3 charges1",
  diag.byClass.dit.count===2&&diag.byClass.outstanding.count===3
  &&diag.byClass.charges.abs===450&&diag.diff===0&&diag.checksOk);
assert("review counts separate from matched",
  diag.review.reviewed===16&&diag.review.pending===6&&diag.review.followup===4);
const fee=s.entries.find(e=>e.ref==="FEE-01");
const created=createMissingBook(s,fee.id);
assert("create missing book keeps proof zero",
  created.ok&&compute(created.state.entries,created.state.settings).diff===0
  &&created.state.settings.bookBalance===200025
  &&created.entry.method==="created");
const errEntry=s.entries.find(e=>e.ref==="ERR-01");
assert("bank error cannot be booked", !createMissingBook(s,errEntry.id).ok);
assert("create missing blocked in locked month",
  !createMissingBook(Object.assign({},s,{lockedMonths:["2026-12"]}),fee.id).ok);
const sugEntries=[
  {id:"E1",side:"bank",date:"2026-01-01",ref:"A1",desc:"x",type:"receipt",amount:7000,matchId:"",method:""},
  {id:"E2",side:"book",date:"2026-03-15",ref:"B9",desc:"y",type:"receipt",amount:7000,matchId:"",method:""}];
assert("amount-only suggestion outside window, not auto",
  amountSuggestions(sugEntries).length===1&&autoMatch(sugEntries,5).total===0);
assert("auto-match skips locked month",
  autoMatch(un1,5,["2026-12"]).total===0&&autoMatch(un1,5,["2026-12"]).skippedLocked>=2);
assert("manual match blocked in locked month",
  !manualMatch(win,"E1","E2",["2026-12"]).ok);
assert("validate duplicate + zero + bad date",
  validateEntryData({side:"bank",date:"2026-12-29",ref:"FEE-01",desc:"x",type:"charges",amount:-450},s.entries,null).length>0
  &&validateEntryData({side:"bank",date:"2026-02-30",ref:"X",desc:"x",type:"charges",amount:0},[],null).length>=2);
// import mapping Arabic debit/credit
const rowsAr=[["التاريخ","المرجع","البيان","مدين","دائن"],
  ["31/12/2026","FEE-9","مصاريف بنكية","١٠٠",""],
  ["2026-12-30","DEP-9","ايداع مبيعات","","5,000"],
  ["bad","X1","x","10",""],
  ["31/12/2026","FEE-9","مكرر","100",""]];
const mapAr=detectMapping(rowsAr[0],null);
assert("arabic headers auto-detected",
  mapAr.date===0&&mapAr.debit===3&&mapAr.credit===4&&mapAr.amount===-1);
const prevAr=importPreview(s.entries,[],rowsAr,mapAr);
assert("import preview accepted2 rejected numbered",
  prevAr.accepted.length===2&&prevAr.rejected.length===2
  &&prevAr.rejected[0].row===4&&prevAr.accepted[0].amount===-100
  &&prevAr.accepted[0].type==="charges"&&prevAr.accepted[1].amount===5000);
const prevLocked=importPreview(s.entries,["2026-12"],rowsAr,mapAr);
assert("import locked month rows rejected",
  prevLocked.accepted.length===0&&prevLocked.rejected.length===4);
const rowsEn=[["Date","Reference","Description","Amount"],
  ["2026-12-28","INT-9","Bank interest","250"],
  ["46174","TRF-9","Transfer in","1000"]];
const mapEn=detectMapping(rowsEn[0],null);
const prevEn=importPreview(s.entries,[],rowsEn,mapEn);
assert("english headers + excel serial date + guess type",
  prevEn.accepted.length===2&&prevEn.accepted[0].type==="interest"
  &&prevEn.accepted[1].date==="2026-06-01");
const tpl={date:"التاريخ",amount:"المبلغ بعلامة"};
const mapTpl=detectMapping(["المبلغ بعلامة","التاريخ","بيان"],tpl);
assert("saved mapping template applied by header name",
  mapTpl.amount===0&&mapTpl.date===1);
const rowsBoth=[["side","date","ref","desc","type","amount","match_id","method"],
  ["bank","2026-12-20","A1","x","receipt","900","M1","manual"],
  ["book","2026-12-20","A1","x","receipt","900","M1","manual"],
  ["bank","2026-12-21","A2","y","receipt","800","M2","manual"]];
const prevBoth=importPreview([],[],rowsBoth,detectMapping(rowsBoth[0],null));
assert("both-sides import validates match pairs",
  prevBoth.mode==="both"&&prevBoth.accepted.length===2&&prevBoth.rejected.length===1);
assert("csv rows parser quoted commas",
  parseCsvRows('a,b\n"x,y",2\n').length===2);
// backup round-trip + validation
const restored=restoreBackup(makeBackup(s));
assert("json backup round-trip 26 diff0",
  restored.entries.length===26&&compute(restored.entries,restored.settings).diff===0);
let threw2=false;
try{restoreBackup({app:"other-app",state:s});}catch(e){threw2=true;}
assert("backup from other app rejected",threw2);
threw2=false;
const broken=JSON.parse(JSON.stringify(makeBackup(s)));
broken.state.entries[0].amount=1;
try{restoreBackup(broken);}catch(e){threw2=true;}
assert("backup broken match pair rejected",threw2);
// local excel export
const sheets=exportSheets(s);
const xml=buildSpreadsheetML(s);
assert("excel export 12 sheets local xml incl import sheet",
  sheets.length===12&&xml.includes("بيانات للاستيراد")&&xml.includes("186600")
  &&xml.includes("Worksheet")&&xml.includes('ss:Type="DateTime"')
  &&xml.includes("dd/mm/yyyy")&&xml.includes('ss:Type="Number"'));
assert("export sheets exceptions rows 10+head",
  sheets.find(x=>x.name==="البنود غير المطابقة").rows.length===11);
assert("export import sheet rows 26+head",
  sheets.find(x=>x.name==="بيانات للاستيراد").rows.length===27);
// dates DD/MM/YYYY + own Excel/CSV round-trip preserves totals
assert("fmtDate/fmtMonth DD/MM/YYYY",
  fmtDate("2026-12-21")==="21/12/2026"&&fmtMonth("2026-12")==="12/2026");
assert("import date formats DD/MM, ISO, serial, arabic digits",
  excelDateToISO("21/12/2026")==="2026-12-21"
  &&excelDateToISO("2026-12-21")==="2026-12-21"
  &&excelDateToISO("46377")==="2026-12-21"
  &&excelDateToISO("٢١/١٢/٢٠٢٦")==="2026-12-21");
const rtRows=rowsFromSpreadsheetML(xml);
const rtPrev=importPreview([],[],rtRows,detectMapping(rtRows[0],null));
const rtComp=compute(rtPrev.accepted,s.settings);
assert("own Excel export re-imports 26, totals preserved",
  rtPrev.accepted.length===26&&rtPrev.rejected.length===0
  &&rtComp.adjBank===186600&&rtComp.adjBook===186600&&rtComp.diff===0
  &&rtComp.matched.length===16);
const csvRt=parseCsv(toCsv(s.entries));
const csvComp=compute(csvRt,s.settings);
assert("own CSV export re-imports, totals preserved, DD/MM dates",
  csvRt.length===26&&csvComp.adjBank===186600&&csvComp.diff===0
  &&toCsv(s.entries).includes("19/12/2026"));
// v3 scored suggestions + bulk
const unm=unmatch(s.entries,"M1");
const scored=scoredSuggestions(unm,[],5);
assert("v3 scored suggestion 100 with reasons",
  scored.length===1&&scored[0].score===100&&scored[0].reasons.length>=3);
assert("v3 bulk accept above threshold",
  acceptSuggestions(Object.assign({},s,{entries:unm}),80).count===1
  &&acceptSuggestions(Object.assign({},s,{entries:unm}),101).count===1);
assert("v3 bulk threshold clamped 50..100",
  acceptSuggestions(Object.assign({},s,{entries:unm}),10).threshold===50);
// v3 follow-up escalation
const fol=followUpList(s.entries,s.settings.asOf);
assert("v3 follow-up overdue old cheque first",
  fol[0].ref==="CHQ-1988"&&fol[0].rank===3&&fol[0].owner!=="");
assert("v3 period proof both zero",
  periodProof(s).bank.diff===0&&periodProof(s).book.diff===0);
// v3 sign-off segregation + snapshot + lock
assert("v3 sign-off same person refused",
  !signOff(s,"same","same","2026-12-31",true).ok);
const so=signOff(s,"preparer x","reviewer y","2026-12-31",true);
assert("v3 sign-off snapshot + lock month",
  so.ok&&so.snapshot.diff===0&&so.snapshot.adjBank===186600
  &&so.state.lockedMonths.includes("2026-12"));
assert("v3 sign-off duplicate period refused",
  !signOff(so.state,"a","b","2026-12-31",false).ok);
// v3 write-off proposal tolerance + different approver
const fee3=s.entries.find(e=>e.ref==="FEE-01");
const prop=proposeWriteOff(s,fee3.id,"preparer x","monthly fee");
assert("v3 proposal within tolerance pending",
  prop.ok&&prop.proposal.status==="pending");
assert("v3 approver must differ from preparer",
  !decideWriteOff(prop.state,prop.proposal.id,"preparer x",true).ok);
const decided=decideWriteOff(prop.state,prop.proposal.id,"reviewer y",true);
assert("v3 approved proposal books entry diff stays 0",
  decided.ok&&decided.proposal.status==="approved"
  &&compute(decided.state.entries,decided.state.settings).diff===0);
const big=s.entries.find(e=>e.ref==="DD-INS");
assert("v3 proposal above tolerance refused",
  !proposeWriteOff(s,big.id,"preparer x","big").ok);
// v3 rules + hash duplicates + v2 migration
const wrongType=JSON.parse(JSON.stringify(s));
wrongType.entries.find(e=>e.ref==="FEE-01").type="payment";
assert("v3 keyword rule reclassifies charge",
  applyRules(wrongType).changed===1);
assert("v3 duplicate hash groups",
  duplicateGroups(s.entries.concat([Object.assign({},s.entries[0],{id:"EX"})])).length===1);
const v2state=JSON.parse(JSON.stringify(s));
v2state.version=2;delete v2state.proposals;delete v2state.signoffs;
delete v2state.rules;delete v2state.settings.tolerance;
v2state.entries.forEach(e=>{delete e.owner;delete e.dueDate;});
const mig3=migrateState(JSON.parse(JSON.stringify(v2state)));
assert("v3 migration from v2 preserves 26 + defaults",
  mig3.version===4&&mig3.entries.length===26&&mig3.settings.tolerance===500
  &&mig3.rules.length===5);
assert("v3 restore accepts v2 backup",
  restoreBackup({app:"bank-reconciliation-control",version:2,state:v2state}).entries.length===26);

// ---- v4 group matching / statement proof / stale decisions ----
const E4=(id,side,date,ref,amount)=>({id:id,side:side,date:date,ref:ref,desc:ref+" SAMPLE",
  type:amount>0?"receipt":"payment",amount:amount,matchId:"",method:"",review:"pending",
  exClass:"",owner:"",dueDate:"",groupId:"",staleDecision:""});
const gst=emptyState("2026-12-31");gst.settings.windowDays=5;
gst.entries=[E4("E1","bank","2026-12-20","B1",10000),E4("E2","book","2026-12-21","K1",6000),
  E4("E3","book","2026-12-24","K2",4000),E4("E4","book","2026-12-21","K3",-1000)];
const gsug=groupSuggestions(gst.entries,[],5);
assert("v4 unique one-to-many group suggested exact",
  gsug.suggestions.length===1&&gsug.suggestions[0].anchorRef==="B1"
  &&gsug.suggestions[0].legCount===2&&gsug.suggestions[0].total===10000
  &&gsug.ambiguous.length===0);
const gacc=acceptGroup(gst,"E1",["E2","E3"]);
assert("v4 accept group one group id all legs matched",
  gacc.ok&&gacc.groupId==="G1"
  &&gacc.state.entries.filter(e=>e.groupId==="G1").length===3
  &&listGroups(gacc.state.entries)[0].diff===0
  &&compute(gacc.state.entries,gacc.state.settings).checks[4].value===0);
const gun=unmatchGroup(gacc.state,"G1");
assert("v4 unmatch group frees all legs",
  gun.ok&&gun.freed===3&&gun.state.entries.every(e=>!e.matchId&&!e.groupId));
assert("v4 group exact sum no tolerance refused",
  !acceptGroup(gst,"E1",["E2","E4"]).ok);
const gstSign=emptyState("2026-12-31");
gstSign.entries=[E4("E1","bank","2026-12-20","B1",5000),E4("E2","book","2026-12-20","K1",7000),
  E4("E3","book","2026-12-20","K2",-2000)];
assert("v4 group same sign required, netting refused",
  groupSuggestions(gstSign.entries,[],5).suggestions.length===0
  &&!acceptGroup(gstSign,"E1",["E2","E3"]).ok);
const gstWin=emptyState("2026-12-31");
gstWin.entries=[E4("E1","bank","2026-12-20","B1",10000),E4("E2","book","2026-12-21","K1",6000),
  E4("E3","book","2026-12-29","K2",4000)];
assert("v4 group leg outside date window not suggested",
  groupSuggestions(gstWin.entries,[],5).suggestions.length===0
  &&groupSuggestions(gstWin.entries,[],10).suggestions.length===1);
const gstAmb=emptyState("2026-12-31");
gstAmb.entries=[E4("E1","bank","2026-12-20","B1",10000),E4("E2","book","2026-12-21","K1",6000),
  E4("E3","book","2026-12-21","K2",4000),E4("E4","book","2026-12-21","K3",5000),
  E4("E5","book","2026-12-21","K4",5000)];
const gamb=groupSuggestions(gstAmb.entries,[],5);
assert("v4 ambiguous group refused with note, not suggested",
  gamb.suggestions.filter(x=>x.anchorRef==="B1").length===0
  &&gamb.ambiguous.length===1&&gamb.ambiguous[0].note.includes("تركيبتان"));
const gstMany=emptyState("2026-12-31");
gstMany.entries=[E4("E1","book","2026-12-20","K1",-9000),E4("E2","bank","2026-12-19","B1",-5000),
  E4("E3","bank","2026-12-21","B2",-4000)];
assert("v4 many-to-one group suggested",
  groupSuggestions(gstMany.entries,[],5).suggestions.some(x=>x.anchorRef==="K1"&&x.legCount===2));
assert("v4 group locked month respected",
  groupSuggestions(gst.entries,["2026-12"],5).suggestions.length===0
  &&!acceptGroup(Object.assign({},gst,{lockedMonths:["2026-12"]}),"E1",["E2","E3"]).ok
  &&!unmatchGroup(Object.assign({},gacc.state,{lockedMonths:["2026-12"]}),"G1").ok);
assert("v4 group only unmatched lines",
  groupSuggestions(gacc.state.entries,[],5).suggestions.length===0);
// statement proof + diagnosis
const proof4=statementProof(s);
assert("v4 statement proof SAMPLE zero credits debits",
  proof4.diff===0&&proof4.credits===118525&&proof4.debits===78900
  &&proof4.opening===147375&&proof4.hints.length===0);
const proofBad=JSON.parse(JSON.stringify(s));
proofBad.settings.statementOpening=146925;
const pb=statementProof(proofBad);
assert("v4 statement proof nonzero diagnosed equals line + div9",
  pb.diff===-450&&pb.hints.some(x=>x.code==="equals_line")
  &&pb.hints.some(x=>x.code==="divisible_by_9"));
assert("v4 diagnosis double book line",
  diagnoseDifference(900,[E4("E9","book","2026-12-01","K9",450)])
    .some(x=>x.code==="double_book_line"));
assert("v4 diagnosis zero diff no hints",
  diagnoseDifference(0,s.entries).length===0);
// stale >180 decision
const staleSt=emptyState("2026-12-31");
staleSt.entries=[E4("E1","book","2026-06-01","OLD-1",-4900),
  E4("E2","book","2026-12-20","NEW-1",-100)];
assert("v4 stale over 180 listed only",
  staleOutstanding(staleSt.entries,"2026-12-31").length===1
  &&staleOutstanding(staleSt.entries,"2026-12-31")[0].age>180);
const sdec=setStaleDecision(staleSt,"E1","reissue");
assert("v4 stale decision persisted no journal",
  sdec.ok&&sdec.state.entries[0].staleDecision==="reissue"
  &&sdec.state.entries.length===2&&!sdec.state.entries[0].matchId);
assert("v4 stale decision refused for young or unknown",
  !setStaleDecision(staleSt,"E2","reissue").ok
  &&!setStaleDecision(staleSt,"E1","bogus").ok);
// migration + backup v4 accepts v3, group backup round-trip
const v3state=JSON.parse(JSON.stringify(s));v3state.version=3;
delete v3state.settings.statementOpening;
v3state.entries.forEach(e=>{delete e.groupId;delete e.staleDecision;});
const mig4=migrateState(JSON.parse(JSON.stringify(v3state)));
assert("v4 migration from v3 preserves 26 + defaults",
  mig4.version===4&&mig4.entries.length===26
  &&mig4.settings.statementOpening===null
  &&mig4.entries.every(e=>e.groupId===""&&e.staleDecision===""));
assert("v4 backup version 4 accepts v3 backup",
  makeBackup(s).version===4
  &&restoreBackup({app:"bank-reconciliation-control",version:3,state:v3state}).entries.length===26);
const gstate=JSON.parse(JSON.stringify(gacc.state));
gstate.settings.statementBalance=10000;gstate.settings.bookBalance=9000;
gstate.settings.openingBank=0;gstate.settings.openingBook=0;
assert("v4 backup with group round-trips",
  restoreBackup(makeBackup(gstate)).entries.filter(e=>e.groupId==="G1").length===3);
const gSheets=exportSheets(gacc.state);
assert("v4 export group + statement proof sheets with legs",
  gSheets.some(x=>x.name==="Group Matching"&&x.rows.length===4)
  &&gSheets.some(x=>x.name==="Statement Proof"
    &&x.rows.some(r=>String(r[0]).includes("Proof difference"))));
assert("v4 SAMPLE totals unchanged after v4",
  compute(s.entries,s.settings).adjBank===186600
  &&compute(s.entries,s.settings).adjBook===186600
  &&compute(s.entries,s.settings).diff===0);
"""
if m and shutil.which("node"):
    with tempfile.TemporaryDirectory() as td:
        p = Path(td) / "t.js"
        p.write_text(m.group(1) + node_test, encoding="utf-8")
        out = subprocess.run(["node", str(p)], capture_output=True, text=True)
    for line in out.stdout.splitlines():
        if line.startswith("JSPASS"):
            check("JS: " + line[7:], True)
    for line in (out.stdout + out.stderr).splitlines():
        if line.startswith("JSFAIL"):
            check("JS: " + line[7:], False)
    check("node exited clean", out.returncode == 0, out.stderr[:400])
else:
    check("node available for JS tests", False, "node missing")

# ---------- workbook structure ----------
from openpyxl import load_workbook

xlsx = ROOT / "bank-reconciliation-control.xlsx"
check("workbook exists", xlsx.exists())
wb = load_workbook(xlsx)
expected = ["الرئيسية", "إعدادات وأرصدة", "كشف البنك", "دفتر النقدية",
            "المطابقة والتسوية", "عمر البنود والتنبيهات", "لوحة وفحوصات",
            "بنود غير مطابقة وتشخيص الفرق", "الاعتماد والمتابعة",
            "Group Matching", "Statement Proof", "الدليل"]
check("12 sheets exact names/order home first guide last",
      wb.sheetnames == expected, str(wb.sheetnames))
check("home links + back-to-home links",
      bool(wb["الرئيسية"]["A10"].hyperlink)
      and all(bool(wb[s]["A3"].hyperlink) for s in expected[1:]))
check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in expected))
check("A4 fit-to-page print setup", all(
    str(wb[s].page_setup.paperSize) == str(wb[s].PAPERSIZE_A4)
    and wb[s].sheet_properties.pageSetUpPr.fitToPage for s in expected))
formulas = [c.value for s in expected for row in wb[s].iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=")]
check("live SUMIFS formulas >= 20",
      sum("SUMIFS" in f for f in formulas) >= 20,
      str(sum("SUMIFS" in f for f in formulas)))
check("live COUNTIFS formulas >= 10",
      sum("COUNTIFS" in f for f in formulas) >= 10,
      str(sum("COUNTIFS" in f for f in formulas)))
check("no external links / macros in formulas",
      not any("[" in f or "http" in f for f in formulas))
bank = wb["كشف البنك"]
check("yellow input / blue formula fills",
      bank["A5"].fill.fgColor.rgb.endswith("FFF2A8")
      and bank["H5"].fill.fgColor.rgb.endswith("DCEEFF"))
check("spare rows carry formulas (row 44)",
      str(bank["H44"].value).startswith("=") and str(bank["K44"].value).startswith("="))
check("seed inputs present (13+13, amounts)",
      sum(1 for r in range(5, 45) if bank.cell(r, 1).value) == 13
      and sum(1 for r in range(5, 45) if wb["دفتر النقدية"].cell(r, 1).value) == 13)
check("data validations on type/method/review",
      len(bank.data_validations.dataValidation) >= 3)
check("review input col L + exception formula col M",
      bank["L5"].value == "تمت المراجعة"
      and str(bank["M5"].value).startswith("=")
      and "غير مطابق بالكشف" in str(bank["M5"].value)
      and "إيداع بالطريق" in str(wb["دفتر النقدية"]["M5"].value))
check("freeze panes + autofilter on ledgers",
      bank.freeze_panes == "A5" and bool(bank.auto_filter.ref))
setws = wb["إعدادات وأرصدة"]
check("settings seed balances + tolerance + statement opening",
      setws["B8"].value == 187000 and setws["B9"].value == 200475
      and setws["B6"].value == 147375 and setws["B10"].value == 500
      and setws["B11"].value == 147375)
check("v4 sheets English titles + stale decision column",
      "Group Matching" in str(wb["Group Matching"]["A1"].value)
      and "Statement Proof" in str(wb["Statement Proof"]["A1"].value)
      and bank["Q4"].value == "قرار البند فوق 180 يوما"
      and len(bank.data_validations.dataValidation) >= 4)
check("workbook date cells real dates dd/mm/yyyy",
      any(isinstance(c.value, datetime.date) and c.number_format == "dd/mm/yyyy"
          for ws in wb.worksheets for row in ws.iter_rows() for c in row)
      and not any(c.number_format == "yyyy-mm-dd"
                  for ws in wb.worksheets for row in ws.iter_rows() for c in row))
check("ledger owner/due/escalation columns",
      bank["N4"].value == "مسؤول المتابعة" and bank["P4"].value == "مستوى تصعيد المتابعة"
      and str(bank["P5"].value).startswith("="))

# ---------- LibreOffice recalculation ----------
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        env = dict(os.environ, HOME=td)
        r = subprocess.run([soffice, "--headless", "--convert-to", "xlsx",
                            "--outdir", td, str(xlsx)],
                           capture_output=True, text=True, timeout=180, env=env)
        conv = Path(td) / xlsx.name
        check("LibreOffice recalc conversion", r.returncode == 0 and conv.exists(),
              (r.stdout + r.stderr)[:300])
        if conv.exists():
            wb2 = load_workbook(conv, data_only=True)
            rec, dash, age = wb2["المطابقة والتسوية"], wb2["لوحة وفحوصات"], wb2["عمر البنود والتنبيهات"]
            check("LO adjusted bank = 186,600", approx(rec["B9"].value, 186600), str(rec["B9"].value))
            check("LO adjusted book = 186,600", approx(rec["B17"].value, 186600), str(rec["B17"].value))
            check("LO difference = 0.00", approx(rec["B18"].value, 0), str(rec["B18"].value))
            check("LO DIT 28,050 / outstanding -26,450",
                  approx(rec["B6"].value, 28050) and approx(rec["B7"].value, -26450))
            check("LO book adjustments -13,875", approx(rec["B25"].value, -13875))
            check("LO KPIs 26/16/10", dash["B4"].value == 26
                  and dash["B5"].value == 16 and dash["B6"].value == 10,
                  f"{dash['B4'].value}/{dash['B5'].value}/{dash['B6'].value}")
            check("LO match rate ~61.54%", approx(dash["B7"].value, 0.6154, 0.001),
                  str(dash["B7"].value))
            check("LO matched abs 179,000 / unmatched abs 72,925",
                  approx(dash["B8"].value, 179000) and approx(dash["B9"].value, 72925))
            check("LO aging totals 10 items / 72,925",
                  age["E10"].value == 10 and approx(age["H10"].value, 72925))
            check("LO aging 90+ bucket 1 / 4,900",
                  age["E9"].value == 1 and approx(age["H9"].value, 4900))
            checks_vals = [dash.cell(r, 2).value for r in range(18, 26)]
            check("LO 8 zero checks all 0.00",
                  all(approx(v, 0) for v in checks_vals), str(checks_vals))
            exc = wb2["بنود غير مطابقة وتشخيص الفرق"]
            check("LO exceptions total 10 / abs 72,925",
                  exc["B14"].value == 10 and approx(exc["C14"].value, 72925),
                  f"{exc['B14'].value}/{exc['C14'].value}")
            check("LO exception classes DIT 2/28050 outstanding 3/26450",
                  exc["B5"].value == 2 and approx(exc["C5"].value, 28050)
                  and exc["B6"].value == 3 and approx(exc["C6"].value, 26450))
            check("LO review counts pending6 reviewed16 followup4",
                  exc["B17"].value == 6 and exc["B18"].value == 16
                  and exc["B19"].value == 4,
                  f"{exc['B17'].value}/{exc['B18'].value}/{exc['B19'].value}")
            check("LO diagnostic diff zero", approx(exc["B21"].value, 0))
            home = wb2["الرئيسية"]
            check("LO home adjusted 186600 diff 0",
                  approx(home["B4"].value, 186600)
                  and approx(home["B5"].value, 186600)
                  and approx(home["B6"].value, 0))
            sign = wb2["الاعتماد والمتابعة"]
            check("LO sign-off ready + escalation counts",
                  sign["B9"].value == "جاهز للاعتماد"
                  and sign["B12"].value == 1 and sign["B14"].value == 2)
            setw = wb2["إعدادات وأرصدة"]
            check("LO period proof zero both sides",
                  approx(setw["B14"].value, 0) and approx(setw["B15"].value, 0))
            grp = wb2["Group Matching"]
            check("LO group sheet zero diffs + example zero",
                  approx(grp["D15"].value, 0) and grp["D16"].value == 0
                  and approx(grp["C23"].value, 0),
                  f"{grp['D15'].value}/{grp['D16'].value}/{grp['C23'].value}")
            prf = wb2["Statement Proof"]
            check("LO statement proof zero credits/debits",
                  approx(prf["B8"].value, 0) and approx(prf["B5"].value, 118525)
                  and approx(prf["B6"].value, 78900) and approx(prf["B9"].value, 0),
                  f"{prf['B8'].value}/{prf['B5'].value}/{prf['B6'].value}")
            check("LO stale over180 counts zero in SAMPLE",
                  prf["B20"].value == 0 and prf["B22"].value == 0)
            errors = [f"{s}!{c.coordinate}={c.value}" for s in wb2.sheetnames
                      for row in wb2[s].iter_rows() for c in row
                      if isinstance(c.value, str) and c.value.startswith("#")]
            check("LO no formula errors", not errors, "; ".join(errors[:5]))
else:
    check("LibreOffice available", False, "soffice not found")

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", "; ".join(FAILURES))
sys.exit(1 if FAIL else 0)

