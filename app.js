/* Cloudflare Pages PWA -> Cloudflare D1 API bridge */
(() => {
  const API_ENDPOINT = "/api/yht";
  function makeRunner(successHandler, failureHandler) {
    return new Proxy({}, {
      get(_target, prop) {
        if (prop === "withSuccessHandler") return (fn) => makeRunner(fn, failureHandler);
        if (prop === "withFailureHandler") return (fn) => makeRunner(successHandler, fn);
        return (...args) => {
          fetch(API_ENDPOINT, {
            method: "POST",
            credentials: "same-origin",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ action: String(prop), args })
          })
          .then(async (res) => {
            const text = await res.text();
            let data;
            try { data = JSON.parse(text); }
            catch (_) { throw new Error("API 응답을 읽지 못했습니다. (" + res.status + ")"); }
            if (!res.ok || !data.ok) throw new Error(data.error || ("API 오류 (" + res.status + ")"));
            return data.result;
          })
          .then((result) => { if (typeof successHandler === "function") successHandler(result); })
          .catch((err) => {
            if (typeof failureHandler === "function") failureHandler(err);
            else console.error(err);
          });
        };
      }
    });
  }
  window.google = window.google || {};
  window.google.script = window.google.script || {};
  window.google.script.run = makeRunner(null, null);
})();

// Excel export library is loaded when the user exports a workbook.

let DATA = { mt: [], gas: [] };
let IS_OWNER = false;
let CAN_SEE_PRICES = false;
let USER_ROLE = null;
let VIEWER_ENABLED = false;
let WORK_ORDER_DEFAULTS = { manager: "방현기 팀장", client: "예스히팅테크닉스", dept: "기술2팀", footerVersion: "Last update 2024-01-11 v.2" };
let currentWorkOrder = null;
let TODAY = "";
let ADMIN_PW = "";
let actionBusy = false;
try { localStorage.removeItem("yht_admin_pw"); localStorage.removeItem("yht_recent_snapshot_v2"); } catch (_) {}
const tabState = {
  mt: { filterMode: "all", search: "", month: "전체", year: "전체", pageSize:30, page:1 },
  gas: { filterMode: "all", search: "", month: "전체", year: "전체", pageSize:30, page:1 },
};
let selected = { mt: new Set(), gas: new Set() };
let currentTab = "mt";
const settlementCart = new Map();
let settlementReport = [], settlementBusy = false;
let settlementPanelOpen = false;
function toggleSettlementPanel(){settlementPanelOpen=!settlementPanelOpen;document.querySelectorAll(".settlement-panel").forEach(p=>{p.classList.toggle("is-open",settlementPanelOpen);const b=p.querySelector(".settlement-toggle");if(b){b.setAttribute("aria-expanded",String(settlementPanelOpen));b.querySelector(".settlement-chevron").textContent=settlementPanelOpen?"접기 ▾":"상세 ▴";}});}
function settlementId(key, rowIndex) { return key + ':' + rowIndex; }
function cartEligible(r) {
  return r.status === '완료' && r.billing !== '완료' && r.qty !== '' && r.price !== '' && r.amount !== '' && Number(r.qty) > 0 && Number.isFinite(Number(r.price)) && Number(r.price) >= 0 && Number(r.amount) === Number(r.qty) * Number(r.price);
}
function refreshSettlementViews() { renderTab('mt'); renderTab('gas'); }
function addToSettlement(key, rowIndex) {
  if (!IS_OWNER || settlementBusy) return;
  const row = DATA[key].find(r => r.rowIndex === rowIndex);
  if (!row || !cartEligible(row)) return showToast('납품완료·미정산 상태와 수량·단가·금액을 확인해 주세요');
  const checks = settlementReport.filter(x => x.matchedRows?.some(m=>m.key===key&&m.row.rowIndex===rowIndex) || (!x.matchedRows&&x.key===key&&x.row&&x.row.rowIndex===rowIndex));
  if (checks.some(x => x.errors.length)) return showToast('업체 리스트 오류 건은 정산함에 담을 수 없습니다');
  const group=checks.find(x=>x.quantityGroup&&x.matchedRows?.length);
  if(group){
    group.matchedRows.forEach(m=>settlementCart.set(settlementId(m.key,m.row.rowIndex),{key:m.key,rowIndex:m.row.rowIndex,row:m.row,snapshot:JSON.stringify(m.row)}));
    refreshSettlementViews();return;
  }
  settlementCart.set(settlementId(key, rowIndex), {key, rowIndex, row: {...row}, snapshot: JSON.stringify(row), ...(checks[0] ? {entry: checks[0].manualSnapshotMatch?undefined:checks[0].entry, snapshot: checks[0].manualSnapshotMatch?JSON.stringify(row):checks[0].snapshot} : {})});
  refreshSettlementViews();
}
function removeFromSettlement(id) {
 if(settlementBusy)return;
 const group=settlementReport.find(x=>!x.errors.length&&x.quantityGroup&&x.matchedRows?.some(m=>settlementId(m.key,m.row.rowIndex)===id));
 if(group)group.matchedRows.forEach(m=>settlementCart.delete(settlementId(m.key,m.row.rowIndex)));
 else settlementCart.delete(id);
 refreshSettlementViews();
}
function clearSettlement() { if (!settlementBusy) { settlementCart.clear(); refreshSettlementViews(); } }
function resetSettlementReport() { if (!settlementBusy) { settlementReport = []; settlementExport=null; settlementCart.clear(); refreshSettlementViews(); } }
function settlementPanelHtml() {
  if (!IS_OWNER) return '';
  const items = [...settlementCart.entries()];
  const sum = items.reduce((n, [, x]) => n + Number(x.row.amount), 0);
  const errors = settlementReport.filter(x => x.errors.length);
  return `<aside class="settlement-panel ${settlementPanelOpen?'is-open':''}" aria-label="이번 정산"><button type="button" class="settlement-toggle" aria-expanded="${settlementPanelOpen}" onclick="toggleSettlementPanel()"><span>이번 정산 ${items.length}건 · ${won(sum)}</span><span class="settlement-chevron">${settlementPanelOpen?'접기 ▾':'상세 ▴'}</span></button><div class="settlement-content"><header class="settle-heading"><h2>이번 정산</h2><span class="settle-count">${items.length}건</span></header><div class="settlement-items">${items.map(([id,x]) => `<div class="settlement-item"><div class="settle-item-head"><b>${esc(x.row.id)}</b><button class="settle-remove" aria-label="${esc(x.row.id)} 빼기" ${settlementBusy?'disabled':''} onclick="removeFromSettlement('${id}')">×</button></div><p class="settle-item-name">${esc(x.row.item)}</p><div class="settle-item-foot"><span>${esc(x.row.qty)}개</span><b>${won(x.row.amount)}</b></div></div>`).join('') || '<div class="settle-empty">선택된 수주가 없습니다<small>목록에서 수주를 선택해 담아주세요</small></div>'}</div><div class="settle-total"><span>합계</span><strong>${won(sum)}</strong></div><div class="settle-actions"><button class="btn-primary settle-confirm" ${!items.length||settlementBusy?'disabled':''} onclick="finalizeSettlement()">${settlementBusy?'처리 중…':'정산 확정하기'}<span aria-hidden="true">→</span></button><button class="settle-clear" ${settlementBusy||!items.length?'disabled':''} onclick="clearSettlement()">선택 비우기</button></div>${settlementReport.length ? `<details class="settlement-report" ${errors.length?'open':''}><summary>업체 대조 ${settlementReport.length}건 · 정상 ${settlementReport.length-errors.length}건 · 오류 ${errors.length}건</summary>${settlementReport.map(x=>`<div class="settlement-item ${x.errors.length?'settlement-error':''}"><b>${esc(x.entry.id)}</b> ${esc(x.entry.item)}<div>${esc(x.errors.join(' / ') || (x.quantityGroup?`정상 · 업체 ${x.quantityGroup.vendorRows}행 합계 ${x.quantityGroup.vendorQty}개 ↔ 장부 ${x.matchedRows.length}행`:'정상'))}</div><div>업체 ${esc(x.entry.qty)}개 × ${esc(x.entry.price)}원${x.row ? `<br>YHT ${x.quantityGroup?'묶음 합계 ':''}${esc(x.row.qty)}개 × ${esc(x.row.price)}원` : ''}</div><small>${esc(x.entry.source)}</small></div>`).join('')}<button type="button" onclick="downloadSettlementResults()" ${settlementBusy||!settlementExport?'disabled':''}>↓ 대조결과 엑셀 다운로드</button><button onclick="resetSettlementReport()" ${settlementBusy?'disabled':''}>대조 종료 / 임시 선택 비우기</button></details>`:''}</div></aside>`;
}
function finalizeSettlement() {
  if (settlementBusy || !IS_OWNER || !settlementCart.size) return;
  const items = [...settlementCart.values()];
  const sum = items.reduce((n,x) => n + Number(x.row.amount),0);
  if (!confirm(`${items.length}건 / ${won(sum)}을 정산 처리하시겠습니까?`)) return;
  settlementBusy = true; refreshSettlementViews();
  google.script.run.withSuccessHandler(res => {
    DATA.mt = res.mt; DATA.gas = res.gas; settlementCart.clear(); settlementReport = []; settlementBusy = false;
    selected.mt.clear(); selected.gas.clear(); renderStats(); refreshSettlementViews(); renderMonthly();
    showToast(`${items.length}건 정산완료 처리했습니다`);
  }).withFailureHandler(e => { settlementBusy = false; refreshSettlementViews(); showToast('오류: '+e.message); }).commitSettlement(items.map(({key,rowIndex,snapshot,entry})=>({key,rowIndex,snapshot,entry})), false, ADMIN_PW);
}
function cancelSettlement(key) {
  if (settlementBusy || !IS_OWNER) return;
  const rows = DATA[key].filter(r => selected[key].has(r.rowIndex));
  if (!rows.length || rows.some(r => r.billing !== '완료')) return showToast('정산완료 건만 선택해 주세요');
  if (!confirm(`${rows.length}건 / ${won(rows.reduce((s,r)=>s+Number(r.amount||0),0))}의 정산을 취소하고 미정산으로 되돌릴까요?`)) return;
  settlementBusy = true; refreshSettlementViews();
  google.script.run.withSuccessHandler(res => {
    DATA.mt=res.mt; DATA.gas=res.gas; selected[key].clear(); settlementBusy=false; settlementCart.clear(); settlementReport=[];
    renderStats(); refreshSettlementViews(); renderMonthly(); showToast(`${rows.length}건 정산을 취소했습니다`);
  }).withFailureHandler(e=>{settlementBusy=false;refreshSettlementViews();showToast('오류: '+e.message);}).commitSettlement(rows.map(row=>({key,rowIndex:row.rowIndex,snapshot:JSON.stringify(row)})),true,ADMIN_PW);
}
let settlementExport = null;
const settlementCellText = cell => cell ? (cell.w ?? cell.v ?? "") : "";
function settlementAnnotation(result) {
  const errors=Array.isArray(result.errors)?result.errors:[];
  const verdict=errors.length?"불일치: "+errors.join(" / "):"일치";
  const actual=result.row;
  return verdict+(result.quantityGroup?` | 업체 ${result.quantityGroup.vendorRows}행 합계 ${result.quantityGroup.vendorQty}개`:"")+(actual?` | YHT ${result.quantityGroup?"묶음 합계":"수량"} ${actual.qty??""} · 단가 ${actual.price??""}`:"");
}
function buildSettlementExport(state,results) {
  const workbook=XLSX.read(state.bytes.slice(0),{type:"array",cellStyles:true});
  const locations=new Map(state.locations.map(loc=>[loc.source,loc]));
  const used=new Set(), notes=new Map();
  results.forEach(result=>{
    const source=result.entry?.source,loc=locations.get(source);
    if(!loc||used.has(source))throw new Error("대조 결과와 원본 엑셀 행을 연결하지 못했습니다. 다시 대조해 주세요.");
    used.add(source);
    const group=loc.sheetName+":"+loc.headerRow;
    if(!notes.has(group)){
      const sheet=workbook.Sheets[loc.sheetName];
      const range=XLSX.utils.decode_range(sheet["!ref"]||"A1");
      let column=loc.noteColumn;
      if(column<0){
        // Append after the entire used range to preserve original columns and notes.
        column=range.e.c+1;
        notes.set(group,{column,added:true});
        XLSX.utils.sheet_add_aoa(sheet,[["대조 비고"]],{origin:{r:loc.headerRow,c:column}});
        sheet["!cols"]=sheet["!cols"]||[];sheet["!cols"][column]={wch:60};
      }else notes.set(group,{column,added:false});
    }
    const {column,added}=notes.get(group),sheet=workbook.Sheets[loc.sheetName];
    const address=XLSX.utils.encode_cell({r:loc.row,c:column});
    const before=added?"":settlementCellText(sheet[address]);
    if(sheet[address]?.f)throw new Error("비고란에 수식이 있어 덮어쓸 수 없습니다. 원본 비고를 별도 열로 옮긴 뒤 다시 대조해 주세요.");
    const text=(before!==""?String(before)+"\n":"")+settlementAnnotation(result);
    XLSX.utils.sheet_add_aoa(sheet,[[text]],{origin:{r:loc.row,c:column}});
  });
  if(used.size!==state.locations.length)throw new Error("일부 행의 대조 결과가 없습니다. 다시 대조해 주세요.");
  const errors=results.filter(x=>x.errors?.length).length;
  const sheet=XLSX.utils.aoa_to_sheet([["업체 대조 건수",results.length],["일치",results.length-errors],["불일치",errors],[],["원본 위치","관리번호","품목","대조 결과","업체 수량","업체 단가","YHT 수량","YHT 단가"],
    ...results.map(x=>[x.entry.source,x.entry.id,x.entry.item,settlementAnnotation(x),x.entry.qty,x.entry.price,x.row?.qty??"",x.row?.price??""])]);
  sheet["!cols"]=[{wch:24},{wch:20},{wch:45},{wch:70},...Array.from({length:4},()=>({wch:16}))];
  let title="YHT 대조결과",n=2;while(workbook.SheetNames.includes(title))title="YHT 대조결과 "+n++;
  XLSX.utils.book_append_sheet(workbook,sheet,title);
  return workbook;
}
function downloadSettlementResults() {
  if(!IS_OWNER||settlementBusy||!settlementExport||!settlementReport.length)return;
  try{
    const workbook=buildSettlementExport(settlementExport,settlementReport);
    const name=settlementExport.name.replace(/\.(xlsx|xls)$/i,"");
    XLSX.writeFile(workbook,name+"_대조결과.xlsx");
    showToast("원본 행에 일치·불일치와 사유를 기록한 엑셀을 저장했습니다");
  }catch(e){showToast(e.message||"대조 결과 저장에 실패했습니다");}
}
function parseSettlementWorkbook(workbook, locations = null) {
  const aliases = {id:['관리번호','의뢰번호','의뢰no','의뢰번호no','as번호'], item:['품목','품목명','작업내용','조치내용','제품명','자재명','내용'],qty:['수량','정산수량'],price:['단가','정산단가','공급단가','자재비단가']};
  const normalize = v => String(v||'').normalize('NFKC').toLowerCase().replace(/[\s._\-()/]/g,'');
  const entries=[];
  workbook.SheetNames.forEach(name=>{
    const rows=XLSX.utils.sheet_to_json(workbook.Sheets[name],{header:1,defval:'',raw:true,blankrows:true,range:0});
    let columns=null,headerRow=-1,noteColumn=-1,ownerColumn=-1;
    rows.forEach((cells,index)=>{
      const found={};
      Object.keys(aliases).forEach(k=>{found[k]=cells.findIndex(v=>aliases[k].includes(normalize(v)));});
      if(Object.values(found).every(i=>i>=0)){columns=found;headerRow=index;ownerColumn=cells.findIndex(v=>['담당자','현장담당자','현장담당자이름','의뢰담당자','의뢰담당자이름','담당자명','이름'].includes(normalize(v)));noteColumn=cells.findIndex(v=>['비고','비고란','대조비고'].includes(normalize(v)));return;}
      if(!columns || !cells.some(v=>v!==''))return;
      const entry={source:name+' '+(index+1)+'행'};
      Object.keys(aliases).forEach(k=>entry[k]=cells[columns[k]]??'');
      if(ownerColumn>=0)entry.owner=cells[ownerColumn]??'';
      // 표 사이 제목·합계·서명은 정산 항목이 아니다. 수량/단가가 있는 미등록 행은 대조 오류로 남긴다.
      if(!entry.id && entry.qty === '' && entry.price === '')return;
      if(!entry.id && !entry.item)return;
      if(!entry.id && /합계|총계|소계/.test(String(entry.item)))return;
      entries.push(entry);
      if(locations)locations.push({source:entry.source,sheetName:name,row:index,headerRow,noteColumn});
    });
  });
  if(!entries.length)throw new Error('관리번호(의뢰 NO)·품목·수량·단가 헤더가 있는 표를 찾지 못했습니다. 헤더를 확인해 주세요.');
  if(entries.length>5000)throw new Error('한 번에 5000건 이하의 리스트를 올려 주세요.');
  return entries;
}
function settlementItemAlias(value) {
  const name=String(value||"").normalize("NFKC").replace(/\s+/g,"").toLowerCase();
  return /^shaft교체작업(?:\(구형가이드\))?$/.test(name)?"shaft교체작업":null;
}
function settlementCompareText(value){
 return String(value??"").normalize("NFKC").toLowerCase().replace(/\s+/g,"").trim();
}
function settlementCompareNumber(value){
 if(value===""||value==null)return NaN;
 return Number(String(value).replace(/[,\s₩원]/g,""));
}
function settlementCandidates(entry){
 const id=settlementCompareText(entry.id);
 const item=settlementItemAlias(entry.item)||settlementCompareText(entry.item);
 return ["mt","gas"].flatMap(key=>DATA[key].filter(row=>
   settlementCompareText(row.id)===id &&
   (settlementItemAlias(row.item)||settlementCompareText(row.item))===item
 ).map(row=>({key,row})));
}
function gasSettlementCandidates(entry){
 const owner=settlementCompareText(entry.owner),id=settlementCompareText(entry.id);
 if(!owner||!id)return [];
 return DATA.gas.filter(row=>
   settlementCompareText(row.id)===id && settlementCompareText(row.owner)===owner &&
   Number(row.qty)===settlementCompareNumber(entry.qty) &&
   Number(row.price)===settlementCompareNumber(entry.price) && cartEligible(row)
 ).map(row=>({key:"gas",row}));
}
function prepareSettlementAliases(entries) {
 return {requests:entries.map(entry=>{
   const gas=gasSettlementCandidates(entry);
   const hasMaintenance=DATA.mt.some(row=>settlementCompareText(row.id)===settlementCompareText(entry.id));
   const candidates=gas.length===1&&!hasMaintenance?gas:settlementCandidates(entry);
   return candidates.length===1?{...entry,item:candidates[0].row.item}:entry;
 })};
}
function resolveGasSettlementRows(results,entries){
 const originals=new Map(entries.map(entry=>[entry.source,entry]));
 const used=new Set(results.filter(x=>!x.errors?.length&&x.row).map(x=>settlementId(x.key,x.row.rowIndex)));
 return results.map(result=>{
  const entry=originals.get(result.entry?.source);
  if(!entry||!settlementCompareText(entry.owner))return result;
  const candidates=gasSettlementCandidates(entry);
  if(candidates.length!==1||DATA.mt.some(row=>settlementCompareText(row.id)===settlementCompareText(entry.id)))return result;
  const {key,row}=candidates[0],id=settlementId(key,row.rowIndex);
  if(!result.errors?.length)return result;
  const identityOnly=result.errors.every(error=>/동일 관리번호.*품목 중복|품목.*(불일치|찾|없|미등록)|일치.*(품목|수주).*(없|찾)/.test(error));
  if(!identityOnly||used.has(id))return result;
  used.add(id);
  return {...result,key,row,snapshot:JSON.stringify(row),errors:[],manualSnapshotMatch:true};
 });
}
function resolveSettlementDuplicates(results){
 const used=new Set(results.filter(x=>!x.errors?.length&&x.row).map(x=>settlementId(x.key,x.row.rowIndex)));
 return results.map(result=>{
   const errors=result.errors||[];
   const duplicateOnly=errors.length&&errors.every(error=>/^동일 관리번호.*품목 중복.*수동 확인/.test(error));
   if(!duplicateOnly)return result;
   const entry=result.entry;
   const candidates=settlementCandidates(entry).filter(({key,row})=>
     !used.has(settlementId(key,row.rowIndex)) && cartEligible(row) &&
     (key!=="gas" || !settlementCompareText(entry.owner) || settlementCompareText(row.owner)===settlementCompareText(entry.owner)) &&
     Number(row.qty)===settlementCompareNumber(entry.qty) &&
     Number(row.price)===settlementCompareNumber(entry.price)
   ).sort((a,b)=>String(a.row.doneDate||"").localeCompare(String(b.row.doneDate||""))||a.key.localeCompare(b.key)||a.row.rowIndex-b.row.rowIndex);
   if(!candidates.length)return result;
   const {key,row}=candidates[0];
   used.add(settlementId(key,row.rowIndex));
   // Equivalent item rows are allocated once, oldest delivery first.
   // Server snapshot validation still applies when the user confirms settlement.
   return {...result,key,row,snapshot:JSON.stringify(row),errors:[],manualSnapshotMatch:true};
 });
}
function resolveSettlementGroups(results,entries){
 const originals=new Map(entries.map(e=>[e.source,e])),groups=new Map(),used=new Set();
 const output=results.map(result=>({...result,entry:originals.get(result.entry?.source)||result.entry}));
 output.forEach((result,index)=>{
  const entry=result.entry;
  if(!entry)return;
  const price=settlementCompareNumber(entry.price),qty=settlementCompareNumber(entry.qty);
  if(!Number.isFinite(price)||!Number.isFinite(qty)||qty<=0)return;
  let candidates=settlementCandidates(entry);
  const owner=settlementCompareText(entry.owner);
  if(owner&&!DATA.mt.some(r=>settlementCompareText(r.id)===settlementCompareText(entry.id))){
   candidates=DATA.gas.filter(r=>settlementCompareText(r.id)===settlementCompareText(entry.id)&&settlementCompareText(r.owner)===owner).map(row=>({key:"gas",row}));
  }
  candidates=candidates.filter(({key,row})=>cartEligible(row)&&Number(row.price)===price&&
   (key!=="gas"||!owner||settlementCompareText(row.owner)===owner))
   .sort((a,b)=>String(a.row.doneDate||"").localeCompare(String(b.row.doneDate||""))||a.key.localeCompare(b.key)||a.row.rowIndex-b.row.rowIndex);
  if(!candidates.length){
   if(result.row&&!result.errors?.length)output[index]={...result,errors:["정산 가능한 미정산 수량이 없습니다."],matchedRows:[]};
   return;
  }
  // Vendor rows sharing the same eligible ledger pool must be checked together.
  const groupId=JSON.stringify(candidates.map(({key,row})=>settlementId(key,row.rowIndex)).sort());
  if(!groups.has(groupId))groups.set(groupId,{candidates,indexes:[],price});
  groups.get(groupId).indexes.push(index);
 });
 groups.forEach(({candidates:all,indexes,price},groupId)=>{
  const candidates=all.filter(({key,row})=>!used.has(settlementId(key,row.rowIndex)));
  const scale=1000000;
  const goal=indexes.reduce((n,i)=>n+Math.round(settlementCompareNumber(output[i].entry.qty)*scale),0);
  const target=goal/scale,total=candidates.reduce((n,x)=>n+Number(x.row.qty),0);
  const paths=new Map([[0,[]]]);
  for(let i=0;i<candidates.length&&!paths.has(goal);i++){
   const qty=Math.round(Number(candidates[i].row.qty)*scale);
   for(const [sum,path] of [...paths]){
    const next=sum+qty;
    if(next<=goal&&!paths.has(next))paths.set(next,[...path,i]);
   }
   if(paths.size>100000)break;
  }
  const path=paths.get(goal);
  const matchedRows=path?path.map(i=>candidates[i]):[];
  if(path)matchedRows.forEach(({key,row})=>used.add(settlementId(key,row.rowIndex)));
  const base=(matchedRows[0]||candidates[0]||all[0]);
  const errors=path?[]:[`수량 불일치: 업체 합계 ${target}개 / YHT 미정산 ${total}개${target>total?` (업체 ${Number((target-total).toFixed(6))}개 초과)`:" (장부 행의 수량 조합과 맞지 않습니다)"}`];
  indexes.forEach(i=>{
   output[i]={...output[i],key:base.key,row:{...base.row,qty:path?target:total,amount:(path?target:total)*price},
    matchedRows,errors,manualSnapshotMatch:true,quantityGroup:{id:groupId,vendorQty:target,vendorRows:indexes.length}};
  });
 });
 return output;
}
async function uploadSettlement(file) {
  if(settlementBusy || !IS_OWNER)return;
  if(settlementCart.size && !confirm('새 리스트를 대조하면 기존 임시 선택을 비웁니다. 계속할까요?'))return;
  settlementBusy=true;refreshSettlementViews();showToast('정산리스트 대조 중…');
  try {
    if(file.size>15*1024*1024)throw new Error('15MB 이하의 엑셀 파일을 올려 주세요.');
    await ensureXlsx();
    const bytes=await file.arrayBuffer(),locations=[];
    const entries=parseSettlementWorkbook(XLSX.read(bytes,{type:'array'}),locations);
    const aliases=prepareSettlementAliases(entries);
    google.script.run.withSuccessHandler(results=>{
      results=resolveSettlementGroups(results,entries);
      settlementExport={bytes,name:file.name,locations};
      settlementReport=results;settlementCart.clear();settlementBusy=false;
      results.filter(x=>!x.errors.length).forEach(x=>{
        (x.matchedRows||[{key:x.key,row:x.row}]).forEach(({key,row})=>settlementCart.set(settlementId(key,row.rowIndex),{key,rowIndex:row.rowIndex,row,snapshot:JSON.stringify(row),entry:x.manualSnapshotMatch?undefined:x.entry}));
      });
      switchTab(results.find(x=>x.key)?.key || 'mt');refreshSettlementViews();
      showToast(`정상 ${settlementCart.size}건을 임시 담았습니다. 오류 건은 정산에서 제외됩니다.`);
    }).withFailureHandler(e=>{settlementBusy=false;refreshSettlementViews();showToast('오류: '+e.message);}).previewSettlement(aliases.requests,ADMIN_PW);
  }catch(e){settlementBusy=false;refreshSettlementViews();showToast('오류: '+e.message);}
}


const THEME_KEY = "yht_theme";
function setTheme(theme) {
  const chosen = ["pink", "butter", "ink"].includes(theme) ? theme : "default";
  document.body.classList.toggle("theme-pink", chosen === "pink");
  document.body.classList.toggle("theme-butter", chosen === "butter");
  document.body.classList.toggle("theme-ink", chosen === "ink");
  document.querySelector('meta[name="theme-color"]').content = chosen === "pink" ? "#FFF7FB" : chosen === "butter" ? "#F7F4EC" : chosen === "ink" ? "#263240" : "#3E6E8E";
  document.querySelectorAll(".theme-option").forEach(button => button.setAttribute("aria-pressed", String(button.dataset.theme === chosen)));
  localStorage.setItem(THEME_KEY, chosen);
}
function openSettings() { document.getElementById("settingsModal").classList.add("open"); }
function closeSettings() { document.getElementById("settingsModal").classList.remove("open"); }
setTheme(localStorage.getItem(THEME_KEY));

function esc(s) {
  if (s === null || s === undefined) return "";
  return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;").replace(/'/g,"&#39;");
}
function won(n) {
  if (n === null || n === undefined || n === "" || isNaN(n)) return "—";
  return Number(n).toLocaleString("ko-KR") + "원";
}
function daysSince(dateStr) {
  if (!dateStr) return null;
  const d = new Date(dateStr), t = new Date(TODAY);
  return Math.floor((t - d) / (1000*60*60*24));
}
function isOverdue(r) {
  if (r.status !== "완료" || r.billing === "완료" || !r.doneDate) return false;
  const d = daysSince(r.doneDate);
  return d !== null && d >= 30;
}
function isPending(r) {
  return r.status === "완료" && r.billing !== "완료" && !isOverdue(r);
}
function orderListDate(key,r) {
  return String((tabState[key].filterMode==="done"?r.doneDate:r.orderDate)||"");
}
function orderMonthKey(r,key) {
  const d=orderListDate(key,r);
  return /^\d{4}-\d{2}-\d{2}$/.test(d)?d.slice(0,7):"미정";
}
function compareOrderDates(key,a,b){
  const ma=orderMonthKey(a,key),mb=orderMonthKey(b,key);
  if(ma==="미정"||mb==="미정")return ma===mb?0:ma==="미정"?1:-1;
  return orderListDate(key,b).localeCompare(orderListDate(key,a));
}
function monthLabel(k) {
  return k === "미정" ? "날짜 미정" : `${k.slice(0,4)}년 ${parseInt(k.slice(5,7),10)}월`;
}
function showToast(msg, linkUrl) {
  const t = document.getElementById("toast");
  const linkHtml = linkUrl ? ` <a href="${linkUrl}" target="_blank" style="color:#FBEADA;text-decoration:underline;font-weight:700">거래명세서 열기</a>` : "";
  t.innerHTML = "📦 " + esc(msg) + linkHtml;
  t.style.display = "block";
  clearTimeout(window._tt);
  window._tt = setTimeout(() => t.style.display = "none", linkUrl ? 15000 : 6000);
}

let xlsxLoadPromise = null;
function ensureXlsx() {
  if (window.XLSX && window.XLSX.utils) return Promise.resolve();
  if (!xlsxLoadPromise) {
    xlsxLoadPromise = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = "./xlsx.min.js";
      script.onload = () => window.XLSX && window.XLSX.utils ? resolve() : reject(new Error("엑셀 기능을 초기화하지 못했습니다"));
      script.onerror = () => reject(new Error("엑셀 기능을 불러오지 못했습니다"));
      document.head.appendChild(script);
    }).catch((err) => { xlsxLoadPromise = null; throw err; });
  }
  return xlsxLoadPromise;
}

const SELECTED_EXCEL_HEADERS = ["관리번호","VUD","라인","공정","설비호기","제품 S/N","품목","수량","단가","금액","수주일","납품예정일","납품완료일","상태","현장담당자","청구여부","비고"];
const VIEWER_EXCEL_HEADERS = ["관리번호","VUD","라인","공정","설비호기","제품 S/N","품목","수량","수주일","납품예정일","납품완료일","상태","현장담당자","비고"];
function orderExcelRows(rows) {
  if (!CAN_SEE_PRICES) {
    return rows.map(r=>[r.id,r.vud,r.line,r.process,r.eqp,r.sn,r.item,r.qty,r.orderDate,r.dueDate,r.doneDate,r.status,r.owner,r.note]);
  }
  return rows.map(r=>[r.id,r.vud,r.line,r.process,r.eqp,r.sn,r.item,r.qty,r.price,r.amount,r.orderDate,r.dueDate,r.doneDate,r.status,r.owner,r.billing,r.note]);
}
async function saveOrdersExcel(key) {
  const chosen = IS_OWNER && selected[key].size > 0;
  const rows = chosen ? DATA[key].filter(r=>selected[key].has(r.rowIndex)) : filteredOrders(key);
  const cells=orderExcelRows(rows);
  if (!cells.length) return showToast("내보낼 데이터가 없어요");
  try {
    await ensureXlsx();
    const headers = CAN_SEE_PRICES ? SELECTED_EXCEL_HEADERS : VIEWER_EXCEL_HEADERS;
    const ws=XLSX.utils.aoa_to_sheet([headers,...cells]);
    ws["!cols"]=headers.map(()=>({wch:14}));
    const wb=XLSX.utils.book_new(), label=chosen?"선택수주":"수주목록";
    XLSX.utils.book_append_sheet(wb,ws,label);
    XLSX.writeFile(wb,`YHT_${key==="mt"?"유지보수":"국소배기"}_${label}${cells.length}건_${TODAY||""}.xlsx`);
    showToast(`${label} ${cells.length}건을 엑셀로 저장했습니다`);
  } catch(e){showToast(e.message||"엑셀 저장에 실패했습니다");}
}

function showLoginGate(message = "") {
  DATA = { mt: [], gas: [] };
  IS_OWNER = false;
  CAN_SEE_PRICES = false;
  USER_ROLE = null;
  PRICE_ITEMS = null;
  priceItemsLoadedAt = 0;
  selected.mt.clear(); selected.gas.clear();
  settlementCart.clear(); settlementReport = [];
  document.getElementById("appMain").hidden = true;
  document.getElementById("loginGate").hidden = false;
  const errEl = document.getElementById("loginError");
  if (errEl) errEl.textContent = message || "";
  const input = document.getElementById("loginPassword");
  if (input) { input.value = ""; setTimeout(() => input.focus(), 20); }
}

function hideLoginGate() {
  document.getElementById("loginGate").hidden = true;
  document.getElementById("appMain").hidden = false;
}

function updateSettingsAdminUI() {
  const sec = document.getElementById("adminSettingsSection");
  if (sec) sec.hidden = !IS_OWNER;
  const badge = document.getElementById("viewerPwBadge");
  if (badge) {
    badge.textContent = VIEWER_ENABLED ? "활성화됨" : "미설정";
    badge.className = "paste-badge " + (VIEWER_ENABLED ? "ok" : "info");
  }
}

function loadData() {
  google.script.run.withSuccessHandler((res) => {
    TODAY = res.todayStr || TODAY;
    if (!res.authenticated) {
      showLoginGate("");
      return;
    }
    DATA.mt = res.mt || []; DATA.gas = res.gas || [];
    selected.mt.clear(); selected.gas.clear();
    USER_ROLE = res.role || null;
    IS_OWNER = Boolean(res.isOwner);
    CAN_SEE_PRICES = Boolean(res.canSeePrices);
    VIEWER_ENABLED = Boolean(res.viewerEnabled);
    if (res.workOrderSettings) WORK_ORDER_DEFAULTS = { ...WORK_ORDER_DEFAULTS, ...res.workOrderSettings };
    hideLoginGate();
    updateRoleBadge();
    updateSettingsAdminUI();
    renderStats();
    const safeTab = (!CAN_SEE_PRICES && (currentTab === "monthly" || currentTab === "prices")) ? "mt" : (currentTab || "mt");
    switchTab(safeTab);
    if (IS_OWNER) fetchPriceItems().catch(() => {});
  }).withFailureHandler((e) => {
    showLoginGate("서버 연결 실패: " + e.message);
  }).getAllData("");
}

function updateRoleBadge() {
  const badge = document.getElementById("roleBadge");
  badge.textContent = IS_OWNER ? "✏️ 관리자 · 로그아웃" : "🏭 생산팀 조회 · 로그아웃";
  badge.className = "badge-role " + (IS_OWNER ? "badge-owner" : "badge-viewer");
  badge.style.cursor = "pointer";
  badge.onclick = doLogout;
  document.getElementById("importSettlementBtn").style.display = IS_OWNER ? "inline-flex" : "none";
  document.querySelectorAll('.nav-btn[data-tab="monthly"], .nav-btn[data-tab="prices"]').forEach(btn => {
    btn.hidden = !CAN_SEE_PRICES;
  });
}

function doLogout() {
  if (!confirm("로그아웃할까요?")) return;
  closeSettings();
  google.script.run.withSuccessHandler(() => {
    showLoginGate("");
    showToast("로그아웃했습니다");
  }).withFailureHandler((e) => {
    showLoginGate("");
    showToast("로그아웃 오류: " + e.message);
  }).logout();
}

function saveViewerPasswordSetting() {
  if (!IS_OWNER) return;
  const input = document.getElementById("viewerPwInput");
  const pw = input.value.trim();
  if (pw.length < 4) return showToast("생산팀 조회 비밀번호는 4자 이상으로 입력해 주세요");
  const btn = document.getElementById("saveViewerPwBtn");
  btn.disabled = true;
  google.script.run.withSuccessHandler((res) => {
    btn.disabled = false;
    input.value = "";
    VIEWER_ENABLED = Boolean(res.viewerEnabled);
    updateSettingsAdminUI();
    showToast("생산팀 조회 비밀번호를 저장했습니다 (기존 생산팀 세션은 재로그인 필요)");
  }).withFailureHandler((e) => {
    btn.disabled = false;
    showToast("오류: " + e.message);
  }).setViewerPassword(pw, "");
}

function disableViewerPasswordSetting() {
  if (!IS_OWNER) return;
  if (!confirm("생산팀 조회 비밀번호를 해제할까요? 해제하면 생산팀 계정은 로그인할 수 없습니다.")) return;
  const btn = document.getElementById("disableViewerPwBtn");
  btn.disabled = true;
  google.script.run.withSuccessHandler((res) => {
    btn.disabled = false;
    VIEWER_ENABLED = Boolean(res.viewerEnabled);
    updateSettingsAdminUI();
    showToast("생산팀 조회 로그인을 해제했습니다");
  }).withFailureHandler((e) => {
    btn.disabled = false;
    showToast("오류: " + e.message);
  }).setViewerPassword("", "");
}

async function downloadFullBackup(format) {
  if (!IS_OWNER || actionBusy) return;
  actionBusy = true;
  const btn = document.getElementById(format === "xlsx" ? "backupXlsxBtn" : "backupJsonBtn");
  if (btn) btn.disabled = true;
  try {
    const data = await new Promise((resolve, reject) => {
      google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).exportFullBackup("");
    });
    if (format === "json") {
      const blob = new Blob([JSON.stringify(data, null, 2)], { type: "application/json;charset=utf-8" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `YHT_전체백업_${data.todayStr || TODAY}.json`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showToast(`JSON 전체 백업을 저장했습니다 (유지보수 ${data.mt.length} · 국소배기 ${data.gas.length} · 단가 ${data.priceItems.length})`);
    } else {
      await ensureXlsx();
      const wb = XLSX.utils.book_new();
      const toSheet = (rows) => {
        const aoa = [SELECTED_EXCEL_HEADERS, ...rows.map(r => [r.id,r.vud,r.line,r.process,r.eqp,r.sn,r.item,r.qty,r.price,r.amount,r.orderDate,r.dueDate,r.doneDate,r.status,r.owner,r.billing,r.note])];
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        ws["!cols"] = SELECTED_EXCEL_HEADERS.map(() => ({ wch: 14 }));
        return ws;
      };
      XLSX.utils.book_append_sheet(wb, toSheet(data.mt), "유지보수");
      XLSX.utils.book_append_sheet(wb, toSheet(data.gas), "국소배기");
      const priceWs = XLSX.utils.aoa_to_sheet([["품목", "단가"], ...data.priceItems.map(p => [p.item, Number(p.price)])]);
      priceWs["!cols"] = [{ wch: 44 }, { wch: 15 }];
      XLSX.utils.book_append_sheet(wb, priceWs, "단가표");
      XLSX.writeFile(wb, `YHT_전체백업_${data.todayStr || TODAY}.xlsx`);
      showToast(`엑셀 전체 백업을 저장했습니다 (유지보수 ${data.mt.length} · 국소배기 ${data.gas.length} · 단가 ${data.priceItems.length})`);
    }
  } catch (e) {
    showToast("백업 오류: " + e.message);
  } finally {
    actionBusy = false;
    if (btn) btn.disabled = false;
  }
}

function openAuditModal() {
  if (!IS_OWNER) return;
  const body = document.getElementById("auditLogBody");
  body.innerHTML = '<div class="empty">변경 이력을 불러오는 중…</div>';
  document.getElementById("auditModal").classList.add("open");
  google.script.run.withSuccessHandler((logs) => {
    if (!logs || !logs.length) {
      body.innerHTML = '<div class="empty">기록된 변경 이력이 아직 없습니다.</div>';
      return;
    }
    const actionLabels = {
      addRow: "단건 등록", addRowsBulk: "일괄 등록", updateRow: "수정", deleteRows: "삭제",
      bulkComplete: "납품완료", partialComplete: "부분납품", undoComplete: "납품취소",
      commitSettlement: "정산확정", cancelSettlement: "정산취소",
      savePriceItem: "단가저장", deletePriceItem: "단가삭제", importPriceItems: "단가반영",
      saveStatementSettings: "명세서설정", setViewerPassword: "생산팀암호",
    };
    const keyLabels = { mt: "유지보수", gas: "국소배기", all: "전체", prices: "단가표", settings: "설정", "": "-" };
    body.innerHTML = `<table class="audit-table"><thead><tr><th>일시(KST)</th><th>작업</th><th>대상</th><th>건수</th><th>내용</th></tr></thead><tbody>${
      logs.map(l => `<tr><td class="nowrap">${esc(l.kst_time)}</td><td class="nowrap"><b>${esc(actionLabels[l.action] || l.action)}</b></td><td class="nowrap">${esc(keyLabels[l.ledger_key] ?? l.ledger_key)}</td><td class="nowrap">${esc(l.target_count)}</td><td>${esc(l.summary)}</td></tr>`).join("")
    }</tbody></table>`;
  }).withFailureHandler((e) => {
    body.innerHTML = `<div class="empty">이력을 불러오지 못했어요: ${esc(e.message)}</div>`;
  }).getAuditLogs(100, "");
}

function closeAuditModal() { document.getElementById("auditModal").classList.remove("open"); }

let dashboardQueue="late";

function renderStats() {
  renderDashboard();
}

function dashboardData(today) {
  const all=["mt","gas"].flatMap(key=>DATA[key].map(row=>({key,row})));
  const validDate=value=>typeof value==="string"&&/^\d{4}-\d{2}-\d{2}$/.test(value)&&Number.isFinite(Date.parse(value))&&new Date(value).toISOString().slice(0,10)===value;
  const pending=all.filter(({row:r})=>r.status!=="완료");
  const done=all.filter(({row:r})=>r.status==="완료");
  const sunday=new Date(today+"T00:00:00Z");
  sunday.setUTCDate(sunday.getUTCDate()+(7-sunday.getUTCDay())%7);
  const end=sunday.toISOString().slice(0,10), month=today.slice(0,7);
  const amount=list=>list.reduce((total,{row:r})=>total+(Number(r.amount)||0),0);
  const by=field=>(a,b)=>String(a.row[field]||"").localeCompare(String(b.row[field]||""));
  const monthlyDone=done.filter(({row:r})=>validDate(r.doneDate)&&r.doneDate.startsWith(month)&&r.doneDate<=today);
  return {end,month,
    late:pending.filter(({row:r})=>validDate(r.dueDate)&&r.dueDate<today).sort(by("dueDate")),
    week:pending.filter(({row:r})=>validDate(r.dueDate)&&r.dueDate>=today&&r.dueDate<=end).sort(by("dueDate")),
    undated:pending.filter(({row:r})=>!validDate(r.dueDate)),
    unpaid:done.filter(({row:r})=>r.billing!=="완료").sort(by("doneDate")),
    monthly:[amount(all.filter(({row:r})=>validDate(r.orderDate)&&r.orderDate.startsWith(month)&&r.orderDate<=today)),amount(monthlyDone),amount(monthlyDone.filter(({row:r})=>r.billing==="완료"))],
    amount};
}

function setDashboardQueue(key){
  if(!["late","week","unpaid","undated"].includes(key))return;
  dashboardQueue=key;renderDashboard();
  document.querySelector('#tab-dashboard [data-queue="'+key+'"]')?.focus({preventScroll:true});
}

function renderDashboard() {
  const el=document.getElementById("tab-dashboard");
  if(!el)return;
  const today=new Intl.DateTimeFormat("sv-SE",{timeZone:"Asia/Seoul"}).format(new Date());
  const d=dashboardData(today);
  if(!CAN_SEE_PRICES && dashboardQueue==="unpaid")dashboardQueue="late";
  if(CAN_SEE_PRICES && dashboardQueue==="undated"&&!d.undated.length)dashboardQueue="late";
  const labels={late:"납기 지남",week:"이번 주 납품 예정",unpaid:"미정산",undated:"납기 미입력"};
  const caption={late:"납품예정일이 지난 미납",week:"오늘~"+d.end.slice(5).replace("-","/"),unpaid:"합계 "+won(d.amount(d.unpaid)),undated:"납품예정일 미지정 미납"};
  const cardKeys = CAN_SEE_PRICES ? ["late","week","unpaid"] : ["late","week","undated"];
  const key=dashboardQueue, items=d[key], unpaid=CAN_SEE_PRICES && key==="unpaid";
  const rows=items.map(({key:k,row:r})=>`<tr><td>${orderDetailLink(k,r)}</td><td>${orderValue(r.item)}</td><td class="today-group">${k==="mt"?"유지보수":"국소배기"}</td><td>${orderValue(unpaid?r.doneDate:r.dueDate)}</td><td>${unpaid?(r.amount===""||r.amount==null?"—":won(r.amount)):orderValue(r.qty)+"개"}</td></tr>`).join("");
  const monthlySection = CAN_SEE_PRICES
    ? `<div class="today-head"><h2>이번 달 금액</h2><button type="button" class="filter-btn" onclick="switchTab('monthly')">월별집계 보기</button></div><div class="section-panel today-month">${["수주","납품완료","정산완료"].map((label,n)=>`<div><span class="today-caption">${label}</span><strong>${won(d.monthly[n])}</strong></div>`).join("")}</div>`
    : "";
  el.innerHTML=`
    <div class="today-head"><h2>오늘 처리할 일</h2><span class="today-caption">${today} 기준</span></div>
    <div class="today-cards" aria-label="업무 목록 선택">${cardKeys.map(k=>`<button type="button" class="dash-card" data-queue="${k}" aria-pressed="${key===k}" aria-controls="dashboardQueueList" onclick="setDashboardQueue('${k}')"><span class="dash-label">${labels[k]}</span><div class="dash-value">${d[k].length}건</div><span class="dash-sub">${caption[k]}</span></button>`).join("")}</div>
    ${CAN_SEE_PRICES && d.undated.length?`<div style="margin-bottom:10px"><button type="button" class="filter-btn" data-queue="undated" aria-pressed="${key==="undated"}" aria-controls="dashboardQueueList" onclick="setDashboardQueue('undated')">납기 미입력 ${d.undated.length}건</button></div>`:""}
    <section class="section-panel today-queue" id="dashboardQueueList" aria-labelledby="dashboardQueueTitle"><div class="section-head"><span id="dashboardQueueTitle">${labels[key]}</span><span class="today-caption" role="status">${items.length}건${unpaid?" · "+won(d.amount(items)):""}</span></div>
    ${items.length?`<table class="today-table"><colgroup><col style="width:17%"><col><col class="today-group" style="width:14%"><col style="width:17%"><col style="width:17%"></colgroup><thead><tr><th>관리번호</th><th>품목</th><th class="today-group">구분</th><th>${unpaid?"납품완료일":"납품예정일"}</th><th>${unpaid?"미정산 금액":"미납 수량"}</th></tr></thead><tbody>${rows}</tbody></table>`:'<div class="empty">해당하는 건이 없어요.</div>'}</section>
    ${monthlySection}`;
}

function switchTab(tab) {
  if (!CAN_SEE_PRICES && (tab === "monthly" || tab === "prices")) tab = "mt";
  currentTab = tab;
  document.body.classList.toggle("view-monthly", tab === "monthly");
  document.querySelectorAll('.nav-btn[data-tab]').forEach(x=>x.classList.toggle('active',x.dataset.tab===tab));
  document.querySelectorAll('.tabcontent').forEach(x=>x.style.display='none');
  const target=document.getElementById('tab-'+tab); if(target) target.style.display='block';
  const titles={prices:"단가리스트",dashboard:'대시보드',mt:'유지보수 수주관리',gas:'국소배기 수주관리',monthly:'월별 집계'};
  document.title=(titles[tab]||tab)+' · YHT 관리장부';
  if(tab==='dashboard') renderDashboard(); if(tab==='mt') renderTab('mt'); if(tab==='gas') renderTab('gas'); if(tab==='monthly') renderMonthly(); if(tab==='prices') renderPriceList();
}

function visibleRows(key) {
  const st = tabState[key];
  let r = DATA[key];
  if (st.search) {
    const q = st.search.toLowerCase();
    r = r.filter(x => [x.id,x.item,x.owner,x.vud].some(v => String(v||"").toLowerCase().includes(q)));
  }
  if (st.year !== "전체") r = r.filter(x=>orderListDate(key,x).startsWith(st.year+"-"));
  if (st.filterMode === "inprogress") r = r.filter(x => x.status !== "완료");
  if (st.filterMode === "done") r = r.filter(x => x.status === "완료");
  if (st.filterMode === "unsettled") r = r.filter(x => x.status === "완료" && x.billing !== "완료");
  if (st.filterMode === "settled") r = r.filter(x => x.billing === "완료");
  return r;
}

function filteredOrders(key, rows=visibleRows(key)) {
  const m=tabState[key].month;
  return m==="전체"?rows:rows.filter(r=>orderMonthKey(r,key)===m);
}
function orderYearHtml(key) {
  const current=tabState[key].year, years=[...new Set(DATA[key].filter(r=>tabState[key].filterMode!=="done"||r.status==="완료").map(r=>orderListDate(key,r).slice(0,4)).filter(y=>/^\d{4}$/.test(y)))].sort().reverse();
  return `<label>${tabState[key].filterMode==="done"?"납품 연도":"수주 연도"}<select onchange="setOrderYear('${key}',this.value)"><option value="전체">전체 연도</option>${years.map(y=>`<option value="${y}" ${y===current?"selected":""}>${y}년</option>`).join("")}</select></label>`;
}
function setOrderYear(key,year){const st=tabState[key];st.year=year;st.month="전체";st.page=1;renderTab(key);}
function monthSelectHtml(key, rowsForCount) {
  const groups = {};
  rowsForCount.forEach(r => { const k = orderMonthKey(r,key); groups[k] = (groups[k]||0)+1; });
  const keys = Object.keys(groups).sort().reverse();
  const st = tabState[key];
  let opts = `<option value="전체" ${st.month==="전체"?"selected":""}>전체 (${rowsForCount.length}건)</option>`;
  keys.forEach(k => { opts += `<option value="${esc(k)}" ${st.month===k?"selected":""}>${monthLabel(k)} (${groups[k]}건)</option>`; });
  return `<select class="layout-month-select" onchange="setMonth('${key}', this.value)">${opts}</select>`;
}

function setMonth(key, v) { tabState[key].month = v; tabState[key].page=1;  renderTab(key); }
function setFilter(key, v) { const st=tabState[key];if((st.filterMode==="done")!==(v==="done")){st.year="전체";st.month="전체";}st.filterMode=v;st.page=1;renderTab(key); }
function startOrderSearch(key,input){}
function handleOrderSearch(key,input,event){if(input.isConnected)setSearch(key,input.value);}
function finishOrderSearch(key,input){if(input.isConnected)setSearch(key,input.value);}
function setSearch(key,v){tabState[key].search=v;tabState[key].page=1;renderTab(key,true);}
function toggleSelect(key, rowIndex) {
  const s = selected[key];
  if (s.has(rowIndex)) s.delete(rowIndex); else s.add(rowIndex);
  renderTab(key);
}

function clearOrderSelection(key){
  selected[key].clear();
  renderTab(key);
}

function orderCheckbox(key,r){
 return IS_OWNER ? `<input type="checkbox" aria-label="${esc(r.id)} 선택" ${selected[key].has(r.rowIndex)?'checked':''} onchange="toggleSelect('${key}',${r.rowIndex})">` : '';
}
function orderValue(value){return value === '' || value == null ? '—' : esc(value);}
function orderMoney(value){return value === '' || value == null ? '—' : esc(Number(value).toLocaleString('ko-KR'));}
function orderBillingLabel(r){return r.billing==='완료'?'정산완료':'미정산';}
function orderStatus(r){
 return `<span class="badge ${esc(r.status)}">${esc(r.status||'—')}</span>${CAN_SEE_PRICES&&r.status==='완료'?`<div class="order-status-note">${esc(orderBillingLabel(r))}</div>`:''}`;
}
function orderRowClass(key,r){return selected[key].has(r.rowIndex)?'order-picked':(CAN_SEE_PRICES&&isOverdue(r)?'order-flagged':'');}
function orderDetailLink(key,r){
 return `<button type="button" class="layout-id" aria-label="${esc(r.id)} ${esc(r.item)} 상세" onclick="showOrderDetail('${key}',${r.rowIndex})">${orderValue(r.id)}</button>`;
}
function showOrderDetail(key,rowIndex){
 const r=DATA[key]?.find(x=>x.rowIndex===rowIndex);
 if(!r)return;
 const dialog=document.getElementById("orderDetailDialog");
 document.getElementById("orderDetailTitle").textContent=(r.id||"관리번호 없음")+" · 수주 상세";
 document.getElementById("orderDetailItem").textContent=r.item||"";
 const money=v=>v===""||v==null?"":won(v);
 const fields=CAN_SEE_PRICES
  ? [["거래처",r.vud],["담당자",r.owner],["상태",r.status],["정산 상태",r.status==="완료"?orderBillingLabel(r):"—"],["라인",r.line],["공정",r.process],["설비호기",r.eqp],["제품 S/N",r.sn],["수주일",r.orderDate],["납품예정일",r.dueDate],["납품완료일",r.doneDate],["수량",r.qty],["단가",money(r.price)],["금액",money(r.amount)],["비고",r.note]]
  : [["거래처",r.vud],["담당자",r.owner],["상태",r.status],["라인",r.line],["공정",r.process],["설비호기",r.eqp],["제품 S/N",r.sn],["수주일",r.orderDate],["납품예정일",r.dueDate],["납품완료일",r.doneDate],["수량",r.qty],["비고",r.note]];
 document.getElementById("orderDetailFields").innerHTML=fields.map(([name,value])=>`<div><dt>${name}</dt><dd>${orderValue(value)}</dd></div>`).join("");
 const edit=document.getElementById("editOrderFromDetail");
 edit.hidden=!IS_OWNER;
 edit.onclick=()=>{if(!IS_OWNER)return;dialog.close();openEditModal(key,rowIndex);};
 if(!dialog.open)dialog.showModal();
}
function orderTableHtml(key,rows){
 const all=rows.length>0&&rows.every(r=>selected[key].has(r.rowIndex));
 const ids=rows.map(r=>r.rowIndex);
 const showDeliveryDate=tabState[key].filterMode==="done";
 const headers=CAN_SEE_PRICES
  ? [...(showDeliveryDate?['납품일']:[]),'관리번호','품목','상태','수주일','수량','금액','담당자']
  : [...(showDeliveryDate?['납품일']:[]),'관리번호','품목','상태','수주일','수량','담당자'];
 const widths=CAN_SEE_PRICES
  ? (showDeliveryDate?[3,10,11,27,9,10,6,13,10]:[3,12,34,11,11,6,13,10])
  : (showDeliveryDate?[0,11,13,38,10,11,7,10]:[0,13,46,11,12,7,11]);
 return `<div class="orders-desktop"><table class="orders-table ${showDeliveryDate?'has-delivery-date':''}" aria-label="수주목록"><colgroup>${widths.map(w=>w?`<col style="width:${w}%">`:'').join('')}</colgroup><thead><tr>${IS_OWNER?`<th aria-label="선택"><input type="checkbox" aria-label="이 월 전체 선택" ${all?'checked':''} onchange="toggleOrderMonth('${key}',[${ids}],this.checked)"></th>`:''}${headers.map(h=>`<th scope="col">${h}</th>`).join('')}</tr></thead><tbody>${rows.map(r=>`<tr class="${orderRowClass(key,r)}">${IS_OWNER?`<td>${orderCheckbox(key,r)}</td>`:''}${showDeliveryDate?`<td class="delivery-date">${orderValue(r.doneDate)}</td>`:""}<td>${orderDetailLink(key,r)}</td><td class="layout-item">${orderValue(r.item)}</td><td>${orderStatus(r)}</td><td>${orderValue(r.orderDate)}</td><td class="order-number">${orderValue(r.qty)}</td>${CAN_SEE_PRICES?`<td class="order-number">${orderMoney(r.amount)}</td>`:''}<td>${orderValue(r.owner)}</td></tr>`).join('')}</tbody></table></div><div class="orders-mobile">${rows.map(r=>`<div class="order-mobile-row ${orderRowClass(key,r)}">${showDeliveryDate?`<div class="order-mobile-delivery">납품일 ${orderValue(r.doneDate)}</div>`:""}<div class="order-mobile-head">${orderCheckbox(key,r)}${orderDetailLink(key,r)}<div style="margin-left:auto;text-align:right">${orderStatus(r)}</div></div><div class="layout-mobile-item">${orderValue(r.item)}</div><div class="order-mobile-meta"><span>${orderValue(r.orderDate)} · ${orderValue(r.owner)}</span><b>${orderValue(r.qty)}개${CAN_SEE_PRICES?` · ${r.amount===""||r.amount==null?"—":won(r.amount)}`:""}</b></div></div>`).join('')}</div>`;
}
function toggleOrderMonth(key,ids,checked){
 if(!IS_OWNER)return;
 ids.forEach(id=>checked?selected[key].add(id):selected[key].delete(id));renderTab(key);
}
function selectedOrder(key){
 if(!IS_OWNER||selected[key].size!==1)return null;
 return DATA[key].find(r=>selected[key].has(r.rowIndex))||null;
}
function editSelectedOrder(key){const r=selectedOrder(key);if(r)openEditModal(key,r.rowIndex);}
function partialSelectedOrder(key){const r=selectedOrder(key);if(r&&r.status!=='완료'&&Number(r.qty)>1)doPartial(key,r.rowIndex,Number(r.qty));}

function cardHtml(key, r) {
  const flagged = isOverdue(r), pending = isPending(r);
  const cls = flagged ? "flagged" : pending ? "pending" : "";
  const checked = selected[key].has(r.rowIndex) ? "checked" : "";
  const checkbox = IS_OWNER ? `<input type="checkbox" ${checked} onchange="toggleSelect('${key}', ${r.rowIndex})">` : "";
  const editBtn = IS_OWNER ? `<button onclick="openEditModal('${key}', ${r.rowIndex})" style="border:none;background:none;cursor:pointer;font-size:12px;padding:0 2px" title="수정">✏️</button>` : "";
  const partialBtn = (IS_OWNER && r.status !== "완료" && Number(r.qty) > 1)
    ? `<button onclick="doPartial('${key}', ${r.rowIndex}, ${Number(r.qty)})" style="border:none;background:none;cursor:pointer;font-size:11px;padding:0 2px;color:#3E6E8E" title="일부 수량만 납품처리">➗부분납품</button>`
    : "";
  const cartId = settlementId(key, r.rowIndex);
  const reportError = settlementReport.some(x=>x.key===key && x.row && x.row.rowIndex===r.rowIndex && x.errors.length);
  const partialSettleBtn = IS_OWNER && r.status === '완료' && r.billing !== '완료'
    ? `<button class="cart-add" onclick="addToSettlement('${key}', ${r.rowIndex})" ${settlementBusy||settlementCart.has(cartId)||reportError||!cartEligible(r)?'disabled':''}>${settlementCart.has(cartId)?'담김':'→ 정산함'}</button>` : '';
  const billingExtra = (r.status==="완료" && r.billing!=="완료" && r.doneDate) ? ` <span style="font-size:9px">(${daysSince(r.doneDate)}일)</span>` : "";
  const billingColor = flagged ? "color:#B3441F;font-weight:700" : pending ? "color:#8A7A4E" : "color:#6B7280";
  const meta = [
    r.vud ? `🏢 ${esc(r.vud)}` : null,
    (r.line||r.process) ? `⚙ ${esc([r.line,r.process].filter(Boolean).join(" / "))}` : null,
    r.eqp ? `설비 ${esc(r.eqp)}` : null,
  ].filter(Boolean).map(x=>`<span>${x}</span>`).join("");
  let deliveryLabel, deliveryColor;
  if (r.status === "완료" && r.doneDate) { deliveryLabel = `납품완료 ${esc(r.doneDate)}`; deliveryColor = "#3F7355"; }
  else if (r.dueDate) { deliveryLabel = `납품예정 ${esc(r.dueDate)}`; deliveryColor = "#3E6E8E"; }
  else { deliveryLabel = "일정 미정"; deliveryColor = "#8A7A4E"; }

  return `<div class="card ${cls}">
    <div>${checkbox}</div>
    <div style="flex:1;min-width:0">
      <div class="card-top">
        <span class="card-id">${esc(r.id)}</span>
        <span class="badge ${esc(r.status)}">${esc(r.status)}</span>
        <span style="color:#6B7280">수주 ${esc(r.orderDate||"—")}</span>
        <span style="font-weight:700;color:${deliveryColor}">${deliveryLabel}</span>
        ${editBtn}
        ${partialBtn}
        ${partialSettleBtn}
      </div>
      <div class="card-item">${esc(r.item)}</div>
      <div class="card-meta">${meta}</div>
      <div class="card-bottom">
        <div class="card-amount">${r.amount === "" || r.amount == null ? "금액 미등록" : won(r.amount)} <span style="font-weight:400;color:#6B7280">(${esc(r.qty)}개×${r.price === "" || r.price == null ? "단가 미등록" : won(r.price)})</span></div>
        <div style="color:#6B7280">${esc(r.owner||"—")} · <span style="${billingColor}">${esc(r.billing||"—")}${billingExtra}</span></div>
      </div>
    </div>
  </div>`;
}

function setOrderPageSize(key,size){
  if(![10,30,50,100,"all"].includes(size))return;
  tabState[key].pageSize=size;tabState[key].page=1;renderTab(key);
}
function setOrderPage(key,page){
  tabState[key].page=Math.max(1,page);renderTab(key);
}
function paginateOrders(rows,size,page){
  if(size==="all")return {rows,pages:1,page:1,start:0,end:rows.length};
  const pages=Math.max(1,Math.ceil(rows.length/size));
  const current=Math.min(pages,Math.max(1,page||1));
  const start=(current-1)*size;
  return {rows:rows.slice(start,start+size),pages,page:current,start,end:Math.min(rows.length,start+size)};
}
function renderTab(key, searchOnly = false) {
  const st = tabState[key];
  const container=document.getElementById('tab-'+key);
  const viewKey=JSON.stringify([st.filterMode,st.search,st.year,st.month,st.pageSize,st.page]);
  const sameView=container.dataset.orderView===viewKey;
  const oldList=container.querySelector('.orders-list');
  const listScroll=sameView&&oldList?oldList.scrollTop:0;
  const pageScroll={x:window.scrollX,y:window.scrollY};
  const openDetails=sameView?[...container.querySelectorAll('.orders-mobile details,.layout-item details')].map(d=>d.open):[];
  const active=document.activeElement;
  const restoreSearch=container.contains(active)&&active.matches('input[type="text"]');
  const restorePageSize=container.contains(active)&&active.matches(".order-page-size");
  const restoreCheckbox=container.contains(active)&&active.matches('input[type="checkbox"]')?active.getAttribute('aria-label'):null;
  const caret=restoreSearch?{start:active.selectionStart,end:active.selectionEnd}:null;
  const allVisible = visibleRows(key);
  const filtered = filteredOrders(key,allVisible);
  const groups = {};
  const monthCounts={};
  filtered.forEach(r=>{const k=orderMonthKey(r,key);monthCounts[k]=(monthCounts[k]||0)+1;});
  const ordered=filtered.slice().sort((a,b)=>compareOrderDates(key,a,b));
  const pagination=paginateOrders(ordered,st.pageSize,st.page);
  st.page=pagination.page;
  pagination.rows.forEach(r => { const k = orderMonthKey(r,key); (groups[k] = groups[k]||[]).push(r); });
  const keys = Object.keys(groups).sort((a,b)=>a==="미정"?1:b==="미정"?-1:b.localeCompare(a));
  const body = keys.map(k => `<div class="month-header">${monthLabel(k)} (${monthCounts[k]}건)</div>` + orderTableHtml(key,groups[k])).join("");

  const filters = CAN_SEE_PRICES
    ? [["all","전체"],["inprogress","진행중만"],["done","납품완료만"],["unsettled","미정산만"],["settled","정산완료만"]]
    : [["all","전체"],["inprogress","진행중만"],["done","납품완료만"]];
  const filterHtml = filters.map(([id,label]) => `<button class="filter-btn ${st.filterMode===id?'active':''}" onclick="setFilter('${key}','${id}')">${label}</button>`).join("");
  const selCount = selected[key].size;
  const hiddenSelected = selCount - pagination.rows.filter(r => selected[key].has(r.rowIndex)).length;
  const canComplete = !hiddenSelected && st.filterMode !== "done" && selCount > 0 && [...selected[key]].every(id => DATA[key].some(r => r.rowIndex === id && r.status !== "완료"));
  const doneSelected = !hiddenSelected && selCount > 0 && [...selected[key]].every(id => DATA[key].some(r => r.rowIndex === id && r.status === "완료"));
  const singleOrder = hiddenSelected ? null : selectedOrder(key);
  const canPartial = singleOrder && singleOrder.status !== "완료" && Number(singleOrder.qty)>1;
  const ownerButtons = IS_OWNER ? `
    <span class="selection-count" role="status">선택 ${selCount}건${hiddenSelected ? ` · 현재 목록 밖 ${hiddenSelected}건` : ""}</span>
    <button type="button" class="filter-btn" ${!selCount?"disabled":""} onclick="clearOrderSelection('${key}')">선택 해제</button>
    <button class="bulk-btn" style="background:var(--steel)" ${canPartial?"":"disabled"} onclick="partialSelectedOrder('${key}')">부분납품</button>
    <button class="bulk-btn" style="background:var(--steel)" ${selCount&&!hiddenSelected?"":"disabled"} onclick="doSelectedWorkOrder('${key}')">주문지시서</button>
    <button class="bulk-btn" style="background:var(--steel)" ${doneSelected?"":"disabled"} onclick="doSelectedStatement('${key}')">거래명세서 작성</button>
    ${st.filterMode !== "settled" ? `<button class="bulk-btn" ${canComplete?"":"disabled"} onclick="doBulkComplete('${key}')">납품완료 처리</button>` : ""}
    <details class="layout-more"><summary>더보기</summary><div class="row">
    ${!["inprogress","settled"].includes(st.filterMode) ? `<button class="bulk-btn" style="background:#8A8A8A" ${selCount===0||hiddenSelected?"disabled":""} onclick="doUndoComplete('${key}')">납품취소</button>` : ""}
    ${st.filterMode !== "inprogress" ? `<button class="bulk-btn" style="background:var(--wait)" ${selCount===0||hiddenSelected||settlementBusy?"disabled":""} onclick="doBulkSettle('${key}')">정산함에 담기</button>` : ""}
    ${!["inprogress","done"].includes(st.filterMode) ? `<button class="bulk-btn" ${settlementBusy||!selCount||hiddenSelected||![...selected[key]].every(id=>DATA[key].some(r=>r.rowIndex===id&&r.billing==="완료"))?"disabled":""} onclick="cancelSettlement('${key}')">정산 취소</button>` : ""}
    <button class="bulk-btn" style="background:var(--danger)" ${selCount===0||hiddenSelected?"disabled":""} onclick="doDelete('${key}')">삭제</button></div></details>
  ` : "";
  const sum=condition=>filtered.reduce((total,r)=>total+(condition(r)?Number(r.amount)||0:0),0);
  const sumQty=condition=>filtered.reduce((total,r)=>total+(condition(r)?Number(r.qty)||0:0),0);
  const metricsHtml = CAN_SEE_PRICES
    ? [["수주금액",sum(()=>true)],["납품완료",sum(r=>r.status==="완료")],["정산완료",sum(r=>r.status==="완료"&&r.billing==="완료")],["미정산",sum(r=>r.status==="완료"&&r.billing!=="완료")]].map(([name,total])=>`<div><span>${name}</span><b>${won(total)}</b></div>`).join("")
    : [["조회 건수",`${filtered.length}건`],["총 수량",`${sumQty(()=>true).toLocaleString("ko-KR")}개`],["진행중",`${filtered.filter(r=>r.status!=="완료").length}건`],["납품완료",`${filtered.filter(r=>r.status==="완료").length}건`]].map(([name,val])=>`<div><span>${name}</span><b>${val}</b></div>`).join("");
  const label=key==="mt"?"유지보수":"국소배기";
  const nextMarkup = `
    ${IS_OWNER?`<div class="panel layout-registration"><div><strong>신규 수주 등록</strong><div class="order-status-note">엑셀에서 복사한 여러 품목을 한 번에 등록</div></div><button type="button" class="btn-primary" onclick="openPasteModal('${key}')">＋ 신규 등록</button></div>`:""}
    <div class="toolbar layout-controls">
        <div class="layout-filter-row">
          <label class="layout-search">수주 검색<input type="text" placeholder="🔍 관리번호 / 품목 / 담당자 검색" value="${esc(st.search)}" oncompositionstart="startOrderSearch('${key}',this)" oncompositionend="finishOrderSearch('${key}', this)" oninput="handleOrderSearch('${key}', this, event)"></label>
          ${orderYearHtml(key)}
          <label>${st.filterMode==="done"?"납품 월":"수주 월"}${monthSelectHtml(key, allVisible)}</label>
          <label>표시 건수<select class="order-page-size" aria-label="수주목록 표시 건수" onchange="setOrderPageSize('${key}',this.value==='all'?'all':Number(this.value))">${[10,30,50,100,"all"].map(size=>`<option value="${size}" ${st.pageSize===size?'selected':''}>${size==="all"?"전체 보기":size+"건 보기"}</option>`).join('')}</select></label>
        </div>
        <div class="filters">${filterHtml}</div>
    </div>
    <div class="settlement-layout orders-layout"><div class="panel">
      <div class="layout-tools"><div><strong>${label} 수주목록</strong><div class="layout-list-count order-status-note">${filtered.length}건</div></div><div class="row order-actions">${ownerButtons}<button type="button" class="filter-btn" ${!(IS_OWNER&&selCount)&&!filtered.length?"disabled":""} onclick="saveOrdersExcel('${key}')">↓ 엑셀 저장</button></div></div>
      <div class="layout-metrics">${metricsHtml}</div>
      <div class="orders-list">${body || '<div class="empty">해당하는 건이 없습니다</div>'}</div>
      <div class="order-pagination"><span>전체 ${filtered.length}건 · ${filtered.length?pagination.start+1:0}–${pagination.end}건 표시</span><div class="row" ${st.pageSize==="all"?'hidden style="display:none"':""}><button class="filter-btn" ${st.page===1?'disabled':''} onclick="setOrderPage('${key}',${st.page-1})">이전</button><span>${st.page} / ${pagination.pages} 페이지</span><button class="filter-btn" ${st.page===pagination.pages?'disabled':''} onclick="setOrderPage('${key}',${st.page+1})">다음</button></div></div>
${!IS_OWNER ? '<div class="lock-note">🏭 생산팀 조회 전용 모드입니다. 단가·금액·정산 정보는 표시되지 않으며, 등록·수정은 관리자만 가능해요.</div>' : ''}
    </div>${CAN_SEE_PRICES && st.filterMode === "unsettled" ? settlementPanelHtml() : ""}</div>
  `;
  if(searchOnly && container.querySelector('.orders-list')){
    const next=document.createElement('div');next.innerHTML=nextMarkup;
    for(const selector of ['.orders-list','.order-pagination','.order-actions','.layout-metrics','.layout-list-count']){
      const current=container.querySelector(selector),replacement=next.querySelector(selector);
      if(current&&replacement)current.innerHTML=replacement.innerHTML;
    }
    const month=container.querySelector('.layout-month-select'),nextMonth=next.querySelector('.layout-month-select');
    if(month&&nextMonth)month.innerHTML=nextMonth.innerHTML;
    container.dataset.orderView=JSON.stringify([st.filterMode,st.search,st.year,st.month,st.pageSize,st.page]);
    return;
  }
  container.innerHTML=nextMarkup;
  container.dataset.orderView=JSON.stringify([st.filterMode,st.search,st.year,st.month,st.pageSize,st.page]);
  container.querySelectorAll('.orders-mobile details,.layout-item details').forEach((d,i)=>d.open=!!openDetails[i]);
  let nextFocus=null;
  if(restoreSearch)nextFocus=container.querySelector('input[type="text"]');
  else if(restorePageSize)nextFocus=container.querySelector('.order-page-size');
  else if(restoreCheckbox)nextFocus=[...container.querySelectorAll('input[type="checkbox"]')].find(input=>input.getAttribute('aria-label')===restoreCheckbox&&input.getClientRects().length);
  if(nextFocus){nextFocus.focus({preventScroll:true});if(caret)nextFocus.setSelectionRange(caret.start,caret.end);}
  const newList=container.querySelector('.orders-list');
  if(newList)newList.scrollTop=listScroll;
  window.scrollTo(pageScroll.x,pageScroll.y);
}

let monthlyYear="전체";
function setMonthlyYear(year){monthlyYear=year;renderMonthly();}
function renderMonthly() {
  const years=[...new Set([...DATA.mt,...DATA.gas].flatMap(r=>[r.orderDate,r.status==="완료"?r.doneDate:""]).map(d=>String(d||"").slice(0,4)).filter(y=>/^\d{4}$/.test(y)))].sort().reverse();
  const filter=`<label>집계 연도 <select onchange="setMonthlyYear(this.value)"><option value="전체">전체 연도</option>${years.map(y=>`<option value="${y}" ${monthlyYear===y?"selected":""}>${y}년</option>`).join("")}</select></label>`;
  function block(key, label) {
    const buckets = {}; // "YYYY-MM" -> {order,done,settle}
    DATA[key].forEach(r => {
      const amt = (Number(r.price)||0) * (Number(r.qty)||0);
      if (r.orderDate) { const m = r.orderDate.slice(0,7); buckets[m] = buckets[m] || {order:0,done:0,settle:0}; buckets[m].order += amt; }
      if (r.doneDate && r.status === "완료") {
        const m = r.doneDate.slice(0,7); buckets[m] = buckets[m] || {order:0,done:0,settle:0};
        buckets[m].done += amt;
        if (r.billing === "완료") buckets[m].settle += amt;
      }
    });

    if(monthlyYear!=="전체")Object.keys(buckets).filter(m=>!m.startsWith(monthlyYear+"-")).forEach(m=>delete buckets[m]);
    // 연도별 합계 집계
    const yearTotals = {}; // "YYYY" -> {order,done,settle}
    Object.keys(buckets).forEach(m => {
      const y = m.slice(0,4);
      yearTotals[y] = yearTotals[y] || {order:0,done:0,settle:0};
      yearTotals[y].order += buckets[m].order;
      yearTotals[y].done += buckets[m].done;
      yearTotals[y].settle += buckets[m].settle;
    });
    const years = Object.keys(yearTotals).sort().reverse();

    const yearCards = years.map(y => `
      <div class="monthly-year-card" style="flex:1;min-width:180px;border:1px solid var(--line);border-radius:8px;padding:10px 12px">
        <div style="font-size:13px;font-weight:700;margin-bottom:6px">${y}년 합계</div>
        <div style="font-size:11.5px;color:var(--sub);display:flex;justify-content:space-between"><span>수주</span><b style="color:var(--ink);font-size:13px">${won(yearTotals[y].order)}</b></div>
        <div style="font-size:11.5px;color:var(--sub);display:flex;justify-content:space-between"><span>납품완료</span><b style="color:var(--ink);font-size:13px">${won(yearTotals[y].done)}</b></div>
        <div style="font-size:11.5px;color:var(--sub);display:flex;justify-content:space-between"><span>정산완료</span><b style="color:var(--ink);font-size:13px">${won(yearTotals[y].settle)}</b></div>
      </div>`).join("");

    // 월별 표는 연도 구분선을 넣어서 표시
    const monthKeys = Object.keys(buckets).sort().reverse();
    let lastYear = null;
    const rows = monthKeys.map(k => {
      const y = k.slice(0,4);
      const yearDivider = y !== lastYear ? `<tr><td colspan="4" class="monthly-year-divider" style="font-weight:700;color:var(--sub);font-size:11.5px">${y}년</td></tr>` : "";
      lastYear = y;
      return yearDivider + `<tr><td>${monthLabel(k)}</td><td>${won(buckets[k].order)}</td><td>${won(buckets[k].done)}</td><td>${won(buckets[k].settle)}</td></tr>`;
    }).join("");

    return `<div style="margin-bottom:22px">
      <div style="font-weight:700;margin-bottom:8px;font-size:14px">${label}</div>
      <div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px">${yearCards || '<div class="empty">데이터 없음</div>'}</div>
      <table class="agg"><thead><tr><th>월</th><th>수주금액</th><th>납품완료금액</th><th>정산완료금액</th></tr></thead>
      <tbody>${rows || '<tr><td colspan=4 class="empty">데이터 없음</td></tr>'}</tbody></table>
    </div>`;
  }
  document.getElementById("tab-monthly").innerHTML = `<div class="panel" style="padding:16px">${filter}<div style="height:14px"></div>${block("mt","유지보수")}${block("gas","국소배기(신규납품)")}</div>`;
}

function doUndoComplete(key) {
  if (actionBusy) return;
  const ids = [...selected[key]];
  if (!ids.length) return;
  const rows = DATA[key].filter(r => ids.includes(r.rowIndex));
  if (rows.some(r => r.billing === "완료")) {
    return showToast("정산완료된 건은 납품 취소할 수 없어요. 먼저 정산 취소를 진행해 주세요");
  }
  if (!confirm(`선택한 ${ids.length}건의 납품완료 처리를 취소하고 대기로 되돌릴까요?`)) return;
  actionBusy = true;
  google.script.run.withSuccessHandler((updated) => {
    actionBusy = false;
    DATA[key] = updated; selected[key] = new Set();
    renderStats(); renderTab(key); renderMonthly();
    showToast(`${ids.length}건 납품처리를 취소했습니다`);
  }).withFailureHandler((e) => { actionBusy = false; showToast("오류: " + e.message); }).undoComplete(key, ids, ADMIN_PW);
}
function doDelete(key) {
  if (actionBusy) return;
  const ids = [...selected[key]];
  if (!ids.length) return;
  const rows = DATA[key].filter(r => ids.includes(r.rowIndex));
  if (rows.some(r => r.billing === "완료")) {
    return showToast("정산완료된 건은 삭제할 수 없어요. 먼저 정산 취소를 진행해 주세요");
  }
  const items = rows.map(r => r.id).join(", ");
  if (!confirm(`정말 ${ids.length}건을 삭제할까요? (${items})\n삭제하면 되돌릴 수 없어요.`)) return;
  actionBusy = true;
  google.script.run.withSuccessHandler((updated) => {
    actionBusy = false;
    DATA[key] = updated; selected[key] = new Set();
    renderStats(); renderTab(key); renderMonthly();
    showToast(`${ids.length}건 삭제했습니다`);
  }).withFailureHandler((e) => { actionBusy = false; showToast("오류: " + e.message); }).deleteRows(key, ids, ADMIN_PW);
}
const partialModal = document.getElementById("partialModal");
const partialQty = document.getElementById("partialQty");
const partialSave = document.getElementById("savePartialBtn");
const partialCancel = document.getElementById("cancelPartialBtn");
const partialError = document.getElementById("partialError");
let partialDraft = null, partialBusy = false;
function updatePartialSummary() {
  if (!partialDraft) return;
  const qty = Number(partialQty.value);
  const valid = Number.isInteger(qty) && qty >= 1 && qty < partialDraft.total;
  document.getElementById("partialSummary").textContent = valid
    ? `이번 납품 ${qty}개 · 남은 수량 ${partialDraft.total-qty}개`
    : `1개부터 ${partialDraft.total-1}개까지 입력해 주세요.`;
  partialSave.disabled = partialBusy || !valid;
}
function doPartial(key, rowIndex) {
  if (!IS_OWNER || partialBusy || partialModal.open) return;
  const row = DATA[key]?.find(r => r.rowIndex === rowIndex);
  const total = Number(row?.qty);
  if (!row || row.status === "완료" || !Number.isInteger(total) || total < 2) return;
  partialDraft = {key,rowIndex,total,row};
  document.getElementById("partialItem").textContent = `${row.id} · ${row.item} · 미납 ${total}개`;
  document.getElementById("partialDate").value = TODAY || new Intl.DateTimeFormat("sv-SE",{timeZone:"Asia/Seoul"}).format(new Date());
  partialQty.max = String(total-1);
  partialQty.value = "1";
  partialError.textContent = "";
  updatePartialSummary();
  partialModal.showModal();
  partialQty.focus();
  partialQty.select();
}
partialQty.addEventListener("input",()=>{partialError.textContent="";updatePartialSummary();});
partialCancel.addEventListener("click",()=>{if(!partialBusy)partialModal.close();});
partialModal.addEventListener("cancel",e=>{if(partialBusy)e.preventDefault();});
partialModal.addEventListener("close",()=>{partialDraft=null;});
document.getElementById("partialForm").addEventListener("submit", e => {
  e.preventDefault();
  if (!IS_OWNER || !partialDraft || partialBusy || !partialModal.open) return;
  const {key,rowIndex,total,row} = partialDraft;
  const qty = Number(partialQty.value);
  if (!Number.isInteger(qty) || qty < 1 || qty >= total) return;
  if (DATA[key].find(r=>r.rowIndex===rowIndex)!==row || Number(row.qty)!==total || row.status==="완료") {
    partialError.textContent="수주 내역이 바뀌었어요. 닫고 다시 선택해 주세요.";
    return;
  }
  const setBusy = busy => {
    partialBusy=busy;partialQty.disabled=busy;partialCancel.disabled=busy;
    partialSave.textContent=busy?"저장 중…":"부분납품 저장";
    updatePartialSummary();
  };
  partialError.textContent="";
  setBusy(true);
  google.script.run.withSuccessHandler(res => {
    DATA[key] = res.rows; selected[key].clear();
    setBusy(false);partialModal.close();
    renderStats();renderTab(key);renderMonthly();
    showToast(`부분납품 ${qty}개 완료 · 미납 ${total-qty}개`);
  }).withFailureHandler(err => {
    setBusy(false);
    partialError.textContent="저장하지 못했어요. "+(err?.message||"잠시 후 다시 확인해 주세요.");
  }).partialComplete(key,rowIndex,qty,ADMIN_PW);
});
function doBulkComplete(key) {
  if (actionBusy) return;
  const ids = [...selected[key]];
  if (!ids.length) return;
  if (tabState[key].filterMode === "done" || !ids.every(id => DATA[key].some(r => r.rowIndex === id && r.status !== "완료"))) {
    showToast("납품완료 건은 다시 납품처리할 수 없습니다");
    return;
  }
  actionBusy = true;
  google.script.run.withSuccessHandler((res) => {
    actionBusy = false;
    DATA[key] = res.rows; selected[key] = new Set();
    renderStats(); renderTab(key); renderMonthly();
    showToast(`${ids.length}건 납품완료 처리했습니다`);
  }).withFailureHandler((e) => { actionBusy = false; showToast("오류: " + e.message); }).bulkComplete(key, ids, ADMIN_PW);
}
let currentStatement = null;

function buildStatementSnapshot() {
  if (!currentStatement) return null;
  const issueDate = document.getElementById("st_issueDate").value || currentStatement.issueDate || TODAY;
  const supplier = {
    company: document.getElementById("sup_company").value.trim() || "케이에스티주식회사",
    bizNo: document.getElementById("sup_bizNo").value.trim(),
    ceo: document.getElementById("sup_ceo").value.trim(),
    address: document.getElementById("sup_address").value.trim(),
    bizType: document.getElementById("sup_bizType").value.trim(),
    bizItem: document.getElementById("sup_bizItem").value.trim(),
  };
  const recipient = {
    company: document.getElementById("rec_company").value.trim() || "㈜예스히팅테크닉스",
    bizNo: document.getElementById("rec_bizNo").value.trim(),
    ceo: document.getElementById("rec_ceo").value.trim(),
    address: document.getElementById("rec_address").value.trim(),
    bizType: document.getElementById("rec_bizType").value.trim(),
    bizItem: document.getElementById("rec_bizItem").value.trim(),
  };
  const rows = currentStatement.rows || [];
  const supplyAmount = rows.reduce((s, r) => s + (Number(r.amount) || 0), 0);
  return {
    statementNo: currentStatement.statementNo,
    ledgerLabel: currentStatement.ledgerLabel || "",
    issueDate,
    supplier,
    recipient,
    rows,
    supplyAmount,
  };
}

function renderStatementSheet() {
  const sheet = document.getElementById("statementSheet");
  const st = buildStatementSnapshot();
  if (!sheet || !st) return;
  const s = st.supplier;
  const rec = st.recipient;
  const rowCount = Math.max(19, st.rows.length);
  const bodyRows = [];
  for (let i = 0; i < rowCount; i++) {
    const r = st.rows[i];
    if (r) {
      const priceText = r.price === "" || r.price == null ? "" : Number(r.price).toLocaleString("ko-KR");
      const amtText = r.amount === "" || r.amount == null ? "" : Number(r.amount).toLocaleString("ko-KR");
      bodyRows.push(
        `<tr>`
        + `<td class="center">${i + 1}</td>`
        + `<td class="item-col">${esc(r.item)}</td>`
        + `<td class="center">${Number(r.qty || 0).toLocaleString("ko-KR")}</td>`
        + `<td class="num">${priceText}</td>`
        + `<td class="num">${amtText}</td>`
        + `<td class="center">${esc(r.id)}</td>`
        + `<td class="center">${esc(r.owner || "")}</td>`
        + `</tr>`
      );
    } else {
      bodyRows.push(
        `<tr><td class="center">${i + 1}</td><td></td><td></td><td></td><td></td><td></td><td></td></tr>`
      );
    }
  }

  sheet.innerHTML =
    `<div class="stmt-top">`
    + `<div class="stmt-date-box"><div class="stmt-date-label">거 래 일 자</div><div class="stmt-date-val">${esc(st.issueDate)}</div></div>`
    + `<div class="stmt-title-wrap"><h3>거래명세서</h3></div>`
    + `<div></div>`
    + `</div>`
    + `<table class="stmt-party-table"><tbody>`
    + `<tr><th class="stmt-side" rowspan="6">공<br>급<br>자</th><th class="stmt-k">상호</th><td>${esc(s.company)}</td><th class="stmt-side right" rowspan="6">공<br>급<br>받<br>는<br>자</th><th class="stmt-k">상호</th><td>${esc(rec.company)}</td></tr>`
    + `<tr><th class="stmt-k">사업자<br>등록번호</th><td>${esc(s.bizNo)}</td><th class="stmt-k">사업자<br>등록번호</th><td>${esc(rec.bizNo)}</td></tr>`
    + `<tr><th class="stmt-k">대표자</th><td>${esc(s.ceo)}</td><th class="stmt-k">대표자</th><td>${esc(rec.ceo)}</td></tr>`
    + `<tr><th class="stmt-k">주소</th><td>${esc(s.address)}</td><th class="stmt-k">주소</th><td>${esc(rec.address)}</td></tr>`
    + `<tr><th class="stmt-k">업태</th><td>${esc(s.bizType)}</td><th class="stmt-k">업태</th><td>${esc(rec.bizType)}</td></tr>`
    + `<tr><th class="stmt-k">종목</th><td>${esc(s.bizItem)}</td><th class="stmt-k">종목</th><td>${esc(rec.bizItem)}</td></tr>`
    + `</tbody></table>`
    + `<table class="stmt-sum-table"><tbody><tr><td>합계금액(VAT 별도)</td><td>${st.supplyAmount.toLocaleString("ko-KR")}</td></tr></tbody></table>`
    + `<table class="stmt-items-table"><thead><tr>`
    + `<th style="width:6%">NO</th><th style="width:35%">품목</th><th style="width:9%">수량</th><th style="width:11%">단가</th><th style="width:13%">금액</th><th style="width:16%">AS번호</th><th style="width:10%">담당자</th>`
    + `</tr></thead><tbody>${bodyRows.join("")}</tbody></table>`
    + `<table class="stmt-sign-table"><tbody><tr>`
    + `<td class="stmt-sign-label">인 수 자</td><td class="stmt-sign-box">(인)</td>`
    + `<td class="stmt-sign-label">납 품 자</td><td class="stmt-sign-box">(인)</td>`
    + `</tr></tbody></table>`;
}

function openStatementModal(res) {
  currentStatement = res;
  const sup = res.supplier || {};
  const rec = res.recipient || {};
  document.getElementById("st_issueDate").value = res.issueDate || TODAY;
  document.getElementById("sup_company").value = sup.company || "케이에스티주식회사";
  document.getElementById("sup_bizNo").value = sup.bizNo || "125-81-90741";
  document.getElementById("sup_ceo").value = sup.ceo || "류 주 환";
  document.getElementById("sup_address").value = sup.address || "경기도 평택시 진위면 동천1길 28";
  document.getElementById("sup_bizType").value = sup.bizType || "제조업";
  document.getElementById("sup_bizItem").value = sup.bizItem || "반도체 실험실용장비";
  document.getElementById("rec_company").value = rec.company || "㈜예스히팅테크닉스";
  document.getElementById("rec_bizNo").value = rec.bizNo || "125-81-85705";
  document.getElementById("rec_ceo").value = rec.ceo || "장 동 복, 김 도 하";
  document.getElementById("rec_address").value = rec.address || "경기도 평택시 진위면 마산12로 27";
  document.getElementById("rec_bizType").value = rec.bizType || "제조업";
  document.getElementById("rec_bizItem").value = rec.bizItem || "반도체부품,자동화기계";
  document.getElementById("stmtSupplierDetails").open = false;
  renderStatementSheet();
  document.getElementById("statementModal").classList.add("open");
}

function closeStatementModal() {
  document.getElementById("statementModal").classList.remove("open");
  document.body.classList.remove("printing-statement");
}

function saveStatementSupplier() {
  const st = buildStatementSnapshot();
  if (!st) return;
  google.script.run.withSuccessHandler((saved) => {
    if (currentStatement) {
      currentStatement.supplier = saved.supplier;
      currentStatement.recipient = saved.recipient;
    }
    renderStatementSheet();
    showToast("공급자·공급받는자 정보를 저장했습니다");
  }).withFailureHandler((e) => showToast("오류: " + e.message)).saveStatementSettings({ supplier: st.supplier, recipient: st.recipient }, ADMIN_PW);
}

function printStatement() {
  renderStatementSheet();
  document.body.classList.add("printing-statement");
  const cleanup = () => {
    document.body.classList.remove("printing-statement");
    window.removeEventListener("afterprint", cleanup);
  };
  window.addEventListener("afterprint", cleanup);
  window.print();
}

async function downloadStatementXlsx() {
  const st = buildStatementSnapshot();
  if (!st) return;
  try {
    await ensureXlsx();
    const s = st.supplier;
    const rec = st.recipient;
    const rowCount = Math.max(19, st.rows.length);
    const aoa = [
      ["거 래 일 자", "", "거래명세서", "", "", "", "", "", "", "", ""],
      [st.issueDate, "", "", "", "", "", "", "", "", "", ""],
      ["공\n급\n자", "상호", s.company, "", "", "공\n급\n받\n는\n자", "상호", rec.company, "", "", ""],
      ["", "사업자\n등록번호", s.bizNo, "", "", "", "사업자\n등록번호", rec.bizNo, "", "", ""],
      ["", "대표자", s.ceo, "", "", "", "대표자", rec.ceo, "", "", ""],
      ["", "주소", s.address, "", "", "", "주소", rec.address, "", "", ""],
      ["", "업태", s.bizType, "", "", "", "업태", rec.bizType, "", "", ""],
      ["", "종목", s.bizItem, "", "", "", "종목", rec.bizItem, "", "", ""],
      ["", "", "", "", "", "", "", "", "", "", ""],
      ["합계금액(VAT 별도)", "", "", "", st.supplyAmount, "", "", "", "", "", ""],
      ["", "", "", "", "", "", "", "", "", "", ""],
      ["NO", "품목", "", "", "수량", "단가", "금액", "AS번호", "", "", "담당자"],
    ];

    const merges = [
      { s: { r: 0, c: 2 }, e: { r: 1, c: 8 } },
      { s: { r: 2, c: 0 }, e: { r: 7, c: 0 } },
      { s: { r: 2, c: 5 }, e: { r: 7, c: 5 } },
      { s: { r: 9, c: 0 }, e: { r: 9, c: 3 } },
      { s: { r: 9, c: 4 }, e: { r: 9, c: 10 } },
      { s: { r: 11, c: 1 }, e: { r: 11, c: 3 } },
      { s: { r: 11, c: 7 }, e: { r: 11, c: 9 } },
    ];
    for (let rr = 2; rr <= 7; rr++) {
      merges.push({ s: { r: rr, c: 2 }, e: { r: rr, c: 4 } });
      merges.push({ s: { r: rr, c: 7 }, e: { r: rr, c: 10 } });
    }

    const rowHeights = [
      { hpt: 22 }, { hpt: 20 },
      { hpt: 24 }, { hpt: 28 }, { hpt: 24 }, { hpt: 26 }, { hpt: 24 }, { hpt: 24 },
      { hpt: 8 }, { hpt: 26 }, { hpt: 8 }, { hpt: 22 },
    ];

    for (let i = 0; i < rowCount; i++) {
      const excelRow = 12 + i;
      const r = st.rows[i];
      if (r) {
        aoa.push([
          i + 1,
          r.item, "", "",
          Number(r.qty) || 0,
          r.price === "" || r.price == null ? "" : Number(r.price),
          r.amount === "" || r.amount == null ? "" : Number(r.amount),
          r.id, "", "",
          r.owner || "",
        ]);
        const lineEstimate = Math.max(1, String(r.item || "").split(/\r?\n/).length, Math.ceil(String(r.item || "").length / 26));
        rowHeights.push({ hpt: Math.max(22, lineEstimate * 17) });
      } else {
        aoa.push([i + 1, "", "", "", "", "", "", "", "", "", ""]);
        rowHeights.push({ hpt: 21 });
      }
      merges.push({ s: { r: excelRow, c: 1 }, e: { r: excelRow, c: 3 } });
      merges.push({ s: { r: excelRow, c: 7 }, e: { r: excelRow, c: 9 } });
    }

    const blankRow = 12 + rowCount;
    aoa.push(["", "", "", "", "", "", "", "", "", "", ""]);
    rowHeights.push({ hpt: 10 });

    const signRow = blankRow + 1;
    aoa.push(["인 수 자", "", "(인)", "", "", "납 품 자", "", "(인)", "", "", ""]);
    rowHeights.push({ hpt: 26 });
    merges.push({ s: { r: signRow, c: 0 }, e: { r: signRow, c: 1 } });
    merges.push({ s: { r: signRow, c: 2 }, e: { r: signRow, c: 4 } });
    merges.push({ s: { r: signRow, c: 5 }, e: { r: signRow, c: 6 } });
    merges.push({ s: { r: signRow, c: 7 }, e: { r: signRow, c: 10 } });

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!merges"] = merges;
    ws["!rows"] = rowHeights;
    ws["!cols"] = [
      { wch: 6 }, { wch: 13 }, { wch: 16 }, { wch: 12 },
      { wch: 8 }, { wch: 11 }, { wch: 13 },
      { wch: 11 }, { wch: 8 }, { wch: 6 }, { wch: 11 },
    ];
    if (ws["E10"]) ws["E10"].z = "#,##0";
    for (let i = 0; i < st.rows.length; i++) {
      const rIdx = 13 + i;
      if (ws["F" + rIdx] && typeof ws["F" + rIdx].v === "number") ws["F" + rIdx].z = "#,##0";
      if (ws["G" + rIdx] && typeof ws["G" + rIdx].v === "number") ws["G" + rIdx].z = "#,##0";
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "거래명세서");
    const safeName = `거래명세서_${st.issueDate}_${st.ledgerLabel}.xlsx`;
    XLSX.writeFile(wb, safeName);
    showToast(`거래명세서 엑셀을 저장했습니다 (${safeName})`);
  } catch (e) {
    showToast("엑셀 저장 오류: " + e.message);
  }
}

function buildWorkOrderSnapshot() {
  if (!currentWorkOrder) return null;
  const key = currentWorkOrder.key || "mt";
  const date = document.getElementById("wo_date").value || TODAY;
  const subject = document.getElementById("wo_subject").value.trim() || (key === "mt" ? "유지보수" : "국소배기장치");
  const due = document.getElementById("wo_due").value.trim() || "-";
  const manager = document.getElementById("wo_manager").value.trim() || WORK_ORDER_DEFAULTS.manager;
  const client = document.getElementById("wo_client").value.trim() || WORK_ORDER_DEFAULTS.client;
  const dept = document.getElementById("wo_dept").value.trim() || WORK_ORDER_DEFAULTS.dept;
  const extra = document.getElementById("wo_extra").value.trim();
  const rows = currentWorkOrder.rows || [];
  return { key, date, subject, due, manager, client, dept, extra, rows, footerVersion: WORK_ORDER_DEFAULTS.footerVersion || "Last update 2024-01-11 v.2" };
}

function renderWorkOrderSheet() {
  const sheet = document.getElementById("workOrderSheet");
  const wo = buildWorkOrderSnapshot();
  if (!sheet || !wo) return;
  const isGas = wo.key === "gas";
  const tableHtml = isGas
    ? `<table class="wo-table wo-table-gas"><colgroup><col style="width:12%"><col style="width:13%"><col style="width:8%"><col style="width:7%"><col style="width:8%"><col style="width:7%"><col style="width:10%"><col style="width:35%"></colgroup><thead><tr><th>자재발주</th><th>의뢰번호</th><th>VUD</th><th>라인</th><th>공정</th><th>수량</th><th>담당자</th><th>품목</th></tr></thead><tbody>${
        wo.rows.map(r => `<tr><td class="wo-nowrap wo-date-col">${esc(r.orderDate || "")}</td><td class="wo-nowrap wo-id-col">${esc(r.id || "")}</td><td>${esc(r.vud || "")}</td><td>${esc(r.line || "")}</td><td>${esc(r.process || "")}</td><td><b>${Number(r.qty || 0).toLocaleString("ko-KR")}</b></td><td>${esc(r.owner || "")}</td><td class="wo-item">${esc(r.item || "")}</td></tr>`).join("")
      }</tbody></table>`
    : `<table class="wo-table"><colgroup><col style="width:11%"><col style="width:8%"><col style="width:6%"><col style="width:6%"><col style="width:9%"><col style="width:8%"><col style="width:27%"><col style="width:5%"><col style="width:9%"><col style="width:11%"></colgroup><thead><tr><th>의뢰번호</th><th>VUD</th><th>라인</th><th>공정</th><th>설비호기</th><th>제품S/N</th><th>품목</th><th>수량</th><th>의뢰<br>담당자</th><th>자재발주일</th></tr></thead><tbody>${
        wo.rows.map(r => `<tr><td class="wo-nowrap">${esc(r.id || "")}</td><td>${esc(r.vud || "")}</td><td>${esc(r.line || "")}</td><td>${esc(r.process || "")}</td><td>${esc(r.eqp || "")}</td><td>${esc(r.sn || "")}</td><td class="wo-item">${esc(r.item || "")}</td><td>${Number(r.qty || 0).toLocaleString("ko-KR")}</td><td>${esc(r.owner || "")}</td><td class="wo-nowrap">${esc(r.orderDate || "")}</td></tr>`).join("")
      }</tbody></table>`;

  sheet.innerHTML =
    `<div class="wo-title">주 문 지 시 서</div>`
    + `<table class="wo-meta-table"><tbody>`
    + `<tr><th>작성일</th><td>${esc(wo.date)}</td><th>담당자</th><td>${esc(wo.manager)}</td></tr>`
    + `<tr><th>발주처</th><td>${esc(wo.client)}</td><th>접수 팀/부서</th><td>${esc(wo.dept)}</td></tr>`
    + `<tr><th>건 명</th><td>${esc(wo.subject)}</td><th>납기 요청일</th><td>${esc(wo.due)}</td></tr>`
    + `</tbody></table>`
    + `<div class="wo-content-bar">내용</div>`
    + `<div class="wo-body-box">`
    + `<p class="wo-lead">하기와 같이 작업 바랍니다.</p>`
    + `<p class="wo-intro">${esc(wo.client)} ${esc(wo.subject)} 하기와 같이 진행 부탁드립니다.</p>`
    + (wo.extra ? `<p class="wo-extra">${esc(wo.extra)}</p>` : "")
    + tableHtml
    + `</div>`
    + `<div class="wo-inquiry">* 문의 사항이 있으실 경우 연락 바랍니다.</div>`
    + `<div class="wo-footer"><div></div><div class="wo-footer-logo"><img src="./icons/kst-logo.gif" alt="KST"></div><div class="wo-footer-ver">${esc(wo.footerVersion)}</div></div>`;
}

function openWorkOrderModal(key, rows) {
  if (!rows || !rows.length) return showToast("주문지시서에 포함할 건이 없어요");
  currentWorkOrder = { key, rows: rows.map(r => ({ ...r })) };
  const dues = [...new Set(rows.map(r => String(r.dueDate || "").trim()).filter(Boolean))];
  document.getElementById("wo_date").value = TODAY || new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Seoul" }).format(new Date());
  document.getElementById("wo_subject").value = key === "mt" ? "유지보수" : "국소배기장치";
  document.getElementById("wo_due").value = dues.length === 1 ? dues[0] : "-";
  document.getElementById("wo_manager").value = WORK_ORDER_DEFAULTS.manager || "방현기 팀장";
  document.getElementById("wo_client").value = WORK_ORDER_DEFAULTS.client || "예스히팅테크닉스";
  document.getElementById("wo_dept").value = WORK_ORDER_DEFAULTS.dept || "기술2팀";
  document.getElementById("wo_extra").value = "";
  renderWorkOrderSheet();
  document.getElementById("workOrderModal").classList.add("open");
}

function closeWorkOrderModal() {
  document.getElementById("workOrderModal").classList.remove("open");
  document.body.classList.remove("printing-work-order");
}

function saveWorkOrderDefaults() {
  if (!IS_OWNER) return;
  const wo = buildWorkOrderSnapshot();
  if (!wo) return;
  google.script.run.withSuccessHandler((saved) => {
    WORK_ORDER_DEFAULTS = { ...WORK_ORDER_DEFAULTS, ...saved };
    renderWorkOrderSheet();
    showToast("주문지시서 기본값을 저장했습니다");
  }).withFailureHandler((e) => showToast("오류: " + e.message)).saveWorkOrderSettings({
    manager: wo.manager,
    client: wo.client,
    dept: wo.dept,
    footerVersion: wo.footerVersion,
  }, "");
}

function printWorkOrder() {
  renderWorkOrderSheet();
  const wo = buildWorkOrderSnapshot();
  const prevTitle = document.title;
  if (wo) {
    const yymmdd = String(wo.date || "").replace(/-/g, "").slice(2, 8);
    document.title = `주문지시서) ${wo.client} ${wo.subject}${yymmdd ? " " + yymmdd : ""}`;
  }
  document.body.classList.add("printing-work-order");
  const cleanup = () => {
    document.body.classList.remove("printing-work-order");
    document.title = prevTitle;
    window.removeEventListener("afterprint", cleanup);
  };
  window.addEventListener("afterprint", cleanup);
  window.print();
}

function doSelectedWorkOrder(key) {
  const ids = [...selected[key]];
  if (!ids.length) return showToast("주문지시서를 작성할 건을 선택해 주세요");
  const rows = DATA[key].filter(r => ids.includes(r.rowIndex));
  if (!rows.length) return showToast("선택한 건을 찾지 못했어요");
  openWorkOrderModal(key, rows);
}

function doSelectedStatement(key) {
  const ids = [...selected[key]];
  if (!ids.length || !ids.every(id => DATA[key].some(r => r.rowIndex === id && r.status === "완료"))) {
    return showToast("납품완료 건만 선택해 주세요");
  }
  google.script.run.withSuccessHandler((res) => {
    selected[key].clear(); renderTab(key);
    openStatementModal(res);
  }).withFailureHandler((e) => showToast("오류: " + e.message)).writeStatement(key, ids, ADMIN_PW);
}
function doBulkSettle(key) {
  [...selected[key]].forEach(id=>addToSettlement(key,id));
  selected[key].clear(); refreshSettlementViews();
}

const HEADER_KEYWORDS = ["의뢰번호","VUD","라인","공정","설비호기","제품","수량","담당자","품목","자재발주","수주","단가","합계","비고","관리번호","PO","납품"];
const DEFAULT_PASTE_ORDER = ["id","vud","line","process","eqp","sn","item","qty","owner","orderDate"];

function looksLikeHeaderRow_(cells) {
  return cells.filter(c => HEADER_KEYWORDS.some(k => c.includes(k))).length >= 2;
}

function cleanPasteCell_(value) {
  return String(value ?? "")
    .replace(/&nbsp;|\u00a0/g, " ")
    .replace(/<br\s*\/?>/gi, " ")
    .replace(/\\_/g, "_")
    .replace(/\r\n|\r|\n/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function splitPasteRecords_(text) {
  const raw = String(text ?? "");
  if (!raw.trim()) return { mode: "empty", records: [], hasUnclosedQuote: false };

  const hasTab = raw.includes("\t");
  const rawLines = raw.split(/\r\n|\r|\n/);
  const firstNonEmpty = rawLines.find(l => l.trim() !== "") || "";
  const isMarkdown = !hasTab && firstNonEmpty.trim().startsWith("|") && firstNonEmpty.trim().endsWith("|");

  if (isMarkdown) {
    const records = [];
    rawLines.forEach((line, idx) => {
      const trimmed = line.trim();
      if (!trimmed) return;
      const cells = (trimmed.startsWith("|") && trimmed.endsWith("|") ? trimmed.slice(1, -1).split("|") : [line])
        .map(cleanPasteCell_);
      if (cells.every(c => /^:?-{3,}:?$/.test(c))) return;
      records.push({ cells, startLine: idx + 1, endLine: idx + 1, mergedLines: false });
    });
    return { mode: "markdown", records, hasUnclosedQuote: false };
  }

  const records = [];
  let row = [];
  let cell = "";
  let inQuotes = false;
  let cellHasContent = false;
  let lineNo = 1;
  let rowStartLine = 1;

  const pushRow = (endLine) => {
    row.push(cell);
    if (row.some(c => c.trim() !== "")) {
      records.push({
        cells: row.map(cleanPasteCell_),
        startLine: rowStartLine,
        endLine,
        mergedLines: false,
      });
    }
    row = [];
    cell = "";
    cellHasContent = false;
  };

  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    if (inQuotes) {
      if (ch === '"') {
        if (raw[i + 1] === '"') {
          cell += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else if (ch === "\r") {
        cell += "\n";
        if (raw[i + 1] === "\n") i++;
        lineNo++;
      } else if (ch === "\n") {
        cell += "\n";
        lineNo++;
      } else {
        cell += ch;
      }
    } else {
      if (ch === '"' && !cellHasContent) {
        inQuotes = true;
        cellHasContent = true;
      } else if (ch === "\t") {
        row.push(cell);
        cell = "";
        cellHasContent = false;
      } else if (ch === "\r" || ch === "\n") {
        const endLine = lineNo;
        if (ch === "\r" && raw[i + 1] === "\n") i++;
        pushRow(endLine);
        lineNo++;
        rowStartLine = lineNo;
      } else {
        cell += ch;
        cellHasContent = true;
      }
    }
  }

  if (row.length > 0 || cell !== "") {
    pushRow(lineNo);
  }

  return { mode: "tsv", records, hasUnclosedQuote: inQuotes };
}

function buildPasteFieldMap_(headerCells) {
  const normalizeHeader = (s) => String(s || "").replace(/\*|\s|\(|\)|\[|\]|\//g, "").toLowerCase();
  const headerMap = {
    "관리번호":"id","의뢰번호":"id","AS번호":"id","PO번호":"id",
    "VUD":"vud","거래처":"vud",
    "라인":"line","공정":"process",
    "설비호기":"eqp","설비":"eqp",
    "제품S/N":"sn","제품 S/N":"sn","S/N":"sn",
    "품목":"item","품목명":"item","조치내용":"item","조치 내용":"item",
    "수량":"qty",
    "담당자":"owner","현장담당자":"owner","의뢰 담당자":"owner","의뢰담당자":"owner",
    "단가":"price",
    "수주일":"orderDate","자재발주":"orderDate","자재발주일":"orderDate",
    "납품예정일":"dueDate","납품예정":"dueDate",
    "비고":"note",
  };
  const normalizedMap = Object.fromEntries(Object.entries(headerMap).map(([name, field]) => [normalizeHeader(name), field]));
  normalizedMap["현장담당자이름"] = "owner";
  normalizedMap["납품완료일"] = "doneDate";
  normalizedMap["납품일"] = "doneDate";
  return headerCells.map(c => normalizedMap[normalizeHeader(c)] || null);
}

function buildPasteRowObject_(cells, fieldNames) {
  const obj = { id:"", vud:"", line:"", process:"", eqp:"", sn:"", item:"", qty:0, price:"", owner:"", orderDate:"", dueDate:"", doneDate:"", note:"" };
  let rawQty = "";
  let hasOrderDate = false;
  fieldNames.forEach((f, i) => {
    if (!f) return;
    const v = cells[i] !== undefined ? String(cells[i]).trim() : "";
    if (v === "") return;
    if (f === "qty") {
      rawQty = v;
      const n = Number(v.replace(/,/g, ""));
      obj.qty = Number.isFinite(n) && n > 0 ? n : 0;
    } else {
      if (f === "orderDate") hasOrderDate = true;
      obj[f] = v;
    }
  });
  if (!obj.orderDate) obj.orderDate = TODAY;
  const missing = [];
  if (!obj.id) missing.push("관리번호");
  if (!obj.item) missing.push("품목");
  if (!obj.qty) missing.push(rawQty ? `수량('${rawQty}')` : "수량");
  return { obj, ok: missing.length === 0, missing, orderDateDefaulted: !hasOrderDate };
}

function mergeUnquotedBrokenRecords_(records, fieldNames, expectedCols, hasHeader) {
  if (!expectedCols || records.length < 2) return records;
  const out = [];
  for (let i = 0; i < records.length; i++) {
    const cur = records[i];
    const curEval = buildPasteRowObject_(cur.cells, fieldNames);
    if (!curEval.ok && cur.cells.length < expectedCols && i + 1 < records.length) {
      let mergedCells = cur.cells.slice();
      let endLine = cur.endLine;
      let j = i + 1;
      let matched = false;
      while (j < records.length) {
        const next = records[j];
        if (buildPasteRowObject_(next.cells, fieldNames).ok) break;
        const combinedLen = mergedCells.length + next.cells.length - 1;
        if (combinedLen > expectedCols) break;
        const lastIdx = mergedCells.length - 1;
        mergedCells[lastIdx] = cleanPasteCell_([mergedCells[lastIdx], next.cells[0]].filter(Boolean).join(" "));
        for (let k = 1; k < next.cells.length; k++) mergedCells.push(next.cells[k]);
        endLine = next.endLine;
        const reached = hasHeader ? mergedCells.length === expectedCols : (mergedCells.length >= 8 && mergedCells.length <= expectedCols);
        if (reached && buildPasteRowObject_(mergedCells, fieldNames).ok) {
          matched = true;
          break;
        }
        if (mergedCells.length >= expectedCols) break;
        j++;
      }
      if (matched) {
        out.push({ cells: mergedCells, startLine: cur.startLine, endLine, mergedLines: true });
        i = j;
        continue;
      }
    }
    out.push(cur);
  }
  return out;
}

function analyzePasteText(text) {
  const split = splitPasteRecords_(text);
  if (!split.records.length) {
    return { mode: split.mode, hasHeader: false, headerLineNo: null, fieldNames: DEFAULT_PASTE_ORDER, hasUnclosedQuote: split.hasUnclosedQuote, totalRecords: 0, rows: [], items: [], errors: [] };
  }

  const first = split.records[0];
  const hasHeader = looksLikeHeaderRow_(first.cells);
  const fieldNames = hasHeader ? buildPasteFieldMap_(first.cells) : DEFAULT_PASTE_ORDER;
  const expectedCols = hasHeader ? first.cells.length : DEFAULT_PASTE_ORDER.length;
  let dataRecords = hasHeader ? split.records.slice(1) : split.records;

  if (split.mode === "tsv") {
    dataRecords = mergeUnquotedBrokenRecords_(dataRecords, fieldNames, expectedCols, hasHeader);
  }

  const items = dataRecords.map((rec, idx) => {
    const evaluated = buildPasteRowObject_(rec.cells, fieldNames);
    const lineLabel = rec.startLine === rec.endLine ? `${rec.startLine}행` : `${rec.startLine}~${rec.endLine}행`;
    const rawPreview = rec.cells.map(c => c || "(빈칸)").join(" | ");
    return {
      index: idx + 1,
      startLine: rec.startLine,
      endLine: rec.endLine,
      lineLabel,
      mergedLines: rec.mergedLines,
      cells: rec.cells,
      rawPreview: rawPreview.length > 120 ? rawPreview.slice(0, 120) + "…" : rawPreview,
      ...evaluated,
    };
  });

  const rows = items.filter(x => x.ok).map(x => x.obj);
  const errors = items.filter(x => !x.ok);
  return {
    mode: split.mode,
    hasHeader,
    headerLineNo: hasHeader ? first.startLine : null,
    fieldNames,
    hasUnclosedQuote: split.hasUnclosedQuote,
    totalRecords: items.length,
    rows,
    items,
    errors,
  };
}

function parsePasteText(text) {
  return analyzePasteText(text).rows;
}

function renderPastePreview() {
  const box = document.getElementById("pastePreview");
  if (!box) return;
  const text = document.getElementById("pasteArea").value;
  if (!text.trim()) {
    box.innerHTML = "";
    return;
  }
  const analysis = analyzePasteText(text);
  const badges = [];
  if (analysis.rows.length) badges.push(`<span class="paste-badge ok">인식 ${analysis.rows.length}건</span>`);
  else badges.push(`<span class="paste-badge err">인식 0건</span>`);
  if (analysis.errors.length) badges.push(`<span class="paste-badge err">오류 ${analysis.errors.length}행</span>`);
  badges.push(`<span class="paste-badge info">${analysis.hasHeader ? "헤더 자동 매칭" : "기본 10열 순서"}${analysis.mode === "markdown" ? " · 표 형식" : ""}</span>`);
  if (analysis.hasUnclosedQuote) badges.push(`<span class="paste-badge warn">닫히지 않은 따옴표(&quot;) 확인</span>`);
  if (analysis.items.some(x => x.mergedLines)) badges.push(`<span class="paste-badge warn">줄바꿈 행 자동 병합</span>`);

  const errHtml = analysis.errors.length
    ? `<ul class="paste-errors">${analysis.errors.slice(0, 10).map(err =>
        `<li><b>${esc(err.lineLabel)}</b> (데이터 ${err.index}번째) · ${esc(err.missing.join(", "))} 확인 필요<span class="paste-error-raw">${esc(err.rawPreview)}</span></li>`
      ).join("")}${analysis.errors.length > 10 ? `<li>외 오류 ${analysis.errors.length - 10}행 더 있음</li>` : ""}</ul>`
    : (analysis.hasHeader && analysis.totalRecords === 0
      ? `<ul class="paste-errors"><li>헤더 줄만 인식되었습니다. 등록할 데이터 행을 함께 붙여넣어 주세요.</li></ul>`
      : "");

  const validItems = analysis.items.filter(x => x.ok);
  const maxPreview = 20;
  const tableHtml = validItems.length
    ? `<div class="paste-preview-wrap"><table class="paste-preview-table"><thead><tr><th class="num">줄</th><th>관리번호</th><th>설비·S/N</th><th>품목</th><th class="num">수량</th><th>담당자</th><th>수주일</th></tr></thead><tbody>${
        validItems.slice(0, maxPreview).map(item => {
          const r = item.obj;
          const spec = [r.vud, r.line, r.process, r.eqp].filter(Boolean).join(" · ");
          const snText = r.sn ? `S/N ${r.sn}` : "S/N -";
          return `<tr>`
            + `<td class="num">${esc(item.lineLabel)}</td>`
            + `<td class="nowrap"><b>${esc(r.id)}</b></td>`
            + `<td>${esc(spec || "-")}<div class="paste-preview-meta">${esc(snText)}</div></td>`
            + `<td class="paste-preview-item">${esc(r.item)}</td>`
            + `<td class="num"><b>${Number(r.qty).toLocaleString("ko-KR")}</b></td>`
            + `<td class="nowrap">${esc(r.owner || "-")}</td>`
            + `<td class="nowrap">${esc(r.orderDate)}${item.orderDateDefaulted ? '<div class="paste-preview-meta">오늘 기본값</div>' : ""}</td>`
            + `</tr>`;
        }).join("")
      }</tbody></table>${validItems.length > maxPreview ? `<div class="paste-preview-more">상위 ${maxPreview}건 미리보기 중 (총 ${validItems.length}건 인식)</div>` : ""}</div>`
    : "";

  box.innerHTML = `<div class="paste-preview-head"><div class="paste-badges">${badges.join("")}</div></div>${errHtml}${tableHtml}`;
}

function openPasteModal(key, fromAdd = false) {
  if(!IS_OWNER)return;
  document.getElementById("pasteArea").value = "";
  renderPastePreview();
  document.getElementById("pasteModal").dataset.key = key;
  document.getElementById("pasteModal").dataset.fromAdd = fromAdd ? "1" : "0";
  document.getElementById("pasteModal").classList.add("open");
  document.getElementById("pasteArea").focus();
}
function closePasteModal(returnToAdd = false) {
  const modal = document.getElementById("pasteModal");
  modal.classList.remove("open");
  if (returnToAdd && modal.dataset.fromAdd === "1") document.getElementById("addModal").classList.add("open");
}
function convertPasteToForm() {
  const analysis = analyzePasteText(document.getElementById("pasteArea").value);
  const rows = analysis.rows;
  if (rows.length !== 1) {
    if (rows.length === 0 && analysis.errors.length) {
      const firstErr = analysis.errors[0];
      return showToast(`인식된 건이 없어요 (${firstErr.lineLabel}: ${firstErr.missing.join("/")} 확인)`);
    }
    return showToast("입력칸으로 변환하려면 발주서 한 건만 붙여넣어 주세요");
  }
  if (analysis.errors.length) {
    const firstErr = analysis.errors[0];
    if (!confirm(`오류 ${analysis.errors.length}행(${firstErr.lineLabel}: ${firstErr.missing.join("/")})이 함께 있습니다. 인식된 1건만 입력칸으로 변환할까요?`)) return;
  }
  const key = document.getElementById("pasteModal").dataset.key;
  closePasteModal();
  openAddModal(key);
  const row = rows[0];
  ["id","vud","line","process","eqp","sn","item","qty","orderDate","dueDate","owner","note"].forEach(field => {
    document.getElementById("f_" + field).value = row[field] == null ? "" : row[field];
  });
  document.getElementById("f_price").value = "";
  fetchPriceItems().then(items => {
    if (!document.getElementById("addModal").classList.contains("open")) return;
    const normalize = value => String(value || "").normalize("NFC").replace(/\\_/g, "_").replace(/\s+/g, " ").trim();
    const rowAlias = settlementItemAlias(row.item);
    const match = items.find(x => normalize(x.item) === normalize(row.item))
      || (rowAlias ? items.find(x => settlementItemAlias(x.item) === rowAlias) : null);
    if (match) {
      document.getElementById("f_price").value = match.price;
      document.getElementById("f_itemSelect").value = match.item;
      priceFromTable = true;
    }
  }).catch(() => {});
  showToast("발주서 한 건을 입력칸으로 변환했습니다. 확인 후 등록하세요");
}
function submitPasteModal() {
  if (actionBusy) return;
  const key = document.getElementById("pasteModal").dataset.key;
  const text = document.getElementById("pasteArea").value;
  const analysis = analyzePasteText(text);
  const rows = analysis.rows;
  if (!rows.length) {
    if (analysis.errors.length) {
      const firstErr = analysis.errors[0];
      showToast(`유효한 건을 찾지 못했어요 (${firstErr.lineLabel}: ${firstErr.missing.join("/")} 확인)`);
    } else {
      showToast("붙여넣은 내용에서 유효한 건을 찾지 못했어요 (관리번호/품목/수량 확인)");
    }
    return;
  }
  if (analysis.errors.length) {
    const firstErr = analysis.errors[0];
    if (!confirm(`오류 ${analysis.errors.length}행(${firstErr.lineLabel}: ${firstErr.missing.join("/")})은 제외하고 유효한 ${rows.length}건만 등록할까요?`)) return;
  }
  const autoOpen = Boolean(document.getElementById("pasteAutoWorkOrder")?.checked);
  const btn = document.getElementById("submitPasteBtn");
  actionBusy = true;
  if (btn) { btn.disabled = true; btn.textContent = "등록 중…"; }
  google.script.run.withSuccessHandler((updated) => {
    actionBusy = false;
    if (btn) { btn.disabled = false; btn.textContent = "여러 건 바로 등록"; }
    DATA[key] = updated;
    closePasteModal();
    renderStats(); renderTab(key); renderMonthly();
    showToast(`${rows.length}건 등록했습니다`);
    if (autoOpen) openWorkOrderModal(key, rows);
  }).withFailureHandler((e) => {
    actionBusy = false;
    if (btn) { btn.disabled = false; btn.textContent = "여러 건 바로 등록"; }
    showToast("오류: " + e.message);
  }).addRowsBulk(key, rows, ADMIN_PW);
}

let editState = null; // { key, rowIndex, original } — null이면 새 건 등록 모드
let priceFromTable = false;
let PRICE_ITEMS = null;
let priceItemsLoadedAt = 0;
let priceItemsPromise = null;

function fetchPriceItems() {
  if (PRICE_ITEMS && Date.now() - priceItemsLoadedAt < 60000) return Promise.resolve(PRICE_ITEMS);
  if (!priceItemsPromise) {
    priceItemsPromise = new Promise((resolve, reject) => {
      google.script.run.withSuccessHandler(resolve).withFailureHandler(reject).getPriceTable(ADMIN_PW);
    }).then((items) => {
      PRICE_ITEMS = items;
      priceItemsLoadedAt = Date.now();
      return items;
    }).finally(() => { priceItemsPromise = null; });
  }
  return priceItemsPromise;
}

async function exportPriceListXlsx() {
  if (!IS_OWNER) return;
  try {
    await ensureXlsx();
    const items = await fetchPriceItems();
    const aoa = [["품목", "단가"], ...items.map(r => [r.item, Number(r.price)])];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = [{ wch: 46 }, { wch: 15 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "단가표");
    XLSX.writeFile(wb, `YHT_단가표_${TODAY}.xlsx`);
    showToast(`단가표 ${items.length}건을 엑셀로 저장했습니다`);
  } catch (e) {
    showToast("단가표 저장 오류: " + e.message);
  }
}

async function importPriceListFile(file) {
  if (!IS_OWNER || !file) return;
  try {
    await ensureXlsx();
    const bytes = await file.arrayBuffer();
    const wb = XLSX.read(bytes, { type: "array" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
    const parsed = [];
    for (let i = 0; i < rows.length; i++) {
      const cells = rows[i];
      if (!cells || !cells.length) continue;
      const item = String(cells[0] ?? "").trim();
      const rawPrice = String(cells[1] ?? "").replace(/[,\s₩원]/g, "").trim();
      if (!item || (i === 0 && /품목|item/i.test(item) && /단가|price/i.test(String(cells[1] ?? "")))) continue;
      const price = Number(rawPrice);
      if (!Number.isFinite(price) || price < 0) continue;
      parsed.push({ item, price });
    }
    if (!parsed.length) return showToast("엑셀에서 유효한 (품목, 단가) 행을 찾지 못했어요");
    if (!confirm(`엑셀에서 인식한 ${parsed.length}개 품목 단가를 반영할까요? (동일 품목명은 단가가 갱신됩니다)`)) return;
    google.script.run.withSuccessHandler((updated) => {
      PRICE_ITEMS = updated;
      priceItemsLoadedAt = Date.now();
      renderPriceList(false);
      showToast(`단가표 ${parsed.length}건을 반영했습니다`);
    }).withFailureHandler((e) => showToast("오류: " + e.message)).importPriceItems(parsed, ADMIN_PW);
  } catch (e) {
    showToast("엑셀 읽기 오류: " + e.message);
  }
}

function addOrUpdatePriceFromBar() {
  const itemEl = document.getElementById("newPriceItem");
  const priceEl = document.getElementById("newPriceValue");
  const item = itemEl.value.trim();
  const price = Number(String(priceEl.value).replace(/[,\s₩원]/g, ""));
  if (!item) return showToast("품목명을 입력해 주세요");
  if (!Number.isFinite(price) || price < 0) return showToast("단가를 숫자로 입력해 주세요");
  google.script.run.withSuccessHandler((updated) => {
    PRICE_ITEMS = updated;
    priceItemsLoadedAt = Date.now();
    renderPriceList(false);
    showToast("단가를 저장했습니다");
  }).withFailureHandler((e) => showToast("오류: " + e.message)).savePriceItem({ item, price }, ADMIN_PW);
}

function editPriceItemRow(id) {
  const target = (PRICE_ITEMS || []).find(x => x.id === id);
  if (!target) return;
  const nextItem = prompt("품목명", target.item);
  if (nextItem === null) return;
  const nextPriceStr = prompt(`"${nextItem.trim()}" 단가 (원)`, String(target.price));
  if (nextPriceStr === null) return;
  const nextPrice = Number(String(nextPriceStr).replace(/[,\s₩원]/g, ""));
  if (!nextItem.trim() || !Number.isFinite(nextPrice) || nextPrice < 0) {
    return showToast("품목명과 숫자 단가를 올바르게 입력해 주세요");
  }
  google.script.run.withSuccessHandler((updated) => {
    PRICE_ITEMS = updated;
    priceItemsLoadedAt = Date.now();
    renderPriceList(false);
    showToast("단가를 수정했습니다");
  }).withFailureHandler((e) => showToast("오류: " + e.message)).savePriceItem({ id, item: nextItem.trim(), price: nextPrice }, ADMIN_PW);
}

function deletePriceItemRow(id) {
  const target = (PRICE_ITEMS || []).find(x => x.id === id);
  if (!target) return;
  if (!confirm(`"${target.item}" 단가를 삭제할까요? (기존 수주 내역 단가는 변경되지 않습니다)`)) return;
  google.script.run.withSuccessHandler((updated) => {
    PRICE_ITEMS = updated;
    priceItemsLoadedAt = Date.now();
    renderPriceList(false);
    showToast("단가를 삭제했습니다");
  }).withFailureHandler((e) => showToast("오류: " + e.message)).deletePriceItem(id, ADMIN_PW);
}

async function renderPriceList(refresh=false){
  const panel=document.getElementById("tab-prices");
  const tools = IS_OWNER
    ? '<button type="button" class="filter-btn" onclick="exportPriceListXlsx()">엑셀 저장</button>'
      + '<button type="button" class="filter-btn" onclick="priceImportInput.click()">엑셀 반영</button>'
      + '<button type="button" class="filter-btn" onclick="renderPriceList(true)">새로고침</button>'
    : "";
  panel.innerHTML=`<div class="panel"><div class="layout-tools"><strong>단가리스트</strong><div class="row">${tools}</div></div><div id="priceListBody" style="padding:0 14px 14px">${IS_OWNER?"단가표를 불러오는 중…":"단가리스트를 보려면 관리자 모드로 전환해 주세요."}</div></div>`;
  if(!IS_OWNER)return;
  const body=panel.querySelector("#priceListBody");
  if(refresh)priceItemsLoadedAt=0;
  try{
    const items=await fetchPriceItems();
    if(!body.isConnected)return;
    const addBar = `<div class="price-add-bar"><input id="newPriceItem" placeholder="새 품목명 (기존 품목명 입력 시 단가 갱신)" style="flex:1;min-width:180px"><input id="newPriceValue" type="number" min="0" placeholder="단가(원)" style="width:130px"><button type="button" class="btn-primary" onclick="addOrUpdatePriceFromBar()">저장</button></div>`;
    const table = items.length
      ? `<table class="agg"><thead><tr><th>품목</th><th>단가</th><th style="width:96px">관리</th></tr></thead><tbody>${items.map(r=>`<tr><td>${esc(r.item)}</td><td>${won(r.price)}</td><td><span class="price-row-actions"><button type="button" onclick="editPriceItemRow(${r.id})">수정</button><button type="button" class="danger" onclick="deletePriceItemRow(${r.id})">삭제</button></span></td></tr>`).join("")}</tbody></table>`
      : "등록된 단가가 없습니다.";
    body.innerHTML = addBar + table;
  }catch(e){if(body.isConnected)body.textContent="단가표를 불러오지 못했어요. "+e.message;}
}
function renderPriceChoices(items) {
  const select = document.getElementById("f_itemSelect");
  const chosen = select.value;
  select.replaceChildren(new Option("직접 입력하거나 품목을 선택하세요", ""));
  items.forEach(({item, price}) => {
    const option = new Option(`${item} · ${Number(price).toLocaleString("ko-KR")}원`, item);
    option.dataset.price = String(price);
    select.add(option);
  });
  select.value = items.some(x => x.item === chosen) ? chosen : "";
  select.disabled = false;
}

function loadPriceChoices() {
  const select = document.getElementById("f_itemSelect");
  select.value = "";
  if (PRICE_ITEMS) renderPriceChoices(PRICE_ITEMS);
  else {
    select.replaceChildren(new Option("단가표 불러오는 중...", ""));
    select.disabled = true;
  }
  fetchPriceItems().then((items) => {
    if (document.getElementById("addModal").classList.contains("open")) renderPriceChoices(items);
  }).catch((e) => {
    if (!PRICE_ITEMS) select.replaceChildren(new Option("단가표를 불러오지 못했습니다", ""));
    showToast("단가표 오류: " + e.message);
  });
}

document.getElementById("f_itemSelect").onchange = (e) => {
  const select = e.target;
  if (!select.value) return;
  const item = select.value;
  const price = Number(select.selectedOptions[0].dataset.price);
  document.getElementById("f_item").value = item;
  document.getElementById("f_price").value = price;
  priceFromTable = true;
};
document.getElementById("f_item").oninput = () => {
  priceFromTable = false;
  document.getElementById("f_itemSelect").value = "";
  document.getElementById("f_price").value = "";
};
document.getElementById("f_price").oninput = () => { priceFromTable = false; };

function openAddModal(defaultKey) {
  editState = null;
  priceFromTable = false;
  document.getElementById("addModalTitle").textContent = "➕ 새 건 등록";
  document.getElementById("f_gubun_field").style.display = "";
  document.getElementById("f_status_field").style.display = "";
  document.getElementById("f_doneDate_field").style.display = "none";
  document.getElementById("pasteFromAddBtn").style.display = "";
  const woWrap = document.getElementById("addAutoWorkOrderWrap");
  if (woWrap) woWrap.style.display = "";
  document.getElementById("f_gubun").disabled = false;
  document.getElementById("f_gubun").value = defaultKey;
  ["f_id","f_vud","f_line","f_process","f_eqp","f_sn","f_item","f_price","f_dueDate","f_owner","f_note"].forEach(id => document.getElementById(id).value = "");
  document.getElementById("f_qty").value = 1;
  document.getElementById("f_orderDate").value = TODAY;
  document.getElementById("f_status").value = "대기";
  document.getElementById("addModal").classList.add("open");
  loadPriceChoices();
}

function openEditModal(key, rowIndex) {
  if(!IS_OWNER)return;
  const row = DATA[key].find(r => r.rowIndex === rowIndex);
  if (!row) return;
  editState = { key: key, rowIndex: rowIndex, original: row };
  priceFromTable = false;
  document.getElementById("addModalTitle").textContent = "✏️ 건 수정 (" + row.id + ")";
  // 구분/상태는 수정 화면에서 바꾸지 않음 (구분은 시트 이동이 필요해서, 상태는 납품처리/취소 버튼으로만 변경)
  document.getElementById("f_gubun_field").style.display = "none";
  document.getElementById("f_status_field").style.display = "none";
  document.getElementById("pasteFromAddBtn").style.display = "none";
  const woWrap = document.getElementById("addAutoWorkOrderWrap");
  if (woWrap) woWrap.style.display = "none";
  document.getElementById("f_doneDate_field").style.display = row.status === "완료" ? "" : "none";
  document.getElementById("f_doneDate").value = row.doneDate || "";
  document.getElementById("f_id").value = row.id || "";
  document.getElementById("f_vud").value = row.vud || "";
  document.getElementById("f_line").value = row.line || "";
  document.getElementById("f_process").value = row.process || "";
  document.getElementById("f_eqp").value = row.eqp || "";
  document.getElementById("f_sn").value = row.sn || "";
  document.getElementById("f_item").value = row.item || "";
  document.getElementById("f_qty").value = row.qty || 1;
  document.getElementById("f_price").value = row.price === "" || row.price == null ? "" : row.price;
  document.getElementById("f_orderDate").value = row.orderDate || "";
  document.getElementById("f_dueDate").value = row.dueDate || "";
  document.getElementById("f_owner").value = row.owner || "";
  document.getElementById("f_note").value = row.note || "";
  document.getElementById("addModal").classList.add("open");
  loadPriceChoices();
}

function closeAddModal() { document.getElementById("addModal").classList.remove("open"); }

function submitAdd() {
  if (actionBusy) return;
  const key = editState ? editState.key : document.getElementById("f_gubun").value;
  const data = {
    id: document.getElementById("f_id").value.trim(),
    vud: document.getElementById("f_vud").value.trim(),
    line: document.getElementById("f_line").value.trim(),
    process: document.getElementById("f_process").value.trim(),
    eqp: document.getElementById("f_eqp").value.trim(),
    sn: document.getElementById("f_sn").value.trim(),
    item: document.getElementById("f_item").value.trim(),
    qty: Number(document.getElementById("f_qty").value) || 0,
    price: document.getElementById("f_price").value === "" ? "" : Number(document.getElementById("f_price").value),
    priceFromTable: priceFromTable,
    orderDate: document.getElementById("f_orderDate").value,
    dueDate: document.getElementById("f_dueDate").value,
    owner: document.getElementById("f_owner").value.trim(),
    status: editState ? editState.original.status : document.getElementById("f_status").value,
    doneDate: editState && editState.original.status === "완료" ? document.getElementById("f_doneDate").value : "",
    billing: editState ? editState.original.billing : "",
    note: document.getElementById("f_note").value.trim(),
  };
  if (!data.id || !data.item || !data.qty || !data.orderDate) {
    showToast("관리번호/품목/수량/수주일은 필수예요");
    return;
  }
  const isNew = !editState;
  const autoOpen = isNew && Boolean(document.getElementById("addAutoWorkOrder")?.checked);
  const btn = document.getElementById("submitAddBtn");
  const prevLabel = btn ? btn.textContent : "등록";
  actionBusy = true;
  if (btn) { btn.disabled = true; btn.textContent = "저장 중…"; }
  const done = (rows, msg) => {
    actionBusy = false;
    if (btn) { btn.disabled = false; btn.textContent = prevLabel; }
    DATA[key] = rows;
    closeAddModal();
    renderStats(); renderTab(key); renderMonthly();
    showToast(msg);
    if (autoOpen) openWorkOrderModal(key, [data]);
  };
  const fail = (e) => {
    actionBusy = false;
    if (btn) { btn.disabled = false; btn.textContent = prevLabel; }
    showToast("오류: " + e.message);
  };
  if (editState) {
    google.script.run.withSuccessHandler((rows) => done(rows, "수정했습니다")).withFailureHandler(fail).updateRow(key, editState.rowIndex, data, ADMIN_PW);
  } else {
    google.script.run.withSuccessHandler((rows) => done(rows, "새 건을 등록했습니다")).withFailureHandler(fail).addRow(key, data, ADMIN_PW);
  }
}

document.getElementById("cancelAddBtn").onclick = closeAddModal;
document.getElementById("submitAddBtn").onclick = submitAdd;
document.getElementById("pasteFromAddBtn").onclick = () => {
  const key = document.getElementById("f_gubun").value;
  closeAddModal();
  openPasteModal(key, true);
};
document.getElementById("pasteArea").addEventListener("input", renderPastePreview);
document.getElementById("cancelPasteBtn").onclick = () => closePasteModal(true);
document.getElementById("convertPasteBtn").onclick = convertPasteToForm;
document.getElementById("submitPasteBtn").onclick = submitPasteModal;
document.getElementById("closeStatementBtn").onclick = closeStatementModal;
document.getElementById("saveSupplierBtn").onclick = saveStatementSupplier;
document.getElementById("printStatementBtn").onclick = printStatement;
document.getElementById("downloadStatementXlsxBtn").onclick = downloadStatementXlsx;
document.getElementById("closeWorkOrderBtn").onclick = closeWorkOrderModal;
document.getElementById("saveWorkOrderDefaultsBtn").onclick = saveWorkOrderDefaults;
document.getElementById("printWorkOrderBtn").onclick = printWorkOrder;
["wo_date","wo_subject","wo_due","wo_manager","wo_client","wo_dept","wo_extra"].forEach(id => {
  document.getElementById(id).addEventListener("input", renderWorkOrderSheet);
});
["st_issueDate","sup_company","sup_bizNo","sup_ceo","sup_address","sup_bizType","sup_bizItem","rec_company","rec_bizNo","rec_ceo","rec_address","rec_bizType","rec_bizItem"].forEach(id => {
  document.getElementById(id).addEventListener("input", renderStatementSheet);
});

const priceImportInput = document.createElement("input");
priceImportInput.type = "file";
priceImportInput.accept = ".xlsx,.xls";
priceImportInput.style.display = "none";
document.body.appendChild(priceImportInput);
priceImportInput.onchange = (e) => {
  const file = e.target.files[0]; priceImportInput.value = "";
  if (file) importPriceListFile(file);
};

const settlementFileInput = document.createElement("input");
settlementFileInput.type = "file";
settlementFileInput.accept = ".xlsx,.xls";
settlementFileInput.style.display = "none";
document.body.appendChild(settlementFileInput);
document.getElementById("importSettlementBtn").onclick = () => settlementFileInput.click();
settlementFileInput.onchange = (e) => {
  const file=e.target.files[0]; settlementFileInput.value='';
  if(file) uploadSettlement(file);
};

document.getElementById("loginForm").addEventListener("submit", (e) => {
  e.preventDefault();
  const input = document.getElementById("loginPassword");
  const errEl = document.getElementById("loginError");
  const btn = document.getElementById("loginSubmitBtn");
  const pw = input.value;
  if (!pw) { errEl.textContent = "비밀번호를 입력해 주세요."; return; }
  errEl.textContent = "";
  btn.disabled = true;
  btn.textContent = "확인 중…";
  google.script.run.withSuccessHandler(() => {
    btn.disabled = false;
    btn.textContent = "로그인";
    input.value = "";
    loadData();
  }).withFailureHandler((err) => {
    btn.disabled = false;
    btn.textContent = "로그인";
    errEl.textContent = err?.message || "로그인에 실패했습니다.";
    input.focus();
    input.select();
  }).login(pw);
});

document.querySelectorAll(".nav-btn[data-tab]").forEach(b => { b.onclick = () => switchTab(b.dataset.tab); });
document.getElementById("roleBadge").onclick = doLogout;
const yhtGuide=document.getElementById("yht-guide-dialog");
document.getElementById("openYhtGuide").onclick=()=>{if(!yhtGuide.open)yhtGuide.showModal();};
document.getElementById("closeYhtGuide").onclick=()=>yhtGuide.close();
document.addEventListener("click",event=>{
  document.querySelectorAll(".layout-more[open]").forEach(menu=>{
    if(!menu.contains(event.target)||event.target.closest(".layout-more button"))menu.open=false;
  });
});
document.addEventListener("keydown",event=>{
  if(event.key==="Escape")document.querySelectorAll(".layout-more[open]").forEach(menu=>{menu.open=false;menu.querySelector("summary").focus();});
});

loadData();
if ('serviceWorker' in navigator && location.protocol === 'https:') {
  let hadController = Boolean(navigator.serviceWorker.controller);
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (hadController) {
      const banner = document.getElementById('updateBanner');
      if (banner) banner.hidden = false;
    }
    hadController = true;
  });
  window.addEventListener('load', () => navigator.serviceWorker.register('/service-worker.js').catch(() => {}));
}
