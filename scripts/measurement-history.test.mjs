// 측정 이력 탭: SharePoint 측정 기록에서 월별 이력을 만드는 규칙을 검증합니다.
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { createRequire } from "node:module";
import { transformWithOxc } from "vite";

const require=createRequire(import.meta.url);
const projectRoot=path.resolve(path.dirname(fileURLToPath(import.meta.url)),"..");
const sourcePath=path.join(projectRoot,"app.jsx");
const url=name=>pathToFileURL(require.resolve(name)).href;
let source=(await fs.readFile(sourcePath,"utf8")).replace('from "react"',`from "${url("react")}"`).replace('from "xlsx"',`from "${url("xlsx")}"`);
source+=`\nexport {
  buildRuntimeFromSharePoint,deriveReplacementRelations,deriveRuntimeWorkflow,applyCurrentRiskPolicy,applyPeriodBasedCategories,
  buildMeasurementHistory,historyRowsByMeasurement,historySummary,historyChartBar,historyMonthOf,historyFilterValues,historyRowMatchesFilters,
  historyGapText,historyDate,excelSafeCell,itemAllPeriods,isRetiredHistoryItem,isDiscontinueRequestItem
};`;
const transformed=await transformWithOxc(source,sourcePath,{lang:"jsx",jsx:{runtime:"automatic"}});
const code=transformed.code.replace('from "react/jsx-runtime"',`from "${url("react/jsx-runtime")}"`);
const app=await import(`data:text/javascript;base64,${Buffer.from(code).toString("base64")}#measurement-history`);

const now=new Date();
const iso=(monthOffset,day)=>{const d=new Date(now.getFullYear(),now.getMonth()+monthOffset,day);return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;};
const items=[],measurements=[],elements=[];
const addItem=(code,extra={})=>items.push({id:String(items.length+1),fields:{Title:`ITEM_${code}`,field_1:code,field_2:`품목 ${code}`,field_3:code,field_4:"Auxiliary Materials",field_5:"Assembly",field_6:"Others",field_8:"직접접촉+비잔류",field_9:"ExistingActive",field_10:true,...extra}});
const addMeasurement=(code,date,role,periodNo,{raw="ND",attemptNo=1,parent=null,suffix="01"}={})=>{
  const id=`${code}_${date.replaceAll("-","")}_${suffix}`;
  measurements.push({id:String(measurements.length+1),fields:{Title:id,field_1:`ITEM_${code}`,Measured_Date:`${date}T00:00:00Z`,field_3:role,field_4:attemptNo,field_5:parent,field_7:`Sheet1 [[MXKPCS:Period_No=${periodNo}]]`}});
  ["Pb","Hg","Cr","Cd","Cl","Br"].forEach(el=>elements.push({fields:{Title:id,field_1:el,field_2:el==="Pb"?raw:"ND",field_3:"",field_4:""}}));
  return id;
};
// 최초 측정만 있는 품목
addItem("A",{field_8:"비접촉"});
addMeasurement("A",iso(-6,10),"Initial",0,{raw:"100"});
const build=()=>{
  const runtime=app.buildRuntimeFromSharePoint({lists:{XRF_Items:items,XRF_Measurements:measurements,XRF_ElementResults:elements}});
  return app.applyPeriodBasedCategories(app.deriveReplacementRelations(runtime.items).map(app.applyCurrentRiskPolicy));
};
// P1 기한 내, P2 미측정, P3 지연, P4 기한 내 + 재측정. 월 1회 품목은 "NG(H) + 직접접촉" = 사용 불허 → 월 1회 정책을 이용합니다.
addItem("M1",{field_8:"직접접촉+잔류"});
addMeasurement("M1",iso(-6,10),"Initial",0,{raw:"900"});
addMeasurement("M1",iso(-5,8),"Periodic",1);
addMeasurement("M1",iso(-3,14),"Periodic",3);
const p4=addMeasurement("M1",iso(-2,9),"Periodic",4);
addMeasurement("M1",iso(-2,20),"Retest",4,{attemptNo:2,parent:p4});
// 단종 품목: 과거 측정과 마감일은 남고 종료 이후 주기는 만들지 않습니다.
addItem("D1",{field_8:"직접접촉+잔류",field_9:"Discontinued",Lifecycle_End_Date:`${iso(-3,20)}T00:00:00Z`});
addMeasurement("D1",iso(-6,10),"Initial",0,{raw:"900"});
addMeasurement("D1",iso(-5,9),"Periodic",1);

const all=build();
const rows=app.buildMeasurementHistory(all);
const of=code=>rows.filter(r=>r.code===code);
const pick=(code,pn)=>of(code).find(r=>r.pn===pn);
const cycle=code=>all.find(i=>i.code===code).cycle;
assert.equal(cycle("M1"),"Monthly");

assert.equal(pick("M1","R").status,"reference");
assert.equal(pick("M1","R").due,null,"최초 측정에는 마감일을 만들지 않는다");
assert.equal(pick("M1","P1").status,"ok");
assert.equal(pick("M1","P1").due,iso(-5,10));
assert.equal(pick("M1","P2").status,"overdue","이후 주기를 측정해도 빠진 주기는 이력에 남는다");
assert.equal(pick("M1","P3").status,"late");
assert.equal(pick("M1","P4").status,"ok","재측정일이 최초 측정의 이행 판정을 바꾸지 않는다");
assert.equal(pick("M1","P4").attempts.length,2);
assert.equal(pick("M1","P4").done,iso(-2,9));
assert.equal(app.historyGapText(pick("M1","P1")),"D-2");
assert.equal(app.historyGapText(pick("M1","P3")),"D+4");
assert.equal(app.historyGapText(pick("M1","P2")),"—");
for(const status of ["overdue","due_soon","upcoming","reference","nodue","retest","substituted"]){
  const row={status,due:iso(-1,10),done:["substituted","retest"].includes(status)?iso(-1,12):null};
  assert.equal(app.historyGapText(row),"—",status);
  assert.deepEqual(app.historyFilterValues([row],"hGap"),["—"]);
}

const currentMonth=iso(0,1).slice(0,7);
assert.ok(rows.every(r=>r.done||r.due.slice(0,7)<=currentMonth),"미래 달의 미측정 주기는 제외한다");

assert.equal(pick("D1","P1").status,"ok","단종 품목의 과거 Pn과 마감일을 복원한다");
assert.equal(pick("D1","P1").due,iso(-5,10));
assert.ok(of("D1").every(r=>r.done||r.due<=iso(-3,20)),"단종일 이후 주기는 만들지 않는다");

const measured=app.historyRowsByMeasurement(rows);
assert.equal(measured.length,measurements.length,"측정월 기준은 저장된 측정을 빠짐없이 한 번씩 센다");
assert.equal(new Set(measured.map(r=>r.measurementId)).size,measurements.length);
assert.equal(measured.filter(r=>r.status==="retest").length,1);

const initialRows=rows.filter(r=>r.status==="reference");
assert.equal(app.historySummary(initialRows,"due").total,0,"최초 측정은 정기 마감 대상에서 제외한다");
for(const basis of ["due","done"]){
  assert.deepEqual(app.historyChartBar([],basis),{count:0,reference:0,regular:0,late:0,open:0});
  assert.deepEqual(app.historyChartBar(initialRows,basis),{count:3,reference:3,regular:0,late:0,open:0});
}
const mixed=[...initialRows,pick("M1","P1"),pick("M1","P2"),pick("M1","P3")];
assert.deepEqual(app.historyChartBar(mixed,"due"),{count:6,reference:3,regular:1,late:1,open:1});
assert.deepEqual(app.historyChartBar(app.historyRowsByMeasurement(mixed),"done"),{count:5,reference:3,regular:1,late:1,open:0});
assert.equal(app.historyChartBar(measured,"done").count,measurements.length,"최초 측정과 재측정을 중복 집계하지 않는다");

const p2Month=rows.filter(r=>r.code==="M1"&&app.historyMonthOf(r,"due")===iso(-4,1).slice(0,7));
const summary=app.historySummary(p2Month,"due");
assert.deepEqual([summary.total,summary.done,summary.open,summary.overdue],[1,0,1,1]);
for(const m of new Set(rows.map(r=>app.historyMonthOf(r,"due")))){
  const s=app.historySummary(rows.filter(r=>app.historyMonthOf(r,"due")===m),"due");
  assert.equal(s.done+s.open,s.total,`${m}: 완료 + 미측정 = 마감 대상`);
  assert.equal(s.ok+s.late,s.done,`${m}: 기한 내 + 지연 = 완료`);
}
// 헤더 필터: 값 정렬, 열 안에서는 OR, 열 사이는 AND
assert.deepEqual(app.historyFilterValues(of("M1"),"hPn").slice(0,3),["R","P1","P2"]);
const filtered=rows.filter(r=>app.historyRowMatchesFilters(r,{hCode:["M1"],hStatus:["ok","late"]}));
assert.deepEqual(filtered.map(r=>r.pn),["P1","P3","P4"]);
assert.equal(rows.filter(r=>app.historyRowMatchesFilters(r,{})).length,rows.length,"빈 필터는 전체를 보여 준다");
if(process.env.HISTORY_PAYLOAD) await fs.writeFile(process.env.HISTORY_PAYLOAD,JSON.stringify({ok:true,lists:{XRF_Items:items,XRF_Measurements:measurements,XRF_ElementResults:elements}}));

// 운영 API와 동일한 필드로 월말, 결측값, 재측정, 대체, 마감이 없는 경우를 검증합니다.
function fromPayload(payload){
  const db=app.buildRuntimeFromSharePoint(payload);
  const base=app.deriveReplacementRelations([...db.requestItems,...db.items]).map(app.applyCurrentRiskPolicy);
  return app.applyPeriodBasedCategories(base).map(item=>({...item,__workflow:app.deriveRuntimeWorkflow(item,db.precisionOverrides,{})}));
}
// SharePoint 재조회 때도 R에서 정한 주기가 유지되어야 합니다.
const cycleWith=(periodic,fields={})=>{
  const first=measurements.find(m=>m.fields.field_1==="ITEM_M1"&&m.fields.field_3==="Initial");
  const item={...items[1],fields:{...items[1].fields,...fields}};
  const later=periodic.map(([date,num],i)=>({fields:{Title:`LATER_${i}`,field_1:"ITEM_M1",
    Measured_Date:date,field_3:"Periodic",Period_No:num}}));
  const [result]=fromPayload({lists:{XRF_Items:[item],XRF_Measurements:[first,...later],XRF_ElementResults:elements}});
  return result.cycle;
};
assert.equal(cycleWith([]),"Monthly");
assert.equal(cycleWith([[iso(-1,10),1]]),"Monthly","최초 측정 5개월 뒤에 P1을 등록해도 월간 주기를 유지한다");
assert.equal(cycleWith([[iso(-1,10),1],[iso(0,10),2]],{Registered_Cycle:"Annual"}),"Annual");
assert.equal(cycleWith([[iso(-1,10),null]]),"Semiannual","이관된 반기 주기를 복원한다");
assert.equal(cycleWith([[iso(-1,10),null],[iso(0,10),2]]),"Semiannual","추가 측정 간격이 짧아도 반기 주기를 유지한다");
function fixture(records,extra={}){
  const XRF_Measurements=records.map(([date,role,period,id,parent],idx)=>({fields:{
    Title:id??`TEST_${idx}`,field_1:"ITEM_M1",Measured_Date:date,field_3:role,Period_No:period,field_5:parent,
  }}));
  const [item]=fromPayload({lists:{XRF_Items:[items[1]],XRF_Measurements}});
  return {...item,registeredCycle:"Monthly",...extra};
}
const history=item=>app.buildMeasurementHistory([item]);
const period=(list,pn)=>list.find(r=>r.pn===pn&&r.due);
const ref=["2024-01-31","Initial",0,"ref"];
const endMonth=fixture([ref,["2024-02-29","Periodic",1,"one"],["2024-03-01","Retest",1,"again","one"],["2024-04-01","Periodic",2]]);
const endRows=history(endMonth);
assert.equal(period(endRows,"P1").due,"2024-02-29");
assert.equal(app.historyGapText(period(endRows,"P1")),"D-DAY");
assert.equal(period(endRows,"P2").due,"2024-03-31");
assert.equal(app.historyGapText(period(endRows,"P2")),"D+1");
assert.equal(period(endRows,"P1").xrf,"확인 필요","원소 결과 누락을 OK로 표시하지 않는다");
assert.equal(app.historySummary(app.historyRowsByMeasurement(endRows),"done").retest,1);
assert.equal(app.historyRowsByMeasurement(endRows).find(r=>r.status==="retest").done,"2024-03-01");
assert.equal(period(history(fixture([ref],{registeredCycle:"Semiannual"})),"P1").due,"2024-07-31");
const annual=history(fixture([["2024-02-29","Initial",0],["2025-01-01","Periodic"],["2025-10-01","Periodic"]],{registeredCycle:"Annual"}));
assert.equal(period(annual,"P1").due,"2025-02-28");
assert.equal(period(annual,"P1").done,"2025-01-01");
assert.equal(period(annual,"P1").attempts.length,2);
assert.equal(app.historyRowsByMeasurement(annual).length,3);
const across=history(fixture([["2023-11-30","Initial",0],["2024-01-05","Periodic",1,"cross"],["2025-01-01","Retest",1,"retry","cross"]]));
assert.equal(app.historyMonthOf(period(across,"P1"),"due"),"2023-12");
assert.deepEqual(app.historyRowsByMeasurement(across).map(r=>app.historyMonthOf(r,"done")),["2023-11","2024-01","2025-01"]);
const noCycle=history({...endMonth,type:"Facility"});
assert.equal(app.historySummary(noCycle).total,0);
assert.equal(app.historyRowsByMeasurement(noCycle).length,4);
assert.equal(app.historySummary(noCycle).last,null);
assert.equal(app.historyRowsByMeasurement([...endRows,...endRows]).length,4);
assert.equal(app.historyRowsByMeasurement(history(fixture([ref,["2024-02-28","Periodic",1,"dupe"],["2024-02-28","Periodic",1,"dupe"]]))).length,2);
assert.equal(app.historyRowsByMeasurement(history(fixture([ref,["2024-02-28","Periodic",1,""]]))).length,1);
assert.equal(app.historyRowsByMeasurement(history(fixture([ref,["2024-02-28","Periodic",1],["2024-02-28","Periodic",1]]))).length,3);
const onDate=history(fixture([[iso(-1,1),"Initial",0]]));
assert.equal(period(onDate,"P1").status,now.getDate()===1?"due_soon":"overdue");
assert.equal(period(onDate,"P2"),undefined,"다음 달의 미측정 주기는 제외한다");
const today=iso(0,now.getDate());
const dueToday=history(fixture([[iso(-48,now.getDate()),"Initial",0]],{registeredCycle:"Annual"}));
assert.equal(period(dueToday,"P4").due,today);
assert.equal(period(dueToday,"P4").status,"due_soon");
assert.deepEqual(app.buildMeasurementHistory([null,{...endMonth,lifecycle:"Cancelled"},{...endMonth,_isRequestRecord:true}]),[]);
assert.deepEqual(app.buildMeasurementHistory(null),[]);
assert.deepEqual(history(fixture([])),[]);
for(const bad of ["2025-02-29","2024-04-31","2024-13-02","invalid","",null]){
  assert.equal(app.historyDate(bad),null);
  const invalid=history(fixture([ref,[bad,"Periodic",1]]));
  assert.equal(period(invalid,"P1").status,"overdue");
  assert.equal(app.historyRowsByMeasurement(invalid).length,1);
  assert.deepEqual(history(fixture([[bad,"Initial",0]])),[]);
}
assert.equal(app.historyDate("2024-02-29T00:00:00Z"),"2024-02-29");
const orphan=history(fixture([ref,["2024-02-27","Retest",1,"orphan","missing"]]));
assert.equal(period(orphan,"P1").status,"overdue");
assert.equal(app.historyRowsByMeasurement(orphan).find(r=>r.measurementId==="orphan").status,"retest");
const missingR=history(fixture([["2024-01-30","Periodic",2]]));
assert.deepEqual(missingR.map(r=>r.status),["nodue"]);
const ceased=history({...endMonth,lifecycle:"ReplacedOld",lifecycleEndDate:null});
assert.ok(ceased.every(r=>r.done),"종료일이 없으면 미측정 주기를 추정하지 않는다");
const stopped=history({...endMonth,lifecycle:"Discontinued",lifecycleEndDate:"2024-12-31",__workflow:{precision:{result:"NG",confirmedAt:"2024-04-30"}}});
assert.ok(stopped.every(r=>r.done||r.due<="2024-04-30"));
const event={periodNo:1,eventType:"SUBSTITUTED",status:"ACTIVE",effectiveDate:"2024-02-20"};
const original=fixture([ref],{periodEvents:[event]});
assert.equal(period(history(original),"P1").status,"substituted");
assert.equal(app.historyRowsByMeasurement(history(original)).length,1,"적용일만 있는 대체 처리는 실제 측정이 아니다");
const substitute=fixture([["2024-02-18","Initial",0,"sub"]],{code:"SUB"});
const linked={...original,periodEvents:[{...event,linkedMeasurement:substitute.latest,substitutePartNumber:"SUB"}]};
const combined=app.historyRowsByMeasurement(app.buildMeasurementHistory([linked,substitute]));
assert.equal(combined.length,2);
assert.equal(combined.find(r=>r.measurementId==="sub").code,"SUB");
assert.equal(app.excelSafeCell("=1+1"),"'=1+1");
assert.equal(app.excelSafeCell("  @test"),"'  @test");
assert.equal(app.excelSafeCell("a".repeat(33000)).length,32767);

// 선택한 로컬 API 응답 전체를 대조합니다. 원본 데이터와 품번은 출력하거나 저장하지 않습니다.
if(process.env.HISTORY_VERIFY_FILE){
  const payload=JSON.parse(await fs.readFile(process.env.HISTORY_VERIFY_FILE,"utf8"));
  const raw=payload.lists.XRF_Measurements.map(r=>r.fields);
  const sourceItems=fromPayload(payload);
  const data=app.buildMeasurementHistory(sourceItems);
  const actual=app.historyRowsByMeasurement(data);
  const byId=new Map(raw.map(m=>[m.Title,m]));
  assert.equal(actual.length,raw.length);
  assert.equal(new Set(actual.map(r=>r.measurementId)).size,raw.length);
  for(const row of actual){
    const m=byId.get(row.measurementId);
    assert.ok(m && row.item.itemId===m.field_1 && row.done===m.Measured_Date.slice(0,10),"원본 측정 ID·품목·날짜 대조 실패");
  }
  for(const [month,group] of Object.entries(Object.groupBy(data,r=>app.historyMonthOf(r,"due")))){
    const s=app.historySummary(group);
    const bar=app.historyChartBar(group,"due");
    assert.equal(bar.count,s.total+s.reference,month);
    assert.equal(bar.regular,s.ok,month);
    assert.equal(s.done+s.open,s.total,month);
    assert.equal(s.ok+s.late,s.done,month);
  }
  for(const [month,group] of Object.entries(Object.groupBy(actual,r=>app.historyMonthOf(r,"done")))){
    const bar=app.historyChartBar(group,"done");
    assert.equal(bar.count,group.length,month);
    assert.equal(bar.reference,raw.filter(m=>m.field_3==="Initial"&&m.Measured_Date.startsWith(month)).length,month);
  }
  let checkedPeriods=0;
  for(const item of sourceItems){
    if(app.isRetiredHistoryItem(item)||app.isDiscontinueRequestItem(item)||item.lifecycle==="Cancelled") continue;
    for(const p of app.itemAllPeriods(item)){
      if(!p.due||(!p.measured&&p.due.slice(0,7)>currentMonth)) continue;
      const matched=data.filter(row=>row.item===item && row.periodNo===p.num && row.due===p.due);
      assert.equal(matched.length,1,"기존 마감 주기별 이력은 한 건이어야 한다");
      assert.equal(matched[0].status,p.status==="compliant"?"ok":p.status);
      checkedPeriods++;
    }
  }
  console.log(JSON.stringify({verified:actual.length,checkedPeriods,source:payload.generatedAt||payload.extractedAt}));
}
console.log(JSON.stringify({ok:true,fixtureRows:rows.length,fixtureMeasurements:measurements.length}));
