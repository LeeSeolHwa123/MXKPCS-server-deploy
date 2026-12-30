import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { createRequire } from "node:module";
import { transformWithOxc } from "vite";

const require=createRequire(import.meta.url);
const projectRoot=path.resolve(path.dirname(fileURLToPath(import.meta.url)),"..");
const sourcePath=path.join(projectRoot,"app.jsx");
const apiPath=path.join(projectRoot,"api","xrf-sharepoint.js");
let source=await fs.readFile(sourcePath,"utf8");
const apiSource=await fs.readFile(apiPath,"utf8");
const reactUrl=pathToFileURL(require.resolve("react")).href;
const reactJsxRuntimeUrl=pathToFileURL(require.resolve("react/jsx-runtime")).href;
const xlsxUrl=pathToFileURL(require.resolve("xlsx")).href;
source=source
  .replace('from "react"',`from "${reactUrl}"`)
  .replace('from "xlsx"',`from "${xlsxUrl}"`)
  .replace('from "./lib/xrf-identity.js"',`from "${pathToFileURL(path.join(projectRoot,"lib","xrf-identity.js")).href}"`);
source+=`
export {
  buildRuntimeFromSharePoint,runtimePrecisionCasesForItem,deriveRuntimeWorkflow,
  precisionCaseFlowKey,summarizePrecisionCases,approvalFilterKey,workflowStageLabel,
  itemXrfWorst,isPrecisionHandoffExceptionCase,precisionRowsForListMode,
  activePrecisionExceptionCaseOf,riskPrecisionPresentationOf,precisionAnalysisResultOf,
  translateUiTextKoToEn,xrfCurrentStageLabel
};
`;

const transformed=await transformWithOxc(source,sourcePath,{lang:"jsx",jsx:{runtime:"automatic"}});
const executableCode=transformed.code.replace('from "react/jsx-runtime"',`from "${reactJsxRuntimeUrl}"`);
const moduleUrl=`data:text/javascript;base64,${Buffer.from(executableCode).toString("base64")}`;
const app=await import(`${moduleUrl}#precision-exception`);

const measurementId="EXCEPTION_CASE_20261026_01";
const runtime=app.buildRuntimeFromSharePoint({lists:{
  XRF_Items:[{id:"1",fields:{Title:"ITM_EXCEPTION",field_1:"EX-01",field_2:"Exception test item",field_4:"Auxiliary Materials",field_5:"Common",field_8:"비접촉",field_9:"ExistingActive",field_10:true}}],
  XRF_Measurements:[{id:"10",fields:{Title:measurementId,field_1:"ITM_EXCEPTION",Measured_Date:"2026-10-26",field_3:"Initial",field_4:1,field_7:"RawData [[MXKPCS:Period_No=0]]"}}],
  XRF_ElementResults:[
    {id:"20",fields:{Title:measurementId,field_1:"Pb",field_2:"1200",field_3:"1",field_4:"Exceeded"}},
    {id:"21",fields:{Title:measurementId,field_1:"Hg",field_2:"ND",field_3:"1",field_4:"N.D."}},
    {id:"22",fields:{Title:measurementId,field_1:"Cr",field_2:"ND",field_3:"1",field_4:"N.D."}},
    {id:"23",fields:{Title:measurementId,field_1:"Cd",field_2:"ND",field_3:"1",field_4:"N.D."}},
    {id:"24",fields:{Title:measurementId,field_1:"Cl",field_2:"ND",field_3:"1",field_4:"N.D."}},
    {id:"25",fields:{Title:measurementId,field_1:"Br",field_2:"ND",field_3:"1",field_4:"N.D."}},
  ],
  XRF_Requests:[],
  XRF_PrecisionExceptions:[{id:"30",fields:{
    Title:`PREC_EXC_${measurementId}`,
    Measurement_ID:measurementId,
    Item_ID:"ITM_EXCEPTION",
    Exception_Reason:"HAZARDOUS_SUBSTANCE_SCREENING",
    Exception_Detail:"유해물질 확인 목적의 조사성 측정",
    Evidence_Reference:"APPROVAL-2026-001",
    Is_Active:true,
    Excluded_At:"2026-10-26T09:00:00Z",
    Excluded_By:"admin",
    Removed_At:null,
    Removed_By:null,
  }}],
  XRF_PrecisionAnalyses:[],
  XRF_PrecisionElementResults:[],
}});

const failures=[];
const assert=(condition,message)=>{if(!condition)failures.push(message);};
const item=runtime.items[0];
const precisionCase=app.runtimePrecisionCasesForItem(item,runtime.precisionOverrides)[0];
const workflow=app.deriveRuntimeWorkflow(item,runtime.precisionOverrides,{});
const summary=app.summarizePrecisionCases([precisionCase]);
const riskPresentation=app.riskPrecisionPresentationOf(item,workflow);

assert(runtime.precisionOverrides[measurementId]?.requestStatus==="EXEMPTED","DB exception must map to EXEMPTED instead of REQUESTED");
assert(runtime.precisionOverrides[measurementId]?.exceptionReasonCode==="HAZARDOUS_SUBSTANCE_SCREENING","exception reason code must survive DB mapping");
assert(precisionCase?.precision?.handoffException===true,"measurement case must retain the exception flag");
assert(app.precisionCaseFlowKey(precisionCase)==="exception","precision tab and risk flow must share the exception bucket");
assert(summary.total===1 && summary.exception===1 && summary.inProgress===0,"exception history must remain in totals but leave the in-progress count");
assert(workflow.stage==="PRECISION_HANDOFF_EXEMPTED","latest-item workflow must expose the exception stage");
assert(workflow.triggerMeasurement?.id===measurementId,"material, precision, and risk tabs must share the same trigger measurement ID");
assert(workflow.approval?.status==="승인","precision exceptions must appear as approved in the material list");
assert(app.approvalFilterKey(workflow.approval?.status)==="approved","material-list approval filters must map precision exceptions to approved");
assert(app.precisionAnalysisResultOf({...item,__workflow:workflow})==="해당 없음","material-list precision result must expose the exception as not applicable");
assert(app.workflowStageLabel(workflow.stage)==="정밀분석 대상 제외","current-action labels must expose the excluded state");
assert(app.xrfCurrentStageLabel(workflow)==="해당 없음","XRF analysis current stage must show the excluded NG case as not applicable");
assert(app.xrfCurrentStageLabel({...workflow,stage:"XRF_REMEASURE_REQUIRED",approval:{status:"보류"}})==="XRF 재측정","an outstanding XRF remeasurement must remain ahead of the precision exception");
assert(app.itemXrfWorst(item)==="NG","exception must not overwrite the source XRF NG result");
assert(app.isPrecisionHandoffExceptionCase(precisionCase)===true,"exception case classifier must recognize the DB-mapped row");
assert(app.precisionRowsForListMode([precisionCase],"targets").length===0,"active precision target list must exclude exception cases");
assert(app.precisionRowsForListMode([precisionCase],"exceptions").length===1,"exception list must retain exception cases for later review");
assert(app.precisionRowsForListMode([precisionCase],"exceptions")[0]?.key===measurementId,"precision exception list must retain the shared measurement ID");
assert(app.activePrecisionExceptionCaseOf(workflow)?.key===measurementId,"risk overview must resolve the active exception by measurement ID");
assert(riskPresentation.resultLabel==="해당 없음","risk overview precision result must expose the shared excluded state as not applicable");
assert(riskPresentation.actionLabel==="제외 사유 확인","risk overview current action must link to the exclusion reason");
assert(app.translateUiTextKoToEn("상세 사유")==="Detailed Reason","English exception headers must not retain Korean detail text");
assert(app.translateUiTextKoToEn("처리일")==="Processed Date","English exception headers must translate the processed date");
assert(app.translateUiTextKoToEn("관리")==="Manage","English exception headers must translate management actions");
assert(app.translateUiTextKoToEn("최종 확인 필요")==="Final Confirmation Required","English precision flow labels must not be partially translated");
["발생 주기","품번","품목명","부서","측정일","대상 원소","인계 사유","인계 상태","성적서","컨펌 상태","정밀 결과","대상 제외","제외 사유","상세 사유","처리일","관리"].forEach(label=>{
  assert(!/[가-힣]/.test(app.translateUiTextKoToEn(label)),`English precision header must not retain Korean text: ${label}`);
});
assert(source.includes('if(balancedHeader&&lang==="en")')&&source.includes('flexDirection:"column"')&&source.includes('height:8,textAlign:"center"'),"English precision filter arrows must occupy a separate row below header labels");
assert(source.includes('gridTemplateColumns:balancedHeader?"16px minmax(0,1fr) 16px"'),"Korean precision filter arrows must remain in the right-hand header column");
assert(source.includes('row?.key,precisionCasePeriodLabel(row)'),"precision exception search must support exact measurement-ID navigation");
assert(source.includes('ko:"대상 제외 목록"'),"precision tab must expose a separate excluded-items selector");
assert(source.includes('"정밀분석 대상 제외 처리"'),"precision exclusion dialog must use an intuitive title");
assert(!source.includes('{r.precision?.exceptionBy||"—"}'),"excluded-items list must not render the processor below the applied date");
assert(source.includes('label="제외 사유" col="paExceptionReason"'),"excluded-items list must expose an exclusion-reason column filter");
assert(source.includes('label="상세 사유" col="paExceptionDetail"'),"excluded-items list must expose a detail column filter");
assert(source.includes('label="처리일" col="paExceptionAt"'),"excluded-items list must expose an applied-date column filter");
assert(source.includes('<td style={{...cell,textAlign:"center"}}><div>{r.precision?.exceptionReasonDetail||"—"}</div>'),"excluded-item details must be center-aligned");
assert(source.includes('aria-label={lang==="en"?"Edit excluded item":"대상 제외 항목 편집"}'),"excluded-item edit action must retain an accessible label");
assert(source.includes('<svg aria-hidden="true" viewBox="0 0 24 24" width="14" height="14"'),"excluded-item edit action must use an inline icon instead of visible text");
assert(!source.includes('>{lang==="en"?"Edit":"편집"}</button>'),"excluded-item edit action must not render the Edit text");
assert(source.includes('const processSteps=steps.slice(0,3)'),"risk analysis flow must keep only the first three cards as sequential stages");
assert(source.includes('lang==="en"?"Case Outcome":"처리 결과"'),"risk analysis flow must group terminal outcomes under one shared result area");
assert(source.includes('const resultSteps=steps.slice(3)'),"OK, NG, and excluded cases must share the same outcome level");
assert(source.includes('>{filteredPrecisionRows.length}</strong>{lang==="en"?"":"건"}</span>'),"precision list summary must retain only the current result count");
assert(!source.includes('건 · 전체 {precisionListRows.length}건</span>'),"precision list summary must not repeat the unfiltered total");
assert(!source.includes('lang==="en"?"Grouped by item · Newest measurement first":"품목별 구분 · 측정일 최신순"'),"precision list summary must not render the grouping and sort note");
assert(source.includes('border:`1px solid ${A.purple.ln}`')&&source.includes('background:A.purple.bg'),"risk analysis flow outcome group must retain the purple fill and border");
assert(!source.includes('const listFilterValues=useMemo(()=>{\n    const uniqueSorted=values=>[...new Set(values.map(value=>String(value||"—")).filter(Boolean))]\n      .sort((a,b)=>a.localeCompare(b,"ko",{numeric:true,sensitivity:"base"}));\n    return {\n      ...UNIQUE_VALS'),"material filter options must not be populated from hard-coded global choices");
assert(source.includes('orderedUniqueFilterValues(column,listItems.flatMap(item=>materialFilterValuesForItem(item,column,approvalStatusOf(item))))'),"material filter options must be derived from the values actually rendered for each list item");
assert(source.includes('if(status && status!==result) visible.push(status)')&&source.includes('if(result!=="—") visible.push(result)'),"XRF filter options must use the visible workflow status and result");
assert(source.includes('const handleAll = ()=>onClear(column)'),"select-all must clear the filter instead of creating one chip for every actual value");
assert(source.includes('approval: ["approved","measuring","request","exception","rejected","hold","cancelled"]'),"actual exception approval states must retain the established business order");
assert(source.includes('xrf: {NG:"NG", OK:"OK", "재측정 필요":"재측정", "확인 필요":"확인 필요"'),"XRF filter labels must match the text rendered in the XRF column");
assert(source.includes('approval: {approved:"승인", measuring:"측정 진행중", request:"의뢰 필요", exception:"해당 없음", rejected:"반려", hold:"보류"'),"approval filter labels must match the approval badges");
assert(source.includes('const COL_NAMES = {category:"분류", photo:"사진"'),"the photo filter must retain its actual column name");
assert(source.includes('paElements:targetElements.length?targetElements:["—"]'),"precision element filter must include the displayed empty value when no target element exists");
assert(source.includes('setPrecisionQuickException({row:r,mode:"apply"})'),"precision target rows must expose a direct exception action");
assert(source.includes('setPrecisionQuickException({row:r,mode:"edit"})'),"exception rows must expose exception editing");
assert(source.includes('mode==="edit"'),"exception editor must support editing an active exception");
assert(source.includes('void save(false)'),"exception editor must support exception removal");
assert(source.includes('Save Changes'),"exception editor must expose a dedicated save action");
assert(source.includes('row?.precision?.exceptionReasonDetail'),"exception-list search must include the saved detailed reason");
assert(source.includes('role="switch" aria-checked={checked}'),"exception actions must use an accessible ON/OFF switch");
assert(source.includes('background:checked?C.charcoalDk:C.card'),"active exception switches must use the requested black styling");
assert(source.includes('const precisionExcluded=!!activePrecisionExceptionCaseOf(wf)')&&source.includes('const approvalReached=approvalFilterKey(approvalValue)==="approved"'),"XRF workflow must show excluded precision as not applicable and advance to approval");
assert(!source.includes('openExceptionDialog'),"precision detail must not retain an exception action");
assert(source.includes('if(isPrecisionHandoffExceptionCase(selectedCase))'),"exception cases must be redirected away from precision detail");
assert(!source.includes('기존과 동일하게 NG 발생 건이 자동으로 누적됩니다.'),"removed precision-list guidance must not remain");
assert(!source.includes('정밀분석 인계에서 제외된 건입니다. XRF NG와 위험도 이력은 유지됩니다.'),"removed exception-list guidance must not remain");

assert(apiSource.includes('action === "setPrecisionHandoffException"'),"API must expose the exception mutation action");
assert(apiSource.includes('XRF_PrecisionExceptions: "XRF_PrecisionExceptions"'),"API must address the dedicated SharePoint exception list");
assert(apiSource.includes('Measurement_ID: triggerMeasurementId'),"API must link a dedicated exception row to its measurement ID");
assert(apiSource.includes('Exception_Reason: enabled ? reasonCode'),"API must store the selected exception reason in the dedicated column");
assert(apiSource.includes('Is_Active: enabled'),"API must keep exception activation state in the dedicated boolean column");
assert(apiSource.includes('action === "migratePrecisionExceptions"'),"API must expose a verified one-time exception migration action");
assert(source.includes('lists.XRF_PrecisionExceptions||lists.precisionExceptions||[]'),"the web runtime must read the dedicated exception list");
assert(apiSource.includes('정밀분석 대상 제외 편집값의 DB 저장 검증에 실패했습니다.'),"API must verify edited exclusion values after saving");
assert(apiSource.includes('if (activeException) throw new Error'),"precision transfer must reject an active exception until it is removed");

if(failures.length){
  console.error("Precision exception regression failures:");
  failures.forEach(message=>console.error(`- ${message}`));
  process.exit(1);
}
console.log(JSON.stringify({
  PASS:true,
  measurementId,
  xrfResult:app.itemXrfWorst(item),
  precisionFlow:app.precisionCaseFlowKey(precisionCase),
  workflowStage:workflow.stage,
  inProgress:summary.inProgress,
  exceptionHistory:summary.exception
},null,2));
