// Node exposes the Excel date parser on the CommonJS default export.
import XLSX from "xlsx";
import { assessReportIdentity, reportIdentityMessage, reportIdentifiersFromGrid, reportIdentifiersFromJson } from "./xrf-identity.js";

export const metals = ["Pb","Hg","Cr","Cd","Cl","Br"];
const aliases = [["Pb","Lead","납"],["Hg","Mercury","수은"],["Cr","Chromium","Hexavalent Chromium","Chromium VI","크롬","육가크롬"],["Cd","Cadmium","카드뮴"],["Cl","Chlorine","Chloride","염소"],["Br","Bromine","Bromide","브롬"]];
const normalized = v => String(v??"").normalize("NFKC").toLowerCase().replace(/[^a-z0-9가-힣]/g,"");
const str = v => String(v??"").trim();
export function requireMatch(ok, message, status=409) {
  if (!ok) throw Object.assign(new Error(message),{status});
}

function iso(v,date1904=false) {
  if (typeof v === "number") {
    const d=XLSX.SSF.parse_date_code(v,{date1904});
    if (!d) return "";
    v=[d.y,d.m,d.d].join("-");
  }
  const match=str(v).match(/(?<!\d)(20\d\d)[./-](\d{1,2})[./-](\d{1,2})(?!\d)/);
  if (!match) return "";
  const date=[match[1],match[2].padStart(2,"0"),match[3].padStart(2,"0")].join("-");
  const parsed=new Date(date+"T00:00:00Z");
  return Number.isFinite(+parsed) && parsed.toISOString().slice(0,10)===date ? date : "";
}

export function canonicalValues(data) {
  return metals.map(m=>{
    const row=data?.elements?.[m] || data?.[m] || {};
    return [
      row.rawPpm ?? row.sourceValue ?? data?.[m+"_ppm"] ?? data?.[m+"_PPM"] ?? row.ppm,
      row.rawSigma ?? row.sourceSigma ?? data?.[m+"_3sigma"] ?? data?.[m+"_3Sigma"] ?? row.sigma,
      row.rawJudgement ?? row.sourceJudgement ?? data?.[m+"_Judgement"] ?? data?.[m+"_Judgment"] ?? row.judge
    ].map(str);
  });
}

// The server reads the staged file again. Never write a browser-supplied element array.
export function validateRevisionFile(bytes, name, expected) {
  let values, date, sheet="", identifiers=[];
  if (/\.json$/i.test(name)) {
    const json=JSON.parse(bytes.toString("utf8"));
    const data=json.measurement||json.item||json;
    values=canonicalValues(data);
    date=iso(data.Measured_Date??data["Meas.Date"]??data.date??data.measuredDate);
    sheet=str(data.Source_Sheet??data.sourceSheet);
    identifiers=reportIdentifiersFromJson(json);
  } else {
    const book=XLSX.read(bytes,{type:"buffer",raw:true,cellDates:false});
    sheet=expected.sourceSheet;
    requireMatch(book.SheetNames.includes(sheet),"측정 시트가 일치하지 않습니다.");
    const ws=book.Sheets[sheet];
    const range=XLSX.utils.decode_range(ws["!ref"]||"A1");
    requireMatch((range.e.r+1)*(range.e.c+1)<=2000000,"워크시트 범위가 너무 큽니다.");
    const grid=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:"",blankrows:true,range:0});
    date=iso(ws.O5?.v,!!book.Workbook?.WBProps?.date1904);
    identifiers=reportIdentifiersFromGrid(grid);
    const locate=labels=>{
      for (const row of grid) {
        const col=row.findIndex(v=>labels.includes(normalized(v)));
        if (col>=0) return [row,col];
      }
      throw new Error("XRF 원소, 함유량, 편차 또는 판정 행이 누락되었습니다.");
    };
    const [elements,start]=locate(["element","elements"]);
    const fields=[["contentppm","content"],["stddeviationppm","standarddeviationppm"],["judgment","judgement"]].map(labels=>locate(labels)[0]);
    values=aliases.map((names,i)=>{
      const codes=names.map(normalized);
      const cols=elements.map((cell,col)=>col>start && codes.includes(normalized(cell))?col:-1).filter(col=>col>=0);
      requireMatch(cols.length===1,metals[i]+" 원소가 누락되거나 중복되었습니다.");
      return fields.map(row=>str(row[cols[0]]));
    });
  }
  const identity=assessReportIdentity(expected.partNumber,identifiers,{fileName:name,partNumbers:expected.partNumbers||[]});
  requireMatch(identity.status==="verified" || (identity.status==="unverified" && expected.manualIdentityConfirmed===true),
    reportIdentityMessage(identity));
  requireMatch(!!date,"보고서 O5 셀 또는 JSON에서 유효한 측정일을 찾지 못했습니다.");
  requireMatch(date===expected.measuredDate,`보고서 측정일(${date})이 확인 화면의 측정일(${expected.measuredDate||"없음"})과 다릅니다.`);
  requireMatch(sheet===expected.sourceSheet,"확인 화면과 저장된 보고서의 시트가 다릅니다.");
  requireMatch(!/\[\[MXKPCS:/i.test(sheet) && sheet.length<=200,"시트 이름을 확인하세요.");
  const numeric=/^(?:[<>≤≥]?\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?|N\.?\s*D\.?|[-—–]+|not detected)$/i;
  for (const [i,[ppm,sigma,judgement]] of values.entries()) {
    for(const [label,value] of [["함유량",ppm],["편차",sigma]]){
      requireMatch(value!=="-" && numeric.test(value.replaceAll(",","")) && value.length<=80,
        `${metals[i]} ${label}이 비어 있거나 유효하지 않습니다. 보고서의 해당 값을 확인하세요.`);
    }
    requireMatch(judgement && judgement.length<=100,`${metals[i]} 판정이 비어 있거나 너무 깁니다.`);
  }
  requireMatch(JSON.stringify(values)===JSON.stringify(expected.after),"미리보기와 실제 파일의 원소값이 다릅니다.");
  return values;
}
