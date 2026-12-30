import assert from "node:assert/strict";
import { assessReportIdentity, reportIdentifiersFromGrid, reportIdentifiersFromJson, reportPartsMatch } from "../lib/xrf-identity.js";

const catalog=["C-01","C-02","C-18-01","C-18-02","A-01"];
for(const variant of ["C01","c1","C_1","C-01","C 1","Ｃ＿０１","C–001"]){
  assert.ok(reportPartsMatch(variant,"C-01"),variant);
  const identity=assessReportIdentity("C-01",[],{fileName:`보고서_${variant}_최종.xlsx`,partNumbers:catalog});
  assert.equal(identity.status,"verified",variant);
  assert.equal(identity.source,"filename",variant);
}
assert.ok(!reportPartsMatch("C-18-01","C-18-02"));
assert.ok(!reportPartsMatch("C1801","C-18-01"));
const correct=[{label:"Sample Name",value:"C1"}];
for(const suffix of ["_2026-12-29","-2026-12-29","_2026_12_29"," 2026.12.29","_2026-1-2","_20261229_01","(2026-12-29)","_v2","-rev3"]){
  for(const ext of ["xls","xlsx","xlsm","csv","json"]){
    for(const [name,status] of [["C01"+suffix,"verified"],["C02"+suffix+"_결과","filename-mismatch"],["C01_C02"+suffix,"ambiguous-filename"]]){
      const result=assessReportIdentity("C-01",correct,{fileName:name+"."+ext,partNumbers:catalog});
      assert.equal(result.status,status,name);
      if(status==="verified")assert.equal(result.source,"filename",name);
    }
  }
}
for(const [fileName,expected] of [["C-18-02_2026-12-29.xlsx","filename-mismatch"],["C-18-01_2026-12-29.xlsx","verified"],["C-18-01_C-18-02_2026-12-29.xlsx","ambiguous-filename"]]){
  assert.equal(assessReportIdentity("C-18-01",[],{fileName,partNumbers:catalog}).status,expected);
}
assert.equal(assessReportIdentity("C-01",correct,{fileName:"C01_2026-12-29.xlsx",partNumbers:[...catalog,"C-01-2026-12-29"]}).status,"filename-mismatch");
assert.equal(assessReportIdentity("C-01",correct,{fileName:"sample_C02_001.xlsx",partNumbers:catalog}).status,"filename-mismatch");
for(const [suffix,expected] of [["MODEL F12","verified"],["MODEL C02","ambiguous-filename"],["C02","ambiguous-filename"],["B12","conflict"]]){
  const name="C-01 ("+suffix+")";
  const ids=reportIdentifiersFromGrid([["Sample Name",name]]);
  assert.equal(assessReportIdentity("C-01",ids,{fileName:name+".xls",partNumbers:catalog}).status,expected);
  assert.equal(assessReportIdentity("C-01",ids,{fileName:"C-01.xlsx",partNumbers:catalog}).status,"conflict");
}
const incorrect=[{label:"PartNo.",value:"C-02"}];
assert.equal(assessReportIdentity("C-01",correct,{fileName:"2026 결과.xlsx",partNumbers:catalog}).source,"report");
assert.equal(assessReportIdentity("C-01",correct,{fileName:"C-02.xlsx",partNumbers:catalog}).status,"filename-mismatch");
assert.equal(assessReportIdentity("C-01",incorrect,{fileName:"C01.xlsx",partNumbers:catalog}).status,"conflict");
assert.equal(assessReportIdentity("C-01",correct,{fileName:"C01_C02.xlsx",partNumbers:catalog}).status,"ambiguous-filename");
assert.equal(assessReportIdentity("C-01",[],{fileName:"2026 결과.xlsx",partNumbers:catalog}).status,"unverified");
assert.equal(assessReportIdentity("C-01",incorrect,{fileName:"2026 결과.xlsx",partNumbers:catalog}).status,"mismatch");
assert.equal(assessReportIdentity("C-01",correct,{fileName:"R2026_test.xlsx",partNumbers:catalog}).source,"report");
assert.equal(assessReportIdentity("C-01",correct,{fileName:"C01_20261229.xlsx",partNumbers:catalog}).source,"filename");
assert.equal(assessReportIdentity("C-01",correct,{fileName:"C02_20261229.xlsx",partNumbers:catalog}).status,"filename-mismatch");
assert.equal(assessReportIdentity("C-01",correct,{fileName:"C-01-final.xlsx",partNumbers:catalog}).source,"filename");
assert.equal(assessReportIdentity("C-01",reportIdentifiersFromGrid([["Sample Name","","c_1"]])).status,"verified");
assert.equal(assessReportIdentity("C-01",reportIdentifiersFromGrid([["PartNo: C-02"]])).status,"mismatch");
assert.equal(assessReportIdentity("C-01",reportIdentifiersFromJson({partNumber:"Ｃ０１"})).status,"verified");
assert.equal(assessReportIdentity("C-01",reportIdentifiersFromGrid([["Part Number","","ABC-999"]])).status,"mismatch");
assert.equal(assessReportIdentity("C-01",reportIdentifiersFromGrid([["Sample Name","","C-01-02"]])).status,"mismatch");
assert.equal(assessReportIdentity("C-01",[],{fileName:"C01_C02.xlsx",partNumbers:catalog}).status,"ambiguous-filename");
assert.equal(assessReportIdentity("C-01",reportIdentifiersFromGrid([["Sample Name","","C01\nC02"]])).status,"mismatch");
assert.equal(assessReportIdentity("C-01",reportIdentifiersFromGrid([["Sample Name","","C01 (C02)"]])).status,"mismatch");
assert.equal(assessReportIdentity("C-01",reportIdentifiersFromGrid([["Part Number","","미확인"]]),{fileName:"C01.xlsx",partNumbers:catalog}).status,"conflict");
console.log("report identity, filename priority and ambiguity: PASS");