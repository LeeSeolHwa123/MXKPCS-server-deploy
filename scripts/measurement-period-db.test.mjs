import assert from "node:assert/strict";
import sharePointHandler from "../api/xrf-sharepoint.js";

const originalFetch=globalThis.fetch;
const originalSecret=process.env.MXKPCS_CLIENT_SECRET;
let createdColumn=null;
let measurementFields=null;
let elementSequence=0;
let writes=0;
const active={Title:"ITM_DB_PERIOD",field_1:"DB-PERIOD",field_9:"ExistingActive",field_10:false};
let master=[active];

async function invoke(body){
  let output="";
  const response={
    statusCode:200,
    setHeader(){},
    end(value=""){ output=value; },
  };
  await sharePointHandler({method:"POST",body,url:"/api/xrf-sharepoint",headers:{}},response);
  return {status:response.statusCode,body:output?JSON.parse(output):null};
}

try{
  process.env.MXKPCS_CLIENT_SECRET="test-only-secret";
  globalThis.fetch=async(input,options={})=>{
    const url=String(input);
    const method=String(options.method||"GET").toUpperCase();
    if(url.includes("/oauth2/v2.0/token")){
      return new Response(JSON.stringify({access_token:"fake-token"}),{status:200});
    }
    if(method!=="GET") writes++;
    if(url.includes("/lists/XRF_Items/items")&&method==="GET"){
      const value=master.map((fields,index)=>({id:String(index+1),fields}));
      return Response.json(url.includes("/items/1?")?value[0]:{value});
    }
    if(url.includes("/lists/XRF_Measurements/columns")&&method==="GET"){
      return new Response(JSON.stringify({value:[{name:"field_7",displayName:"Source_Sheet"}]}),{status:200});
    }
    if(url.includes("/lists/XRF_Measurements/items")){
      if(method==="GET") return Response.json({value:[{fields:{
        Title:"DB-PERIOD_20261021_01",field_1:"ITM_DB_PERIOD",Measured_Date:"2026-10-22"
      }}]});
      if(method==="POST"){
        measurementFields=JSON.parse(options.body)?.fields||null;
        return new Response(JSON.stringify({id:"measurement-row",fields:measurementFields}),{status:201});
      }
    }
    if(url.includes("/lists/XRF_ElementResults/items")&&method==="POST"){
      elementSequence+=1;
      return new Response(JSON.stringify({id:`element-${elementSequence}`,fields:JSON.parse(options.body)?.fields||{}}),{status:201});
    }
    throw new Error(`Unexpected mock Graph request: ${method} ${url}`);
  };

  const payload={
    itemId:"ITM_DB_PERIOD",
    partNumber:"DB-PERIOD",
    measuredDate:"2026-10-21",
    role:"Periodic",
    periodNo:3,
    attemptNo:1,
    elements:{Pb:{rawPpm:"10",rawSigma:"1",rawJudgement:"OK"}},
  };
  const save=extra=>invoke({action:"saveMeasurement",payload:{...payload,...extra}});
  const expectBlocked=async extra=>{
    const result=await save(extra);
    assert.equal(result.status,409);
    assert.equal(result.body.ok,false);
    assert.equal(writes,0,"거절된 측정은 마스터, 측정, 원소, 요청을 변경하지 않는다");
  };
  for(const state of ["Discontinued","ReplacedOld","Cancelled"]){
    master=[{...active,field_9:state,field_10:true}];
    await expectBlocked({itemSpItemId:"1",itemPatch:{actionNote:"test"},requestSpItemId:"2",requestStatus:"Applied"});
    await expectBlocked({role:"Initial",periodNo:0});
    await expectBlocked({role:"Retest",itemSpItemId:"1"});
  }
  master=[];
  await expectBlocked({});
  master=[active,active];
  await expectBlocked({});
  master=[active];
  await expectBlocked({itemSpItemId:"1",itemId:"OTHER"});
  await expectBlocked({itemSpItemId:"1",partNumber:"OTHER"});
  const result=await save({});

  assert.equal(result.status,200);
  assert.equal(result.body.ok,true);
  assert.equal(createdColumn,null);
  assert.equal(measurementFields.field_7,"[[MXKPCS:Period_No=3]]");
  assert.equal(measurementFields.Measured_Date,payload.measuredDate,"신규 측정은 보고서 측정일을 저장한다");
  assert.equal(measurementFields.Title,"DB-PERIOD_20261021_02","측정일 정정 이후에도 발급한 ID를 다시 사용하지 않는다");
  assert.equal(measurementFields.field_2,undefined);
  assert.equal(measurementFields.field_3,"Periodic");
  assert.equal(elementSequence,6);
  master=[{...active,field_9:"NewReplacement",field_10:true}];
  assert.equal((await save({itemSpItemId:"1"})).status,200);
  assert.equal(elementSequence,12);
  console.log("measurement-period-db: PASS");
}finally{
  globalThis.fetch=originalFetch;
  if(originalSecret===undefined) delete process.env.MXKPCS_CLIENT_SECRET;
  else process.env.MXKPCS_CLIENT_SECRET=originalSecret;
}
