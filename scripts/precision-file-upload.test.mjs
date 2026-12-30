import assert from "node:assert/strict";
import handler from "../api/xrf-sharepoint.js";

const originalFetch = globalThis.fetch;
const oldSite = process.env.MXKPCS_SITE_ID;
process.env.MXKPCS_SITE_ID = "example.sharepoint.com,mock,site";
const originalSecret = process.env.MXKPCS_CLIENT_SECRET;
process.env.MXKPCS_CLIENT_SECRET = "test-only-secret";

const files = [];
const uploadedBytes = new Map();
const folders=new Map();
let sessionFolder;
const mid="C-18-01_20260716_01";
let patchedPdfName = null;
let patchedConfirmation = null;
let patchedMeasurementFile = null;
let patchedPrecisionReport = null;
let sessionName = "";
let sessionBytes = Buffer.alloc(0);
let precisionHeaderAvailable = true;

function json(value, status = 200) {
  return new Response(JSON.stringify(value), { status, headers: { "Content-Type": "application/json" } });
}

globalThis.fetch = async (input, options = {}) => {
  const url = String(input);
  const method = String(options.method || "GET").toUpperCase();
  if (url.includes("/oauth2/v2.0/token")) return json({ access_token: "fake-token" });
  if (url.includes("/lists/XRF_Measurements/columns") && method === "GET") {
    return json({ value: ["field_6", "Source_File_ID", "Source_File_URL"].map(name => ({ name })) });
  }
  if (url.includes("/lists/XRF_PrecisionAnalyses/columns") && method === "GET") {
    return json({ value: ["field_5", "field_6", "Report_File_ID", "Report_File_URL"].map(name => ({ name })) });
  }
  if (url.includes("/lists/XRF_Measurements/items/58/fields") && method === "PATCH") {
    patchedMeasurementFile = JSON.parse(options.body);
    return json({ id: "58" });
  }
  if (url.includes("/lists/XRF_PrecisionAnalyses/items/5/fields") && method === "PATCH") {
    const fields = JSON.parse(options.body);
    patchedPdfName = fields.field_5;
    patchedConfirmation = fields.field_6;
    if (fields.Report_File_ID) patchedPrecisionReport = fields;
    return json({ id: "5" });
  }
  if (url.includes("/lists/XRF_Measurements/items") && method === "GET") {
    return json({ value: [{ id: "58", fields: { Title: "C-18-01_20260716_01" } }] });
  }
  if (url.includes("/lists/XRF_PrecisionAnalyses/items") && method === "GET") {
    return json({ value: precisionHeaderAvailable
      ? [{ id: "5", fields: { Title: "PREC_C-18-01_20260716_01", field_1: "C-18-01_20260716_01" } }]
      : [] });
  }
  if (url.includes("/lists/XRF_ReportLibrary/drive")) {
    return json({ id: "report-drive", driveType: "documentLibrary" });
  }
  if (url.includes("/drives/report-drive/root:/") && method==="GET") {
    const folder=folders.get(url.split("root:/")[1]);
    return folder ? json(folder) : json({},404);
  }
  if (url.includes("/drives/report-drive/root/children") && method==="POST") {
    const {name}=JSON.parse(options.body);
    assert([mid,"PREC_"+mid].includes(name));
    const folder={id:"folder-"+(folders.size+1),folder:{},name};
    folders.set(name,folder);
    return json(folder,201);
  }
  const children=url.match(/items\/(folder-\d+)\/children/);
  if(children && method==="GET") return json({value:files.filter(item=>item.parent===children[1])});
  if (url.endsWith("/createUploadSession") && method === "POST") {
    const parts=url.split("/items/")[1].split(":/");
    sessionFolder=parts[0];
    sessionName=decodeURIComponent(parts[1]);
    assert.equal(JSON.parse(options.body).item["@microsoft.graph.conflictBehavior"],"fail");
    sessionBytes = Buffer.alloc(0);
    return json({ uploadUrl: "https://example.sharepoint.com/_api/v2.0/uploadSession?test=1" });
  }
  if (url.includes("/_api/v2.0/uploadSession") && method === "PUT") {
    const bytes = Buffer.from(options.body);
    const [, startText, endText, totalText] = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(options.headers["Content-Range"]);
    assert.equal(Number(startText), sessionBytes.length);
    assert.equal(Number(endText) - Number(startText) + 1, bytes.length);
    sessionBytes = Buffer.concat([sessionBytes, bytes]);
    if (sessionBytes.length < Number(totalText)) return json({ nextExpectedRanges: [`${sessionBytes.length}-`] }, 202);
    uploadedBytes.set(sessionName, sessionBytes);
    const item = {
      id: `file-${files.length + 1}`, name: sessionName, parent: sessionFolder, size: sessionBytes.length,
      file: {}, webUrl: `https://example.sharepoint.com/${encodeURIComponent(sessionName)}`,
      lastModifiedDateTime: new Date(2026, 8, 16, 12, files.length).toISOString(),
    };
    files.push(item);
    return json(item, 201);
  }
  throw new Error(`Unexpected mock Graph request: ${method} ${url}`);
};

async function invoke(method, body, url = "/api/xrf-sharepoint") {
  let output = "";
  const response = {
    statusCode: 200,
    setHeader(key,value) { this[key]=value; },
    end(value = "") { output = value; },
  };
  await handler({ method, body, url }, response);
  return { status: response.statusCode, location:response.Location,body: output.startsWith("{")?JSON.parse(output):output };
}

async function upload(kind, fileName, bytes) {
  const measurementId = "C-18-01_20260716_01";
  const start = await invoke("POST", { action: "beginPrecisionFileUpload", payload: {
    measurementId, kind, fileName, size: bytes.length,
  } });
  assert.equal(start.status, 200);
  assert.equal(start.body.ok, true);
  const { uploadUrl, storedName } = start.body.result;
  assert.equal(storedName,fileName);
  assert.equal(sessionFolder,folders.get(kind==="source"?mid:"PREC_"+mid)?.id);
  let offset = 0;
  let driveItemId = null;
  while (offset < bytes.length) {
    const end = Math.min(offset + start.body.result.chunkBytes, bytes.length);
    const part = await invoke("POST", { action: "uploadPrecisionFileChunk", payload: {
      uploadUrl, offset, totalSize: bytes.length, base64: bytes.subarray(offset, end).toString("base64"),
    } });
    assert.equal(part.body.ok, true);
    offset = end;
    if (part.body.result.complete) driveItemId = part.body.result.driveItemId;
    else assert.deepEqual(part.body.result.nextExpectedRanges, [`${offset}-`]);
  }
  assert.ok(driveItemId);
  const finish = await invoke("POST", { action: "finishPrecisionFileUpload", payload: {
    measurementId, storedName, driveItemId,
  } });
  assert.equal(finish.body.result.name, fileName);
  assert.deepEqual(uploadedBytes.get(storedName), bytes);
}

try {
  const originalConsoleError = console.error;
  console.error = () => {};
  let prematureReport;
  let unsafeChunk;
  try {
    prematureReport = await invoke("POST", { action: "beginPrecisionFileUpload", payload: {
      measurementId: "C-18-01_20260716_01", kind: "report", fileName: "early.pdf", size: 12,
    } });
    unsafeChunk = await invoke("POST", { action: "uploadPrecisionFileChunk", payload: {
      uploadUrl: "http://localhost/internal", offset: 0, totalSize: 4, base64: "dGVzdA==",
    } });
  } finally {
    console.error = originalConsoleError;
  }
  assert.equal(prematureReport.body.ok, false);
  assert.match(prematureReport.body.error, /XRF 원본 파일을 먼저 업로드/);
  assert.equal(unsafeChunk.body.ok, false);
  precisionHeaderAvailable = false;
  // Parsed originals must go through staged validation. Only PDF recovery uses the old binary endpoint.
  console.error=()=>{};
  try{
    const bypass=await invoke("POST",{action:"beginPrecisionFileUpload",payload:{measurementId:mid,kind:"source",fileName:"original.xls",size:16}});
    assert.equal(bypass.status,409);
    await upload("source", "original.pdf", Buffer.alloc(8 * 320 * 1024 + 17, 0x61));
    const duplicate=await invoke("POST",{action:"beginPrecisionFileUpload",payload:{measurementId:mid,kind:"source",fileName:"another.pdf",size:16}});
    assert.equal(duplicate.status,409);
  }finally{console.error=originalConsoleError;}
  precisionHeaderAvailable = true;
  await upload("report", "analysis.pdf", Buffer.from("%PDF-1.4\ntest"));
  const listed = await invoke("GET", null, "/api/xrf-sharepoint?precisionFilesFor=C-18-01_20260716_01");
  assert.equal(listed.body.files.source.name, "original.pdf");
  assert.equal(listed.body.files.report.name, "analysis.pdf");
  assert.equal(patchedPdfName, "analysis.pdf");
  assert.equal(patchedConfirmation, false);
  assert.equal(patchedMeasurementFile.field_6, "original.pdf");
  assert.equal(patchedMeasurementFile.Source_File_ID, "file-1");
  assert.equal(patchedPrecisionReport.Report_File_ID, "file-2");
  const open=()=>invoke("GET",null,"/api/xrf-sharepoint?openXrfFor="+mid);
  const link=await open();
  assert.equal(link.status,302);
  assert.equal(link.location,files[0].webUrl);
  const legacy={...files[0],id:"old",parent:folders.get("PREC_"+mid).id,name:"source_12345678-1234-1234-1234-123456789abc_old.xls",lastModifiedDateTime:"2030-01-01",webUrl:"https://example.sharepoint.com/old.xls"};
  files.push(legacy);
  assert.equal((await open()).location,files[0].webUrl,"new source folder takes priority");
  files.splice(0,1);
  assert.equal((await open()).location,legacy.webUrl);
  assert.equal((await invoke("GET",null,"/api/xrf-sharepoint?precisionFilesFor="+mid)).body.files.source.name,"old.xls");
  legacy.webUrl="https://untrusted.invalid/source.xls";
  assert.equal((await open()).status,404);
  files.pop();
  assert.equal((await open()).status,404,"a precision PDF is not an XRF source");
  console.log("precision-file-upload: PASS");
} finally {
  globalThis.fetch = originalFetch;
  if (oldSite === undefined) delete process.env.MXKPCS_SITE_ID;
  else process.env.MXKPCS_SITE_ID = oldSite;
  if (originalSecret === undefined) delete process.env.MXKPCS_CLIENT_SECRET;
  else process.env.MXKPCS_CLIENT_SECRET = originalSecret;
}
