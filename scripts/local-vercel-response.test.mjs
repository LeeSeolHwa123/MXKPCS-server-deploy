import assert from "node:assert/strict";
import { parseCurlResponse, forwardedResponseHeaders } from "./local-vercel-response.mjs";

const reportLink="https://example.sharepoint.com/sites/test/_layouts/15/Doc.aspx?file=source.xls";
assert.equal(forwardedResponseHeaders({location:reportLink}).location,reportLink,"XRF report redirect must reach the browser");
const pngBytes=Buffer.from([0x89,0x50,0x4e,0x47,0x0d,0x0a,0x1a,0x0a,0x00,0xff,0x41,0x80]);
const binaryResponse=Buffer.concat([
  Buffer.from("HTTP/1.1 200 OK\r\nContent-Type: image/png\r\nContent-Length: 12\r\nCache-Control: private, max-age=300\r\n\r\n","latin1"),
  pngBytes,
]);
const binary=parseCurlResponse(binaryResponse);
assert.equal(binary.status,200);
assert.equal(binary.headers["content-type"],"image/png");
assert.deepEqual(binary.body,pngBytes,"binary image bytes must pass through without UTF-8 conversion");
assert.deepEqual(forwardedResponseHeaders(binary.headers,binary.body,"GET"),{
  "content-type":"image/png",
  "cache-control":"private, max-age=300",
  "content-length":"12",
});

const jsonBody=Buffer.from('{"ok":false,"error":"missing"}');
const json=parseCurlResponse(Buffer.concat([
  Buffer.from("HTTP/1.1 404 Not Found\nContent-Type: application/json; charset=utf-8\n\n"),
  jsonBody,
]));
assert.equal(json.status,404);
assert.equal(json.body.toString("utf8"),jsonBody.toString("utf8"));

console.log("local-vercel-response: PASS");
