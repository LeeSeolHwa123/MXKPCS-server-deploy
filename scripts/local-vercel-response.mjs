const HEADER_SEPARATORS=[Buffer.from("\r\n\r\n"),Buffer.from("\n\n")];

function headerBoundary(buffer,start=0){
  let selected=null;
  for(const separator of HEADER_SEPARATORS){
    const index=buffer.indexOf(separator,start);
    if(index===-1) continue;
    if(!selected || index<selected.index) selected={index,length:separator.length};
  }
  return selected;
}

export function parseCurlResponse(value){
  const buffer=Buffer.isBuffer(value)?value:Buffer.from(value||"");
  let cursor=0;
  while(cursor<buffer.length){
    const boundary=headerBoundary(buffer,cursor);
    if(!boundary) throw new Error("upstream response headers were not found");
    const headerText=buffer.subarray(cursor,boundary.index).toString("latin1");
    const lines=headerText.split(/\r?\n/);
    const statusMatch=/^HTTP\/\S+\s+(\d{3})(?:\s|$)/i.exec(lines.shift()||"");
    if(!statusMatch) throw new Error("upstream HTTP status line was invalid");
    const status=Number(statusMatch[1]);
    const headers={};
    for(const line of lines){
      const separator=line.indexOf(":");
      if(separator<=0) continue;
      const name=line.slice(0,separator).trim().toLowerCase();
      const headerValue=line.slice(separator+1).trim();
      if(name && !(name in headers)) headers[name]=headerValue;
    }
    const bodyStart=boundary.index+boundary.length;
    if(status>=100&&status<200){
      cursor=bodyStart;
      continue;
    }
    return {status,headers,body:buffer.subarray(bodyStart)};
  }
  throw new Error("upstream response was empty");
}

export function forwardedResponseHeaders(headers={},body=Buffer.alloc(0),method="GET"){
  const output={};
  const allowed=["content-type","cache-control","content-disposition","etag","last-modified","location"];
  for(const name of allowed){
    if(headers[name]) output[name]=headers[name];
  }
  if(!output["content-type"]) output["content-type"]="application/octet-stream";
  if(String(method).toUpperCase()!=="HEAD") output["content-length"]=String(body.length);
  return output;
}
