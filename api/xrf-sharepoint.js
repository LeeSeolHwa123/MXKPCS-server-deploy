// Node.js SharePoint API Handler
// SharePoint XRF DB READ + WRITE gateway
// Client secret must exist only in server-side environment variables.
import { createHash, timingSafeEqual } from "node:crypto";

const GRAPH_ROOT = "https://graph.microsoft.com/v1.0";
const DEFAULT_TENANT = "unconfigured";
const DEFAULT_CLIENT_ID = "unconfigured";
const DEFAULT_SITE_ID = "unconfigured";

const LIST_IDS = {
  XRF_Items: process.env.MXKPCS_LIST_XRF_Items || "XRF_Items",
  XRF_Requests: process.env.MXKPCS_LIST_XRF_Requests || "XRF_Requests",
  XRF_Measurements: process.env.MXKPCS_LIST_XRF_Measurements || "XRF_Measurements",
  XRF_ElementResults: process.env.MXKPCS_LIST_XRF_ElementResults || "XRF_ElementResults",
  XRF_PrecisionAnalyses: process.env.MXKPCS_LIST_XRF_PrecisionAnalyses || "XRF_PrecisionAnalyses",
  XRF_PrecisionElementResults: process.env.MXKPCS_LIST_XRF_PrecisionElementResults || "XRF_PrecisionElementResults",
  // Microsoft Graph supports addressing a SharePoint list by title as well as by GUID.
  XRF_PrecisionExceptions: "XRF_PrecisionExceptions",
  XRF_ReportLibrary: process.env.MXKPCS_LIST_XRF_ReportLibrary || "XRF_ReportLibrary",
  XRF_ItemPhotoLibrary: process.env.MXKPCS_LIST_XRF_ItemPhotoLibrary || "XRF_ItemPhotoLibrary",
};

const WRITABLE_LISTS = new Set([
  "XRF_Items",
  "XRF_Requests",
  "XRF_Measurements",
  "XRF_ElementResults",
  "XRF_PrecisionAnalyses",
  "XRF_PrecisionElementResults",
  "XRF_PrecisionExceptions",
]);

const XRF_SOURCE_ELEMENTS = ["Pb", "Hg", "Cr", "Cd", "Cl", "Br"];
const MAX_RETRIES = 4;
const RETRY_BASE_MS = 350;
const PRECISION_FILE_CHUNK_BYTES = 8 * 320 * 1024; // 2.5 MiB; base64 JSON stays below Vercel's 4.5 MB request limit.
const PRECISION_FILE_MAX_BYTES = 250 * 1024 * 1024;
const ITEM_PHOTO_MAX_BYTES = 10 * 1024 * 1024;
const PRECISION_HANDOFF_PASSWORD_HASH = Buffer.from(process.env.MXKPCS_HANDOFF_PASSWORD_SHA256 || "", "hex");
const FILE_REFERENCE_COLUMNS = {
  XRF_Items: [
    { name: "Photo_File_Name", displayName: "Item Photo File Name", text: { allowMultipleLines: false, maxLength: 255 } },
    { name: "Photo_File_ID", displayName: "Item Photo File ID", text: { allowMultipleLines: false, maxLength: 255 } },
    { name: "Photo_File_URL", displayName: "Item Photo File URL", text: { allowMultipleLines: true, linesForEditing: 3 } },
  ],
  XRF_Requests: [
    { name: "Requester_Name", displayName: "Requester Name", text: { allowMultipleLines: false, maxLength: 255 } },
  ],
  XRF_Measurements: [
    { name: "Source_File_ID", displayName: "XRF Source File ID", text: { allowMultipleLines: false, maxLength: 255 } },
    { name: "Source_File_URL", displayName: "XRF Source File URL", text: { allowMultipleLines: true, linesForEditing: 3 } },
    { name: "Requester_Name", displayName: "Requester Name", text: { allowMultipleLines: false, maxLength: 255 } },
  ],
  XRF_PrecisionAnalyses: [
    { name: "Report_File_ID", displayName: "Precision Report File ID", text: { allowMultipleLines: false, maxLength: 255 } },
    { name: "Report_File_URL", displayName: "Precision Report File URL", text: { allowMultipleLines: true, linesForEditing: 3 } },
  ],
};
const PRECISION_EXCEPTION_REASON_CODES = new Set([
  "원재료 및 구성성분 영향",
  "제조공정 및 오염 영향",
  "시료 및 측정조건 영향",
  "관리기준 및 판정 오류",
  "기타 (직접 입력)",
]);
const PRECISION_EXCEPTION_OTHER_REASON = "기타 (직접 입력)";
let graphTokenCache = { key: "", token: "", expiresAt: 0 };

function sleep(ms) { return new Promise(resolve => setTimeout(resolve, ms)); }
function cleanText(v) { return v == null ? "" : String(v); }
function nonEmpty(v) { const s = cleanText(v).trim(); return s ? s : null; }
function dateOnly(v) { const s = cleanText(v).trim(); return s ? s.slice(0, 10) : null; }
function yyyymmdd(v) { return cleanText(v).slice(0, 10).replace(/-/g, ""); }
function unique(arr) { return [...new Set(arr.filter(Boolean))]; }
function bool(v) { return v === true || v === 1 || v === "1" || String(v).toLowerCase() === "true"; }
const PERIOD_NO_MARKER = /\s*\[\[MXKPCS:Period_No=(\d+)\]\]\s*$/i;
function sourceSheetWithPeriodNo(sourceSheet, periodNo) {
  const marker = `[[MXKPCS:Period_No=${periodNo}]]`;
  const cleanSource = cleanText(sourceSheet).replace(PERIOD_NO_MARKER, "").trim();
  const maxSourceLength = Math.max(0, 255 - marker.length - (cleanSource ? 1 : 0));
  return `${cleanSource.slice(0, maxSourceLength)}${cleanSource ? " " : ""}${marker}`;
}
function createFields(obj) {
  return Object.fromEntries(Object.entries(obj || {}).filter(([, value]) => value !== null && value !== undefined));
}

function parseJsonObject(value) {
  if (!value) return {};
  try {
    const parsed = typeof value === "string" ? JSON.parse(value) : value;
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed : {};
  } catch {
    return {};
  }
}

function sendJson(res, status, body) {
  res.statusCode = status;
  res.setHeader("Content-Type", "application/json; charset=utf-8");
  res.setHeader("Cache-Control", "no-store, max-age=0");
  res.end(JSON.stringify(body));
}

async function fetchWithRetry(url, options = {}, policy = {}) {
  const method = String(options?.method || "GET").toUpperCase();
  const isRead = method === "GET" || method === "HEAD" || method === "OPTIONS";
  const retry429 = policy.retry429 ?? true;
  const retry5xx = policy.retry5xx ?? isRead;
  const retryNetwork = policy.retryNetwork ?? isRead;
  let lastError = null;

  for (let attempt = 0; attempt <= MAX_RETRIES; attempt += 1) {
    let response;
    try {
      response = await fetch(url, options);
    } catch (error) {
      lastError = error;
      if (!retryNetwork || attempt === MAX_RETRIES) throw error;
      await sleep(RETRY_BASE_MS * Math.pow(2, attempt));
      continue;
    }

    if (response.ok) return response;

    const text = await response.text();
    const retryable = (response.status === 429 && retry429)
      || (response.status >= 500 && retry5xx);
    if (!retryable || attempt === MAX_RETRIES) {
      const error = new Error(`Graph HTTP ${response.status}: ${text.slice(0, 1800)}`);
      error.status = response.status;
      throw error;
    }

    const retryAfter = Number(response.headers.get("retry-after"));
    await sleep(Number.isFinite(retryAfter) && retryAfter > 0
      ? retryAfter * 1000
      : RETRY_BASE_MS * Math.pow(2, attempt));
  }
  throw lastError || new Error("Graph request failed");
}

async function acquireGraphToken() {
  const tenant = process.env.MXKPCS_TENANT || DEFAULT_TENANT;
  const clientId = process.env.MXKPCS_CLIENT_ID || DEFAULT_CLIENT_ID;
  const clientSecret = process.env.MXKPCS_CLIENT_SECRET;
  if (!clientSecret) throw new Error("서버 환경변수 MXKPCS_CLIENT_SECRET가 설정되어 있지 않습니다.");
  const cacheKey = `${tenant}|${clientId}|${clientSecret.length}`;
  if (graphTokenCache.key === cacheKey && graphTokenCache.token && Date.now() < graphTokenCache.expiresAt) {
    return graphTokenCache.token;
  }

  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });
  const response = await fetchWithRetry(
    `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/token`,
    { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body },
    { retry429: true, retry5xx: true, retryNetwork: true }
  );
  const payload = await response.json();
  if (!payload?.access_token) throw new Error("Microsoft Graph access token을 받지 못했습니다.");
  graphTokenCache = {
    key: cacheKey,
    token: payload.access_token,
    expiresAt: Date.now() + Math.max(60, Number(payload.expires_in || 3600) - 120) * 1000,
  };
  return payload.access_token;
}

function graphHeaders(accessToken, extra = {}) {
  return { Authorization: `Bearer ${accessToken}`, Accept: "application/json", ...extra };
}

function reportFolderName(measurementId, kind) {
  const id = cleanText(measurementId).trim();
  if (!/^[A-Za-z0-9_-]{1,120}$/.test(id)) throw new Error("유효하지 않은 XRF 측정 ID입니다.");
  return kind === "source" ? id : `PREC_${id}`;
}

function precisionUploadName(kind, fileName) {
  if (kind !== "source" && kind !== "report") throw Object.assign(new Error("지원하지 않는 파일 종류입니다."), { status: 400 });
  const name = cleanText(fileName).trim();
  if (!name || name.length > 160 || /[\\/:*?"<>|\x00-\x1f]/.test(name) || name === "." || name === "..") {
    throw Object.assign(new Error("파일명을 확인하세요. 경로 문자와 160자를 넘는 이름은 사용할 수 없습니다."), { status: 400 });
  }
  if (kind === "report" && !/\.pdf$/i.test(name)) throw Object.assign(new Error("정밀분석 성적서는 PDF만 업로드할 수 있습니다."), { status: 400 });
  if (kind === "source" && !/\.(xlsx|xlsm|xls|csv|json|pdf)$/i.test(name)) {
    throw Object.assign(new Error("XRF 원본은 xlsx, xlsm, xls, csv, json, pdf 형식만 허용합니다."), { status: 400 });
  }
  if (/^(source|report)_[0-9a-f-]{36}_/i.test(name) || /[. ]$/.test(name)) {
    throw Object.assign(new Error("기존 저장 형식과 혼동되는 파일명입니다. 파일명을 바꾼 뒤 다시 시도하세요."), { status: 400 });
  }
  return name;
}

function precisionFileMetadata(item, folderKind) {
  if (!item?.file || !item.name) return null;
  // 구버전 PREC 폴더에는 두 종류가 함께 있습니다. 일반 폴더의 PDF도 XRF 원본입니다.
  const legacy = /^(source|report)_[0-9a-f-]{36}_(.+)$/i.exec(item.name);
  const kind = legacy ? legacy[1].toLowerCase() : folderKind;
  if (folderKind === "source" && kind !== "source") return null;
  const name = legacy ? legacy[2] : item.name;
  if (kind === "report" ? !/\.pdf$/i.test(name) : !/\.(xlsx|xlsm|xls|csv|json|pdf)$/i.test(name)) return null;
  return {
    id: item.id, kind, name,
    size: Number(item.size || 0), uploadedAt: item.lastModifiedDateTime || null,
    webUrl: item.webUrl || null,
  };
}

function itemPhotoFolderName(itemId) {
  const id = cleanText(itemId).trim();
  if (!/^[A-Za-z0-9_-]{1,120}$/.test(id)) throw new Error("유효하지 않은 품목 ID입니다.");
  return `ITEM_${id}`;
}

function validatedItemPhotoSourceName(fileName) {
  const name = cleanText(fileName).trim();
  if (!name || name.length > 160 || /[\\/:*?"<>|\x00-\x1f]/.test(name) || name === "." || name === "..") {
    throw new Error("사진 파일명을 확인하세요. 경로 문자와 160자를 넘는 이름은 사용할 수 없습니다.");
  }
  if (!/\.(jpe?g|png|webp)$/i.test(name)) throw new Error("품목 사진은 JPG, PNG, WEBP 형식만 업로드할 수 있습니다.");
  return name;
}

function itemPhotoPartNumber(partNumber) {
  const value = cleanText(partNumber).trim();
  if (!value || value.length > 120 || /[\\/:*?"<>|#%\x00-\x1f]/.test(value) || value === "." || value === "..") {
    throw new Error("사진 파일명으로 사용할 품번을 확인하세요.");
  }
  return value;
}

function itemPhotoUploadName(partNumber, sourceFileName) {
  const sourceName = validatedItemPhotoSourceName(sourceFileName);
  const extension = /\.(jpe?g|png|webp)$/i.exec(sourceName)?.[0]?.toLowerCase();
  return `${itemPhotoPartNumber(partNumber)}${extension}`;
}

function itemPhotoBaseName(fileName) {
  return cleanText(fileName).trim().replace(/\.(jpe?g|png|webp)$/i, "");
}

function itemPhotoMetadata(item, itemId = "") {
  const storedName = cleanText(item?.name).trim();
  const legacyMatch = /^photo_[0-9a-f-]{36}_(.+)$/i.exec(storedName);
  const displayName = legacyMatch?.[1] || storedName;
  if (!item?.file || !/\.(jpe?g|png|webp)$/i.test(displayName)) return null;
  return {
    itemId,
    id: item.id,
    name: displayName,
    storedName,
    size: Number(item.size || 0),
    mimeType: item.file?.mimeType || "application/octet-stream",
    uploadedAt: item.lastModifiedDateTime || null,
    webUrl: item.webUrl || null,
    parentId: item.parentReference?.id || null,
  };
}

function validateUploadSessionUrl(raw) {
  const url = new URL(cleanText(raw));
  const host = url.hostname.toLowerCase();
  if (url.protocol !== "https:" || url.username || url.password || url.port
    || !(host.endsWith(".sharepoint.com") || host.endsWith(".1drv.com"))) {
    throw new Error("유효하지 않은 Graph 업로드 세션 URL입니다.");
  }
  return url.href;
}

async function precisionDriveId(siteId, accessToken) {
  const response = await fetchWithRetry(`${listUrl(siteId, "XRF_ReportLibrary")}/drive`, {
    method: "GET", headers: graphHeaders(accessToken),
  });
  const drive = await response.json();
  if (!drive?.id || drive.driveType !== "documentLibrary") throw new Error("XRF_ReportLibrary 문서 라이브러리를 찾지 못했습니다.");
  return drive.id;
}

async function itemPhotoDriveId(siteId, accessToken) {
  const response = await fetchWithRetry(`${listUrl(siteId, "XRF_ItemPhotoLibrary")}/drive`, {
    method: "GET", headers: graphHeaders(accessToken),
  });
  const drive = await response.json();
  if (!drive?.id || drive.driveType !== "documentLibrary") throw new Error("XRF_ItemPhotoLibrary 문서 라이브러리를 찾지 못했습니다.");
  return drive.id;
}

async function reportFiles(driveId, measurementId, accessToken) {
  const groups = await Promise.all(["source","report"].map(async folderKind => {
    const folder = await namedDriveFolder(driveId, reportFolderName(measurementId, folderKind), accessToken);
    if (!folder?.id) return [];
    const rows = await graphGetAll(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(folder.id)}/children?$top=200`, accessToken);
    return rows.map(item => ({ item, folderKind, folderId:folder.id, metadata:precisionFileMetadata(item, folderKind) }))
      .filter(row => row.metadata);
  }));
  return groups.flat();
}

async function namedDriveFolder(driveId, folderName, accessToken, create = false) {
  const root = `${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/root`;
  const path = `${root}:/${encodeURIComponent(folderName)}`;
  const find = async () => {
    const response = await fetch(path, { method: "GET", headers: graphHeaders(accessToken) });
    if (response.status === 404) return null;
    if (!response.ok) throw new Error(`문서 폴더 조회 실패: HTTP ${response.status}`);
    const item = await response.json();
    if (!item?.folder) throw new Error("문서 저장 경로가 폴더가 아닙니다.");
    return item;
  };
  let folder = await find();
  if (folder || !create) return folder;
  const response = await fetch(`${root}/children`, {
    method: "POST", headers: graphHeaders(accessToken, { "Content-Type": "application/json" }),
    body: JSON.stringify({ name: folderName, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }),
  });
  if (response.status === 409) folder = await find();
  else if (response.ok) folder = await response.json();
  else throw new Error(`문서 폴더 생성 실패: HTTP ${response.status}`);
  if (!folder?.id) throw new Error("문서 폴더 ID를 받지 못했습니다.");
  return folder;
}

async function itemPhotoFolder(driveId, itemId, accessToken, create = false) {
  return namedDriveFolder(driveId, itemPhotoFolderName(itemId), accessToken, create);
}

async function itemPhotoFolderFiles(driveId, folder, itemId, accessToken) {
  if (!folder?.id) return [];
  return (await graphGetAll(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(folder.id)}/children?$top=200`, accessToken))
    .map(item => itemPhotoMetadata(item, itemId))
    .filter(Boolean);
}

async function itemPhotoDriveItem(driveId, driveItemId, itemId, accessToken) {
  const response = await fetchWithRetry(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(driveItemId)}`, {
    method: "GET", headers: graphHeaders(accessToken),
  });
  return itemPhotoMetadata(await response.json(), itemId);
}

function latestItemPhoto(files) {
  return (files || []).reduce((latest, file) => !latest || String(file.uploadedAt) > String(latest.uploadedAt) ? file : latest, null);
}

async function handleListItemPhotos(siteId, accessToken) {
  const driveId = await itemPhotoDriveId(siteId, accessToken);
  const rootRows = await graphGetAll(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/root/children?$top=200`, accessToken);
  const itemRows = await readList(siteId, "XRF_Items", accessToken);
  const rootFiles = rootRows.map(row => itemPhotoMetadata(row)).filter(Boolean);
  const folders = rootRows.filter(row => row?.folder && /^ITEM_[A-Za-z0-9_-]{1,120}$/.test(cleanText(row?.name)));
  const legacyEntries = await Promise.all(folders.map(async folder => {
    const itemId = cleanText(folder.name).slice(5);
    const latest = latestItemPhoto(await itemPhotoFolderFiles(driveId, folder, itemId, accessToken));
    return latest ? [itemId, latest] : null;
  }));
  const photos = Object.fromEntries(legacyEntries.filter(Boolean));
  for (const row of itemRows) {
    const itemId = cleanText(row?.fields?.Title).trim();
    const partNumber = cleanText(row?.fields?.field_1).trim();
    const linkedId = cleanText(row?.fields?.Photo_File_ID).trim();
    if (!itemId || !partNumber) continue;
    const matches = rootFiles.filter(file => file.id === linkedId || itemPhotoBaseName(file.storedName).toLowerCase() === partNumber.toLowerCase());
    const latest = latestItemPhoto(matches);
    if (latest) photos[itemId] = { ...latest, itemId };
  }
  return photos;
}

async function handleBeginItemPhotoUpload(siteId, accessToken, payload) {
  const itemId = cleanText(payload?.itemId).trim();
  const size = Number(payload?.size);
  if (!Number.isSafeInteger(size) || size < 1 || size > ITEM_PHOTO_MAX_BYTES) {
    throw new Error("품목 사진은 1바이트 이상, 10MB 이하만 업로드할 수 있습니다.");
  }
  const item = await findListItem(siteId, "XRF_Items", payload?.itemSpItemId, accessToken);
  if (!item || cleanText(item?.fields?.Title).trim() !== itemId) {
    throw new Error("실제 DB에 등록된 품목에만 사진을 업로드할 수 있습니다.");
  }
  const storedName = itemPhotoUploadName(item?.fields?.field_1, payload?.fileName);
  const driveId = await itemPhotoDriveId(siteId, accessToken);
  const url = `${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/root:/${encodeURIComponent(storedName)}:/createUploadSession`;
  const response = await fetchWithRetry(url, {
    method: "POST", headers: graphHeaders(accessToken, { "Content-Type": "application/json" }),
    body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "replace", name: storedName } }),
  }, { retry5xx: false, retryNetwork: false });
  const session = await response.json();
  if (!session?.uploadUrl) throw new Error("Graph 사진 업로드 세션을 시작하지 못했습니다.");
  return { uploadUrl: validateUploadSessionUrl(session.uploadUrl), storedName, chunkBytes: PRECISION_FILE_CHUNK_BYTES };
}

async function handleFinishItemPhotoUpload(siteId, accessToken, payload) {
  const itemId = cleanText(payload?.itemId).trim();
  const storedName = cleanText(payload?.storedName).trim();
  const driveItemId = cleanText(payload?.driveItemId).trim();
  if (!driveItemId || !storedName) throw new Error("완료된 사진의 Graph ID가 없습니다.");
  const item = await findListItem(siteId, "XRF_Items", payload?.itemSpItemId, accessToken);
  if (!item) throw new Error("사진을 연결할 품목 행을 찾지 못했습니다.");
  if (cleanText(item?.fields?.Title).trim() !== itemId) throw new Error("사진 품목 ID와 SharePoint 행이 일치하지 않습니다.");
  const desiredName = itemPhotoUploadName(item?.fields?.field_1, storedName);
  const driveId = await itemPhotoDriveId(siteId, accessToken);
  const photo = await itemPhotoDriveItem(driveId, driveItemId, itemId, accessToken);
  if (!photo || photo.size < 1 || photo.storedName !== desiredName) throw new Error("문서 라이브러리에 업로드된 품번 사진을 확인하지 못했습니다.");
  await patchListItem(siteId, "XRF_Items", item.id, {
    Photo_File_Name: photo.name,
    Photo_File_ID: photo.id,
    Photo_File_URL: photo.webUrl,
  }, accessToken);
  return photo;
}

async function handleNormalizeItemPhotoName(siteId, accessToken, payload) {
  const itemId = cleanText(payload?.itemId).trim();
  const driveItemId = cleanText(payload?.driveItemId).trim();
  itemPhotoFolderName(itemId);
  if (!driveItemId) throw new Error("정리할 사진의 Graph ID가 없습니다.");

  const item = await findListItem(siteId, "XRF_Items", payload?.itemSpItemId, accessToken);
  if (!item || cleanText(item?.fields?.Title).trim() !== itemId) {
    throw new Error("사진 파일명을 정리할 품목 행을 확인하지 못했습니다.");
  }
  const desiredName = itemPhotoUploadName(item?.fields?.field_1, payload?.fileName);
  const driveId = await itemPhotoDriveId(siteId, accessToken);
  const current = await itemPhotoDriveItem(driveId, driveItemId, itemId, accessToken);
  if (!current) throw new Error("정리할 품목 사진을 찾지 못했습니다.");
  const rootResponse = await fetchWithRetry(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/root`, {
    method: "GET", headers: graphHeaders(accessToken),
  });
  const root = await rootResponse.json();
  if (!root?.id) throw new Error("사진 라이브러리 루트 ID를 확인하지 못했습니다.");
  const moved = current.parentId !== root.id;
  const renamed = current.storedName !== desiredName;

  let normalized = current;
  if (renamed || moved) {
    const response = await fetchWithRetry(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(driveItemId)}`, {
      method: "PATCH",
      headers: graphHeaders(accessToken, { "Content-Type": "application/json" }),
      body: JSON.stringify({ name: desiredName, ...(moved ? { parentReference: { id: root.id } } : {}) }),
    }, { retry5xx: false, retryNetwork: false });
    normalized = itemPhotoMetadata(await response.json(), itemId);
    if (!normalized) throw new Error("정리된 사진 파일 정보를 확인하지 못했습니다.");
  }

  await patchListItem(siteId, "XRF_Items", item.id, {
    Photo_File_Name: normalized.name,
    Photo_File_ID: normalized.id,
    Photo_File_URL: normalized.webUrl,
  }, accessToken);
  let deletedEmptyFolder = false;
  if (moved && current.parentId) {
    const legacyFolderResponse = await fetchWithRetry(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(current.parentId)}`, {
      method: "GET", headers: graphHeaders(accessToken),
    });
    const legacyFolder = await legacyFolderResponse.json();
    if (legacyFolder?.folder && cleanText(legacyFolder?.name) === itemPhotoFolderName(itemId)) {
      const remaining = await graphGetAll(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(current.parentId)}/children?$top=2`, accessToken);
      if (!remaining.length) {
        await fetchWithRetry(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(current.parentId)}`, {
          method: "DELETE", headers: graphHeaders(accessToken),
        }, { retry5xx: false, retryNetwork: false });
        deletedEmptyFolder = true;
      }
    }
  }
  return { ...normalized, renamed, moved, deletedEmptyFolder };
}

async function sendItemPhoto(res, siteId, accessToken, itemId, requestedFileId = "") {
  itemPhotoFolderName(itemId);
  const driveId = await itemPhotoDriveId(siteId, accessToken);
  const fileId = cleanText(requestedFileId).trim();
  if (fileId && !/^[A-Za-z0-9!._-]{1,240}$/.test(fileId)) throw new Error("유효하지 않은 사진 파일 ID입니다.");
  let photo = null;
  if (!fileId) {
    const itemRows = await readList(siteId, "XRF_Items", accessToken);
    const item = itemRows.find(row => cleanText(row?.fields?.Title).trim() === cleanText(itemId).trim());
    const partNumber = cleanText(item?.fields?.field_1).trim();
    if (partNumber) {
      const rootRows = await graphGetAll(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/root/children?$top=200`, accessToken);
      photo = latestItemPhoto(rootRows.map(row => itemPhotoMetadata(row, itemId)).filter(file => file && itemPhotoBaseName(file.storedName).toLowerCase() === partNumber.toLowerCase()));
    }
    if (!photo) {
      const folder = await itemPhotoFolder(driveId, itemId, accessToken);
      photo = latestItemPhoto(await itemPhotoFolderFiles(driveId, folder, itemId, accessToken));
    }
  }
  const resolvedFileId = fileId || photo?.id || "";
  if (!resolvedFileId) return sendJson(res, 404, { ok: false, error: "등록된 품목 사진이 없습니다." });
  const response = await fetchWithRetry(`${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(resolvedFileId)}/content`, {
    method: "GET", headers: graphHeaders(accessToken),
  });
  const buffer = Buffer.from(await response.arrayBuffer());
  res.statusCode = 200;
  res.setHeader("Content-Type", response.headers.get("content-type") || photo?.mimeType || "application/octet-stream");
  res.setHeader("Content-Length", String(buffer.length));
  res.setHeader("Cache-Control", "private, max-age=300");
  return res.end(buffer);
}

function latestPrecisionFiles(rows) {
  const output = { source:null, report:null };
  // 신규 폴더를 우선 사용합니다. 구버전 파일의 변경 시간이 더 최근이어도 우선순위를 유지합니다.
  for (const kind of ["source","report"]) {
    const candidates = rows.filter(r => r.metadata.kind === kind);
    const preferred = candidates.filter(r => r.folderKind === kind);
    const selected = (preferred.length ? preferred : candidates)
      .sort((a,b) => String(b.metadata.uploadedAt).localeCompare(String(a.metadata.uploadedAt)))[0];
    if (selected) output[kind] = selected.metadata;
  }
  return output;
}

async function handleListPrecisionFiles(siteId, accessToken, measurementId) {
  reportFolderName(measurementId, "source");
  const driveId = await precisionDriveId(siteId, accessToken);
  return latestPrecisionFiles(await reportFiles(driveId, measurementId, accessToken));
}

async function handleBeginPrecisionFileUpload(siteId, accessToken, payload) {
  const measurementId = cleanText(payload?.measurementId).trim();
  const kind = cleanText(payload?.kind).trim();
  const originalName = cleanText(payload?.fileName).trim();
  const storedName = precisionUploadName(kind, originalName);
  if (kind === "source" && !/\.pdf$/i.test(storedName)) {
    throw Object.assign(new Error("측정 원본 검증을 위해 페이지를 새로고침하고 다시 첨부하세요."), {status:409});
  }
  const size = Number(payload?.size);
  if (!Number.isSafeInteger(size) || size < 1 || size > PRECISION_FILE_MAX_BYTES) {
    throw new Error("파일은 1바이트 이상, 250MB 이하만 업로드할 수 있습니다.");
  }
  const measurements = await readList(siteId, "XRF_Measurements", accessToken);
  if (!measurements.some(row => cleanText(row?.fields?.Title).trim() === measurementId)) {
    throw new Error("실제 DB에 등록된 XRF 측정 건만 파일을 첨부할 수 있습니다.");
  }
  const precisionRows = await readList(siteId, "XRF_PrecisionAnalyses", accessToken);
  if (kind === "report" && !precisionRows.some(row => cleanText(row?.fields?.field_1).trim() === measurementId)) {
    throw new Error("정밀분석 인계가 DB에 저장된 뒤 파일을 업로드하세요.");
  }
  const driveId = await precisionDriveId(siteId, accessToken);
  const folderName = reportFolderName(measurementId, kind);
  const existing = await reportFiles(driveId, measurementId, accessToken);
  if (kind === "source" && latestPrecisionFiles(existing).source) {
    throw Object.assign(new Error("기존 원본은 재첨부 기능으로 변경하세요."),{status:409});
  }
  if (kind === "report" && !latestPrecisionFiles(existing).source) {
    throw new Error("XRF 원본 파일을 먼저 업로드하세요.");
  }
  if (existing.some(r => r.folderKind === kind && r.item.name.toLowerCase() === storedName.toLowerCase())) {
    throw Object.assign(new Error("같은 이름의 파일이 있습니다. 기존 보고서는 교체 기능을 사용하세요."),{status:409});
  }
  const folder = await namedDriveFolder(driveId, folderName, accessToken, true);
  const url = `${GRAPH_ROOT}/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(folder.id)}:/${encodeURIComponent(storedName)}:/createUploadSession`;
  const response = await fetchWithRetry(url, {
    method: "POST", headers: graphHeaders(accessToken, { "Content-Type": "application/json" }),
    body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "fail", name: storedName } }),
  }, { retry5xx: false, retryNetwork: false });
  const session = await response.json();
  if (!session?.uploadUrl) throw new Error("Graph 업로드 세션을 시작하지 못했습니다.");
  return { uploadUrl: validateUploadSessionUrl(session.uploadUrl), storedName, chunkBytes: PRECISION_FILE_CHUNK_BYTES };
}

async function handlePrecisionFileChunk(payload) {
  const uploadUrl = validateUploadSessionUrl(payload?.uploadUrl);
  const offset = Number(payload?.offset);
  const total = Number(payload?.totalSize);
  const base64 = cleanText(payload?.base64);
  if (!Number.isSafeInteger(offset) || offset < 0 || !Number.isSafeInteger(total)
    || total < 1 || total > PRECISION_FILE_MAX_BYTES || !base64 || !/^[A-Za-z0-9+/]+={0,2}$/.test(base64)) {
    throw new Error("업로드 조각의 크기 또는 형식이 올바르지 않습니다.");
  }
  const bytes = Buffer.from(base64, "base64");
  if (!bytes.length || bytes.length > PRECISION_FILE_CHUNK_BYTES || offset + bytes.length > total
    || Buffer.from(bytes).toString("base64") !== base64) {
    throw new Error("업로드 조각 데이터가 올바르지 않습니다.");
  }
  if (offset + bytes.length < total && bytes.length % (320 * 1024) !== 0) {
    throw new Error("마지막 조각을 제외한 업로드 크기는 320KiB의 배수여야 합니다.");
  }
  const response = await fetch(uploadUrl, {
    method: "PUT", headers: {
      "Content-Length": String(bytes.length),
      "Content-Range": `bytes ${offset}-${offset + bytes.length - 1}/${total}`,
    }, body: bytes,
  });
  if (![200, 201, 202].includes(response.status)) {
    const detail = await response.text();
    throw new Error(`Graph 파일 업로드 HTTP ${response.status}: ${detail.slice(0, 500)}`);
  }
  const result = await response.json();
  return response.status === 202
    ? { complete: false, nextExpectedRanges: result?.nextExpectedRanges || [] }
    : { complete: true, driveItemId: result?.id || null };
}

async function handleFinishPrecisionFileUpload(siteId, accessToken, payload) {
  const measurementId = cleanText(payload?.measurementId).trim();
  const storedName = cleanText(payload?.storedName).trim();
  const driveItemId = cleanText(payload?.driveItemId).trim();
  reportFolderName(measurementId, "source");
  if (!driveItemId || !storedName) throw new Error("완료된 파일의 Graph ID가 없습니다.");
  const driveId = await precisionDriveId(siteId, accessToken);
  const rows = await reportFiles(driveId, measurementId, accessToken);
  const file = rows.find(row => row.item.id === driveItemId && row.item.name === storedName)?.metadata;
  if (!file || (payload.kind && payload.kind !== file.kind) || file.size < 1) throw new Error("문서 라이브러리에 업로드된 파일을 확인하지 못했습니다.");
  const measurementRows = await readList(siteId, "XRF_Measurements", accessToken);
  const measurement = measurementRows.find(row => cleanText(row?.fields?.Title).trim() === measurementId);
  if (!measurement) throw new Error("XRF 측정 행을 찾지 못해 원본 파일을 연결할 수 없습니다.");
  const precisionRows = await readList(siteId, "XRF_PrecisionAnalyses", accessToken);
  const header = precisionRows.find(row => cleanText(row?.fields?.field_1).trim() === measurementId);
  if (file.kind === "source") {
    if (!/\.pdf$/i.test(file.name) || rows.filter(r=>r.metadata.kind==="source").length!==1) {
      throw Object.assign(new Error("원본을 확인하거나 재첨부 기능을 사용하세요."),{status:409});
    }
    await patchListItemExistingFields(siteId, "XRF_Measurements", measurement.id, {
      field_6: file.name,
      Source_File_ID: file.id,
      Source_File_URL: file.webUrl,
    }, accessToken);
  } else {
    if (!header) throw new Error("정밀분석 인계 기록을 찾지 못해 성적서 파일을 연결할 수 없습니다.");
    await patchListItemExistingFields(siteId, "XRF_PrecisionAnalyses", header.id, {
      field_5: file.name,
      field_6: false,
      Report_File_ID: file.id,
      Report_File_URL: file.webUrl,
    }, accessToken);
  }
  return file;
}

async function graphGetAll(firstUrl, accessToken) {
  const rows = [];
  let nextUrl = firstUrl;
  while (nextUrl) {
    const response = await fetchWithRetry(nextUrl, { method: "GET", headers: graphHeaders(accessToken) });
    const payload = await response.json();
    if (Array.isArray(payload?.value)) rows.push(...payload.value);
    nextUrl = payload?.["@odata.nextLink"] || null;
  }
  return rows;
}

async function patchListItemExistingFields(siteId, listName, itemId, fields, accessToken, options = {}) {
  const columns = await graphGetAll(`${listUrl(siteId, listName)}/columns?$top=200`, accessToken);
  const names = new Set(columns.map(column => cleanText(column?.name).trim()));
  const supported = Object.fromEntries(Object.entries(fields).filter(([name]) => names.has(name)));
  if (!Object.keys(supported).length) {
    if (options.allowEmpty) return null;
    throw new Error(`${listName}에 저장 가능한 파일 참조 열이 없습니다.`);
  }
  return patchListItem(siteId, listName, itemId, supported, accessToken);
}

async function handleEnsureFileReferenceColumns(siteId, accessToken) {
  const created = [];
  const existing = [];
  for (const [listName, definitions] of Object.entries(FILE_REFERENCE_COLUMNS)) {
    const columns = await graphGetAll(`${listUrl(siteId, listName)}/columns?$top=200`, accessToken);
    const names = new Set(columns.map(column => cleanText(column?.name).trim()));
    for (const definition of definitions) {
      if (names.has(definition.name)) {
        existing.push(`${listName}.${definition.name}`);
        continue;
      }
      const response = await fetchWithRetry(`${listUrl(siteId, listName)}/columns`, {
        method: "POST",
        headers: graphHeaders(accessToken, { "Content-Type": "application/json" }),
        body: JSON.stringify({
          description: "MXKPCS document-library file reference",
          enforceUniqueValues: false,
          hidden: false,
          indexed: false,
          ...definition,
        }),
      }, { retry5xx: false, retryNetwork: false });
      const column = await response.json();
      created.push(`${listName}.${column?.name || definition.name}`);
    }
  }
  return { created, existing };
}

async function handleListColumns(siteId, accessToken, listName) {
  if (!LIST_IDS[listName]) throw new Error("조회할 수 없는 SharePoint List입니다.");
  return (await graphGetAll(`${listUrl(siteId, listName)}/columns?$top=200`, accessToken)).map(column => ({
    id: column?.id || null,
    name: column?.name || null,
    displayName: column?.displayName || null,
    hidden: column?.hidden === true,
    readOnly: column?.readOnly === true,
    required: column?.required === true,
    indexed: column?.indexed === true,
    enforceUniqueValues: column?.enforceUniqueValues === true,
    defaultValue: column?.defaultValue?.value ?? null,
    type: column?.text ? "text" : column?.number ? "number" : column?.dateTime ? "dateTime"
      : column?.boolean ? "boolean" : column?.choice ? "choice"
        : column?.hyperlinkOrPicture ? "hyperlinkOrPicture" : "other",
    allowMultipleLines: column?.text?.allowMultipleLines === true,
    choices: Array.isArray(column?.choice?.choices) ? column.choice.choices : [],
  }));
}

async function handleListInfo(siteId, accessToken, listName) {
  if (!LIST_IDS[listName]) throw new Error("조회할 수 없는 SharePoint List입니다.");
  const response = await fetchWithRetry(listUrl(siteId, listName), {
    method: "GET", headers: graphHeaders(accessToken),
  });
  const list = await response.json();
  return {
    id: list?.id || null,
    name: list?.name || null,
    displayName: list?.displayName || null,
    webUrl: list?.webUrl || null,
    createdDateTime: list?.createdDateTime || null,
    lastModifiedDateTime: list?.lastModifiedDateTime || null,
    template: list?.list?.template || null,
    hidden: list?.list?.hidden === true,
  };
}

function listUrl(siteId, listName) {
  const listId = LIST_IDS[listName];
  if (!listId) throw new Error(`알 수 없는 SharePoint List: ${listName}`);
  return `${GRAPH_ROOT}/sites/${encodeURIComponent(siteId)}/lists/${encodeURIComponent(listId)}`;
}

function compactListItem(row) {
  return {
    id: row?.id ?? null,
    eTag: row?.eTag ?? row?.["@odata.etag"] ?? null,
    createdDateTime: row?.createdDateTime ?? null,
    lastModifiedDateTime: row?.lastModifiedDateTime ?? null,
    createdBy: row?.createdBy ?? null,
    lastModifiedBy: row?.lastModifiedBy ?? null,
    fields: row?.fields ?? {},
  };
}

async function readList(siteId, listName, accessToken) {
  const url = `${listUrl(siteId, listName)}/items?$expand=fields&$top=200`;
  return (await graphGetAll(url, accessToken)).map(compactListItem);
}

async function findListItem(siteId, listName, itemSpItemId, accessToken) {
  if (itemSpItemId) {
    const response = await fetchWithRetry(`${listUrl(siteId, listName)}/items/${encodeURIComponent(itemSpItemId)}?$expand=fields`, {
      method: "GET", headers: graphHeaders(accessToken),
    });
    return compactListItem(await response.json());
  }
  return null;
}

function graphOperationError(context, error) {
  const wrapped = new Error(`[${context}] ${error?.message || String(error)}`);
  wrapped.status = error?.status;
  wrapped.cause = error;
  return wrapped;
}

async function createListItem(siteId, listName, fields, accessToken) {
  if (!WRITABLE_LISTS.has(listName)) throw new Error(`쓰기 허용되지 않은 List: ${listName}`);
  try {
    const response = await fetchWithRetry(`${listUrl(siteId, listName)}/items`, {
      method: "POST",
      headers: graphHeaders(accessToken, { "Content-Type": "application/json" }),
      body: JSON.stringify({ fields: createFields(fields) }),
    });
    return compactListItem(await response.json());
  } catch (error) {
    throw graphOperationError(`${listName} CREATE`, error);
  }
}

async function patchListItem(siteId, listName, itemId, fields, accessToken) {
  if (!WRITABLE_LISTS.has(listName)) throw new Error(`쓰기 허용되지 않은 List: ${listName}`);
  if (!itemId) throw new Error(`${listName} patch itemId가 없습니다.`);
  try {
    const response = await fetchWithRetry(`${listUrl(siteId, listName)}/items/${encodeURIComponent(itemId)}/fields`, {
      method: "PATCH",
      headers: graphHeaders(accessToken, { "Content-Type": "application/json" }),
      body: JSON.stringify(fields),
    });
    return await response.json();
  } catch (error) {
    throw graphOperationError(`${listName} PATCH id=${itemId}`, error);
  }
}

async function deleteListItem(siteId, listName, itemId, accessToken) {
  if (!WRITABLE_LISTS.has(listName)) throw new Error(`삭제 허용되지 않은 List: ${listName}`);
  if (!itemId) throw new Error(`${listName} delete itemId가 없습니다.`);
  const response = await fetch(`${listUrl(siteId, listName)}/items/${encodeURIComponent(itemId)}`, {
    method: "DELETE",
    headers: graphHeaders(accessToken),
  });
  if (!response.ok && response.status !== 404) {
    const text = await response.text();
    throw new Error(`Graph DELETE ${response.status}: ${text.slice(0, 1200)}`);
  }
}

function makeItemId(partNumber) {
  const body = cleanText(partNumber).trim().replace(/[^A-Za-z0-9]+/g, "_").replace(/^_+|_+$/g, "");
  if (!body) throw new Error("Part Number가 없어 Item_ID를 만들 수 없습니다.");
  return `ITM_${body}`;
}

function registrationKey(value) {
  return cleanText(value).trim().replace(/\s+/g, " ").toLocaleUpperCase("en-US");
}

function findDuplicateRegistration(itemRows, requestRows, partNumber, itemId) {
  const partKey = registrationKey(partNumber);
  const itemIdKey = registrationKey(itemId);
  const item = (itemRows || []).find(row => {
    const fields = row?.fields || {};
    return registrationKey(fields.field_1) === partKey
      || registrationKey(fields.Title) === itemIdKey;
  }) || null;
  if (item) return { source: "XRF_Items", row: item };

  const request = (requestRows || []).find(row => {
    const fields = row?.fields || {};
    const requestType = registrationKey(fields.field_1);
    const status = registrationKey(fields.field_2);
    if (!["NEW", "REPLACEMENT"].includes(requestType)) return false;
    if (["REJECTED", "REVERTED", "CANCELLED"].includes(status)) return false;
    return registrationKey(fields.field_5) === partKey
      || registrationKey(fields.field_4) === itemIdKey;
  }) || null;
  return request ? { source: "XRF_Requests", row: request } : null;
}

function nextRequestId(existingRows, requestType, targetPartNumber, requestedDate) {
  const date = yyyymmdd(requestedDate || new Date().toISOString().slice(0, 10));
  const titles = new Set(existingRows.map(r => cleanText(r?.fields?.Title).trim()).filter(Boolean));
  let base;
  if (requestType === "Discontinue") {
    base = `${cleanText(targetPartNumber || "DISC").trim() || "DISC"}-REQ-${date}`;
    if (!titles.has(base)) return base;
    for (let n = 2; n < 1000; n += 1) {
      const candidate = `${base}-${String(n).padStart(2, "0")}`;
      if (!titles.has(candidate)) return candidate;
    }
  } else {
    const prefix = requestType === "Replacement" ? "REQ_REP" : "REQ_NEW";
    const rx = new RegExp(`^${prefix}_${date}_(\\d{3})$`);
    let max = 0;
    for (const title of titles) {
      const m = title.match(rx);
      if (m) max = Math.max(max, Number(m[1]));
    }
    return `${prefix}_${date}_${String(max + 1).padStart(3, "0")}`;
  }
  throw new Error("Request_ID를 발번하지 못했습니다.");
}

function nextMeasurementId(rows, itemId, partNumber, measuredDate) {
  const date = dateOnly(measuredDate);
  const dateCompact = yyyymmdd(date);
  let maxSequence = 0;
  for (const row of rows) {
    const f = row?.fields || {};
    if (cleanText(f.field_1).trim() !== cleanText(itemId).trim()) continue;
    if (dateOnly(f.Measured_Date) !== date) continue;
    const m = cleanText(f.Title).match(/_(\d{2})$/);
    if (m) maxSequence = Math.max(maxSequence, Number(m[1]));
    else maxSequence += 1;
  }
  // A revision can change Measured_Date while the original ID, folder and links stay fixed.
  const used = new Set(rows.map(r => cleanText(r?.fields?.Title).trim().toUpperCase()));
  const prefix = `${cleanText(partNumber).trim()}_${dateCompact}_`;
  let candidate;
  do { candidate = prefix + String(++maxSequence).padStart(2, "0"); }
  while (used.has(candidate.toUpperCase()));
  return candidate;
}

function rawElementFields(measurementId, element, row) {
  return {
    Title: measurementId,
    field_1: element,
    // SharePoint의 Raw_* 컬럼은 모두 Text이므로 XLS/XLSX 숫자 셀도 문자열로 저장합니다.
    field_2: cleanText(row?.rawPpm ?? row?.ppm),
    field_3: cleanText(row?.rawSigma ?? row?.sigma),
    field_4: cleanText(row?.rawJudgement ?? row?.sourceJudgement ?? row?.judge),
  };
}

async function validatedSource(siteId, accessToken, payload, items) {
  if (!payload?.sourceFileName && !payload?.importFile) return null;
  const {prepareImport}=await import("../lib/xrf-import.js");
  return prepareImport(reportMaintenance,siteId,accessToken,payload,items||await readList(siteId,"XRF_Items",accessToken));
}

async function handleLinkXrfImport(siteId, accessToken, payload) {
  const {linkMissingSource}=await import("../lib/xrf-import.js");
  return linkMissingSource(reportMaintenance,siteId,accessToken,payload);
}

async function createMeasurementRecord(siteId, accessToken, payload, source=null) {
  const itemId = cleanText(payload?.itemId).trim();
  const partNumber = cleanText(payload?.partNumber).trim();
  const measuredDate = dateOnly(payload?.measuredDate);
  const role = cleanText(payload?.role || "Initial").trim();
  const periodNo = role === "Initial" ? 0 : Number(payload?.periodNo);
  if (!itemId || !partNumber || !measuredDate) throw new Error("측정 저장에 Item_ID, Part_Number, Measured_Date가 필요합니다.");
  if (!["Initial", "Periodic", "Retest"].includes(role)) throw new Error(`허용되지 않은 Measurement_Role: ${role}`);
  if (!Number.isInteger(periodNo) || periodNo < 0 || (role === "Periodic" && periodNo < 1)) {
    throw new Error("측정 저장에 올바른 Period_No가 필요합니다. R은 0, Pn은 n으로 저장해야 합니다.");
  }

  const columns = await graphGetAll(`${listUrl(siteId, "XRF_Measurements")}/columns?$top=200`, accessToken);
  const nativePeriodColumn = columns.find(column => {
    const name = cleanText(column?.name).trim();
    const displayName = cleanText(column?.displayName).trim();
    return name === "Period_No" || displayName === "Period_No";
  });
  const measurements = await readList(siteId, "XRF_Measurements", accessToken);
  const measurementId = nextMeasurementId(measurements, itemId, partNumber, measuredDate);
  const created = [];
  let writeStage = "XRF 원본 검증 및 연결";
  try {
    const linked=source ? await source.publish(measurementId) : null;
    writeStage = "XRF_Measurements Header CREATE";
    const headerFields = {
      Title: measurementId,
      field_1: itemId,
      Measured_Date: measuredDate,
      field_3: role,
      field_4: Number(payload?.attemptNo || 1),
      field_5: nonEmpty(payload?.parentMeasurementId),
      field_6: nonEmpty(payload?.sourceFileName),
      // 전용 열이 없는 현재 DB에서는 원본 시트명 뒤의 메타데이터로 Pn을 영구 보존합니다.
      // 관리자가 Period_No 열을 추가하면 아래에서 자동으로 전용 숫자 열 저장으로 전환됩니다.
      field_7: nonEmpty(nativePeriodColumn ? payload?.sourceSheet : sourceSheetWithPeriodNo(payload?.sourceSheet, periodNo)),
      Requester_Name: nonEmpty(payload?.requesterName),
    };
    if (nativePeriodColumn?.name) headerFields[nativePeriodColumn.name] = periodNo;
    if(linked){
      if(columns.some(c=>c.name==="Source_File_ID")) headerFields.Source_File_ID=linked.id;
      if(columns.some(c=>c.name==="Source_File_URL")) headerFields.Source_File_URL=linked.webUrl;
    }
    const header = await createListItem(siteId, "XRF_Measurements", headerFields, accessToken);
    created.push(["XRF_Measurements", header.id]);

    for (const element of XRF_SOURCE_ELEMENTS) {
      writeStage = `XRF_ElementResults ${element} CREATE`;
      const row = payload?.elements?.[element] || {};
      const elementItem = await createListItem(siteId, "XRF_ElementResults", rawElementFields(measurementId, element, row), accessToken);
      created.push(["XRF_ElementResults", elementItem.id]);
    }

    return { measurementId, measurementSpItemId: header.id };
  } catch (error) {
    let incomplete=false;
    for (const [listName, itemSpId] of created.reverse()) {
      try { await deleteListItem(siteId, listName, itemSpId, accessToken); } catch { incomplete=true; }
    }
    if(!incomplete && source)try { await source.restore(); } catch { incomplete=true; }
    if(incomplete)throw Object.assign(new Error(measurementId+" 일부 복구 실패. 재시도 전에 측정, 원소 행과 원본을 대조하세요."),{needsReview:true});
    const stagedError = new Error(`${writeStage} 실패: ${error?.message || String(error)}`);
    stagedError.status = error?.status;
    throw stagedError;
  }
}

function requestFieldsFromPayload(requestId, payload, itemId) {
  const requestType = payload.requestType;
  const form = payload.form || {};
  const isReplacement = requestType === "Replacement";
  const isDiscontinue = requestType === "Discontinue";
  const reasonLegacy = isReplacement
    ? (form.replacementReason === "기타" ? form.replacementReasonOther : form.replacementReason)
    : isDiscontinue
      ? (form.discontinueReason === "기타" ? form.discontinueReasonOther : form.discontinueReason)
      : form.requestReason;
  const dispositionLegacy = isReplacement ? form.oldItemDisposition : isDiscontinue ? form.stockDisposition : "";

  return {
    Title: requestId,
    field_1: requestType,
    field_2: payload.status || "Pending",
    field_3: nonEmpty(payload.targetItemId),
    field_4: nonEmpty(itemId),
    field_5: nonEmpty(payload.partNumber),
    field_6: nonEmpty(form.itemName),
    field_7: nonEmpty(form.type),
    field_8: nonEmpty(form.handlingDept),
    field_9: nonEmpty(form.materialCategory),
    field_10: nonEmpty(form.materialState),
    field_11: nonEmpty(form.manufacturer),
    field_13: nonEmpty(form.crType),
    field_14: isDiscontinue ? null : (payload.xrfInputMode === "upload" ? "Upload" : "Request"),
    field_15: nonEmpty(reasonLegacy),
    field_16: nonEmpty(dispositionLegacy),
    field_18: nonEmpty(form.note),
    Use_Date: dateOnly(form.useDate),
    Effective_Date: dateOnly(isReplacement ? form.replacementDate : isDiscontinue ? form.finalUseDate : null),
    Request_Reason: nonEmpty(form.requestReason),
    Replacement_Reason: isReplacement ? nonEmpty(form.replacementReason) : null,
    Replacement_Reason_Other: isReplacement && form.replacementReason === "기타" ? nonEmpty(form.replacementReasonOther) : null,
    Old_Item_Disposition: isReplacement ? nonEmpty(form.oldItemDisposition) : null,
    Replacement_Date: isReplacement ? dateOnly(form.replacementDate) : null,
    Discontinue_Reason: isDiscontinue ? nonEmpty(form.discontinueReason) : null,
    Discontinue_Reason_Other: isDiscontinue && form.discontinueReason === "기타" ? nonEmpty(form.discontinueReasonOther) : null,
    Final_Use_Date: isDiscontinue ? dateOnly(form.finalUseDate) : null,
    Stock_Disposition: isDiscontinue ? nonEmpty(form.stockDisposition) : null,
    Processed_At: payload.status && payload.status !== "Pending" ? (payload.processedAt || new Date().toISOString()) : null,
    Processed_By: payload.status && payload.status !== "Pending" ? nonEmpty(payload.actor || "admin") : null,
    Before_Target_Snapshot_JSON: payload.beforeTargetSnapshot ? JSON.stringify(payload.beforeTargetSnapshot) : null,
    Is_Migration: false,
    Requester_Name: nonEmpty(form.requesterName),
  };
}

function itemFieldsFromPayload(itemId, payload) {
  const item = payload.item || {};
  return {
    Title: itemId,
    field_1: cleanText(payload.partNumber).trim(),
    field_2: cleanText(item.name || payload.form?.itemName || "신규 등록 요청 품목").trim(),
    field_3: nonEmpty(item.nameEn),
    field_4: item.type || payload.form?.type || "Auxiliary Materials",
    field_5: item.dept || payload.form?.handlingDept || "Assembly",
    field_6: item.materialCategory || payload.form?.materialCategory || "Others",
    field_7: nonEmpty(item.materialState || payload.form?.materialState),
    field_8: item.crType || payload.form?.crType || "비접촉",
    field_9: item.lifecycle || (payload.requestType === "Replacement" ? "NewReplacement" : "NewItem"),
    field_10: item.isCurrent !== false,
    field_11: item.registrationPeriodNo == null ? null : Number(item.registrationPeriodNo),
    field_13: nonEmpty(item.actionNote),
    Replacement_Of: payload.requestType === "Replacement" ? nonEmpty(payload.targetPartNumber) : nonEmpty(item.replacementOf),
    Replacement_Date: payload.requestType === "Replacement"
      ? dateOnly(item.replacementDate || payload.form?.replacementDate)
      : null,
  };
}

async function handleCreateRequest(siteId, accessToken, payload) {
  const requestType = payload?.requestType;
  if (!["New", "Replacement", "Discontinue"].includes(requestType)) throw new Error("requestType은 New / Replacement / Discontinue 중 하나여야 합니다.");

  const requestRows = await readList(siteId, "XRF_Requests", accessToken);
  const isDiscontinue = requestType === "Discontinue";
  const itemId = isDiscontinue ? null : (payload?.itemId || makeItemId(payload?.partNumber));
  let source=null;
  if (!isDiscontinue) {
    const itemRows = await readList(siteId, "XRF_Items", accessToken);
    const duplicate = findDuplicateRegistration(itemRows, requestRows, payload?.partNumber, itemId);
    if (duplicate) {
      const error = new Error(`동일 품번(${cleanText(payload?.partNumber).trim()})의 신규등록이 이미 존재하거나 처리 중입니다.`);
      error.status = 409;
      throw error;
    }
    if(payload.initialMeasurement?.elements){
      source=await validatedSource(siteId,accessToken,{...payload.initialMeasurement,itemId,partNumber:payload.partNumber},itemRows);
      if(payload.xrfInputMode==="upload" && !source)throw new Error("신규 등록에 필요한 원본 파일이 없습니다.");
    }else if(payload.xrfInputMode==="upload")throw new Error("신규 등록 측정 결과가 없습니다.");
  }
  const requestId = nextRequestId(requestRows, requestType, payload?.targetPartNumber, payload?.requestedDate);
  const created = [];
  let measurement=null;
  try {
    const request = await createListItem(siteId, "XRF_Requests", requestFieldsFromPayload(requestId, payload, itemId), accessToken);
    created.push(["XRF_Requests", request.id]);

    let item = null;
    if (!isDiscontinue) {
      item = await createListItem(siteId, "XRF_Items", itemFieldsFromPayload(itemId, payload), accessToken);
      created.push(["XRF_Items", item.id]);
    }

    if (!isDiscontinue && payload?.initialMeasurement?.elements) {
      measurement = await createMeasurementRecord(siteId, accessToken, {
        itemId,
        partNumber: payload.partNumber,
        measuredDate: payload.initialMeasurement.measuredDate,
        role: "Initial",
        periodNo: 0,
        attemptNo: 1,
        parentMeasurementId: null,
        sourceFileName: payload.initialMeasurement.sourceFileName,
        sourceSheet: payload.initialMeasurement.sourceSheet,
        requesterName: payload.form?.requesterName,
        elements: payload.initialMeasurement.elements,
      },source);
      if (payload?.initialMeasurement?.requestStatus && payload.initialMeasurement.requestStatus !== "Pending") {
        await patchListItem(siteId, "XRF_Requests", request.id, {
          field_2: payload.initialMeasurement.requestStatus,
          Processed_At: new Date().toISOString(),
          Processed_By: nonEmpty(payload.actor || "admin"),
        }, accessToken);
      }
    }

    // Existing target is patched last. This keeps create/measurement failures from leaving the old master in a terminal state.
    if (requestType === "Replacement" && payload?.targetSpItemId) {
      await patchListItem(siteId, "XRF_Items", payload.targetSpItemId, {
        field_9: "ReplacedOld",
        field_10: false,
        Replacement_Date: dateOnly(payload?.form?.replacementDate),
        Lifecycle_End_Date: dateOnly(payload?.form?.replacementDate),
      }, accessToken);
    }

    if (isDiscontinue && payload?.status === "Applied" && payload?.targetSpItemId) {
      await patchListItem(siteId, "XRF_Items", payload.targetSpItemId, {
        field_9: "Discontinued",
        field_10: false,
        Replacement_Date: dateOnly(payload?.form?.finalUseDate || payload?.requestedDate),
      }, accessToken);
    }

    return {
      requestId,
      requestSpItemId: request.id,
      itemId,
      itemSpItemId: item?.id || null,
      measurement,
    };
  } catch (error) {
    // A completed measurement must never be orphaned when a later status patch fails.
    if(error.needsReview)throw error;
    if(measurement)throw new Error(measurement.measurementId+" 측정 저장 후 상태 갱신 오류. 중복 등록 전 품목·의뢰 상태를 확인하세요. "+error.message);
    for (const [listName, itemSpId] of created.reverse()) {
      try { await deleteListItem(siteId, listName, itemSpId, accessToken); }
      catch { throw new Error(requestId+" 등록 복구 실패. 재시도 전 의뢰와 품목을 확인하세요."); }
    }
    throw error;
  }
}

async function handleSaveMeasurement(siteId, accessToken, payload) {
  // 화면을 연 뒤 다른 사용자가 단종·대체 처리했을 수 있어 첫 쓰기 전에 마스터를 다시 확인합니다.
  // 구형 요청에는 SharePoint 행 번호가 없으므로 Item_ID로 유일한 행을 확인합니다.
  const itemId = cleanText(payload?.itemId).trim();
  const partNumber = cleanText(payload?.partNumber).trim();
  const candidates = payload?.itemSpItemId
    ? [await findListItem(siteId, "XRF_Items", payload.itemSpItemId, accessToken)]
    : (await readList(siteId, "XRF_Items", accessToken)).filter(row => cleanText(row?.fields?.Title).trim() === itemId);
  const fields = candidates.length === 1 ? candidates[0]?.fields : null;
  if (!fields || !itemId || !partNumber || cleanText(fields.Title).trim() !== itemId || cleanText(fields.field_1).trim() !== partNumber) {
    const error = new Error("측정 대상 품목을 확인할 수 없습니다. 목록을 새로고침하고 품번을 확인하세요.");
    error.status = 409;
    throw error;
  }
  if (["Discontinued", "ReplacedOld", "Cancelled"].includes(cleanText(fields.field_9).trim())) {
    const error = new Error("단종·대체·취소된 품목에는 측정 결과를 추가할 수 없습니다. 목록을 새로고침하세요.");
    error.status = 409;
    throw error;
  }
  const source=await validatedSource(siteId,accessToken,payload);
  const measurement = await createMeasurementRecord(siteId, accessToken, payload,source);
  try {
    if (payload?.itemSpItemId && payload?.itemPatch) {
      const patch = {};
      if (payload.itemPatch.actionNote !== undefined) patch.field_13 = nonEmpty(payload.itemPatch.actionNote);
      if (payload.itemPatch.registrationPeriodNo !== undefined) patch.field_11 = payload.itemPatch.registrationPeriodNo == null ? null : Number(payload.itemPatch.registrationPeriodNo);
      if (Object.keys(patch).length) await patchListItem(siteId, "XRF_Items", payload.itemSpItemId, patch, accessToken);
    }
    if (payload?.requestSpItemId && payload?.requestStatus) {
      const fields = { field_2: payload.requestStatus };
      if (payload.requestStatus !== "Pending") {
        fields.Processed_At = new Date().toISOString();
        fields.Processed_By = nonEmpty(payload.actor || "admin");
      }
      await patchListItem(siteId, "XRF_Requests", payload.requestSpItemId, fields, accessToken);
    }
    return measurement;
  } catch(error) {
    throw new Error(measurement.measurementId+" 측정 저장 후 상태 갱신 오류. 중복 등록 전 품목·의뢰 상태를 확인하세요. "+error.message);
  }
}

async function handleSavePeriodSubstitution(siteId, accessToken, payload) {
  if (!verifyPrecisionHandoffPassword(payload?.adminPassword)) {
    const error = new Error("관리자 비밀번호가 올바르지 않습니다.");
    error.status = 403;
    throw error;
  }
  const sourceItem = await findListItem(siteId, "XRF_Items", payload?.itemSpItemId, accessToken);
  const substituteItem = await findListItem(siteId, "XRF_Items", payload?.substituteItemSpItemId, accessToken);
  const periodNo = Number(payload?.periodNo);
  const linkedMeasurementId = cleanText(payload?.linkedMeasurementId).trim();
  if (!sourceItem || !substituteItem) throw new Error("원품목 또는 대체품 DB 행을 찾지 못했습니다.");
  if (!Number.isInteger(periodNo) || periodNo < 1) throw new Error("대체품 사용 이력에는 올바른 Pn 번호가 필요합니다.");
  if (!linkedMeasurementId) throw new Error("대체품 XRF 측정 ID가 필요합니다.");
  const measurements = await readList(siteId, "XRF_Measurements", accessToken);
  const linkedMeasurement = measurements.find(row => cleanText(row?.fields?.Title).trim() === linkedMeasurementId);
  if (!linkedMeasurement) throw new Error("연결할 대체품 XRF 측정 건을 찾지 못했습니다.");
  if (cleanText(linkedMeasurement?.fields?.field_1).trim() !== cleanText(substituteItem?.fields?.Title).trim()) {
    throw new Error("선택한 XRF 측정 건이 대체품 Item_ID와 일치하지 않습니다.");
  }

  const now = new Date().toISOString();
  const eventId = cleanText(payload?.eventId).trim()
    || `SUB_${cleanText(sourceItem?.fields?.Title).trim()}_P${periodNo}_${yyyymmdd(payload?.effectiveDate || linkedMeasurement?.fields?.Measured_Date || now)}`;
  const event = {
    eventId,
    eventType: "SUBSTITUTED",
    status: "ACTIVE",
    periodNo,
    effectiveDate: dateOnly(payload?.effectiveDate || linkedMeasurement?.fields?.Measured_Date),
    substituteItemId: cleanText(substituteItem?.fields?.Title).trim(),
    substitutePartNumber: cleanText(substituteItem?.fields?.field_1).trim(),
    substituteItemName: cleanText(substituteItem?.fields?.field_2).trim(),
    substituteItemNameEn: cleanText(substituteItem?.fields?.field_3).trim(),
    linkedMeasurementId,
    reason: nonEmpty(payload?.reason) || "해당 주기 대체품 사용",
    createdAt: now,
    createdBy: nonEmpty(payload?.actor || "admin"),
  };
  const requestRows = await readList(siteId, "XRF_Requests", accessToken);
  const existing = requestRows.find(row => cleanText(row?.fields?.Title).trim() === eventId) || null;
  const fields = {
    Title: eventId,
    field_1: "PeriodSubstitution",
    field_2: "Applied",
    field_3: cleanText(sourceItem?.fields?.Title).trim(),
    field_4: event.substituteItemId,
    field_5: event.substitutePartNumber,
    field_6: event.substituteItemName,
    field_15: event.reason,
    Effective_Date: event.effectiveDate,
    Processed_At: now,
    Processed_By: event.createdBy,
    Before_Target_Snapshot_JSON: JSON.stringify(event),
    Is_Migration: false,
  };
  let request;
  if (existing) {
    await patchListItem(siteId, "XRF_Requests", existing.id, fields, accessToken);
    request = existing;
  } else {
    request = await createListItem(siteId, "XRF_Requests", fields, accessToken);
  }
  return { event, itemSpItemId: sourceItem.id, requestSpItemId: request.id };
}

async function handleCorrectM02Cb100PartNumber(siteId, accessToken, payload) {
  if (!verifyPrecisionHandoffPassword(payload?.adminPassword)) {
    const error = new Error("관리자 비밀번호가 올바르지 않습니다.");
    error.status = 403;
    throw error;
  }

  const oldItemId = "ITM_M_07_01";
  const oldPartNumber = "M-07-01";
  const oldMeasurementId = "M-07-01_20260130_01";
  const newItemId = "ITM_M_02_01";
  const newPartNumber = "M-02-01";
  const newMeasurementId = "M-02-01_20260130_01";
  const eventId = "SUB_ITM_M_02_P1_20260130";

  const itemRows = await readList(siteId, "XRF_Items", accessToken);
  const measurementRows = await readList(siteId, "XRF_Measurements", accessToken);
  const elementRows = await readList(siteId, "XRF_ElementResults", accessToken);
  const precisionRows = await readList(siteId, "XRF_PrecisionAnalyses", accessToken);
  const requestRows = await readList(siteId, "XRF_Requests", accessToken);

  const newItem = itemRows.find(row => cleanText(row?.fields?.Title).trim() === newItemId
    || cleanText(row?.fields?.field_1).trim() === newPartNumber) || null;
  const newMeasurement = measurementRows.find(row => cleanText(row?.fields?.Title).trim() === newMeasurementId) || null;
  const oldItem = itemRows.find(row => cleanText(row?.fields?.Title).trim() === oldItemId
    && cleanText(row?.fields?.field_1).trim() === oldPartNumber) || null;
  const oldMeasurement = measurementRows.find(row => cleanText(row?.fields?.Title).trim() === oldMeasurementId
    && cleanText(row?.fields?.field_1).trim() === oldItemId) || null;
  const eventRow = requestRows.find(row => cleanText(row?.fields?.Title).trim() === eventId
    && cleanText(row?.fields?.field_1).trim().toLowerCase() === "periodsubstitution") || null;

  if (!oldItem && !oldMeasurement && newItem && newMeasurement && eventRow) {
    const event = parseJsonObject(eventRow?.fields?.Before_Target_Snapshot_JSON);
    if (event?.substituteItemId === newItemId && event?.substitutePartNumber === newPartNumber
      && event?.linkedMeasurementId === newMeasurementId) {
      return {
        alreadyApplied: true,
        substituteItemSpItemId: newItem.id,
        substituteMeasurementSpItemId: newMeasurement.id,
        requestSpItemId: eventRow.id,
      };
    }
  }
  if (newItem || newMeasurement) throw new Error("M-02-01 품번 또는 측정 ID가 이미 다른 행에서 사용 중입니다.");
  if (!oldItem || !oldMeasurement || !eventRow) throw new Error("정정할 CB-100 품목, 측정 또는 대체 이력 행을 찾지 못했습니다.");
  if (precisionRows.some(row => cleanText(row?.fields?.field_1).trim() === oldMeasurementId)) {
    throw new Error("CB-100 측정 건에 정밀분석 참조가 있어 자동 정정을 중단했습니다.");
  }
  const oldElements = elementRows.filter(row => cleanText(row?.fields?.Title).trim() === oldMeasurementId);
  if (oldElements.length !== XRF_SOURCE_ELEMENTS.length
    || XRF_SOURCE_ELEMENTS.some(element => !oldElements.some(row => cleanText(row?.fields?.field_1).trim() === element))) {
    throw new Error("CB-100 원소 결과가 6개로 완전하지 않아 자동 정정을 중단했습니다.");
  }

  const oldEventJson = eventRow?.fields?.Before_Target_Snapshot_JSON;
  const oldEvent = parseJsonObject(oldEventJson);
  const correctedEvent = {
    ...oldEvent,
    eventId,
    substituteItemId: newItemId,
    substitutePartNumber: newPartNumber,
    linkedMeasurementId: newMeasurementId,
  };
  const rollback = [];
  try {
    await patchListItem(siteId, "XRF_Items", oldItem.id, { Title: newItemId, field_1: newPartNumber }, accessToken);
    rollback.push(["XRF_Items", oldItem.id, { Title: oldItemId, field_1: oldPartNumber }]);

    await patchListItem(siteId, "XRF_Measurements", oldMeasurement.id, { Title: newMeasurementId, field_1: newItemId }, accessToken);
    rollback.push(["XRF_Measurements", oldMeasurement.id, { Title: oldMeasurementId, field_1: oldItemId }]);

    for (const row of oldElements) {
      await patchListItem(siteId, "XRF_ElementResults", row.id, { Title: newMeasurementId }, accessToken);
      rollback.push(["XRF_ElementResults", row.id, { Title: oldMeasurementId }]);
    }

    await patchListItem(siteId, "XRF_Requests", eventRow.id, {
      field_4: newItemId,
      field_5: newPartNumber,
      Before_Target_Snapshot_JSON: JSON.stringify(correctedEvent),
    }, accessToken);
    rollback.push(["XRF_Requests", eventRow.id, {
      field_4: eventRow?.fields?.field_4,
      field_5: eventRow?.fields?.field_5,
      Before_Target_Snapshot_JSON: oldEventJson,
    }]);

    const verifiedItems = await readList(siteId, "XRF_Items", accessToken);
    const verifiedMeasurements = await readList(siteId, "XRF_Measurements", accessToken);
    const verifiedElements = await readList(siteId, "XRF_ElementResults", accessToken);
    const verifiedRequests = await readList(siteId, "XRF_Requests", accessToken);
    const verifiedEventRow = verifiedRequests.find(row => String(row.id) === String(eventRow.id));
    const verifiedEvent = parseJsonObject(verifiedEventRow?.fields?.Before_Target_Snapshot_JSON);
    if (!verifiedItems.some(row => String(row.id) === String(oldItem.id)
      && cleanText(row?.fields?.Title).trim() === newItemId
      && cleanText(row?.fields?.field_1).trim() === newPartNumber)) throw new Error("CB-100 품번 정정 검증에 실패했습니다.");
    if (!verifiedMeasurements.some(row => String(row.id) === String(oldMeasurement.id)
      && cleanText(row?.fields?.Title).trim() === newMeasurementId
      && cleanText(row?.fields?.field_1).trim() === newItemId)) throw new Error("CB-100 측정 연결 정정 검증에 실패했습니다.");
    if (verifiedElements.filter(row => cleanText(row?.fields?.Title).trim() === newMeasurementId).length !== XRF_SOURCE_ELEMENTS.length) {
      throw new Error("CB-100 원소 결과 연결 정정 검증에 실패했습니다.");
    }
    if (verifiedEvent?.substituteItemId !== newItemId || verifiedEvent?.substitutePartNumber !== newPartNumber
      || verifiedEvent?.linkedMeasurementId !== newMeasurementId) throw new Error("CB-100 대체 이력 정정 검증에 실패했습니다.");

    return {
      alreadyApplied: false,
      oldPartNumber,
      newPartNumber,
      substituteItemSpItemId: oldItem.id,
      substituteMeasurementSpItemId: oldMeasurement.id,
      requestSpItemId: eventRow.id,
      correctedElementCount: oldElements.length,
    };
  } catch (error) {
    for (const [listName, itemSpId, fields] of rollback.reverse()) {
      try { await patchListItem(siteId, listName, itemSpId, fields, accessToken); } catch {}
    }
    throw error;
  }
}

async function handleCorrectS01ReplacementLifecycle(siteId, accessToken, payload) {
  if (!verifyPrecisionHandoffPassword(payload?.adminPassword)) {
    const error = new Error("관리자 비밀번호가 올바르지 않습니다.");
    error.status = 403;
    throw error;
  }

  const parentItemId = "ITM_S_01";
  const parentPartNumber = "S-01";
  const replacementDate = "2026-07-14";
  const expectedChildren = new Set(["S-01-01", "S-01-02"]);
  const itemRows = await readList(siteId, "XRF_Items", accessToken);
  const parent = itemRows.find(row => cleanText(row?.fields?.Title).trim() === parentItemId
    && cleanText(row?.fields?.field_1).trim() === parentPartNumber) || null;
  if (!parent) throw new Error("정정할 S-01 원품목 행을 찾지 못했습니다.");

  const children = itemRows.filter(row => cleanText(row?.fields?.Replacement_Of).trim() === parentPartNumber);
  const childParts = new Set(children.map(row => cleanText(row?.fields?.field_1).trim()));
  if (children.length !== expectedChildren.size || [...expectedChildren].some(code => !childParts.has(code))) {
    throw new Error("S-01-01 및 S-01-02 대체 관계가 완전하지 않아 S-01 자동 정정을 중단했습니다.");
  }
  if (children.some(row => dateOnly(row?.fields?.Replacement_Date) !== replacementDate)) {
    throw new Error("S-01 대체품의 대체일이 서로 일치하지 않아 자동 정정을 중단했습니다.");
  }

  const alreadyApplied = cleanText(parent?.fields?.field_9).trim() === "ReplacedOld"
    && parent?.fields?.field_10 === false
    && dateOnly(parent?.fields?.Replacement_Date) === replacementDate
    && dateOnly(parent?.fields?.Lifecycle_End_Date) === replacementDate;
  if (alreadyApplied) return { alreadyApplied: true, parentSpItemId: parent.id, replacementDate };

  await patchListItem(siteId, "XRF_Items", parent.id, {
    field_9: "ReplacedOld",
    field_10: false,
    Replacement_Date: replacementDate,
    Lifecycle_End_Date: replacementDate,
  }, accessToken);

  const verified = await findListItem(siteId, "XRF_Items", parent.id, accessToken);
  if (cleanText(verified?.fields?.field_9).trim() !== "ReplacedOld"
    || verified?.fields?.field_10 !== false
    || dateOnly(verified?.fields?.Replacement_Date) !== replacementDate
    || dateOnly(verified?.fields?.Lifecycle_End_Date) !== replacementDate) {
    throw new Error("S-01 대체 종료 상태 저장 검증에 실패했습니다.");
  }
  return {
    alreadyApplied: false,
    parentSpItemId: parent.id,
    lifecycle: "ReplacedOld",
    isCurrent: false,
    replacementDate,
    lifecycleEndDate: replacementDate,
    childPartNumbers: [...expectedChildren],
  };
}

async function handleMigrateM02Cb100Substitution(siteId, accessToken, payload) {
  if (!verifyPrecisionHandoffPassword(payload?.adminPassword)) {
    const error = new Error("관리자 비밀번호가 올바르지 않습니다.");
    error.status = 403;
    throw error;
  }
  const sourceItemId = "ITM_M_02";
  const sourcePartNumber = "M-02";
  const sourceMeasurementId = "M-02_20260130_01";
  const substituteItemId = "ITM_M_02_01";
  const substitutePartNumber = "M-02-01";
  const substituteMeasurementId = "M-02-01_20260130_01";
  const effectiveDate = "2026-01-30";
  const eventId = "SUB_ITM_M_02_P1_20260130";

  const itemRows = await readList(siteId, "XRF_Items", accessToken);
  const measurementRows = await readList(siteId, "XRF_Measurements", accessToken);
  const elementRows = await readList(siteId, "XRF_ElementResults", accessToken);
  const precisionRows = await readList(siteId, "XRF_PrecisionAnalyses", accessToken);
  const requestRows = await readList(siteId, "XRF_Requests", accessToken);
  const sourceItem = itemRows.find(row => cleanText(row?.fields?.Title).trim() === sourceItemId
    && cleanText(row?.fields?.field_1).trim() === sourcePartNumber);
  if (!sourceItem) throw new Error("M-02 원품목을 찾지 못했습니다.");
  const sourceMeasurement = measurementRows.find(row => cleanText(row?.fields?.Title).trim() === sourceMeasurementId) || null;
  const existingSubstituteItem = itemRows.find(row => cleanText(row?.fields?.Title).trim() === substituteItemId
    || cleanText(row?.fields?.field_1).trim() === substitutePartNumber) || null;
  const existingSubstituteMeasurement = measurementRows.find(row => cleanText(row?.fields?.Title).trim() === substituteMeasurementId) || null;
  const existingEventRow = requestRows.find(row => cleanText(row?.fields?.Title).trim() === eventId
    && cleanText(row?.fields?.field_1).trim().toLowerCase() === "periodsubstitution") || null;
  const existingEvent = existingEventRow
    ? { ...parseJsonObject(existingEventRow?.fields?.Before_Target_Snapshot_JSON), eventId }
    : null;

  if (!sourceMeasurement && existingSubstituteItem && existingSubstituteMeasurement && existingEvent) {
    return {
      alreadyApplied: true,
      substituteItemSpItemId: existingSubstituteItem.id,
      substituteMeasurementSpItemId: existingSubstituteMeasurement.id,
      event: existingEvent,
    };
  }
  if (!sourceMeasurement) throw new Error("이관할 M-02 P1 측정 건을 찾지 못했습니다.");
  if (cleanText(sourceMeasurement?.fields?.field_1).trim() !== sourceItemId
    || dateOnly(sourceMeasurement?.fields?.Measured_Date) !== effectiveDate) {
    throw new Error("M-02 P1 원본 측정 건의 Item_ID 또는 측정일이 예상값과 다릅니다.");
  }
  if (precisionRows.some(row => cleanText(row?.fields?.field_1).trim() === sourceMeasurementId)) {
    throw new Error("M-02 P1에 정밀분석 참조가 있어 자동 이관을 중단했습니다.");
  }
  const sourceElements = elementRows.filter(row => cleanText(row?.fields?.Title).trim() === sourceMeasurementId);
  if (sourceElements.length !== XRF_SOURCE_ELEMENTS.length
    || XRF_SOURCE_ELEMENTS.some(element => !sourceElements.some(row => cleanText(row?.fields?.field_1).trim() === element))) {
    throw new Error("M-02 P1 원소 결과가 6개로 완전하지 않아 자동 이관을 중단했습니다.");
  }
  if (existingSubstituteItem && cleanText(existingSubstituteItem?.fields?.Title).trim() !== substituteItemId) {
    throw new Error("M-02-01 품번이 다른 Item_ID로 이미 사용 중입니다.");
  }

  let substituteItem = existingSubstituteItem;
  let substituteMeasurement = existingSubstituteMeasurement;
  const created = [];
  const backup = {
    sourceMeasurementSpItemId: sourceMeasurement.id,
    measurementFields: sourceMeasurement.fields,
    elementRows: sourceElements.map(row => ({ spItemId: row.id, fields: row.fields })),
  };
  try {
    if (!substituteItem) {
      substituteItem = await createListItem(siteId, "XRF_Items", {
        Title: substituteItemId,
        field_1: substitutePartNumber,
        field_2: "CB-100 초음파세척액",
        field_3: "CB-100 Ultrasonic cleaning agent",
        field_4: sourceItem.fields?.field_4 || "Auxiliary Materials",
        field_5: sourceItem.fields?.field_5 || "Molding",
        field_6: sourceItem.fields?.field_6 || "Chemical",
        field_7: sourceItem.fields?.field_7 || "Liquid",
        field_8: sourceItem.fields?.field_8 || "직접접촉+비잔류",
        field_9: "Discontinued",
        field_10: false,
        field_13: "M-02 P1 기간 임시 대체 사용 이력 · 현재 사용 종료",
        Lifecycle_End_Date: effectiveDate,
      }, accessToken);
      created.push(["XRF_Items", substituteItem.id]);
    }

    if (!substituteMeasurement) {
      const elements = Object.fromEntries(sourceElements.map(row => [cleanText(row?.fields?.field_1).trim(), {
        rawPpm: row?.fields?.field_2,
        rawSigma: row?.fields?.field_3,
        rawJudgement: row?.fields?.field_4,
      }]));
      const measurement = await createMeasurementRecord(siteId, accessToken, {
        itemId: substituteItemId,
        partNumber: substitutePartNumber,
        measuredDate: effectiveDate,
        role: "Initial",
        periodNo: 0,
        attemptNo: 1,
        sourceFileName: sourceMeasurement?.fields?.field_6,
        sourceSheet: sourceMeasurement?.fields?.field_7,
        requesterName: sourceMeasurement?.fields?.Requester_Name,
        elements,
      });
      if (measurement.measurementId !== substituteMeasurementId) {
        throw new Error(`CB-100 측정 ID가 예상값과 다릅니다: ${measurement.measurementId}`);
      }
      substituteMeasurement = await findListItem(siteId, "XRF_Measurements", measurement.measurementSpItemId, accessToken);
      created.push(["XRF_Measurements", measurement.measurementSpItemId]);
      if (sourceMeasurement?.fields?.Source_File_ID || sourceMeasurement?.fields?.Source_File_URL) {
        await patchListItemExistingFields(siteId, "XRF_Measurements", measurement.measurementSpItemId, {
          Source_File_ID: sourceMeasurement?.fields?.Source_File_ID,
          Source_File_URL: sourceMeasurement?.fields?.Source_File_URL,
        }, accessToken, { allowEmpty: true });
      }
    }

    const verifiedElementRows = await readList(siteId, "XRF_ElementResults", accessToken);
    const verifiedElements = verifiedElementRows.filter(row => cleanText(row?.fields?.Title).trim() === substituteMeasurementId);
    if (verifiedElements.length !== XRF_SOURCE_ELEMENTS.length) throw new Error("CB-100 R 원소 결과 6건 검증에 실패했습니다.");

    const event = {
      eventId,
      eventType: "SUBSTITUTED",
      status: "ACTIVE",
      periodNo: 1,
      effectiveDate,
      substituteItemId,
      substitutePartNumber,
      substituteItemName: "CB-100 초음파세척액",
      substituteItemNameEn: "CB-100 Ultrasonic cleaning agent",
      linkedMeasurementId: substituteMeasurementId,
      reason: "M-02 P1 기간 CB-100 임시 대체 사용",
      createdAt: new Date().toISOString(),
      createdBy: nonEmpty(payload?.actor || "admin"),
      migrationBackup: backup,
    };
    const eventFields = {
      Title: eventId,
      field_1: "PeriodSubstitution",
      field_2: "Applied",
      field_3: sourceItemId,
      field_4: substituteItemId,
      field_5: substitutePartNumber,
      field_6: event.substituteItemName,
      field_15: event.reason,
      Effective_Date: effectiveDate,
      Processed_At: event.createdAt,
      Processed_By: event.createdBy,
      Before_Target_Snapshot_JSON: JSON.stringify(event),
      Is_Migration: false,
    };
    if (existingEventRow) {
      await patchListItem(siteId, "XRF_Requests", existingEventRow.id, eventFields, accessToken);
    } else {
      const eventRow = await createListItem(siteId, "XRF_Requests", eventFields, accessToken);
      created.push(["XRF_Requests", eventRow.id]);
    }

    for (const row of sourceElements) await deleteListItem(siteId, "XRF_ElementResults", row.id, accessToken);
    await deleteListItem(siteId, "XRF_Measurements", sourceMeasurement.id, accessToken);

    const finalMeasurements = await readList(siteId, "XRF_Measurements", accessToken);
    const finalElements = await readList(siteId, "XRF_ElementResults", accessToken);
    if (finalMeasurements.some(row => cleanText(row?.fields?.Title).trim() === sourceMeasurementId)) {
      throw new Error("기존 M-02 P1 측정 헤더 제거 검증에 실패했습니다.");
    }
    if (finalElements.some(row => cleanText(row?.fields?.Title).trim() === sourceMeasurementId)) {
      throw new Error("기존 M-02 P1 원소 결과 제거 검증에 실패했습니다.");
    }
    return {
      alreadyApplied: false,
      substituteItemSpItemId: substituteItem.id,
      substituteMeasurementSpItemId: substituteMeasurement.id,
      event,
      deletedSourceMeasurementId: sourceMeasurementId,
      migratedElementCount: verifiedElements.length,
    };
  } catch (error) {
    // 원본 M-02 행은 마지막 단계까지 유지합니다. 생성 단계 실패 시 이번 작업에서 만든 행만 되돌립니다.
    if (sourceMeasurement && (await readList(siteId, "XRF_Measurements", accessToken))
      .some(row => cleanText(row?.fields?.Title).trim() === sourceMeasurementId)) {
      for (const [listName, itemSpId] of created.reverse()) {
        try {
          if (listName === "XRF_Measurements") {
            const rows = await readList(siteId, "XRF_ElementResults", accessToken);
            for (const row of rows.filter(candidate => cleanText(candidate?.fields?.Title).trim() === substituteMeasurementId)) {
              await deleteListItem(siteId, "XRF_ElementResults", row.id, accessToken);
            }
          }
          await deleteListItem(siteId, listName, itemSpId, accessToken);
        } catch {}
      }
    }
    throw error;
  }
}

async function handleUpdateItem(siteId, accessToken, payload) {
  const itemSpItemId = payload?.itemSpItemId;
  const oldCode = cleanText(payload?.oldCode).trim();
  const newCode = cleanText(payload?.newCode).trim();
  if (!itemSpItemId || !newCode) throw new Error("품목 수정에 itemSpItemId와 newCode가 필요합니다.");
  await patchListItem(siteId, "XRF_Items", itemSpItemId, {
    field_1: newCode,
    field_2: cleanText(payload?.name).trim(),
    field_3: nonEmpty(payload?.nameEn),
    field_5: cleanText(payload?.dept).trim(),
  }, accessToken);

  if (oldCode && oldCode !== newCode) {
    const itemRows = await readList(siteId, "XRF_Items", accessToken);
    for (const row of itemRows) {
      if (row.id === itemSpItemId) continue;
      if (cleanText(row?.fields?.Replacement_Of).trim() === oldCode) {
        await patchListItem(siteId, "XRF_Items", row.id, { Replacement_Of: newCode }, accessToken);
      }
    }
    const requestRows = await readList(siteId, "XRF_Requests", accessToken);
    for (const row of requestRows) {
      if (cleanText(row?.fields?.field_5).trim() === oldCode) {
        await patchListItem(siteId, "XRF_Requests", row.id, { field_5: newCode }, accessToken);
      }
    }
  }
  return { oldCode, newCode };
}

async function handleProcessDiscontinue(siteId, accessToken, payload) {
  if (!payload?.requestSpItemId) throw new Error("단종 처리 Request SharePoint Item ID가 없습니다.");
  const approved = payload?.status === "Applied";
  const rejected = payload?.status === "Rejected";
  if (!approved && !rejected) throw new Error("단종 처리 status는 Applied 또는 Rejected여야 합니다.");

  await patchListItem(siteId, "XRF_Requests", payload.requestSpItemId, {
    field_2: payload.status,
    Processed_At: payload.processedAt || new Date().toISOString(),
    Processed_By: nonEmpty(payload.actor || "admin"),
    Before_Target_Snapshot_JSON: approved && payload.beforeTargetSnapshot ? JSON.stringify(payload.beforeTargetSnapshot) : null,
  }, accessToken);

  if (approved && payload?.targetSpItemId) {
    await patchListItem(siteId, "XRF_Items", payload.targetSpItemId, {
      field_9: "Discontinued",
      field_10: false,
      Replacement_Date: dateOnly(payload.finalUseDate || payload.processedAt),
    }, accessToken);
  }
  return { status: payload.status };
}

async function handleRevertDiscontinue(siteId, accessToken, payload) {
  if (!payload?.requestSpItemId || !payload?.targetSpItemId) throw new Error("원복에 Request/Target SharePoint Item ID가 필요합니다.");
  const restored = payload?.restored || {};
  await patchListItem(siteId, "XRF_Items", payload.targetSpItemId, {
    field_9: restored.lifecycle || "ExistingActive",
    field_10: restored.isCurrent !== false,
    Replacement_Date: dateOnly(restored.replacementDate),
  }, accessToken);
  await patchListItem(siteId, "XRF_Requests", payload.requestSpItemId, {
    field_2: "Reverted",
    Reverted_At: dateOnly(payload.revertedAt || new Date().toISOString()),
    Reverted_By: nonEmpty(payload.actor || "admin"),
    Revert_Reason: nonEmpty(payload.reason),
    Restored_Target_Snapshot_JSON: payload.restored ? JSON.stringify(payload.restored) : null,
  }, accessToken);
  return { status: "Reverted" };
}

function precisionIdForTrigger(triggerMeasurementId) {
  const raw = `PREC_${cleanText(triggerMeasurementId).trim()}`;
  return raw.length <= 250 ? raw : `PREC_${Buffer.from(raw).toString("base64url").slice(0, 220)}`;
}

function verifyPrecisionHandoffPassword(value) {
  const actual = createHash("sha256").update(String(value || "")).digest();
  return actual.length === PRECISION_HANDOFF_PASSWORD_HASH.length
    && timingSafeEqual(actual, PRECISION_HANDOFF_PASSWORD_HASH);
}

async function handleSetPrecisionHandoffException(siteId, accessToken, payload) {
  if (!verifyPrecisionHandoffPassword(payload?.precisionHandoffPassword)) {
    const error = new Error("관리자 비밀번호가 올바르지 않습니다.");
    error.status = 403;
    throw error;
  }

  const triggerMeasurementId = cleanText(payload?.triggerMeasurementId).trim();
  if (!triggerMeasurementId) throw new Error("정밀분석 대상에서 제외할 XRF Measurement_ID가 없습니다.");
  const enabled = bool(payload?.enabled);
  const reasonCode = cleanText(payload?.reasonCode).trim().toUpperCase();
  const reasonDetail = cleanText(payload?.reasonDetail).trim();
  const evidence = cleanText(payload?.evidence).trim();

  if (enabled && !PRECISION_EXCEPTION_REASON_CODES.has(reasonCode)) {
    throw new Error("허용된 정밀분석 대상 제외 사유를 선택하세요.");
  }
  if (enabled && reasonCode === PRECISION_EXCEPTION_OTHER_REASON && !reasonDetail) {
    throw new Error("기타 상세 사유를 입력하세요.");
  }

  const measurements = await readList(siteId, "XRF_Measurements", accessToken);
  const measurement = measurements.find(row => cleanText(row?.fields?.Title).trim() === triggerMeasurementId) || null;
  if (!measurement) {
    throw new Error("실제 DB에 등록된 XRF 측정 건만 정밀분석 대상에서 제외할 수 있습니다.");
  }

  const precisionRows = await readList(siteId, "XRF_PrecisionAnalyses", accessToken);
  const header = precisionRows.find(row => cleanText(row?.fields?.field_1).trim() === triggerMeasurementId) || null;
  const alreadyRequested = !!cleanText(header?.fields?.Requested_At).trim();
  const hasPrecisionResult = !!cleanText(header?.fields?.field_5).trim() || header?.fields?.field_6 === true;
  if (enabled && (alreadyRequested || hasPrecisionResult)) {
    throw new Error("이미 정밀분석에 인계되었거나 결과가 등록된 건은 정밀분석 대상에서 제외할 수 없습니다.");
  }

  const exceptionRows = await readList(siteId, "XRF_PrecisionExceptions", accessToken);
  const eventIdRaw = `PREC_EXC_${triggerMeasurementId}`;
  const eventId = eventIdRaw.length <= 250
    ? eventIdRaw
    : `PREC_EXC_${Buffer.from(triggerMeasurementId).toString("base64url").slice(0, 220)}`;
  let eventRow = exceptionRows.find(row => cleanText(row?.fields?.Measurement_ID).trim() === triggerMeasurementId) || null;
  const now = new Date().toISOString();
  const actor = cleanText(payload?.actor || "admin").trim() || "admin";
  const wasActive = eventRow?.fields?.Is_Active === true || bool(eventRow?.fields?.Is_Active);
  if (!enabled && (!eventRow || !wasActive)) {
    throw new Error("해제할 정밀분석 대상 제외 기록이 없습니다.");
  }

  const fields = {
    Title: eventId,
    Measurement_ID: triggerMeasurementId,
    Item_ID: cleanText(measurement?.fields?.field_1).trim(),
    Exception_Reason: enabled ? reasonCode : cleanText(eventRow?.fields?.Exception_Reason).trim(),
    Exception_Detail: enabled ? reasonDetail : cleanText(eventRow?.fields?.Exception_Detail),
    Evidence_Reference: enabled ? evidence : cleanText(eventRow?.fields?.Evidence_Reference),
    Is_Active: enabled,
    Excluded_At: enabled ? (eventRow?.fields?.Excluded_At || now) : eventRow?.fields?.Excluded_At,
    Excluded_By: enabled ? (cleanText(eventRow?.fields?.Excluded_By).trim() || actor) : eventRow?.fields?.Excluded_By,
    Removed_At: enabled ? null : now,
    Removed_By: enabled ? null : actor,
  };

  if (!eventRow) {
    eventRow = await createListItem(siteId, "XRF_PrecisionExceptions", fields, accessToken);
  } else {
    await patchListItem(siteId, "XRF_PrecisionExceptions", eventRow.id, fields, accessToken);
  }

  const verified = await findListItem(siteId, "XRF_PrecisionExceptions", eventRow.id, accessToken);
  if (bool(verified?.fields?.Is_Active) !== enabled
    || cleanText(verified?.fields?.Measurement_ID).trim() !== triggerMeasurementId) {
    throw new Error("정밀분석 대상 제외 상태의 DB 저장 검증에 실패했습니다.");
  }
  if (enabled && (cleanText(verified?.fields?.Exception_Reason).trim() !== reasonCode
    || cleanText(verified?.fields?.Exception_Detail).trim() !== reasonDetail
    || cleanText(verified?.fields?.Evidence_Reference).trim() !== evidence)) {
    throw new Error("정밀분석 대상 제외 편집값의 DB 저장 검증에 실패했습니다.");
  }
  return {
    eventId,
    exceptionSpItemId: eventRow.id,
    triggerMeasurementId,
    handoffException: enabled,
    reasonCode: enabled ? reasonCode : "",
    reasonDetail: enabled ? reasonDetail : "",
    evidence: enabled ? evidence : "",
  };
}

async function inspectPrecisionExceptionSchema(siteId, accessToken) {
  const [list, columns] = await Promise.all([
    handleListInfo(siteId, accessToken, "XRF_PrecisionExceptions"),
    handleListColumns(siteId, accessToken, "XRF_PrecisionExceptions"),
  ]);
  const byName = new Map(columns.map(column => [column.name, column]));
  const expected = [
    ["Title", "text", false, false, false, false],
    ["Measurement_ID", "text", true, true, true, false],
    ["Item_ID", "text", true, false, false, false],
    ["Exception_Reason", "choice", true, false, false, false],
    ["Exception_Detail", "text", false, false, false, true],
    ["Evidence_Reference", "text", false, false, false, true],
    ["Is_Active", "boolean", false, false, false, false],
    ["Excluded_At", "dateTime", true, false, false, false],
    ["Excluded_By", "text", true, false, false, false],
    ["Removed_At", "dateTime", false, false, false, false],
    ["Removed_By", "text", false, false, false, false],
  ];
  const issues = [];
  for (const [name, type, required, unique, indexed, multiline] of expected) {
    const column = byName.get(name);
    if (!column) { issues.push(`${name}: missing`); continue; }
    if (column.type !== type) issues.push(`${name}: type=${column.type}, expected=${type}`);
    if (required && !column.required) issues.push(`${name}: required=false`);
    if (unique && !column.enforceUniqueValues) issues.push(`${name}: unique=false`);
    if (indexed && !column.indexed) issues.push(`${name}: indexed=false`);
    if (multiline && !column.allowMultipleLines) issues.push(`${name}: allowMultipleLines=false`);
  }
  const active = byName.get("Is_Active");
  const warnings = [];
  if (active && !active.required) warnings.push("Is_Active: required=false");
  if (active && !active.indexed) warnings.push("Is_Active: indexed=false");
  if (active && ![true, "true", "1", 1].includes(active.defaultValue)) {
    issues.push(`Is_Active: default=${String(active.defaultValue)}, expected=Yes`);
  }
  return { list, columns, issues, warnings };
}

function legacyPrecisionExceptionTarget(row, measurementById) {
  const fields = row?.fields || {};
  const event = parseJsonObject(fields.Before_Target_Snapshot_JSON);
  const measurementId = cleanText(event?.triggerMeasurementId || fields.field_4).trim();
  const measurement = measurementById.get(measurementId);
  const active = String(event?.status || fields.field_2 || "").trim().toUpperCase() === "ACTIVE"
    || String(fields.field_2 || "").trim().toLowerCase() === "applied";
  const eventIdRaw = cleanText(event?.eventId || fields.Title || `PREC_EXC_${measurementId}`).trim();
  return {
    sourceSpItemId: row?.id || null,
    fields: {
      Title: eventIdRaw.slice(0, 250),
      Measurement_ID: measurementId,
      Item_ID: cleanText(event?.itemId || fields.field_3 || measurement?.fields?.field_1).trim(),
      Exception_Reason: cleanText(event?.reasonCode || fields.field_5).trim(),
      Exception_Detail: cleanText(event?.reasonDetail || fields.field_15),
      Evidence_Reference: cleanText(event?.evidence),
      Is_Active: active,
      Excluded_At: event?.createdAt || fields.Processed_At || row?.createdDateTime || null,
      Excluded_By: cleanText(event?.createdBy || fields.Processed_By || "admin").trim() || "admin",
      Removed_At: active ? null : (event?.revokedAt || fields.Reverted_At || row?.lastModifiedDateTime || null),
      Removed_By: active ? null : (cleanText(event?.revokedBy || fields.Reverted_By).trim() || null),
    },
  };
}

async function handleMigratePrecisionExceptions(siteId, accessToken, payload) {
  const dryRun = payload?.dryRun !== false;
  const deleteLegacyPrecision = payload?.deleteLegacyPrecision === true;
  if (!dryRun && !verifyPrecisionHandoffPassword(payload?.precisionHandoffPassword)) {
    const error = new Error("관리자 비밀번호가 올바르지 않습니다.");
    error.status = 403;
    throw error;
  }

  const schema = await inspectPrecisionExceptionSchema(siteId, accessToken);
  if (schema.issues.length) {
    const error = new Error(`XRF_PrecisionExceptions 스키마 검증 실패: ${schema.issues.join("; ")}`);
    error.status = 409;
    throw error;
  }

  const [requestRows, measurementRows, existingRows] = await Promise.all([
    readList(siteId, "XRF_Requests", accessToken),
    readList(siteId, "XRF_Measurements", accessToken),
    readList(siteId, "XRF_PrecisionExceptions", accessToken),
  ]);
  const measurementById = new Map(measurementRows.map(row => [cleanText(row?.fields?.Title).trim(), row]));
  const legacyRows = requestRows.filter(row => cleanText(row?.fields?.field_1).trim().toLowerCase() === "precisionhandoffexception");
  const periodSubstitutionRows = requestRows.filter(row => cleanText(row?.fields?.field_1).trim().toLowerCase() === "periodsubstitution");
  const targets = legacyRows.map(row => legacyPrecisionExceptionTarget(row, measurementById));
  const invalid = targets.filter(target => {
    const fields = target.fields;
    return !fields.Measurement_ID || !measurementById.has(fields.Measurement_ID) || !fields.Item_ID
      || !fields.Exception_Reason || !fields.Excluded_At || !fields.Excluded_By;
  });
  const duplicateMeasurements = targets.map(target => target.fields.Measurement_ID)
    .filter((value, index, all) => value && all.indexOf(value) !== index);
  if (invalid.length || duplicateMeasurements.length) {
    const error = new Error(`마이그레이션 원본 검증 실패: invalid=${invalid.map(row => row.sourceSpItemId).join(",")}; duplicate=${unique(duplicateMeasurements).join(",")}`);
    error.status = 409;
    throw error;
  }
  const allowedReasons = new Set(schema.columns.find(column => column.name === "Exception_Reason")?.choices || []);
  const unsupportedReasons = unique(targets.map(target => target.fields.Exception_Reason).filter(reason => allowedReasons.size && !allowedReasons.has(reason)));
  if (unsupportedReasons.length) {
    const error = new Error(`Exception_Reason 선택값에 없는 기존 사유: ${unsupportedReasons.join(", ")}`);
    error.status = 409;
    throw error;
  }

  const plan = {
    list: schema.list,
    schemaColumns: schema.columns,
    schemaWarnings: schema.warnings,
    legacyPrecisionCount: legacyRows.length,
    existingExceptionCount: existingRows.length,
    periodSubstitutionCount: periodSubstitutionRows.length,
    measurementIds: targets.map(target => target.fields.Measurement_ID),
    periodSubstitutionIds: periodSubstitutionRows.map(row => ({ spItemId: row.id, title: row?.fields?.Title || "" })),
  };
  if (dryRun) return { dryRun: true, plan };

  const existingByMeasurement = new Map(existingRows.map(row => [cleanText(row?.fields?.Measurement_ID).trim(), row]));
  const created = [];
  const updated = [];
  for (const target of targets) {
    const existing = existingByMeasurement.get(target.fields.Measurement_ID);
    if (existing) {
      await patchListItem(siteId, "XRF_PrecisionExceptions", existing.id, target.fields, accessToken);
      updated.push(existing.id);
    } else {
      const createdRow = await createListItem(siteId, "XRF_PrecisionExceptions", target.fields, accessToken);
      created.push(createdRow.id);
    }
  }

  const verifiedRows = await readList(siteId, "XRF_PrecisionExceptions", accessToken);
  const verifiedByMeasurement = new Map(verifiedRows.map(row => [cleanText(row?.fields?.Measurement_ID).trim(), row]));
  const mismatches = [];
  for (const target of targets) {
    const actual = verifiedByMeasurement.get(target.fields.Measurement_ID)?.fields;
    const expected = target.fields;
    if (!actual
      || cleanText(actual.Item_ID).trim() !== expected.Item_ID
      || cleanText(actual.Exception_Reason).trim() !== expected.Exception_Reason
      || cleanText(actual.Exception_Detail) !== expected.Exception_Detail
      || cleanText(actual.Evidence_Reference) !== expected.Evidence_Reference
      || bool(actual.Is_Active) !== expected.Is_Active
      || cleanText(actual.Excluded_By).trim() !== expected.Excluded_By) {
      mismatches.push(expected.Measurement_ID);
    }
  }
  if (mismatches.length) {
    const error = new Error(`새 예외 리스트 재조회 검증 실패: ${mismatches.join(", ")}`);
    error.status = 500;
    throw error;
  }

  const deletedLegacyPrecisionIds = [];
  if (deleteLegacyPrecision) {
    for (const row of legacyRows) {
      await deleteListItem(siteId, "XRF_Requests", row.id, accessToken);
      deletedLegacyPrecisionIds.push(row.id);
    }
    const remainingRequests = await readList(siteId, "XRF_Requests", accessToken);
    const remainingLegacy = remainingRequests.filter(row => cleanText(row?.fields?.field_1).trim().toLowerCase() === "precisionhandoffexception");
    if (remainingLegacy.length) throw new Error(`기존 PrecisionHandoffException 삭제 검증 실패: ${remainingLegacy.map(row => row.id).join(", ")}`);
  }

  return {
    dryRun: false,
    plan,
    created,
    updated,
    verifiedCount: targets.length,
    deletedLegacyPrecisionIds,
    periodSubstitutionPreserved: periodSubstitutionRows.map(row => row.id),
  };
}

async function handleUpsertPrecision(siteId, accessToken, payload) {
  const triggerMeasurementId = cleanText(payload?.triggerMeasurementId).trim();
  if (!triggerMeasurementId) throw new Error("정밀분석 Trigger_Measurement_ID가 없습니다.");
  const precisionRows = await readList(siteId, "XRF_PrecisionAnalyses", accessToken);
  let header = precisionRows.find(r => cleanText(r?.fields?.field_1).trim() === triggerMeasurementId) || null;
  const alreadyRequested = !!cleanText(header?.fields?.Requested_At).trim();
  const exceptionRows = await readList(siteId, "XRF_PrecisionExceptions", accessToken);
  const activeException = exceptionRows.some(row => cleanText(row?.fields?.Measurement_ID).trim() === triggerMeasurementId
    && bool(row?.fields?.Is_Active));
  if (activeException) throw new Error("정밀분석 대상 제외를 먼저 해제한 뒤 인계하세요.");
  if (!alreadyRequested && !verifyPrecisionHandoffPassword(payload?.precisionHandoffPassword)) {
    const error = new Error("정밀분석 인계 비밀번호가 올바르지 않습니다.");
    error.status = 403;
    throw error;
  }
  const precisionId = header?.fields?.Title || payload?.precisionId || precisionIdForTrigger(triggerMeasurementId);
  const override = payload?.override || {};
  const headerFields = {
    field_1: triggerMeasurementId,
    Requested_At: dateOnly(override.requestedAt || payload.requestedAt || new Date().toISOString()),
    Requested_By: nonEmpty(override.requestedBy || payload.actor || "admin"),
    field_5: nonEmpty(override.resultFileId || override.resultFileName),
    field_6: override.finalConfirm === "확인" || bool(override.finalConfirmed),
  };
  if (override.measuredDate) headerFields.Measured_Date = dateOnly(override.measuredDate);
  if (override.labName) headerFields.field_2 = nonEmpty(override.labName);
  if (override.reportNo) headerFields.field_3 = nonEmpty(override.reportNo);

  if (!header) {
    header = await createListItem(siteId, "XRF_PrecisionAnalyses", { Title: precisionId, ...headerFields }, accessToken);
  } else {
    await patchListItem(siteId, "XRF_PrecisionAnalyses", header.id, headerFields, accessToken);
  }

  const elementResults = override.elementResults || {};
  if (Object.keys(elementResults).length) {
    const elementRows = await readList(siteId, "XRF_PrecisionElementResults", accessToken);
    for (const [element, state] of Object.entries(elementResults)) {
      if (!element || !state || (!state.presence && state.ppm === undefined)) continue;
      const existing = elementRows.find(r => cleanText(r?.fields?.Title).trim() === precisionId && cleanText(r?.fields?.field_1).trim() === element);
      const fields = {
        Title: precisionId,
        field_1: element,
        field_2: state.presence || "함유",
        field_3: state.presence === "미함유" || state.ppm === "" || state.ppm == null ? null : Number(state.ppm),
      };
      if (existing) await patchListItem(siteId, "XRF_PrecisionElementResults", existing.id, fields, accessToken);
      else await createListItem(siteId, "XRF_PrecisionElementResults", fields, accessToken);
    }
  }

  if ((override.finalConfirm === "확인" || bool(override.finalConfirmed)) && payload?.requestSpItemId && payload?.finalResult) {
    const requestStatus = payload.finalResult === "OK" ? "Applied" : payload.finalResult === "NG" ? "Rejected" : null;
    if (requestStatus) {
      await patchListItem(siteId, "XRF_Requests", payload.requestSpItemId, {
        field_2: requestStatus,
        Processed_At: new Date().toISOString(),
        Processed_By: nonEmpty(payload.actor || "admin"),
      }, accessToken);
    }
  }

  return { precisionId, precisionSpItemId: header.id };
}

async function handleDeleteRecord(siteId, accessToken, payload) {
  const listName = payload?.listName;
  if (!WRITABLE_LISTS.has(listName)) throw new Error("삭제 대상 List가 허용되지 않았습니다.");
  await deleteListItem(siteId, listName, payload?.itemSpItemId, accessToken);
  return { listName, itemSpItemId: payload?.itemSpItemId };
}

async function handleWriteProbe(siteId, accessToken) {
  const id = `WRITE_PROBE_${Date.now()}`;
  const row = await createListItem(siteId, "XRF_Requests", {
    Title: id,
    field_1: "New",
    field_2: "Cancelled",
    field_18: "자동 WRITE 권한 확인용 임시 행 - 즉시 삭제",
    Is_Migration: true,
  }, accessToken);
  await deleteListItem(siteId, "XRF_Requests", row.id, accessToken);
  return { ok: true, probeId: id };
}

async function readBootstrap(siteId, accessToken) {
  const names = [
    "XRF_Items",
    "XRF_Requests",
    "XRF_Measurements",
    "XRF_ElementResults",
    "XRF_PrecisionAnalyses",
    "XRF_PrecisionElementResults",
    "XRF_PrecisionExceptions",
  ];
  const entries = await Promise.all(names.map(async name => [name, await readList(siteId, name, accessToken)]));
  const lists = Object.fromEntries(entries);
  return {
    ok: true,
    generatedAt: new Date().toISOString(),
    siteId,
    lists,
    counts: Object.fromEntries(Object.entries(lists).map(([name, rows]) => [name, rows.length])),
  };
}

async function parseBody(req) {
  if (req.body && typeof req.body === "object") return req.body;
  if (typeof req.body === "string") return JSON.parse(req.body || "{}");
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const raw = Buffer.concat(chunks).toString("utf8");
  return raw ? JSON.parse(raw) : {};
}

export { findDuplicateRegistration };
// Local maintenance scripts only. No HTTP action exposes the library migration.
export const reportMaintenance = {
  acquireGraphToken, graphHeaders, graphGetAll, fetchWithRetry, readList, listUrl, precisionDriveId,
  siteId: process.env.MXKPCS_SITE_ID || DEFAULT_SITE_ID, graphRoot: GRAPH_ROOT,
  referenceColumns: FILE_REFERENCE_COLUMNS, reportFolderName, precisionUploadName, reportFiles, namedDriveFolder,
  findListItem, rawElementFields, latestPrecisionFiles, precisionFileMetadata, verifyPrecisionHandoffPassword,
  chunkBytes: PRECISION_FILE_CHUNK_BYTES, maxBytes: PRECISION_FILE_MAX_BYTES, validateUploadSessionUrl,
};

export default async function handler(req, res) {
  if (req.method === "OPTIONS") {
    res.statusCode = 204;
    res.setHeader("Allow", "GET, POST, DELETE, OPTIONS");
    return res.end();
  }

  try {
    let checkedBody = null;
    if (req.method === "POST") {
      const origin = req.headers?.origin;
      if (origin) {
        const host = req.headers?.host;
        const scheme = req.headers?.["x-forwarded-proto"] === "https" || process.env.VERCEL === "1" ? "https" : "http";
        if (!host || origin !== `${scheme}://${host}`) {
          return sendJson(res, 403, { ok: false, error: "요청 출처를 확인할 수 없습니다." });
        }
      }
      checkedBody = await parseBody(req);
    }
    const siteId = process.env.MXKPCS_SITE_ID || DEFAULT_SITE_ID;
    const accessToken = await acquireGraphToken();

    if (req.method === "GET") {
      const params = new URL(req.url || "/", "http://localhost").searchParams;
      if (params.has("openXrfFor")) {
        const { source } = await handleListPrecisionFiles(siteId, accessToken, params.get("openXrfFor"));
        const target = source?.webUrl ? new URL(source.webUrl) : null;
        res.setHeader("Cache-Control","private, no-store");
        if (target?.protocol !== "https:" || target.host !== siteId.split(",")[0] || target.username || target.password) {
          res.statusCode = 404;
          res.setHeader("Content-Type","text/plain; charset=utf-8");
          return res.end("연결된 XRF 원본을 찾지 못했습니다. 원본 파일 연결을 확인하세요. / XRF report not found.");
        }
        res.statusCode = 302;
        res.setHeader("Location",target.href);
        return res.end();
      }
      if (params.has("columnsFor")) {
        return sendJson(res, 200, { ok: true, columns: await handleListColumns(siteId, accessToken, params.get("columnsFor")) });
      }
      if (params.has("listInfoFor")) {
        return sendJson(res, 200, { ok: true, list: await handleListInfo(siteId, accessToken, params.get("listInfoFor")) });
      }
      if (params.has("precisionFilesFor")) {
        return sendJson(res, 200, { ok: true, files: await handleListPrecisionFiles(siteId, accessToken, params.get("precisionFilesFor")) });
      }
      if (params.has("itemPhotoFor")) {
        return sendItemPhoto(res, siteId, accessToken, params.get("itemPhotoFor"), params.get("itemPhotoId"));
      }
      return sendJson(res, 200, { ...await readBootstrap(siteId, accessToken), readOnly: false, authRequired: false, writeAccessEmail: null });
    }

    if (req.method === "DELETE") {
      const body = await parseBody(req);
      const result = await handleDeleteRecord(siteId, accessToken, body);
      return sendJson(res, 200, { ok: true, action: "deleteRecord", result });
    }

    if (req.method !== "POST") {
      res.setHeader("Allow", "GET, POST, DELETE, OPTIONS");
      return sendJson(res, 405, { ok: false, error: "Method Not Allowed" });
    }

    const body = checkedBody || await parseBody(req);
    const action = cleanText(body?.action).trim();
    const payload = body?.payload || {};
    let result;
    if(action==="beginXrfImport"){
      const {beginImport}=await import("../lib/xrf-import.js");
      result=await beginImport(reportMaintenance,siteId,accessToken,payload);
    } else if(action==="linkXrfImport"){
      result=await handleLinkXrfImport(siteId,accessToken,payload);
    } else if (action === "beginXrfRevision" || action === "finishXrfRevision") {
      const { handleRevision } = await import("../lib/xrf-revision.js");
      result = await handleRevision(reportMaintenance, siteId, accessToken, action, payload);
    }
    else if (action === "createRequest") result = await handleCreateRequest(siteId, accessToken, payload);
    else if (action === "saveMeasurement") result = await handleSaveMeasurement(siteId, accessToken, payload);
    else if (action === "savePeriodSubstitution") result = await handleSavePeriodSubstitution(siteId, accessToken, payload);
    else if (action === "correctM02Cb100PartNumber") result = await handleCorrectM02Cb100PartNumber(siteId, accessToken, payload);
    else if (action === "correctS01ReplacementLifecycle") result = await handleCorrectS01ReplacementLifecycle(siteId, accessToken, payload);
    else if (action === "migrateM02Cb100Substitution") result = await handleMigrateM02Cb100Substitution(siteId, accessToken, payload);
    else if (action === "updateItem") result = await handleUpdateItem(siteId, accessToken, payload);
    else if (action === "processDiscontinue") result = await handleProcessDiscontinue(siteId, accessToken, payload);
    else if (action === "revertDiscontinue") result = await handleRevertDiscontinue(siteId, accessToken, payload);
    else if (action === "setPrecisionHandoffException") result = await handleSetPrecisionHandoffException(siteId, accessToken, payload);
    else if (action === "migratePrecisionExceptions") result = await handleMigratePrecisionExceptions(siteId, accessToken, payload);
    else if (action === "upsertPrecision") result = await handleUpsertPrecision(siteId, accessToken, payload);
    else if (action === "beginPrecisionFileUpload") result = await handleBeginPrecisionFileUpload(siteId, accessToken, payload);
    else if (action === "uploadPrecisionFileChunk") result = await handlePrecisionFileChunk(payload);
    else if (action === "finishPrecisionFileUpload") result = await handleFinishPrecisionFileUpload(siteId, accessToken, payload);
    else if (action === "beginItemPhotoUpload") result = await handleBeginItemPhotoUpload(siteId, accessToken, payload);
    else if (action === "finishItemPhotoUpload") result = await handleFinishItemPhotoUpload(siteId, accessToken, payload);
    else if (action === "normalizeItemPhotoName") result = await handleNormalizeItemPhotoName(siteId, accessToken, payload);
    else if (action === "ensureFileReferenceColumns") result = await handleEnsureFileReferenceColumns(siteId, accessToken);
    else if (action === "deleteRecord") result = await handleDeleteRecord(siteId, accessToken, payload);
    else if (action === "writeProbe") result = await handleWriteProbe(siteId, accessToken);
    else throw new Error(`지원하지 않는 action: ${action}`);

    return sendJson(res, 200, { ok: true, action, result });
  } catch (error) {
    console.error("[xrf-sharepoint]", error);
    const status = Number(error?.status) || 500;
    return sendJson(res, status >= 400 && status < 600 ? status : 500, {
      ok: false,
      error: error?.message || String(error),
    });
  }
}
