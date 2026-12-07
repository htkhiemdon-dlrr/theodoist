'use strict';

window.DashboardDrive = (() => {
 const source = Object.freeze({kind: 'google-drive'});
 const baseUrl = 'https://www.googleapis.com/drive/v3/files/';
 const initialReport = {id: '1RQVEoSfTRDaMcgvMN5TIFiklgtTYj9Q8', name: 'BaoCaoThu_TongHop_2026.xlsx'};
 const excelMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

 async function request(file, apiKey, params) {
  const url = new URL(encodeURIComponent(file.id), baseUrl);
  url.search = new URLSearchParams({key: apiKey, ...params});
  const headers = file.resourceKey ? {'X-Goog-Drive-Resource-Keys': file.id + '/' + file.resourceKey} : {};
  const response = await fetch(url, {headers, cache: 'no-store', signal: AbortSignal.timeout(20000)});
  if (response.ok) return response;
  const body = await response.json().catch(() => null);
  const reason = body?.error?.details?.find(item => typeof item?.reason === 'string')?.reason ||
   body?.error?.errors?.[0]?.reason;
  const code = /^[\w]{1,80}$/.test(reason || '') ? ', ' + reason : '';
  if (response.status === 404) {
   throw Error('Không tìm thấy file Excel. Kiểm tra ID, quyền chia sẻ và resource key nếu liên kết có tham số resourcekey.');
  }
  throw Error('Google Drive API từ chối đọc báo cáo (HTTP ' + response.status + code + '). Kiểm tra API key và quyền tải file.');
 }

 async function discoverReports(listUrl) {
  let url;
  try { url = new URL(listUrl); } catch { throw Error('Chưa điền URL /exec của Apps Script trong drive-config.js.'); }
  if (url.origin !== 'https://script.google.com' || !/^\/macros\/s\/[\w-]+\/exec$/.test(url.pathname)) {
   throw Error('URL danh sách cần là URL /exec của Google Apps Script.');
  }
  url.search = '';
  url.hash = '';
  let body;
  try {
   const response = await fetch(url, {cache: 'no-store', credentials: 'omit', signal: AbortSignal.timeout(8000)});
   if (!response.ok) throw Error('HTTP ' + response.status);
   body = await response.json();
  } catch {
   return discoverReportsViaScript(url);
  }
  if (typeof body?.error === 'string') throw Error(body.error);
  if (!Array.isArray(body?.files)) throw Error('Danh sách Google Drive trả về không hợp lệ.');
  return body.files;
 }

 function discoverReportsViaScript(url) {
  const nonce = Array.from(crypto.getRandomValues(new Uint8Array(16)), n => n.toString(16).padStart(2, '0')).join('');
  const callback = 'dashboardDrive_' + nonce;
  url.searchParams.set('callback', callback);
  return new Promise((resolve, reject) => {
   const script = document.createElement('script');
   function finish(error, reports) {
    clearTimeout(timer);
    script.remove();
    delete window[callback];
    if (error) reject(error);
    else resolve(reports);
   }
   const timer = setTimeout(() => finish(Error('Apps Script không phản hồi. Kiểm tra URL /exec và quyền truy cập công khai.')), 8000);
   window[callback] = body => {
    if (typeof body?.error === 'string') return finish(Error(body.error));
    if (!Array.isArray(body?.files)) return finish(Error('Danh sách Google Drive trả về không hợp lệ.'));
    finish(null, body.files);
   };
   script.onerror = () => finish(Error('Không tải được danh sách Google Drive trên thiết bị này.'));
   script.src = url.href;
   document.head.append(script);
  });
 }

 async function describeFile(file, apiKey) {
  if (!/^[\w-]+$/.test(file?.id || '') || (file.resourceKey && !/^[\w-]+$/.test(file.resourceKey))) {
   throw Error('ID hoặc resource key của file báo cáo không hợp lệ.');
  }
  const meta = await (await request(file, apiKey, {
   fields: 'id,name,mimeType,modifiedTime,size,version,trashed,capabilities(canDownload)'
  })).json();
  if (meta.mimeType !== excelMime || !/\.xlsx$/i.test(meta.name || '') || meta.trashed) {
   throw Error('Nguồn đã cấu hình phải là file Excel .xlsx còn tồn tại trên Drive.');
  }
  if (meta.capabilities?.canDownload === false) {
   throw Error('File Excel đang bị giới hạn tải xuống.');
  }
  const modified = Date.parse(meta.modifiedTime) || 0;
  return {
   name: meta.name,
   revision: meta.id + ':' + meta.version,
   modified,
   size: Number(meta.size),
   getFile: async () => {
    const response = await request(file, apiKey, {alt: 'media'});
    return new File([await response.blob()], meta.name, {lastModified: modified});
   }
  };
 }

 async function listFiles({allowFallback = false} = {}) {
  const {apiKey, folderListUrl} = window.DASHBOARD_PUBLIC_DRIVE || {};
  if (typeof apiKey !== 'string' || !apiKey.trim()) {
   throw Error('Chưa có Google Drive API key trong drive-config.js.');
  }
  let files;
  let warning = '';
  try {
   files = await discoverReports(folderListUrl);
  } catch (error) {
   if (!allowFallback) throw error;
   files = [initialReport];
   warning = 'Chưa tải được danh sách thư mục. Đang dùng báo cáo 2026 theo liên kết trực tiếp.';
  }
  if (!files.length) throw Error('Chưa tìm thấy báo cáo Excel đã chia sẻ qua liên kết trong thư mục Drive.');
  const reports = await Promise.all(files.map(async file => {
   try { return await describeFile(file, apiKey.trim()); }
   catch (error) { return {name: file?.name || 'Báo cáo', error: error.message}; }
  }));
  return {reports, warning};
 }
 return {source, listFiles};
})();
