'use strict';

window.DashboardDrive = (() => {
 const folderId = '1eClj1ayE9rj8N3cQPxJIik6OXEvhZNky';
 const clientKey = 'dong-nai-dashboard-drive-client';
 const scope = 'https://www.googleapis.com/auth/drive.readonly';
 const api = 'https://www.googleapis.com/drive/v3/';
 let accessToken = '';
 let expiresAt = 0;

 function clearToken() {
  accessToken = '';
  expiresAt = 0;
 }
 function connected() {
  return Boolean(accessToken) && Date.now() < expiresAt;
 }
 function authorize(clientId, {reuseGrant = false} = {}) {
  if (!/^[\w-]+\.apps\.googleusercontent\.com$/.test(clientId)) {
   return Promise.reject(Error('Nhập OAuth Client ID của ứng dụng web Google.'));
  }
  if (!window.google?.accounts?.oauth2) {
   return Promise.reject(Error('Chưa tải được trang đăng nhập Google. Hãy tải lại dashboard và thử lại.'));
  }
  return new Promise((resolve, reject) => {
   const client = google.accounts.oauth2.initTokenClient({
    client_id: clientId,
    scope,
    include_granted_scopes: false,
    callback: response => {
     if (!response.access_token || !google.accounts.oauth2.hasGrantedAllScopes(response, scope)) {
      reject(Error('Google chưa cấp quyền đọc Drive. Hãy kiểm tra tài khoản và quyền của ứng dụng.'));
      return;
     }
     accessToken = response.access_token;
     expiresAt = Date.now() + Math.max(0, Number(response.expires_in) - 30) * 1000;
     try { localStorage.setItem(clientKey, clientId); } catch {}
     resolve();
    },
    error_callback: () => reject(Error('Không mở được hoặc đã đóng cửa sổ đăng nhập Google.'))
   });
   client.requestAccessToken({prompt: reuseGrant ? '' : 'select_account'});
  });
 }
 function savedClient() {
  try { return localStorage.getItem(clientKey) || ''; } catch { return ''; }
 }
 async function request(path, params = {}) {
  if (!connected()) throw Error('Bấm Kết nối Google Drive để cấp lại quyền đọc.');
  const url = new URL(path, api);
  url.search = new URLSearchParams(params);
  const response = await fetch(url, {
   headers: {Authorization: 'Bearer ' + accessToken},
   cache: 'no-store',
   signal: AbortSignal.timeout(25000)
  });
  if (response.status === 401) {
   clearToken();
   throw Error('Quyền đọc Drive đã hết hạn. Hãy kết nối Google Drive lại.');
  }
  if (!response.ok) {
   const error = (await response.json().catch(() => null))?.error;
   const reasons = [
    ...(error?.details || []).map(detail => detail.reason),
    ...(error?.errors || []).map(detail => detail.reason)
   ].filter(reason => typeof reason === 'string' && /^[a-z0-9_]{1,80}$/i.test(reason));
   const action = params.alt === 'media' ? 'Tải Excel' : path === 'files' ? 'Liệt kê tệp' : 'Mở thư mục';
   const reason = reasons[0] || 'không có mã chi tiết';
   const guidance = response.status === 404
    ? 'Kiểm tra liên kết và quyền của tài khoản Google.'
    : 'Kiểm tra dự án OAuth đã bật Google Drive API và tài khoản có quyền tải Excel.';
   throw Error(action + ' thất bại (HTTP ' + response.status + ', ' + reason + '). ' + guidance);
  }
  return response;
 }
 async function listFiles(id) {
  await request('files/' + encodeURIComponent(id), {fields: 'id', supportsAllDrives: 'true'});
  const files = [];
  let pageToken;
  do {
   const params = {
    q: "'" + id + "' in parents and trashed = false and mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'",
    fields: 'nextPageToken,files(id,name,modifiedTime,size,version)',
    supportsAllDrives: 'true',
    includeItemsFromAllDrives: 'true',
    pageSize: '100'
   };
   if (pageToken) params.pageToken = pageToken;
   const page = await (await request('files', params)).json();
   for (const item of page.files || []) {
    if (!/^BaoCaoThu[-_]TongHop(?:[ _(-].*)?\.xlsx$/i.test(item.name)) continue;
    files.push({
     name: item.name,
     modified: Date.parse(item.modifiedTime) || 0,
     size: Number(item.size),
     revision: item.id + ':' + item.version,
     getFile: async () => {
      const response = await request('files/' + encodeURIComponent(item.id), {alt: 'media', supportsAllDrives: 'true'});
      return new File([await response.blob()], item.name, {lastModified: Date.parse(item.modifiedTime) || 0});
     }
    });
   }
   pageToken = page.nextPageToken;
  } while (pageToken);
  return files;
 }
 return {source: Object.freeze({kind: 'google-drive', folderId}), authorize, connected, clearToken, listFiles, savedClient};
})();
