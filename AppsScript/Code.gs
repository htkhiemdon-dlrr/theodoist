const REPORT_FOLDER_ID = '1eClj1ayE9rj8N3cQPxJIik6OXEvhZNky';
const REPORT_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const REPORT_NAME = /^BaoCaoThu[-_]TongHop(?:[ _(-].*)?\.xlsx$/i;

function doGet(e) {
  const callback = e && e.parameter && e.parameter.callback;
  if (callback && !/^dashboardDrive_[a-f0-9]{32}$/.test(callback)) {
    return reply_({error: 'Callback không hợp lệ.'});
  }

  let result;
  try {
    const items = [];
    const files = DriveApp.getFolderById(REPORT_FOLDER_ID).getFilesByType(REPORT_MIME);
    while (files.hasNext()) {
      const file = files.next();
      const name = file.getName();
      if (file.isTrashed() || !REPORT_NAME.test(name)) continue;
      const access = file.getSharingAccess();
      if (access !== DriveApp.Access.ANYONE && access !== DriveApp.Access.ANYONE_WITH_LINK) continue;
      const item = {id: file.getId(), name};
      const resourceKey = file.getResourceKey();
      if (resourceKey) item.resourceKey = resourceKey;
      items.push(item);
    }
    result = {files: items};
  } catch (_) {
    result = {error: 'Không đọc được danh sách báo cáo. Kiểm tra quyền của chủ Apps Script và ID thư mục.'};
  }
  return reply_(result, callback);
}

function reply_(result, callback) {
  const value = JSON.stringify(result).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  return callback
    ? ContentService.createTextOutput(callback + '(' + value + ');').setMimeType(ContentService.MimeType.JAVASCRIPT)
    : ContentService.createTextOutput(value).setMimeType(ContentService.MimeType.JSON);
}
