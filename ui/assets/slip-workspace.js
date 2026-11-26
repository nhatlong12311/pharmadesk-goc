let slipInventory = null;
let slipBusy = false;
let slipScan = 0;
let scanning = false;
let reportSignature = null;

function resetSlipView() {
  reportSignature = null;
  showPreview({files: [], wards: []});
  displayReport({});
  $('legacyPreview').hidden = true;
  $('legacyPreview').open = false;
  $('q').value = '';
}

function updateInventory(data) {
  const changed = !slipInventory || slipInventory.signature !== data.signature;
  const outdated = reportSignature && reportSignature !== data.signature;
  if (outdated) resetSlipView();
  slipInventory = data;
  $('folderPath').textContent = data.folder;
  $('sessionRpt').textContent = f(data.rpt.length);
  $('sessionExcel').textContent = f(data.xls.length);
  $('slipDelete').hidden = !data.rpt.length;
  $('slipLast').hidden = !data.has_result;
  if (!changed) return;
  if ($('slipOptions').open) renderSlipFiles();
  $('slipStatus').textContent = !data.rpt.length && !data.xls.length ? 'Chưa có phiếu. Thêm RPT vào thư mục trên hoặc chọn Đổi thư mục.'
    : data.rpt.length && !$('only').checked ? 'Đã nhận diện ' + f(data.rpt.length) + ' phiếu RPT.'
    : 'Đã nhận diện ' + f(data.xls.length) + ' tệp Excel.';
  if (outdated) $('slipStatus').textContent = 'Danh sách phiếu đã thay đổi. Bấm Tổng hợp để lập phiếu mới.';
}

function renderSlipFiles() {
  const list = document.createDocumentFragment();
  for (const name of [...(slipInventory?.rpt || []), ...(slipInventory?.xls || [])]) {
    const item = document.createElement('li');
    item.textContent = name;
    list.append(item);
  }
  $('slipFiles').replaceChildren(list);
}

$('slipOptions').ontoggle = () => { if ($('slipOptions').open) renderSlipFiles(); };

function clearInventory() {
  slipInventory = null;
  $('slipFiles').replaceChildren();
  $('sessionRpt').textContent = $('sessionExcel').textContent = '—';
  $('slipDelete').hidden = true;
}

async function scanSlips(force = false) {
  if (slipBusy || (scanning && !force)) return;
  const seq = ++slipScan;
  scanning = true;
  try {
    const known = slipInventory?.signature;
    const reply = await api('/api/slips' + (known ? '?known=' + encodeURIComponent(known) : ''));
    if (seq !== slipScan) return;
    if (!reply.ok) throw new Error(reply.msg);
    const data = reply.unchanged ? {...slipInventory, has_result: reply.has_result} : reply;
    updateInventory(data);
  } catch (error) {
    if (seq !== slipScan) return;
    clearInventory();
    resetSlipView();
    $('slipStatus').textContent = error.message || 'Chưa đọc được thư mục nguồn.';
  } finally {
    if (seq === slipScan) scanning = false;
  }
}

async function slipAction(label, operation) {
  if (slipBusy) return;
  slipBusy = true;
  slipScan++;
  scanning = false;
  const controls = document.querySelectorAll('#slipPanel button, #only, [data-report-action]');
  controls.forEach(button => button.disabled = true);
  setS(label, 'busy');
  clearGuideError();
  try {
    await operation();
    setS('SẴN SÀNG', '');
  } catch (error) {
    const text = error.message || 'Chưa hoàn thành thao tác.';
    $('slipStatus').textContent = text.split('\n')[0];
    setLog(text);
    renderRunError(text);
    setS('CÓ LỖI', 'err');
  } finally {
    slipBusy = false;
    controls.forEach(button => button.disabled = button.hasAttribute('data-report-action') && !resultMode);
  }
}

async function clearSlipSession() {
  const result = await post('/api/slips/clean', {});
  if (!result.ok) throw new Error(result.msg);
  resetSlipView();
  setLog('Đã làm sạch phiên.');
}

$('slipRefresh').onclick = () => slipAction('ĐANG LÀM MỚI', async () => {
  await clearSlipSession();
  clearInventory();
  const data = await api('/api/slips');
  if (!data.ok) throw new Error(data.msg);
  updateInventory(data);
  $('slipStatus').textContent = 'Đã bắt đầu phiên mới · ' + f(data.rpt.length) + ' RPT · ' + f(data.xls.length) + ' Excel.';
});
$('slipChoose').onclick = () => slipAction('ĐANG CHỌN THƯ MỤC', async () => {
  const data = await post('/api/select-folder', {quick: true});
  if (!data.ok) throw new Error(data.msg);
  if (!data.cancelled) { resetSlipView(); updateInventory(data); }
});
$('slipRun').onclick = () => slipAction('ĐANG TỔNG HỢP', async () => {
  resetSlipView();
  $('slipStatus').textContent = 'Đang đọc phiếu và tổng hợp…';
  const result = await post('/api/slips/run', {excelOnly: $('only').checked, folder: slipInventory?.folder});
  if (!result.ok) throw new Error(result.msg || result.log);
  setLog(result.log);
  reportSignature = result.signature;
  showPreview(result.preview);
  $('legacyPreview').hidden = false;
  displayReport(result.report);
  $('slipStatus').textContent = 'Đã tổng hợp ' + f(result.preview.files.length) + ' phiếu.';
  $('slipLast').hidden = false;
  // The click may have detected files before the next background scan.
  const data = await api('/api/slips');
  if (data.ok) {
    updateInventory(data);
    if (resultMode) $('slipStatus').textContent = 'Đã tổng hợp ' + f(result.preview.files.length) + ' phiếu.';
  }
});
$('slipClean').onclick = () => slipAction('ĐANG LÀM SẠCH', async () => {
  await clearSlipSession();
  $('slipStatus').textContent = 'Đã làm sạch phiên. Các phiếu gốc vẫn nằm trong thư mục nguồn.';
});
$('slipLast').onclick = () => slipAction('ĐANG MỞ KẾT QUẢ', async () => {
  resetSlipView();
  const report = await api('/api/result?preview=1');
  displayReport(report);
  reportSignature = slipInventory?.signature || null;
  if (report.preview) {
    showPreview(report.preview);
    draw();
    $('legacyPreview').hidden = false;
  }
  $('slipStatus').textContent = resultMode ? 'Đang xem kết quả đã lưu gần nhất.' : 'Chưa có kết quả đã lưu.';
});
$('only').onchange = () => {
  clearGuideError();
  setS('SẴN SÀNG', '');
  resetSlipView();
  slipInventory = null;
  scanSlips(true);
};
$('slipDelete').onclick = () => {
  const folder = slipInventory?.folder;
  if (!folder || !confirm('Xóa vĩnh viễn tất cả tệp RPT gốc trong thư mục này và các thư mục con?\n\n' + folder)) return;
  slipAction('ĐANG XÓA RPT', async () => {
    const result = await post('/api/clear-rpt', {quick: true, folder});
    if (!result.ok) throw new Error(result.msg || 'Chưa xóa được các phiếu.');
    resetSlipView();
    const data = await api('/api/slips');
    if (!data.ok) throw new Error(data.msg);
    updateInventory(data);
    $('slipStatus').textContent = result.msg;
  });
};

function scanVisibleSlips() {
  if (!document.hidden && $('gopMain').style.display !== 'none') scanSlips();
}
setInterval(scanVisibleSlips, 5000);
window.addEventListener('focus', scanVisibleSlips);
document.addEventListener('visibilitychange', scanVisibleSlips);
resetSlipView();
scanVisibleSlips();
