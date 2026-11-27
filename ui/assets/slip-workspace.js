let slipInventory = null;
let slipBusy = false;
let slipScan = 0;
let scanning = false;
let reportSignature = null;

function setSessionCount(id, count) {
  const metric = $(id);
  if (count == null) metric.style.removeProperty('--file-share');
  metric.textContent = count == null ? '—' : f(count);
  metric.toggleAttribute('data-zero', count === 0);
}

function setSlipStep(current) {
  document.querySelectorAll('.slip-steps li').forEach((step, index) => {
    const done = index < current;
    step.classList.toggle('done', done);
    if (index === current) step.setAttribute('aria-current', 'step');
    else step.removeAttribute('aria-current');
    step.firstElementChild.textContent = done ? '✓' : String(index + 1);
  });
}

function showWardSummary(count, wards, missing) {
  const detail = missing || !wards.length ? 'Chưa xác định đủ khoa nhận'
    : wards.length === 1 ? '1 khoa · Phiếu lĩnh khoa ' + wards[0]
    : f(wards.length) + ' khoa · Bồi hoàn tủ trực';
  $('wardSummary').textContent = f(count) + ' phiếu · ' + detail;
}

function resetSlipView() {
  setSlipStep(0);
  $('wardSummary').textContent = '';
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
  if (changed) $('wardSummary').textContent = '';
  slipInventory = data;
  $('folderPath').textContent = data.folder;
  setSessionCount('sessionRpt', data.rpt.length);
  setSessionCount('sessionExcel', data.xls.length);
  const total = data.rpt.length + data.xls.length;
  for (const [id, count] of [['sessionRpt', data.rpt.length], ['sessionExcel', data.xls.length]]) {
    $(id).style.setProperty('--file-share', total ? count / total : 0);
  }
  $('slipLast').hidden = !data.has_result;
  if (!changed) return;
  if ($('slipOptions').open) renderSlipFiles();
  $('slipStatus').textContent = !data.rpt.length && !data.xls.length ? 'Chưa có phiếu. Thêm RPT vào thư mục trên hoặc bấm Chọn thư mục.'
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
  setSessionCount('sessionRpt', null);
  setSessionCount('sessionExcel', null);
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
  $('slipPanel').setAttribute('aria-busy', 'true');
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
    $('slipRunLabel').textContent = 'Tổng hợp';
    slipBusy = false;
    $('slipPanel').removeAttribute('aria-busy');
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
  const hasInputs = data.xls.length || (!$('only').checked && data.rpt.length);
  if (hasInputs) {
    $('slipStatus').textContent = 'Đang đọc khoa nhận trên phiếu…';
    const info = await post('/api/slips/inspect', {folder: data.folder, excelOnly: $('only').checked});
    if (!info.ok) throw new Error(info.msg || info.log);
    if (info.signature !== data.signature) throw new Error('Danh sách phiếu vừa thay đổi. Hãy làm mới lại.');
    showWardSummary(info.count, info.wards, info.missing);
  }
  $('slipStatus').textContent = 'Đã bắt đầu phiên mới · ' + f(data.rpt.length) + ' RPT · ' + f(data.xls.length) + ' Excel.';
});
$('slipChoose').onclick = () => slipAction('ĐANG CHỌN THƯ MỤC', async () => {
  const data = await post('/api/select-folder', {quick: true});
  if (!data.ok) throw new Error(data.msg);
  if (!data.cancelled) { resetSlipView(); updateInventory(data); }
});
$('slipRun').onclick = () => slipAction('ĐANG TỔNG HỢP', async () => {
  resetSlipView();
  setSlipStep(1);
  $('slipRunLabel').textContent = 'Đang gộp…';
  $('slipStatus').textContent = 'Đang đọc phiếu và tổng hợp…';
  const clock = $('mergeClock');
  const started = performance.now();
  const updateClock = () => {
    const seconds = Math.floor((performance.now() - started) / 1000);
    clock.textContent = Math.floor(seconds / 60) + ':' + String(seconds % 60).padStart(2, '0');
  };
  updateClock();
  clock.hidden = false;
  const timer = setInterval(updateClock, 1000);
  let result;
  try {
    result = await post('/api/slips/run', {excelOnly: $('only').checked, folder: slipInventory?.folder});
  } finally {
    clearInterval(timer);
    clock.hidden = true;
  }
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
  if (resultMode) {
    setSlipStep(2);
    showWardSummary(result.preview.files.length, result.preview.wards, result.preview.files.some(row => !row.kho));
  }
});
$('slipLast').onclick = () => slipAction('ĐANG MỞ KẾT QUẢ', async () => {
  resetSlipView();
  const report = await api('/api/result?preview=1');
  displayReport(report);
  reportSignature = slipInventory?.signature || null;
  if (resultMode) setSlipStep(2);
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
$('slipClean').onclick = () => {
  const folder = slipInventory?.folder;
  if (!folder) { toast('Hãy làm mới để kiểm tra thư mục nguồn.', 'er'); return; }
  slipAction('ĐANG LÀM SẠCH', async () => {
    const plan = await post('/api/slips/purge', {folder});
    if (!plan.ok) throw new Error(plan.msg);
    const {rpt, excel, temp} = plan.counts;
    const shown = plan.paths.slice(0, 8).join('\n');
    const more = plan.paths.length > 8 ? '\n… và ' + (plan.paths.length - 8) + ' tệp khác.' : '';
    if (!confirm('Xóa vĩnh viễn ' + rpt + ' RPT, ' + excel + ' Excel và ' + temp + ' tệp tạm?\n\n'
      + 'Thư mục nguồn (gồm thư mục con): ' + folder
      + '\nBao gồm Excel trùng tên phiếu RPT trong cùng thư mục, Excel trong Excel_xuat, báo cáo tổng hợp và bản tạm của PharmaDesk.\n\n'
      + shown + more)) return;
    const result = await post('/api/slips/purge', {folder, signature: plan.signature});
    if (!result.ok && result.removed === undefined) throw new Error(result.msg);
    resetSlipView();
    const data = await api('/api/slips');
    if (!data.ok) throw new Error(data.msg);
    updateInventory(data);
    if (!result.ok) throw new Error(result.msg);
    setLog(result.msg);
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
