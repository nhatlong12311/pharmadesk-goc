let slipInventory = null;
let slipBusy = false;
let slipScan = 0;
let scanning = false;
let reportSignature = null;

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
}

function updateInventory(data) {
  const changed = !slipInventory || slipInventory.signature !== data.signature;
  const outdated = reportSignature && reportSignature !== data.signature;
  if (outdated) resetSlipView();
  if (changed) $('wardSummary').textContent = '';
  slipInventory = data;
  $('folderPath').textContent = data.folder;
  $('slipLast').hidden = !data.has_result;
  if (!changed) return;
  renderSlipFiles();
  $('slipStatus').textContent = !data.rpt.length && !data.xls.length ? 'Chưa có phiếu. Thêm RPT vào thư mục trên hoặc bấm Chọn thư mục.'
    : data.rpt.length && !$('only').checked ? 'Đã nhận diện ' + f(data.rpt.length) + ' phiếu RPT.'
    : 'Đã nhận diện ' + f(data.xls.length) + ' tệp Excel.';
  if (outdated) $('slipStatus').textContent = 'Danh sách phiếu đã thay đổi. Bấm Tổng hợp để lập phiếu mới.';
}

function renderSlipFiles() {
  const list = document.createDocumentFragment();
  const useRpt = !$('only').checked && slipInventory.rpt.length > 0;
  const names = useRpt ? slipInventory.rpt : slipInventory.xls;
  $('slipFileCount').textContent = f(names.length) + (useRpt ? ' tệp RPT' : names.length ? ' tệp Excel' : ' tệp');
  for (const name of names) {
    const item = document.createElement('li');
    const type = document.createElement('span');
    type.className = 'slip-file-type';
    type.textContent = name.split('.').pop().toUpperCase();
    const label = document.createElement('span');
    label.textContent = name;
    item.append(type, label);
    list.append(item);
  }
  $('slipFiles').replaceChildren(list);
}

function clearInventory() {
  slipInventory = null;
  $('slipFiles').replaceChildren();
  $('slipFileCount').textContent = '';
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
    if (!resultMode) setSlipStep(0);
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
// Resolve after the user has either saved the checked rows or chosen the original report.
function reviewCatalog(review, revision) {
  const dialog = $('catalogDialog');
  const form = $('catalogForm');
  const save = $('catalogSave');
  const skip = $('catalogSkip');
  const fields = [];
  const option = value => new Option(value, value);
  $('catalogIntro').textContent = f(review.items.length) + ' mã chưa có trong Sheet2. Chọn mã cần lưu, sửa tên hiển thị và phân nhóm để dùng cho phiếu này và những lần sau.';
  $('catalogNotice').textContent = '';
  $('catalogGroups').replaceChildren(...review.groups.map(option));
  const rows = document.createDocumentFragment();
  function textField(row, labelText, value, listId) {
    const label = document.createElement('label');
    label.textContent = labelText;
    const input = document.createElement('input');
    input.type = 'text';
    input.required = true;
    input.maxLength = 255;
    input.value = value;
    input.setAttribute('list', listId);
    label.append(input);
    row.append(label);
    return input;
  }
  review.items.forEach((item, index) => {
    const row = document.createElement('div');
    row.className = 'catalog-row';
    const label = document.createElement('label');
    label.className = 'catalog-code';
    const checked = document.createElement('input');
    checked.type = 'checkbox';
    checked.checked = true;
    label.append(checked, item.code);
    row.append(label);
    const choices = document.createElement('datalist');
    choices.id = 'catalogNames' + index;
    choices.append(...item.names.map(option));
    row.append(choices);
    const name = textField(row, 'Tên hiển thị', item.names[0] || '', choices.id);
    const group = textField(row, 'Phân nhóm', item.group, 'catalogGroups');
    fields.push({code: item.code, checked, name, group});
    checked.onchange = () => {
      name.disabled = group.disabled = !checked.checked;
      save.disabled = !fields.some(field => field.checked.checked);
    };
    rows.append(row);
  });
  $('catalogRows').replaceChildren(rows);
  save.disabled = skip.disabled = false;
  save.textContent = 'Lưu vào mẫu và mở Excel';
  let saved = 0;
  let saving = false;
  return new Promise(resolve => {
    dialog.onclose = () => {
      form.onsubmit = dialog.oncancel = skip.onclick = null;
      $('catalogRows').replaceChildren();
      resolve(saved);
    };
    dialog.oncancel = event => { if (saving) event.preventDefault(); };
    skip.onclick = () => dialog.close();
    form.onsubmit = async event => {
      event.preventDefault();
      if (saving) return;
      const entries = fields.filter(field => field.checked.checked).map(field => ({
        code: field.code, name: field.name.value.trim(), group: field.group.value.trim()
      }));
      saving = true;
      save.disabled = skip.disabled = true;
      $('catalogRows').inert = true;
      save.textContent = 'Đang lưu…';
      try {
        const result = await post('/api/slips/catalog', {revision, entries});
        if (!result.ok) throw new Error(result.msg);
        saved = result.count;
        dialog.close();
      } catch (error) {
        $('catalogNotice').textContent = error.message || 'Chưa lưu được mẫu tổng.';
      } finally {
        saving = false;
        $('catalogRows').inert = false;
        save.disabled = skip.disabled = false;
        save.textContent = 'Lưu vào mẫu và mở Excel';
      }
    };
    dialog.showModal();
  });
}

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
  const options = {excelOnly: $('only').checked, folder: slipInventory?.folder};
  try {
    result = await post('/api/slips/run', options);
  } finally {
    clearInterval(timer);
    clock.hidden = true;
  }
  if (!result.ok) throw new Error(result.msg || result.log);
  let saved = 0;
  if (result.catalog_review) {
    $('slipStatus').textContent = 'Đã tổng hợp. Đang chờ rà soát mã thuốc mới.';
    saved = await reviewCatalog(result.catalog_review, result.report.revision);
    if (saved) {
      $('slipStatus').textContent = 'Đã lưu mẫu. Đang lập lại phiếu với danh mục mới…';
      try {
        result = await post('/api/slips/run', {...options, expectedSignature: result.signature});
        if (!result.ok) throw new Error(result.msg || result.log);
      } catch (error) {
        throw new Error('Đã lưu ' + f(saved) + ' mã vào Sheet2. Chưa cập nhật được phiếu. Hãy đóng file kết quả trong Excel rồi bấm Tổng hợp lại.\n' + error.message);
      }
    }
  }
  setLog(result.log);
  reportSignature = result.signature;
  showPreview(result.preview);
  $('legacyPreview').open = true;
  $('legacyPreview').hidden = false;
  displayReport(result.report);
  const finished = 'Đã tổng hợp ' + f(result.preview.files.length) + ' phiếu.' + (saved ? ' Đã lưu ' + f(saved) + ' mã mới vào Sheet2.' : '');
  $('slipStatus').textContent = finished;
  $('slipLast').hidden = false;
  if (resultMode) {
    setSlipStep(2);
    showWardSummary(result.preview.files.length, result.preview.wards, result.preview.files.some(row => !row.kho));
  }
  await openXl();
  // The click may have detected files before the next background scan.
  const data = await api('/api/slips');
  if (data.ok) {
    updateInventory(data);
    if (resultMode) $('slipStatus').textContent = finished;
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
    $('legacyPreview').open = true;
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

$('openSlipDemo').onclick = () => {
  $('slipDemo').showModal();
  $('slipDemoFrame').src = '/ui/assets/stageshow-demo.html';
};
$('slipDemo').onclose = () => $('slipDemoFrame').removeAttribute('src');
