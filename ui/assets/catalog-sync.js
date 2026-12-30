// Only query the local PharmaDesk process. It handles pairing and background synchronization.
function initCatalogSync(hasDraft, onStatus) {
  const editor = $('drugCatalogDialog');
  const dialog = $('catalogSyncDialog');
  const form = $('catalogSyncForm');
  const role = form.elements.syncRole;
  const host = $('catalogSyncHost');
  const code = $('catalogSyncCode');
  const pair = $('catalogSyncPair');
  const pairCode = $('catalogSyncPairCode');
  const save = $('catalogSyncSave');
  const now = $('catalogSyncNow');
  const error = $('catalogSyncError');
  const base = '/api/catalog/sync';
  const scheduleHint = 'Máy nhận đã ghép tự đồng bộ một lần khi mở phiên bản mới lần đầu. Lịch 08:00 và 15:00 vẫn giữ nguyên. Nếu mở muộn, máy kiểm tra bù mốc gần nhất trong ngày.';
  let current = null;
  let timer, expiry;
  let sequence = 0;
  let busy = false;
  let readError = false;

  function showError(message = '', transient = false) {
    readError = transient;
    error.hidden = !message;
    error.textContent = message;
  }

  function clearCode() {
    clearTimeout(expiry);
    code.value = '';
    pairCode.textContent = '';
    pair.textContent = 'Tạo mã ghép';
  }

  function render() {
    const active = current?.role === role.value;
    const receiving = role.value === 'receive';
    const publishing = role.value === 'publish';
    const blocked = !current || busy || hasDraft();
    $('catalogSyncOptions').disabled = blocked;
    $('catalogSyncClose').disabled = busy;
    $('catalogSyncReceiver').hidden = host.disabled = code.disabled = !receiving;
    $('catalogSyncServer').hidden = !active || !publishing;
    $('catalogSyncNetwork').hidden = role.value === 'off';
    $('catalogSyncRevoke').hidden = current?.role !== 'publish' || publishing;
    $('catalogSyncHint').textContent = {
      off: active ? 'Chọn một máy chủ để sửa danh mục. ' + scheduleHint
        : 'Khi tắt đồng bộ, máy này giữ danh mục gần nhất.',
      publish: 'Giữ PharmaDesk mở khi chia sẻ. Nếu một mã có nhiều dòng, máy nhận dùng tên hiển thị và phân nhóm của dòng cuối trên máy này. ' + scheduleHint,
      receive: 'Máy nhận thêm mã còn thiếu và dùng tên hiển thị, chữ đậm, phân nhóm của máy chủ cho mọi dòng cùng mã, kể cả khi hàm lượng hoặc đơn vị khác nhau. ' + scheduleHint
    }[role.value];
    $('catalogSyncPairHint').textContent = active
      ? 'Để đổi máy chủ hoặc IP, nhập địa chỉ và mã ghép mới.'
      : 'Trên máy chủ, mở Đồng bộ và chọn Tạo mã ghép.';
    const addresses = current?.addresses?.join(' · ') || (current?.tone === 'waiting'
      ? 'Đang lấy địa chỉ IP…' : 'Chưa tìm thấy IP mạng nội bộ.');
    if ($('catalogSyncAddresses').textContent !== addresses) $('catalogSyncAddresses').textContent = addresses;
    save.textContent = busy ? 'Đang xử lý…' : receiving ? (active ? 'Ghép lại' : 'Ghép máy')
      : publishing ? 'Bật máy chủ' : active ? 'Lưu cài đặt' : 'Tắt đồng bộ';
    save.hidden = active && publishing;
    save.disabled = blocked || (receiving ? !host.value.trim() || !/^[0-9]{8}$/.test(code.value) : active);
    now.hidden = !active || role.value === 'off';
    now.disabled = blocked;
    $('catalogSyncInfo').hidden = now.hidden && !(active && current.tone === 'error');
    if ($('catalogSyncInfo').hidden) return;
    const status = $('catalogSyncStatus');
    if (status.textContent !== current.msg) status.textContent = current.msg || '';
    status.dataset.tone = current.tone;
    $('catalogSyncLast').textContent = current.last_success ? 'Lần gần nhất · ' + current.last_success : '';
    const skipped = $('catalogSyncSkipped');
    skipped.hidden = !current.skipped_count;
    if (!skipped.hidden) {
      skipped.querySelector('summary').textContent = 'Máy chủ cũ chưa gửi đủ dữ liệu cho ' + f(current.skipped_count) + ' mã. Hãy cập nhật máy chủ rồi đồng bộ lại.';
      skipped.querySelector('p').textContent = current.skipped.join(', ') + (current.skipped_count > current.skipped.length ? '…' : '');
    }
  }

  function accept(status, reset = false) {
    if (!status.ok || !['off', 'receive', 'publish'].includes(status.role)) {
      throw new Error(status.msg || 'Chưa đọc được trạng thái đồng bộ.');
    }
    const updated = current && status.applied > current.applied;
    if (reset || status.role !== current?.role || status.host !== current?.host) {
      role.value = status.role;
      host.value = status.host || '';
      clearCode();
    }
    current = status;
    onStatus(status, updated);
    if (dialog.open) render();
  }

  function schedule() {
    clearTimeout(timer);
    if (dialog.open || editor.open || current?.role !== 'off') {
      timer = setTimeout(refresh, dialog.open ? 3000 : 15000);
    }
  }

  async function refresh() {
    if (busy) return;
    const id = ++sequence;
    try {
      const status = await api(base);
      if (id !== sequence) return;
      accept(status);
      if (readError) showError();
    } catch (err) {
      if (id === sequence && dialog.open) showError(err.message || 'Chưa đọc được trạng thái đồng bộ.', true);
    } finally {
      if (id === sequence) schedule();
    }
  }

  async function run(action, data = {}) {
    if (busy || hasDraft() || !current) return;
    ++sequence; // An older status response must not undo a new pairing.
    busy = true;
    showError();
    render();
    try {
      const result = await post(base + '/' + action, data);
      if (!result.ok) throw new Error(result.msg || 'Chưa thể đồng bộ danh mục.');
      if (action === 'pair') {
        clearCode();
        pairCode.textContent = result.code;
        pair.textContent = 'Tạo mã mới';
        expiry = setTimeout(clearCode, 600000);
      } else accept(result, action === 'config');
    } catch (err) {
      showError(err.message || 'Không kết nối được với PharmaDesk. Hãy thử lại.');
    } finally {
      busy = false;
      render();
      schedule();
    }
  }

  $('catalogSyncOpen').addEventListener('click', () => {
    role.value = current?.role || 'off';
    host.value = current?.host || '';
    showError(hasDraft() ? 'Hãy lưu hoặc bỏ thay đổi của thuốc đang chọn trước khi đổi cài đặt.' : '');
    render();
    dialog.showModal();
    refresh();
  });
  $('catalogSyncClose').addEventListener('click', () => dialog.close());
  dialog.addEventListener('cancel', event => { if (busy) event.preventDefault(); });
  dialog.addEventListener('close', () => {
    clearCode();
    schedule();
  });
  form.addEventListener('input', event => {
    if (event.target.name === 'syncRole') clearCode();
    showError();
    render();
  });
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (save.disabled || save.hidden) return;
    const config = {role: role.value};
    if (role.value === 'receive') Object.assign(config, {host: host.value.trim(), code: code.value});
    run('config', config);
  });
  pair.addEventListener('click', () => run('pair'));
  now.addEventListener('click', () => run('now'));
  refresh();
  return refresh;
}
