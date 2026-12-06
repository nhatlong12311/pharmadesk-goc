(() => {
  const dialog = $('drugCatalogDialog');
  const search = $('drugCatalogSearch');
  const results = $('drugCatalogResults');
  const form = $('drugCatalogForm');
  const name = $('drugCatalogName');
  const group = $('drugCatalogGroup');
  const save = $('drugCatalogSave');
  let selected = null;
  let saving = false;
  let reloading = false;
  let loading = false;
  let sequence = 0;
  let debounce = null;
  let searching = null;
  let lastTrigger = null;

  const dirty = () => !!selected && (name.value !== selected.item.name || group.value !== selected.item.group);

  function notice(message = '', tone = '') {
    const node = $('drugCatalogNotice');
    node.textContent = message;
    node.hidden = !message;
    node.dataset.tone = tone;
    node.setAttribute('aria-live', tone === 'error' ? 'assertive' : 'polite');
  }

  function updateControls() {
    const changed = dirty();
    const locked = saving || reloading;
    search.disabled = locked;
    name.disabled = group.disabled = locked;
    $('drugCatalogClose').disabled = saving;
    $('drugCatalogRetry').disabled = locked || loading;
    $('drugCatalogReload').disabled = locked || loading;
    $('drugCatalogRevert').disabled = locked || !changed;
    $('drugCatalogDirty').hidden = !changed;
    save.disabled = locked || !changed || !name.value.trim() || !group.value.trim();
    save.textContent = saving ? 'Đang lưu…' : 'Lưu thay đổi';
    form.setAttribute('aria-busy', String(locked));
    results.setAttribute('aria-busy', String(loading));
    for (const button of results.querySelectorAll('button')) button.disabled = locked;
  }

  function mayDiscard() {
    return !dirty() || confirm('Bạn có thay đổi chưa lưu cho mã ' + selected.item.code + '. Bỏ những thay đổi này?');
  }

  function selectItem(item, revision, focus = true) {
    selected = {item: {...item}, revision};
    name.value = item.name;
    group.value = item.group;
    $('drugCatalogCode').textContent = item.code;
    $('drugCatalogSource').textContent = item.source_name || 'Chưa có tên gốc';
    $('drugCatalogStrength').textContent = item.strength || '—';
    $('drugCatalogUnit').textContent = item.unit || '—';
    $('drugCatalogPrompt').hidden = true;
    form.hidden = false;
    dialog.dataset.selected = 'true';
    $('drugCatalogReload').hidden = true;
    notice();
    markSelection();
    updateControls();
    if (focus) name.focus({preventScroll: true});
  }

  function markSelection() {
    for (const button of results.querySelectorAll('button')) {
      const active = button.dataset.code === selected?.item.code;
      button.setAttribute('aria-pressed', String(active));
      button.querySelector('.drug-catalog-selected-mark').hidden = !active;
    }
  }

  function drawResults(data) {
    const fragment = document.createDocumentFragment();
    for (const item of data.items) {
      const row = document.createElement('li');
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'drug-catalog-result';
      button.dataset.code = item.code;
      const code = document.createElement('span');
      code.className = 'drug-catalog-result-code';
      code.textContent = item.code;
      const mark = document.createElement('span');
      mark.className = 'drug-catalog-selected-mark';
      mark.textContent = '✓';
      mark.setAttribute('aria-hidden', 'true');
      code.append(mark);
      const title = document.createElement('span');
      title.className = 'drug-catalog-result-name';
      title.textContent = item.name;
      const subtitle = document.createElement('span');
      subtitle.className = 'drug-catalog-result-group';
      subtitle.textContent = item.group || 'Chưa phân nhóm';
      button.append(code, title, subtitle);
      button.addEventListener('click', () => {
        if (saving || reloading || item.code === selected?.item.code || !mayDiscard()) return;
        // Keep the revision from this result with the selection, even if another search completes later.
        selectItem(item, data.revision);
      });
      row.append(button);
      fragment.append(row);
    }
    results.replaceChildren(fragment);
    markSelection();
    $('drugCatalogEmpty').hidden = !!data.items.length;
    $('drugCatalogEmpty').textContent = data.total
      ? 'Không tìm thấy thuốc phù hợp. Thử mã dược hoặc một phần tên khác.'
      : 'Danh mục chưa có thuốc để chỉnh sửa.';
    const matched = Number(data.matched) || 0;
    $('drugCatalogCount').textContent = matched > data.items.length
      ? 'Hiện ' + f(data.items.length) + ' / ' + f(matched) + ' thuốc. Nhập thêm để thu hẹp kết quả.'
      : f(matched) + (search.value.trim() ? ' thuốc phù hợp' : ' thuốc trong danh mục');
    const suggestions = document.createDocumentFragment();
    for (const value of data.groups || []) suggestions.append(new Option(value, value));
    $('drugCatalogGroups').replaceChildren(suggestions);
  }

  async function searchDrugs() {
    if (!dialog.open || saving || reloading) return;
    clearTimeout(debounce);
    if (searching) searching.abort();
    const controller = new AbortController();
    searching = controller;
    const id = ++sequence;
    loading = true;
    $('drugCatalogCount').textContent = 'Đang tìm trong danh mục…';
    $('drugCatalogRetry').hidden = true;
    updateControls();
    try {
      const data = await api('/api/catalog/drugs?q=' + encodeURIComponent(search.value.trim()), {signal: controller.signal});
      if (id !== sequence || !dialog.open) return;
      if (!data.ok || !Array.isArray(data.items)) throw new Error(data.msg || 'Chưa đọc được danh mục thuốc.');
      drawResults(data);
    } catch (error) {
      if (id !== sequence || !dialog.open || error.name === 'AbortError') return;
      results.replaceChildren();
      $('drugCatalogCount').textContent = 'Chưa tải được danh mục';
      $('drugCatalogEmpty').textContent = error.message || 'Không kết nối được với PharmaDesk. Hãy thử tải lại.';
      $('drugCatalogEmpty').hidden = false;
      $('drugCatalogRetry').hidden = false;
    } finally {
      if (id === sequence) {
        loading = false;
        searching = null;
        updateControls();
      }
    }
  }

  function openCatalog(event) {
    if (slipBusy || $('testRun').disabled) {
      toast('Hãy chờ hoàn tất Tổng hợp hoặc Trừ tổng trước khi sửa danh mục thuốc.', 'er');
      return;
    }
    lastTrigger = event.currentTarget;
    selected = null;
    search.value = name.value = group.value = '';
    results.replaceChildren();
    form.hidden = true;
    $('drugCatalogPrompt').hidden = false;
    $('drugCatalogEmpty').hidden = true;
    $('drugCatalogRetry').hidden = true;
    dialog.dataset.selected = 'false';
    notice();
    updateControls();
    dialog.showModal();
    search.focus();
    searchDrugs();
  }

  function closeCatalog() {
    if (!saving && mayDiscard()) dialog.close();
  }

  $('openDrugCatalog').addEventListener('click', openCatalog);
  $('openCompareCatalog').addEventListener('click', openCatalog);
  $('drugCatalogClose').addEventListener('click', closeCatalog);
  dialog.addEventListener('cancel', event => {
    event.preventDefault();
    closeCatalog();
  });
  dialog.addEventListener('close', () => {
    clearTimeout(debounce);
    sequence++;
    if (searching) searching.abort();
    searching = null;
    loading = false;
    reloading = false;
    selected = null;
    lastTrigger?.focus({preventScroll: true});
  });
  search.addEventListener('input', () => {
    clearTimeout(debounce);
    sequence++;
    if (searching) searching.abort();
    loading = false;
    // Search never replaces the editable selection or its unsaved values.
    debounce = setTimeout(searchDrugs, 220);
  });
  search.addEventListener('keydown', event => {
    if (event.key === 'Enter') {
      event.preventDefault();
      searchDrugs();
    } else if (event.key === 'ArrowDown') {
      const first = results.querySelector('button:not(:disabled)');
      if (first) { event.preventDefault(); first.focus(); }
    }
  });
  results.addEventListener('keydown', event => {
    if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) return;
    const buttons = [...results.querySelectorAll('button:not(:disabled)')];
    const index = buttons.indexOf(event.target);
    if (index < 0) return;
    event.preventDefault();
    if (event.key === 'ArrowUp' && index === 0) { search.focus(); return; }
    const target = event.key === 'Home' ? 0 : event.key === 'End' ? buttons.length - 1
      : Math.max(0, Math.min(buttons.length - 1, index + (event.key === 'ArrowDown' ? 1 : -1)));
    buttons[target].focus();
  });
  $('drugCatalogRetry').addEventListener('click', searchDrugs);
  for (const input of [name, group]) input.addEventListener('input', () => {
    notice();
    updateControls();
  });
  $('drugCatalogRevert').addEventListener('click', () => {
    if (selected && !saving && !reloading && mayDiscard()) selectItem(selected.item, selected.revision);
  });
  $('drugCatalogReload').addEventListener('click', async () => {
    if (!selected || saving || reloading || loading || !mayDiscard()) return;
    const code = selected.item.code;
    const id = ++sequence;
    clearTimeout(debounce);
    if (searching) searching.abort();
    const controller = new AbortController();
    searching = controller;
    loading = true;
    reloading = true;
    updateControls();
    notice('Đang tải lại thông tin thuốc…');
    try {
      const data = await api('/api/catalog/drugs?q=' + encodeURIComponent(code), {signal: controller.signal});
      if (id !== sequence || !dialog.open) return;
      if (!data.ok) throw new Error(data.msg || 'Chưa tải lại được thông tin thuốc.');
      const item = data.items.find(row => row.code === code);
      if (!item) throw new Error('Mã thuốc này không còn trong danh mục. Hãy tìm và chọn thuốc khác.');
      search.value = code;
      drawResults(data);
      selectItem(item, data.revision);
      notice('Đã tải thông tin mới nhất. Bạn có thể chỉnh sửa và lưu lại.');
    } catch (error) {
      if (id !== sequence || !dialog.open || error.name === 'AbortError') return;
      notice(error.message || 'Chưa tải lại được thông tin thuốc.', 'error');
    } finally {
      if (id === sequence) {
        loading = false;
        reloading = false;
        searching = null;
        updateControls();
      }
    }
  });
  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (!selected || saving || reloading || !dirty() || !form.reportValidity()) return;
    const values = {revision: selected.revision, code: selected.item.code, name: name.value.trim(), group: group.value.trim()};
    if (!values.name || !values.group) {
      notice('Hãy nhập tên hiển thị và phân nhóm.', 'error');
      (!values.name ? name : group).focus();
      return;
    }
    clearTimeout(debounce);
    sequence++;
    if (searching) searching.abort();
    loading = false;
    saving = true;
    $('drugCatalogReload').hidden = true;
    notice('Đang lưu thay đổi…');
    updateControls();
    let saved = false;
    try {
      const result = await post('/api/catalog/drugs', values);
      if (!result.ok) throw new Error(result.msg || 'Chưa lưu được danh mục thuốc.');
      selectItem(result.item, result.revision, false);
      if (result.changed) document.dispatchEvent(new CustomEvent('pharmadesk:catalog-updated', {detail: {code: result.item.code}}));
      notice(result.changed
        ? 'Đã lưu mã ' + result.item.code + '. Bấm Tổng hợp lại ở Tổng hợp phiếu hoặc Trừ tổng để cập nhật kết quả.'
        : 'Thông tin của mã ' + result.item.code + ' đã khớp với danh mục hiện tại.', 'success');
      saved = true;
    } catch (error) {
      notice(error.message || 'Chưa xác nhận được việc lưu. Hãy tải lại thông tin thuốc để kiểm tra rồi thử lại.', 'error');
      $('drugCatalogReload').hidden = false;
    } finally {
      saving = false;
      updateControls();
      if (saved) searchDrugs();
    }
  });
  window.addEventListener('beforeunload', event => {
    if (!dialog.open || (!dirty() && !saving)) return;
    event.preventDefault();
    event.returnValue = '';
  });
})();
