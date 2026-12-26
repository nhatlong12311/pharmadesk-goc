// Build formatted drug names from literal text in both the editor and Trừ tổng.
function renderDrugName(container, runs) {
  container.replaceChildren();
  for (const [text, bold] of runs) {
    if (bold) {
      const strong = document.createElement('strong');
      strong.textContent = text;
      container.append(strong);
    } else {
      container.append(document.createTextNode(text));
    }
  }
}

function readDrugName(editor) {
  const runs = [];
  function visit(node, bold) {
    if (node.nodeType === Node.TEXT_NODE) {
      const text = node.data;
      if (!text) return;
      const previous = runs.at(-1);
      if (previous && previous[1] === bold) previous[0] += text;
      else runs.push([text, bold]);
      return;
    }
    // Chromium can use either semantic tags or inline font weights for native editing.
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const weight = node.style.fontWeight;
    if (weight) bold = weight === 'bold' || Number(weight) >= 600;
    else if (node.matches('strong, b')) bold = true;
    for (const child of node.childNodes) visit(child, bold);
  }
  visit(editor, false);
  while (runs.length && !runs[0][0].trim()) runs.shift();
  while (runs.length && !runs.at(-1)[0].trim()) runs.pop();
  if (runs.length) {
    runs[0][0] = runs[0][0].trimStart();
    runs.at(-1)[0] = runs.at(-1)[0].trimEnd();
  }
  return runs;
}

(() => {
  const dialog = $('drugCatalogDialog');
  const search = $('drugCatalogSearch');
  const results = $('drugCatalogResults');
  const form = $('drugCatalogForm');
  const name = $('drugCatalogName');
  const group = $('drugCatalogGroup');
  const bold = $('drugCatalogBold');
  const save = $('drugCatalogSave');
  const add = $('drugCatalogAdd');
  const addDialog = $('drugAddDialog');
  const addForm = $('drugAddForm');
  const addError = $('drugAddError');
  const groupHint = $('drugCatalogGroupHint');
  const defaultGroupHint = groupHint.textContent;
  const nameError = $('drugCatalogNameError');
  const nameCounter = document.createElement('span');
  nameCounter.className = 'drug-name-counter';
  nameCounter.setAttribute('aria-hidden', 'true');
  bold.before(nameCounter);
  save.setAttribute('aria-keyshortcuts', 'Control+S Meta+S');
  save.title = 'Lưu thay đổi (Ctrl+S)';
  let selected = null;
  let saving = false;
  let reloading = false;
  let loading = false;
  let sequence = 0;
  let debounce = null;
  let searching = null;
  let lastTrigger = null;
  let receiving = false;
  let refreshSelected = false;
  let latestRevision = '';
  let adding = false;

  const dirty = () => !!selected && (JSON.stringify(readDrugName(name)) !== JSON.stringify(selected.item.name_runs)
    || group.value !== selected.item.group);

  const refreshSync = initCatalogSync(dirty, (status, updated) => {
    const wasReceiving = receiving;
    receiving = status.role === 'receive';
    add.hidden = receiving;
    $('drugAddHint').textContent = status.role === 'publish'
      ? 'Các máy đã ghép sẽ nhận thuốc mới trong lần đồng bộ tiếp theo. Hãy kiểm tra mã dược và tên gốc trước khi lưu.'
      : 'Kiểm tra mã dược và tên gốc theo phiếu trước khi lưu.';
    if (addDialog.open && receiving) {
      addError.textContent = 'Máy này đã chuyển sang chế độ nhận. Hãy thêm thuốc trên máy chủ.';
      addError.hidden = false;
    }
    const banner = $('catalogSyncBanner');
    banner.hidden = status.role === 'off';
    const text = (receiving
      ? 'Máy nhận · Chỉ xem. Sửa tên và phân nhóm trên máy chủ.'
      : 'Máy chủ · Giữ PharmaDesk mở để các máy nhận cập nhật.')
      + (status.tone === 'error' ? ' Mở Đồng bộ để kiểm tra lỗi.' : '');
    if (banner.textContent !== text) banner.textContent = text;
    banner.dataset.tone = status.tone;
    dialog.dataset.receiving = String(receiving);
    $('drugCatalogPrompt').querySelector('h3').textContent = receiving ? 'Chọn thuốc để xem' : 'Chọn thuốc để chỉnh sửa';
    if (!dialog.open) return;
    if (receiving !== wasReceiving) updateControls();
    if (!updated) return;
    // Keep existing reports and any local draft. Only refresh catalog data.
    if (dirty() || saving || reloading) {
      notice('Đã nhận bản mới. Hãy kiểm tra thay đổi chưa lưu trước khi tải lại thuốc.');
      $('drugCatalogReload').hidden = false;
      return;
    }
    refreshSelected = !!selected;
    searchDrugs();
  });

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
    group.disabled = bold.disabled = locked || receiving;
    name.contentEditable = String(!locked && !receiving);
    name.setAttribute('aria-readonly', String(receiving));
    name.setAttribute('aria-disabled', String(locked));
    const length = Array.from(name.textContent.trim()).length;
    const invalidName = !!selected && (!length || length > 255);
    const invalidGroup = !!selected && !group.value.trim();
    nameCounter.textContent = length + '/255';
    nameError.hidden = !invalidName;
    if (invalidName) nameError.textContent = length ? 'Tên hiển thị tối đa 255 ký tự.' : 'Hãy nhập tên hiển thị.';
    name.setAttribute('aria-invalid', String(invalidName));
    group.setAttribute('aria-invalid', String(invalidGroup));
    groupHint.textContent = invalidGroup ? 'Hãy chọn hoặc nhập phân nhóm.' : defaultGroupHint;
    $('drugCatalogClose').disabled = saving;
    add.disabled = locked || loading || !latestRevision || changed;
    add.title = changed ? 'Hãy lưu hoặc bỏ thay đổi trước khi thêm thuốc.' : '';
    $('drugAddSave').disabled = adding || receiving || loading || !latestRevision;
    $('catalogSyncOpen').disabled = locked;
    $('drugCatalogRetry').disabled = locked || loading;
    $('drugCatalogReload').disabled = locked || loading;
    $('drugCatalogRevert').disabled = locked || !changed;
    $('drugCatalogDirty').hidden = !changed;
    save.disabled = locked || receiving || !changed || invalidName || invalidGroup;
    save.textContent = saving ? 'Đang lưu…' : 'Lưu thay đổi';
    form.setAttribute('aria-busy', String(locked));
    results.setAttribute('aria-busy', String(loading));
    // A pending search still displays the previous rows. Keep them out of keyboard and pointer navigation.
    results.inert = locked || loading;
  }

  function mayDiscard() {
    return !dirty() || confirm('Bạn có thay đổi chưa lưu cho mã ' + selected.item.code + '. Bỏ những thay đổi này?');
  }

  function focusEditor() {
    name.focus({preventScroll: true});
    form.scrollIntoView({block: 'start'});
    name.scrollIntoView({block: 'nearest'});
  }

  function selectItem(item, revision, focus = true) {
    selected = {item: {...item}, revision};
    renderDrugName(name, item.name_runs);
    bold.setAttribute('aria-pressed', 'false');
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
    if (focus) focusEditor();
  }

  function markSelection() {
    const buttons = results.querySelectorAll('button');
    let tabStop = buttons[0];
    for (const button of buttons) {
      button.tabIndex = -1;
      const active = button.dataset.code === selected?.item.code;
      if (active) tabStop = button;
      button.setAttribute('aria-pressed', String(active));
      button.querySelector('.drug-catalog-selected-mark').hidden = !active;
    }
    if (tabStop) {
      tabStop.tabIndex = 0;
      // The list shrinks when the editor opens in a narrow window.
      if (tabStop.offsetTop < results.scrollTop || tabStop.offsetTop + tabStop.offsetHeight > results.scrollTop + results.clientHeight) {
        results.scrollTop = tabStop.offsetTop - 4;
      }
    }
  }

  function drawResults(data) {
    latestRevision = data.revision;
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
        if (saving || reloading || loading) return;
        if (item.code === selected?.item.code) return focusEditor();
        if (!mayDiscard()) return;
        // Keep the revision from this result with the selection, even if another search completes later.
        selectItem(item, data.revision);
      });
      row.append(button);
      fragment.append(row);
    }
    results.replaceChildren(fragment);
    results.scrollTop = 0;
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

  function beginSearch() {
    loading = true;
    $('drugCatalogCount').textContent = 'Đang tìm trong danh mục…';
    $('drugCatalogRetry').hidden = true;
    $('drugCatalogEmpty').hidden = true;
    updateControls();
  }

  async function searchDrugs() {
    if (!dialog.open || saving || reloading) return;
    clearTimeout(debounce);
    if (searching) searching.abort();
    const controller = new AbortController();
    searching = controller;
    const id = ++sequence;
    if (!loading) beginSearch();
    try {
      const data = await api('/api/catalog/drugs?q=' + encodeURIComponent(search.value.trim()), {signal: controller.signal});
      if (id !== sequence || !dialog.open) return;
      if (!data.ok || !Array.isArray(data.items)) throw new Error(data.msg || 'Chưa đọc được danh mục thuốc.');
      drawResults(data);
      if (refreshSelected && selected && !dirty()) {
        const code = selected.item.code;
        // A changed name may no longer match the current search. Keep the search intact.
        const detail = data.items.some(row => row.code === code) ? data :
          await api('/api/catalog/drugs?q=' + encodeURIComponent(code), {signal: controller.signal});
        if (id !== sequence || !dialog.open || dirty()) return;
        const item = detail.items?.find(row => row.code === code);
        if (item) {
          selectItem(item, detail.revision, false);
          notice('Đã nhận thay đổi. Lần tổng hợp tiếp theo sẽ dùng danh mục mới.', 'success');
        } else {
          notice('Chưa cập nhật được thuốc đang chọn. Hãy tải lại thông tin thuốc.', 'error');
          $('drugCatalogReload').hidden = false;
        }
        refreshSelected = false;
      }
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
    latestRevision = '';
    selected = null;
    refreshSelected = false;
    search.value = group.value = '';
    name.replaceChildren();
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
    refreshSync();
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
    beginSearch();
    // Search never replaces the editable selection or its unsaved values.
    debounce = setTimeout(searchDrugs, 220);
  });
  search.addEventListener('keydown', event => {
    if (event.key === 'Enter') {
      event.preventDefault();
      searchDrugs();
    } else if (event.key === 'ArrowDown' && !results.inert) {
      const first = results.querySelector('button');
      if (first) { event.preventDefault(); first.focus(); }
    }
  });
  // Tab leaves the list in one step. Arrow keys move the tab stop within it.
  results.addEventListener('focusin', event => {
    if (!event.target.matches('button')) return;
    const previous = results.querySelector('button[tabindex="0"]');
    if (previous) previous.tabIndex = -1;
    event.target.tabIndex = 0;
  });
  results.addEventListener('keydown', event => {
    if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) return;
    const buttons = [...results.querySelectorAll('button')];
    const index = buttons.indexOf(event.target);
    if (index < 0) return;
    event.preventDefault();
    if (event.key === 'ArrowUp' && index === 0) { search.focus(); return; }
    const target = event.key === 'Home' ? 0 : event.key === 'End' ? buttons.length - 1
      : Math.max(0, Math.min(buttons.length - 1, index + (event.key === 'ArrowDown' ? 1 : -1)));
    buttons[target].focus();
  });
  $('drugCatalogRetry').addEventListener('click', searchDrugs);

  const hasNewDrug = () => addDialog.open && [...addForm.querySelectorAll('input')].some(input => input.value.trim());
  add.addEventListener('click', () => {
    if (add.hidden || add.disabled || dirty()) return;
    addForm.reset();
    addError.hidden = true;
    addDialog.showModal();
  });
  function cancelAdd(event) {
    event.preventDefault();
    if (!adding && (!hasNewDrug() || confirm('Bỏ thông tin thuốc mới chưa lưu?'))) addDialog.close();
  }
  addDialog.addEventListener('cancel', cancelAdd);
  $('drugAddClose').addEventListener('click', cancelAdd);
  addForm.addEventListener('submit', async event => {
    event.preventDefault();
    if (!addDialog.open || adding || receiving || loading || !latestRevision) return;
    const values = {revision: latestRevision};
    for (const input of addForm.querySelectorAll('input')) {
      values[input.name] = input.value.trim();
      if (input.required && !values[input.name]) {
        addError.textContent = 'Hãy điền đủ các trường có dấu *.';
        addError.hidden = false;
        input.focus();
        return;
      }
    }
    adding = true;
    addError.hidden = true;
    $('drugAddFields').disabled = $('drugAddClose').disabled = true;
    $('drugAddSave').textContent = 'Đang lưu…';
    updateControls();
    try {
      const result = await post('/api/catalog/drugs/add', values);
      if (!result.ok) throw new Error(result.msg || 'Chưa thêm được thuốc.');
      addDialog.close();
      search.value = result.item.code;
      refreshSelected = false;
      selectItem(result.item, result.revision, false);
      document.dispatchEvent(new CustomEvent('pharmadesk:catalog-updated', {detail: {code: result.item.code}}));
      notice('Đã thêm mã ' + result.item.code + '. Bấm Tổng hợp lại để cập nhật kết quả.', 'success');
      form.scrollIntoView({block: 'nearest'});
    } catch (error) {
      addError.textContent = error.message || 'Chưa xác nhận được việc lưu. Hãy kiểm tra lại mã dược.';
      addError.hidden = false;
      addError.scrollIntoView({block: 'nearest'});
    } finally {
      adding = false;
      $('drugAddFields').disabled = $('drugAddClose').disabled = false;
      $('drugAddSave').textContent = 'Thêm thuốc';
      // Refresh a stale revision without losing the new drug fields on conflict.
      searchDrugs();
    }
  });

  function toggleBold() {
    if (saving || reloading || receiving || !selected) return;
    name.focus({preventScroll: true});
    // The native command keeps the selection and participates in Chromium's undo history.
    document.execCommand('bold');
    bold.setAttribute('aria-pressed', String(document.queryCommandState('bold')));
    updateControls();
  }
  bold.addEventListener('mousedown', event => event.preventDefault());
  bold.addEventListener('click', toggleBold);
  document.addEventListener('selectionchange', () => {
    if (dialog.open && name.contains(document.getSelection()?.anchorNode)) {
      bold.setAttribute('aria-pressed', String(document.queryCommandState('bold')));
    }
  });
  name.addEventListener('keydown', event => {
    if ((event.ctrlKey || event.metaKey) && !event.altKey && event.key.toLowerCase() === 'b') {
      event.preventDefault();
      toggleBold();
    }
  });
  name.addEventListener('beforeinput', event => {
    if (['insertParagraph', 'insertLineBreak'].includes(event.inputType)
        || (event.inputType.startsWith('format') && event.inputType !== 'formatBold')) event.preventDefault();
  });
  name.addEventListener('paste', event => {
    event.preventDefault();
    if (receiving) return;
    const text = event.clipboardData.getData('text/plain').replace(/[\r\n]+/g, ' ');
    if (text) document.execCommand('insertText', false, text);
  });
  name.addEventListener('drop', event => event.preventDefault());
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
      selectItem(item, data.revision, false);
      notice(receiving ? 'Đã tải thông tin mới nhất.' : 'Đã tải thông tin mới nhất. Bạn có thể chỉnh sửa và lưu lại.');
    } catch (error) {
      if (id !== sequence || !dialog.open || error.name === 'AbortError') return;
      notice(error.message || 'Chưa tải lại được thông tin thuốc.', 'error');
    } finally {
      if (id === sequence) {
        loading = false;
        reloading = false;
        searching = null;
        updateControls();
        $('drugCatalogNotice').scrollIntoView({block: 'nearest'});
      }
    }
  });
  form.addEventListener('keydown', event => {
    if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === 's') {
      event.preventDefault();
      if (!save.disabled && !event.repeat && !event.isComposing) form.requestSubmit(save);
    }
  });
  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (!selected || saving || reloading || receiving || !dirty() || !form.reportValidity()) return;
    const runs = readDrugName(name);
    const values = {revision: selected.revision, code: selected.item.code,
      name: runs.map(([text]) => text).join(''), name_runs: runs, group: group.value.trim()};
    if (Array.from(values.name).length > 255) { name.focus(); return; }
    if (!values.name || !values.group) {
      notice('Hãy nhập tên hiển thị và phân nhóm.', 'error');
      (!values.name ? name : group).focus();
      return;
    }
    const resumeSearch = loading;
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
        ? 'Đã lưu mã ' + result.item.code + '. Bấm Tổng hợp lại để cập nhật kết quả.'
        : 'Thông tin của mã ' + result.item.code + ' đã khớp với danh mục hiện tại.', 'success');
      saved = true;
    } catch (error) {
      notice(error.message || 'Chưa xác nhận được việc lưu. Hãy tải lại thông tin thuốc để kiểm tra rồi thử lại.', 'error');
      $('drugCatalogReload').hidden = false;
    } finally {
      saving = false;
      updateControls();
      if (saved || resumeSearch) searchDrugs();
      $('drugCatalogNotice').scrollIntoView({block: 'nearest'});
    }
  });
  window.addEventListener('beforeunload', event => {
    if (!dialog.open || (!dirty() && !saving && !adding && !hasNewDrug())) return;
    event.preventDefault();
    event.returnValue = '';
  });
})();
