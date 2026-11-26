(() => {
  const dialog = $('aiDialog');
  const input = $('aiInput');
  const select = $('aiModel');
  const transcript = $('aiMessages');
  const status = $('aiStatus');
  const turns = [];
  const cloudTurns = [];
  const key = $('aiCloudKey');
  const shareContext = $('aiShareContext');
  const shareHistory = $('aiShareHistory');
  const isCloud = () => select.value === 'gemini';
  let pending = null;
  let discovering = false;
  let preferred = null;
  let canRemember = false;
  let savedKey = false;
  let checkingKey = false;
  let changingKey = false;

  function updateControls() {
    $('aiSend').disabled = !!pending || changingKey || !input.value.trim();
    $('aiNew').disabled = !pending && !transcript.childElementCount && !input.value;
    $('aiRefresh').disabled = !!pending || discovering;
    select.disabled = !!pending || changingKey;
    key.disabled = shareContext.disabled = shareHistory.disabled = !!pending || changingKey;
    const typed = key.value.trim();
    $('aiRemember').hidden = !canRemember || (savedKey && !typed);
    $('aiRemember').textContent = savedKey ? 'Cập nhật khóa đã lưu' : 'Ghi nhớ khóa trên máy này';
    $('aiRemember').disabled = !!pending || changingKey || checkingKey || !typed;
    $('aiForget').hidden = !savedKey;
    $('aiForget').disabled = !!pending || changingKey || checkingKey;
    key.placeholder = savedKey ? 'Nhập khóa mới nếu muốn thay đổi' : '';
    $('aiKeyHelp').textContent = savedKey
      ? 'Đã ghi nhớ khóa cho tài khoản Windows này. Bạn có thể gửi câu hỏi ngay.'
      : canRemember ? 'Ghi nhớ để lần sau mở PharmaDesk, trợ lý tự chọn Gemini và dùng khóa đã lưu.'
                    : 'Bạn có thể dùng khóa trong phiên này.';
  }

  function scrollToLatest() {
    $('aiScroll').scrollTop = $('aiScroll').scrollHeight;
  }

  function notify(text, error = false) {
    status.textContent = text;
    status.hidden = !text;
    status.classList.toggle('error', error);
    scrollToLatest();
  }

  function sourceLabel() {
    return select.selectedOptions[0]?.textContent || 'Tra cứu tích hợp';
  }

  function showSource() {
    $('aiSource').textContent = sourceLabel();
    $('aiCloudSettings').hidden = !isCloud();
    $('aiUseCloud').hidden = isCloud();
    $('aiRefresh').hidden = isCloud();
    $('aiSetup').textContent = isCloud()
      ? 'Google xử lý câu hỏi qua Internet. Hãy bỏ thông tin nhận dạng người bệnh trước khi gửi.'
      : select.value ? 'Mô hình trên máy nhận hội thoại, phân hệ, trạng thái và số đếm.'
                     : 'Tra cứu hướng dẫn có sẵn ngay cả khi ngoại tuyến.';
    $('aiComposeHint').textContent = isCloud() ? 'Câu hỏi sẽ gửi đến Google' : 'Enter để gửi';
    updateControls();
  }

  async function refreshModels() {
    if (discovering || pending) return;
    discovering = true;
    updateControls();
    try {
      const response = await api('/api/assistant/models');
      if (!response.ok || !Array.isArray(response.models)) throw new Error();
      const names = response.models;
      const previous = select.value;
      for (const option of [...select.options].slice(2)) option.remove();
      for (const name of names) select.add(new Option(name, 'local:' + name));
      const value = pending ? previous : preferred ?? (names.length ? 'local:' + names[0] : '');
      select.value = [...select.options].some(option => option.value === value) ? value : '';
      showSource();
    } catch {
      if (!isCloud()) $('aiSetup').textContent = 'Chưa tìm được mô hình trên máy. Bấm Làm mới để thử lại.';
    } finally {
      discovering = false;
      updateControls();
    }
  }

  function keyStatus(text) {
    $('aiKeyStatus').textContent = text;
    $('aiKeyStatus').hidden = !text;
  }

  async function checkSavedKey() {
    if (checkingKey || changingKey || pending) return;
    checkingKey = true;
    updateControls();
    try {
      const result = await api('/api/assistant/credential');
      canRemember = !!result.supported;
      if (!result.ok) throw new Error(result.msg);
      savedKey = result.saved;
      if (savedKey && preferred === null && !pending) {
        preferred = select.value = 'gemini';
        showSource();
      }
    } catch (error) {
      keyStatus(error.message || 'Chưa kiểm tra được khóa đã lưu.');
    } finally {
      checkingKey = false;
      updateControls();
    }
  }

  async function changeSavedKey(save) {
    if (changingKey || checkingKey || pending) return;
    const headers = {};
    if (save) {
      const value = key.value.trim();
      if (!/^[!-~]{1,512}$/.test(value)) {
        keyStatus('Hãy kiểm tra lại khóa vừa nhập.');
        key.focus();
        return;
      }
      headers['X-PharmaDesk-Gemini-Key'] = value;
    }
    changingKey = true;
    updateControls();
    try {
      const result = await api('/api/assistant/credential', {method: save ? 'PUT' : 'DELETE', headers});
      if (!result.ok) throw new Error(result.msg);
      savedKey = result.saved;
      key.value = '';
      cloudTurns.length = 0;
      keyStatus(save ? 'Đã lưu vào Trình quản lý thông tin xác thực của Windows.' : 'Đã xóa khóa khỏi máy.');
    } catch (error) {
      keyStatus(error.message || 'Chưa cập nhật được khóa đã lưu.');
    } finally {
      changingKey = false;
      updateControls();
    }
  }

  function currentContext() {
    const tab = document.querySelector('#sidebarNav [aria-current="page"]');
    const count = id => {
      const value = $(id).textContent.replace(/[.\s]/g, '');
      return /^\d+$/.test(value) ? Number(value) : null;
    };
    return {
      module: tab.getAttribute('aria-controls').replace(/Main$/, ''),
      step: resultMode ? 3 : (slipInventory?.rpt.length || slipInventory?.xls.length) ? 2 : 1, rpt: count('sessionRpt'), excel: count('sessionExcel'), drugs: count('sessionDrugs')
    };
  }

  function message(label, text, isUser = false) {
    const turn = document.createElement('div');
    turn.className = isUser ? 'ai-turn ai-user' : 'ai-turn';
    const name = document.createElement('small');
    name.textContent = label;
    const bubble = document.createElement('p');
    bubble.textContent = text;
    turn.append(name, bubble);
    transcript.append(turn);
    return turn;
  }

  function addNavigation(turn, target) {
    if (!Object.hasOwn(moduleDescriptions, target)) return;
    const tab = document.querySelector('#sidebarNav [aria-controls="' + target + 'Main"]');
    const action = document.createElement('button');
    action.type = 'button';
    action.className = 'ai-jump';
    action.textContent = 'Mở ' + tab.getAttribute('aria-label');
    action.addEventListener('click', () => {
      dialog.close();
      showTab(target);
      $('screenTitle').focus({preventScroll: true});
    });
    turn.append(action);
  }

  async function ask(text) {
    const question = text.trim();
    if (!question || pending || changingKey) return;
    if (checkingKey && preferred === null) preferred = select.value;
    const cloud = isCloud();
    const typedKey = key.value.trim();
    if (cloud && (typedKey ? !/^[!-~]{1,512}$/.test(typedKey) : !savedKey)) {
      $('aiSettings').open = true;
      if (!input.value) input.value = question;
      notify('Hãy dán khóa API từ Google AI Studio vào mục Nguồn trả lời.', true);
      key.focus();
      updateControls();
      return;
    }
    const controller = new AbortController();
    const model = cloud ? '' : select.value.slice('local:'.length);
    const headers = {'Content-Type': 'application/json'};
    const body = {question};
    if (cloud) {
      body.provider = 'gemini';
      if (typedKey) headers['X-PharmaDesk-Gemini-Key'] = typedKey;
      else body.useSavedKey = true;
      body.shareContext = shareContext.checked;
      body.shareHistory = shareHistory.checked;
      if (body.shareContext) body.context = currentContext();
      if (body.shareHistory) body.history = cloudTurns.slice(-8);
    } else {
      Object.assign(body, {model, history: turns.slice(-8), context: currentContext()});
    }
    const label = sourceLabel();
    pending = controller;
    const userTurn = message('Bạn', question, true);
    $('aiWelcome').hidden = true;
    input.value = '';
    updateControls();
    notify(cloud || model ? 'Mô hình đang trả lời…' : 'Đang tra cứu…');
    try {
      const result = await api('/api/assistant/chat', {
        method: 'POST', headers, signal: controller.signal, body: JSON.stringify(body)
      });
      if (pending !== controller) return;
      if (result.savedKeyMissing) {
        savedKey = false;
        $('aiSettings').open = true;
        keyStatus('');
      }
      if (!result.ok) throw new Error(result.msg || 'Không nhận được câu trả lời.');
      const turn = message(label, result.answer);
      if (result.reference) {
        const reference = document.createElement('details');
        reference.className = 'ai-reference';
        const heading = document.createElement('summary');
        heading.textContent = 'Đối chiếu hướng dẫn PharmaDesk';
        const excerpt = document.createElement('p');
        excerpt.textContent = result.reference;
        reference.append(heading, excerpt);
        turn.append(reference);
      }
      if (result.module) addNavigation(turn, result.module);
      if (!cloud || body.shareHistory) {
        const history = cloud ? cloudTurns : turns;
        history.push({role: 'user', content: question}, {role: 'assistant', content: result.answer.slice(0, 1600)});
        if (history.length > 8) history.splice(0, 2);
      }
      notify('');
    } catch (error) {
      if (pending !== controller) return;
      if (!input.value) {
        input.value = question;
        userTurn.remove();
      }
      notify(error.message || 'Không kết nối được trợ lý. Hãy gửi lại câu hỏi.', true);
    } finally {
      if (pending === controller) {
        pending = null;
        updateControls();
      }
    }
  }

  $('askAi').addEventListener('click', () => {
    dialog.showModal();
    input.focus();
    checkSavedKey();
    refreshModels();
  });
  $('aiRemember').addEventListener('click', () => changeSavedKey(true));
  $('aiForget').addEventListener('click', () => changeSavedKey(false));
  key.addEventListener('input', () => { keyStatus(''); updateControls(); });
  $('aiClose').addEventListener('click', () => dialog.close());
  $('aiRefresh').addEventListener('click', refreshModels);
  select.addEventListener('change', () => {
    preferred = select.value;
    keyStatus('');
    cloudTurns.length = 0;
    if (!isCloud()) {
      key.value = '';
      shareHistory.checked = shareContext.checked = false;
    }
    notify('');
    showSource();
  });
  for (const control of [shareContext, shareHistory, key]) {
    control.addEventListener('input', () => { cloudTurns.length = 0; });
  }
  $('aiNew').addEventListener('click', () => {
    if (pending) pending.abort();
    pending = null;
    turns.length = cloudTurns.length = 0;
    input.value = '';
    transcript.replaceChildren();
    $('aiWelcome').hidden = false;
    notify('');
    updateControls();
    input.focus();
  });
  $('aiWelcome').addEventListener('click', event => {
    const prompt = event.target.closest('button');
    if (prompt?.id === 'aiUseCloud') {
      select.value = 'gemini';
      select.dispatchEvent(new Event('change'));
      $('aiSettings').open = true;
      key.focus();
    } else if (prompt) ask(prompt.textContent);
  });
  $('aiForm').addEventListener('submit', event => {
    event.preventDefault();
    ask(input.value);
  });
  input.addEventListener('input', updateControls);
  input.addEventListener('keydown', event => {
    if (event.key === 'Enter' && !event.shiftKey && !event.isComposing && event.keyCode !== 229) {
      event.preventDefault();
      ask(input.value);
    }
  });
})();
