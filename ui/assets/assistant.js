(() => {
  const dialog = $('aiDialog');
  const input = $('aiInput');
  const select = $('aiModel');
  const transcript = $('aiMessages');
  const status = $('aiStatus');
  const turns = [];
  let pending = null;
  let discovering = false;
  let preferred = null;

  function updateControls() {
    $('aiSend').disabled = !!pending || !input.value.trim();
    $('aiNew').disabled = !pending && !transcript.childElementCount && !input.value;
    $('aiRefresh').disabled = !!pending || discovering;
    select.disabled = !!pending || discovering;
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

  async function refreshModels() {
    if (discovering || pending) return;
    discovering = true;
    updateControls();
    $('aiSetup').textContent = 'Đang tìm mô hình trên máy…';
    try {
      const response = await api('/api/assistant/models');
      if (!response.ok || !Array.isArray(response.models)) throw new Error();
      select.replaceChildren(new Option('Tra cứu tích hợp', ''));
      for (const name of response.models) select.add(new Option(name, name));
      $('aiInstall').hidden = response.models.length > 0;
      if (preferred === null) select.value = response.models[0] || '';
      else select.value = response.models.includes(preferred) ? preferred : '';
      $('aiSetup').textContent = response.models.length
        ? 'Mô hình nhận hội thoại, tên phân hệ, bước và số đếm của phiên.'
        : 'Tra cứu dùng được ngay. Để hỏi đáp tự do, mở Ollama trên máy, tải mô hình bằng lệnh ollama pull qwen2.5:3b rồi bấm Làm mới.';
    } catch {
      $('aiSetup').textContent = 'Chưa đọc được danh sách mô hình. Bấm Làm mới để thử lại.';
    } finally {
      discovering = false;
      $('aiSource').textContent = sourceLabel();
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
      step: guideIndex + 1, rpt: count('sessionRpt'), excel: count('sessionExcel'), drugs: count('sessionDrugs')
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
    if (!question || pending) return;
    const controller = new AbortController();
    const model = select.value;
    const label = sourceLabel();
    pending = controller;
    const userTurn = message('Bạn', question, true);
    $('aiWelcome').hidden = true;
    input.value = '';
    updateControls();
    notify(model ? 'Mô hình đang trả lời…' : 'Đang tra cứu…');
    try {
      const result = await api('/api/assistant/chat', {
        method: 'POST', headers: {'Content-Type': 'application/json'}, signal: controller.signal,
        body: JSON.stringify({question, model, context: currentContext(), history: turns.slice(-8)})
      });
      if (pending !== controller) return;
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
      turns.push({role: 'user', content: question}, {role: 'assistant', content: result.answer.slice(0, 1600)});
      if (turns.length > 8) turns.splice(0, 2);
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
    refreshModels();
  });
  $('aiClose').addEventListener('click', () => dialog.close());
  $('aiRefresh').addEventListener('click', refreshModels);
  select.addEventListener('change', () => {
    preferred = select.value;
    $('aiSource').textContent = sourceLabel();
  });
  $('aiNew').addEventListener('click', () => {
    if (pending) pending.abort();
    pending = null;
    turns.length = 0;
    input.value = '';
    transcript.replaceChildren();
    $('aiWelcome').hidden = false;
    notify('');
    updateControls();
    input.focus();
  });
  $('aiWelcome').addEventListener('click', event => {
    const prompt = event.target.closest('button');
    if (prompt) ask(prompt.textContent);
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
