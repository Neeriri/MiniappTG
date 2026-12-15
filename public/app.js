(() => {
  const tg = window.Telegram?.WebApp;
  if (tg) {
    tg.ready();
    tg.expand();
  }

  const TABLE_CATEGORY_OPTIONS = [
    { value: 'comparison', label: 'Сравнительная таблица (методы / характеристики)' },
    { value: 'test_results', label: 'Результаты тестирования и проверок' },
    { value: 'calculations', label: 'Расчётные данные и замеры' },
    { value: 'parameters', label: 'Описание параметров / функций / структур' },
    { value: 'plan_stages', label: 'Этапы выполнения работы' },
    { value: 'summary', label: 'Сводная итоговая таблица' },
  ];

  const state = {
    initData: tg?.initData || '',
    me: null,
    reportVolume: 'medium',
    includeCodeMode: 'auto',
    answerVolume: 'short',
    repTitleFile: null,
    repScreenshots: [], // [{ file, comment }]
    repTableReqs: [], // [{ category, description }]
    repSourceFiles: [],
    qSourceFiles: [],
    activeOrder: null,
  };

  function showToast(msg) {
    const el = document.getElementById('toast');
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(showToast._t);
    showToast._t = setTimeout(() => el.classList.add('hidden'), 3400);
  }

  function setLoading(visible, title = 'Собираем документ Word...', step = '') {
    const overlay = document.getElementById('loadingOverlay');
    if (visible) {
      document.getElementById('loadingTitle').textContent = title;
      document.getElementById('loadingStep').textContent = step || 'Подготовка...';
      overlay.classList.remove('hidden');
    } else {
      overlay.classList.add('hidden');
    }
  }

  async function apiFetch(url, options = {}) {
    const headers = {
      ...(options.headers || {}),
      'x-telegram-init-data': state.initData,
    };
    const res = await fetch(url, { ...options, headers });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      const err = new Error(data.error || `Ошибка (${res.status})`);
      err.code = data.code || null;
      err.payload = data;
      throw err;
    }
    return data;
  }

  /**
   * Polls /api/jobs/:jobId every 1.1s updating live pipeline stage text so mobile WebViews never hit HTTP timeouts
   */
  async function waitForAsyncJob(jobId, loadingTitle) {
    const startedAt = Date.now();
    let netErrors = 0;
    while (true) {
      await new Promise((r) => setTimeout(r, 1100));
      const elapsedSec = Math.floor((Date.now() - startedAt) / 1000);
      try {
        const job = await apiFetch(`/api/jobs/${jobId}`);
        netErrors = 0;
        if (job.stage) {
          setLoading(true, loadingTitle, `${job.stage} (${elapsedSec} сек.)`);
        }
        if (job.status === 'done') {
          return job.result;
        }
        if (job.status === 'failed') {
          const err = new Error(job.error || 'Ошибка генерации');
          err.code = job.errorCode || null;
          throw err;
        }
      } catch (err) {
        if (err.code || err.message === 'Ошибка генерации' || netErrors >= 3) {
          throw err;
        }
        netErrors += 1;
      }
    }
  }

  function esc(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function mountFormatForms() {
    const tpl = document.getElementById('tplFormatForm');
    document.getElementById('reportFormatMount').appendChild(tpl.content.cloneNode(true));
    document.getElementById('ticketsFormatMount').appendChild(tpl.content.cloneNode(true));
  }

  function readFormatForm(containerId, includeTitlePage = true) {
    const root = document.getElementById(containerId);
    const result = { includeTitlePage };
    root.querySelectorAll('[data-fmt-field]').forEach((el) => {
      const key = el.getAttribute('data-fmt-field');
      result[key] = el.type === 'checkbox' ? el.checked : el.value;
    });
    return result;
  }

  function switchTab(tabName) {
    document.querySelectorAll('.tab-btn').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.tab-panel').forEach((panel) => {
      panel.classList.toggle('active', panel.id === `tab-${tabName}`);
    });
  }

  document.querySelectorAll('.tab-btn').forEach((btn) => {
    btn.addEventListener('click', () => switchTab(btn.dataset.tab));
  });
  document.getElementById('creditsPill').addEventListener('click', () => switchTab('profile'));

  function bindSegmented(containerId, onSelect) {
    document.querySelectorAll(`#${containerId} .seg-btn`).forEach((btn) => {
      btn.addEventListener('click', () => {
        document
          .querySelectorAll(`#${containerId} .seg-btn`)
          .forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
        onSelect(btn.dataset.value);
      });
    });
  }
  bindSegmented('repVolumeSelector', (val) => (state.reportVolume = val));
  bindSegmented('qVolumeSelector', (val) => (state.answerVolume = val));

  function bindCollapseToggle(btnId, bodyId) {
    const btn = document.getElementById(btnId);
    const body = document.getElementById(bodyId);
    if (!btn || !body) return;
    btn.addEventListener('click', () => {
      body.classList.toggle('hidden');
    });
  }

  bindCollapseToggle('btnToggleFallbackUni', 'fallbackUniFields');
  bindCollapseToggle('btnToggleExtraTitle', 'extraTitleFields');
  bindCollapseToggle('btnToggleTablesCard', 'tablesCollapseBody');
  bindCollapseToggle('btnToggleShotsCard', 'shotsCollapseBody');
  bindCollapseToggle('btnToggleRepFormat', 'repFormatAndUrlBody');
  bindCollapseToggle('btnToggleQSources', 'qSourcesBody');
  bindCollapseToggle('btnToggleQFormat', 'ticketsFormatMount');

  function updateUniHintBadge() {
    const badge = document.getElementById('uniHintBadge');
    if (!badge) return;
    const hasCustomTitle =
      Boolean(state.repTitleFile) ||
      state.repSourceFiles.some((f) => f.name.toLowerCase().endsWith('.docx')) ||
      Boolean(state.me?.savedTitleFileName);

    if (hasCustomTitle) {
      badge.textContent = 'есть ваш титульник ✓';
      badge.classList.add('is-ready');
    } else {
      badge.textContent = 'нужен без своего титульника';
      badge.classList.remove('is-ready');
    }
  }

  // === GOST TABLE BUILDER ===
  const tableReqsBox = document.getElementById('tableRequestsContainer');
  function updateTablesCountBadge() {
    const badge = document.getElementById('tablesCountBadge');
    if (!badge) return;
    badge.textContent = `${state.repTableReqs.length} шт.`;
    badge.classList.toggle('has-items', state.repTableReqs.length > 0);
  }

  function renderTableRequests() {
    tableReqsBox.innerHTML = '';
    updateTablesCountBadge();
    state.repTableReqs.forEach((item, idx) => {
      const el = document.createElement('div');
      el.className = 'table-req-item';
      const optsHtml = TABLE_CATEGORY_OPTIONS.map(
        (o) =>
          `<option value="${o.value}" ${item.category === o.value ? 'selected' : ''}>${esc(
            o.label
          )}</option>`
      ).join('');
      el.innerHTML = `
        <div class="table-req-head">
          <span>Таблица №${idx + 1}</span>
          <button type="button" class="mini-danger-btn">Удалить</button>
        </div>
        <select class="select tbl-cat-sel" style="margin-bottom:6px; font-size:13px;">${optsHtml}</select>
        <select class="select tbl-place-sel" style="margin-bottom:6px; font-size:12.5px;">
          <option value="auto" ${(item.placement || 'auto') === 'auto' ? 'selected' : ''}>📍 Куда вставить: Автоматически по контексту темы</option>
          <option value="theory" ${item.placement === 'theory' ? 'selected' : ''}>📍 В начало (Теория / Постановка задачи)</option>
          <option value="practice" ${item.placement === 'practice' ? 'selected' : ''}>📍 В середину (Ход работы / Расчёты)</option>
          <option value="testing" ${item.placement === 'testing' ? 'selected' : ''}>📍 После шагов работы (Тесты / Итоги)</option>
        </select>
        <input type="text" class="input" style="font-size:13px;" placeholder="Какую именно часть оформить в виде этой таблицы?" value="${esc(
          item.description
        )}" />
      `;
      el.querySelector('.mini-danger-btn').addEventListener('click', () => {
        state.repTableReqs.splice(idx, 1);
        renderTableRequests();
      });
      el.querySelector('.tbl-cat-sel').addEventListener('change', (ev) => {
        state.repTableReqs[idx].category = ev.target.value;
      });
      el.querySelector('.tbl-place-sel').addEventListener('change', (ev) => {
        state.repTableReqs[idx].placement = ev.target.value;
      });
      el.querySelector('input').addEventListener('input', (ev) => {
        state.repTableReqs[idx].description = ev.target.value;
      });
      tableReqsBox.appendChild(el);
    });
  }

  document.getElementById('btnAddTableReq').addEventListener('click', () => {
    if (state.repTableReqs.length >= 5) {
      showToast('Максимум 5 таблиц за раз');
      return;
    }
    state.repTableReqs.push({ category: 'comparison', description: '' });
    renderTableRequests();
  });

  // Title File upload
  document.getElementById('repTitleFileInput').addEventListener('change', (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    state.repTitleFile = file;
    document.getElementById('repTitleFileLabel').textContent = `✅ Выбран титульник: ${file.name}`;
  });

  document.getElementById('btnClearSavedTitle').addEventListener('click', async () => {
    try {
      await apiFetch('/api/profile/title-file', { method: 'DELETE' });
      if (state.me) state.me.savedTitleFileName = null;
      document.getElementById('savedTitleBanner').classList.add('hidden');
      updateUniHintBadge();
      showToast('Сохранённый титульник удалён');
    } catch (err) {
      showToast(err.message);
    }
  });

  // Screenshots with per-image optional comments
  const repScreenshotsInput = document.getElementById('repScreenshotsInput');
  const screenshotsGrid = document.getElementById('screenshotsGrid');

  function updateShotsCountBadge() {
    const badge = document.getElementById('shotsCountBadge');
    if (!badge) return;
    badge.textContent = `${state.repScreenshots.length} / 10`;
    badge.classList.toggle('has-items', state.repScreenshots.length > 0);
  }

  function renderScreenshots() {
    screenshotsGrid.innerHTML = '';
    updateShotsCountBadge();
    state.repScreenshots.forEach((entry, idx) => {
      const url = URL.createObjectURL(entry.file);
      const row = document.createElement('div');
      row.className = 'shot-row-card';
      row.innerHTML = `
        <img src="${url}" alt="img_${idx + 1}" />
        <div class="shot-row-body">
          <span>img_${idx + 1}.jpg (Рисунок ${idx + 1})</span>
          <input type="text" class="shot-comment-input" placeholder="Кратко что на скрине (необязательно)" value="${esc(
            entry.comment
          )}" />
        </div>
        <button type="button" class="mini-danger-btn">✕</button>
      `;
      row.querySelector('.shot-comment-input').addEventListener('input', (ev) => {
        state.repScreenshots[idx].comment = ev.target.value;
      });
      row.querySelector('.mini-danger-btn').addEventListener('click', () => {
        state.repScreenshots.splice(idx, 1);
        renderScreenshots();
      });
      screenshotsGrid.appendChild(row);
    });
  }

  repScreenshotsInput.addEventListener('change', (e) => {
    for (const f of Array.from(e.target.files || [])) {
      if (state.repScreenshots.length < 10) {
        state.repScreenshots.push({ file: f, comment: '' });
      }
    }
    renderScreenshots();
    e.target.value = '';
  });

  function bindSourceFilesPicker(inputId, listId, stateKey) {
    const inputEl = document.getElementById(inputId);
    const listEl = document.getElementById(listId);

    const render = () => {
      listEl.innerHTML = '';
      if (stateKey === 'repSourceFiles') updateUniHintBadge();
      state[stateKey].forEach((f, idx) => {
        const chip = document.createElement('div');
        chip.className = 'attached-chip';
        chip.innerHTML = `
          <span>📄 ${esc(f.name)}</span>
          <button type="button" class="mini-danger-btn">✕</button>
        `;
        chip.querySelector('button').addEventListener('click', () => {
          state[stateKey].splice(idx, 1);
          render();
        });
        listEl.appendChild(chip);
      });
    };

    inputEl.addEventListener('change', (e) => {
      for (const f of Array.from(e.target.files || [])) {
        if (state[stateKey].length >= 2) {
          showToast('Максимум 2 файла-источника');
          break;
        }
        state[stateKey].push(f);
      }
      render();
      e.target.value = '';
    });
  }

  bindSourceFilesPicker('repSourcesInput', 'repSourcesList', 'repSourceFiles');
  bindSourceFilesPicker('qSourcesInput', 'qSourcesList', 'qSourceFiles');

  // Sample Report (KNITU-KAI Lab #5 with GOST table!)
  document.getElementById('btnSampleReport').addEventListener('click', () => {
    document.getElementById('repTopic').value = 'Работа с файлами';
    document.getElementById('repStudentName').value = 'Хаметов Н.Ф.';
    document.getElementById('repStudentGroup').value = '4333';
    document.getElementById('repSubject').value = 'Системное программирование';
    document.getElementById('repWorkType').value = 'Лабораторная работа № 5';
    document.getElementById('repTeacherName').value = 'Григорьева В.В.';
    document.getElementById('repUniversity').value =
      '«Казанский национальный исследовательский технический университет им. А.Н. Туполева-КАИ» (КНИТУ-КАИ)\nКолледж информационных технологий «КИТ»';
    document.getElementById('repCity').value = 'Казань';
    document.getElementById('repTaskText').value = [
      '№1 Создать целочисленный массив из 10 элементов. Вывести массив в файл. Найти сумму всех элементов массива и вывести результат в файл.',
      '№2 Описать структуру Book (Фамилия автора, название книги, издательство, год издания). Реализовать запись/чтение бинарного файла, редактирование записи по номеру и подсчёт книг указанного автора.',
    ].join('\n');
    state.repTableReqs = [
      {
        category: 'test_results',
        description: 'Результаты тестирования файлового ввода-вывода и операций со структурой Book',
      },
    ];
    renderTableRequests();
    document.getElementById('extraTitleFields')?.classList.remove('hidden');
    document.getElementById('tablesCollapseBody')?.classList.remove('hidden');
    showToast('Подставлен пример отчёта с таблицей ГОСТ');
  });

  // Sample Questions
  const qQuestionsText = document.getElementById('qQuestionsText');
  function updateQuestionsCounter() {
    const count = qQuestionsText.value
      .split('\n')
      .map((l) => l.trim())
      .filter((l) => l.length >= 4 && !/^билет\s*№?\s*\d+$/i.test(l)).length;
    document.getElementById('questionsCounter').textContent = `${count} вопр.`;
  }
  qQuestionsText.addEventListener('input', updateQuestionsCounter);

  document.getElementById('btnSampleQuestions').addEventListener('click', () => {
    document.getElementById('qSubject').value = 'Обеспечение качества и тестирование ПО';
    qQuestionsText.value = [
      "10. Что означает статус Deferred (Won't Fix)? Кто обычно принимает такое решение?",
      '18. Как в xUnit проверить, что метод выбрасывает ожидаемое исключение?',
      '27. Почему юнит-тест, обращающийся к реальной БД, плох? В чем разница между юнит- и интеграционным тестом?',
      '35. Чем Stub отличается от Mock?',
      '59. Три принципа POM:',
      '74. Что такое регрессия?',
    ].join('\n');
    updateQuestionsCounter();
    showToast('Подставлен пример вопросов QA');
  });

  document.getElementById('qExtractFileInput').addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true, 'Извлекаем вопросы...', 'Читаем файл или снимок');
    try {
      const fd = new FormData();
      fd.append('file', file);
      const res = await apiFetch('/api/extract-questions', { method: 'POST', body: fd });
      if (res.text) {
        qQuestionsText.value = qQuestionsText.value.trim()
          ? `${qQuestionsText.value.trim()}\n${res.text}`
          : res.text;
        updateQuestionsCounter();
        showToast(`Добавлено строк: ${res.count}`);
      }
    } catch (err) {
      showToast(err.message);
    } finally {
      setLoading(false);
      e.target.value = '';
    }
  });

  // === READY ORDER & REVISION EDITOR MODAL ===
  function renderRevisionPanelForOrder(order) {
    const revPanel = document.getElementById('revisionPanel');
    if (!order.canRevise) {
      revPanel.classList.add('hidden');
      return;
    }
    revPanel.classList.remove('hidden');

    // Populate editable sections dropdown
    const sel = document.getElementById('revTargetBlock');
    sel.innerHTML = '<option value="all">Весь отчёт целиком / Добавить новый раздел</option>';
    (order.editableBlocks || []).forEach((b) => {
      const opt = document.createElement('option');
      opt.value = b.id;
      opt.textContent = b.title;
      sel.appendChild(opt);
    });

    // Update revision quota pill & buttons
    const q = order.revisionQuota || {};
    const badge = document.getElementById('revQuotaBadge');
    const warn = document.getElementById('revLimitNotice');
    const btnApply = document.getElementById('btnApplyRevision');
    const btnBuy1Star = document.getElementById('btnBuy1StarRevision');

    const periodHint = q.isFirstHour ? '1-й час: лимит 5/ч' : 'лимит 2/ч';
    if (q.method === 'admin') {
      badge.textContent = `⚡ Админ (${q.remainingFree}/${q.maxFreePerHour})`;
    } else if (q.remainingFree > 0) {
      badge.textContent = `Беспл.: ${q.remainingFree}/${q.maxFreePerHour} (${periodHint})`;
    } else if (q.paidCredits > 0) {
      badge.textContent = `Оплачено правок: ${q.paidCredits}`;
    } else {
      badge.textContent = `0/${q.maxFreePerHour} в этом часе`;
    }

    if (q.allowed === false) {
      warn.textContent = `Бесплатные правки в этом часе исчерпаны (${q.usedFreeInWindow}/${q.maxFreePerHour}). Следующая бесплатная правка через ${q.minutesUntilNextFree} мин. — или внесите правку прямо сейчас за 1 ⭐️!`;
      warn.classList.remove('hidden');
      btnApply.classList.add('hidden');
      btnBuy1Star.classList.remove('hidden');
    } else {
      warn.classList.add('hidden');
      btnApply.classList.remove('hidden');
      btnBuy1Star.classList.add('hidden');
    }
  }

  let selectedFeedbackRating = '';

  function renderFeedbackPanelForOrder(order) {
    const panel = document.getElementById('orderFeedbackPanel');
    if (!panel) return;
    selectedFeedbackRating = order.feedbackRating || '';
    document.getElementById('feedbackCommentInput').value = order.feedbackComment || '';
    document.querySelectorAll('.fb-rate-btn').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.rate === selectedFeedbackRating);
    });
    const savedBadge = document.getElementById('feedbackSavedBadge');
    savedBadge.classList.toggle('hidden', !order.feedbackRating && !order.feedbackComment);
  }

  document.querySelectorAll('.fb-rate-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      selectedFeedbackRating =
        selectedFeedbackRating === btn.dataset.rate ? '' : btn.dataset.rate;
      document.querySelectorAll('.fb-rate-btn').forEach((b) => {
        b.classList.toggle('active', b.dataset.rate === selectedFeedbackRating);
      });
    });
  });

  document.getElementById('btnSendFeedback').addEventListener('click', async () => {
    if (!state.activeOrder) return;
    const comment = document.getElementById('feedbackCommentInput').value.trim();
    if (!selectedFeedbackRating && !comment) {
      showToast('Выберите оценку или напишите комментарий');
      return;
    }
    try {
      await apiFetch(`/api/orders/${state.activeOrder.id}/feedback`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ rating: selectedFeedbackRating, comment }),
      });
      state.activeOrder.feedbackRating = selectedFeedbackRating;
      state.activeOrder.feedbackComment = comment;
      document.getElementById('feedbackSavedBadge').classList.remove('hidden');
      showToast('✅ Спасибо! Комментарий отправлен');
    } catch (err) {
      showToast(err.message);
    }
  });

  function openReadyOrderModal(order) {
    state.activeOrder = order;
    const revTag = order.revisionCount > 0 ? ` (ред. №${order.revisionCount})` : '';
    document.getElementById('modalTitle').textContent = `✅ ${order.title}${revTag}`;
    document.getElementById('linkDownloadFull').href = order.fullDownloadUrl;

    const box = document.getElementById('modalPreviewContent');
    if (order.kind === 'report') {
      const s = order.previewSummary || {};
      box.innerHTML = `
        <div class="preview-topic-line"><b>Тема:</b> ${esc(s.topic || order.title)}</div>
        ${
          order.customTitleUsed
            ? `<div style="color:#34d399; font-size:12.5px; margin-bottom:4px;">🏛 Титульник: ${esc(
                order.customTitleUsed
              )}</div>`
            : ''
        }
        <div class="preview-stats-chips">
          <div class="preview-chip"><span>📑 Блоков ГОСТ</span><b>${s.blocksCount || 0}</b></div>
          <div class="preview-chip"><span>📊 Таблиц</span><b>${s.tablesCount || 0}</b></div>
          <div class="preview-chip"><span>🖼️ Рисунков</span><b>${s.imagesCount || 0}</b></div>
          <div class="preview-chip"><span>💻 Листингов</span><b>${s.codeCount || 0}</b></div>
        </div>
      `;
    } else if (Array.isArray(order.previewBlocks) && order.previewBlocks.length) {
      box.innerHTML =
        `<div style="margin-bottom:6px; color:#34d399; font-weight:600;">Ответов: ${order.totalQuestions} (блоков: ${order.blocksCount})</div>` +
        order.previewBlocks
          .map(
            (b) =>
              `<div style="margin-bottom:6px;">${
                b.blockTitle ? `<b style="color:#fbbf24;">${esc(b.blockTitle)}</b><br/>` : ''
              }${(b.items || [])
                .map((it) => `${esc(it.label)} ${esc(it.question)}`)
                .join('<br/>')}</div>`
          )
          .join('');
    } else {
      box.innerHTML = `<div>Документ Microsoft Word (.docx) готов к скачиванию.</div>`;
    }

    renderFeedbackPanelForOrder(order);
    renderRevisionPanelForOrder(order);
    document.getElementById('resultModal').classList.remove('hidden');
    loadProfile();
  }

  document.getElementById('btnCloseModal').addEventListener('click', () => {
    document.getElementById('resultModal').classList.add('hidden');
  });

  // Quick revision chips & table toggle inside Revision Panel
  document.querySelectorAll('[data-rev-preset]').forEach((chip) => {
    chip.addEventListener('click', () => {
      document.getElementById('revInstruction').value = chip.getAttribute('data-rev-preset');
    });
  });

  const revAddTableToggle = document.getElementById('revAddTableToggle');
  revAddTableToggle.addEventListener('change', () => {
    document.getElementById('revTableFields').classList.toggle('hidden', !revAddTableToggle.checked);
  });

  // Apply Report Revision
  async function submitReportRevision() {
    if (!state.activeOrder) return;
    const instruction = document.getElementById('revInstruction').value.trim();
    const targetBlockId = document.getElementById('revTargetBlock').value;
    const wantTable = revAddTableToggle.checked;
    const tableRequest = wantTable
      ? {
          category: document.getElementById('revTableCategory').value,
          description: document.getElementById('revTableDesc').value.trim(),
        }
      : null;

    if (!instruction && !(tableRequest && tableRequest.description)) {
      showToast('Напишите, что именно изменить в отчёте');
      return;
    }

    setLoading(true, 'Вносим правку в отчёт...', 'Обновляем JSON-раздел и пересобираем Word...');
    try {
      const startJob = await apiFetch(`/api/orders/${state.activeOrder.id}/revise?async=1`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          targetBlockId,
          instruction,
          tableRequest,
        }),
      });

      const finalRes = startJob.jobId
        ? await waitForAsyncJob(startJob.jobId, 'Вносим правку в отчёт...')
        : startJob;

      document.getElementById('revInstruction').value = '';
      revAddTableToggle.checked = false;
      document.getElementById('revTableFields').classList.add('hidden');

      openReadyOrderModal(finalRes.order);
      showToast(finalRes.changeSummary || '✅ Правка внесена, Word обновлён!');
    } catch (err) {
      if (err.code === 'REVISION_LIMIT' && err.payload?.revisionQuota) {
        state.activeOrder.revisionQuota = err.payload.revisionQuota;
        renderRevisionPanelForOrder(state.activeOrder);
      }
      showToast(err.message);
    } finally {
      setLoading(false);
    }
  }

  document.getElementById('btnApplyRevision').addEventListener('click', submitReportRevision);

  // Buy 1 Star extra revision when hourly free limit is exhausted
  document.getElementById('btnBuy1StarRevision').addEventListener('click', async () => {
    await buyPlan('revision', async () => {
      // Refresh order detail and auto-apply pending revision if typed!
      if (state.activeOrder) {
        const det = await apiFetch(`/api/orders/${state.activeOrder.id}/detail`);
        state.activeOrder = det.order;
        renderRevisionPanelForOrder(det.order);
        if (document.getElementById('revInstruction').value.trim()) {
          await submitReportRevision();
        }
      }
    });
  });

  // Submit Report Generation (Async Pipeline!)
  document.getElementById('btnGenerateReport').addEventListener('click', async () => {
    const topic = document.getElementById('repTopic').value.trim();
    const studentName = document.getElementById('repStudentName').value.trim();
    const studentGroup = document.getElementById('repStudentGroup').value.trim();
    const subject = document.getElementById('repSubject').value.trim();
    const workType = document.getElementById('repWorkType').value.trim();
    const teacherName = document.getElementById('repTeacherName').value.trim();
    const university = document.getElementById('repUniversity').value.trim();
    const city = document.getElementById('repCity').value.trim();
    const year = document.getElementById('repYear').value.trim();
    const taskText = document.getElementById('repTaskText').value.trim();
    const sourceUrl = document.getElementById('repSourceUrl').value.trim();

    const hasDocxInUploads =
      Boolean(state.repTitleFile) ||
      state.repSourceFiles.some((f) => f.name.toLowerCase().endsWith('.docx'));
    const hasSavedCustomTitle = Boolean(state.me?.savedTitleFileName);
    const hasAnyCustomTitle = hasDocxInUploads || hasSavedCustomTitle;

    if (!topic) {
      showToast('Обязательно укажите тему работы');
      return;
    }
    if (!studentGroup && !(hasSavedCustomTitle && state.me?.savedTitleMeta?.detectedGroup)) {
      if (!hasDocxInUploads) {
        showToast('Обязательно укажите вашу группу');
        return;
      }
    }
    if (!hasAnyCustomTitle && !studentName) {
      showToast('Обязательно укажите ФИО студента');
      return;
    }
    if (!hasAnyCustomTitle && !university) {
      showToast('Укажите ВУЗ/колледж (так как не прикреплён файл со своим титульником)');
      return;
    }

    setLoading(true, 'Генерируем отчёт по ГОСТу...', 'Отправляем задачу в очередь...');

    try {
      const titleData = {
        topic,
        studentName,
        studentGroup,
        subject,
        workType,
        teacherName,
        university,
        city,
        year,
      };
      const formatOptions = readFormatForm('reportFormatMount', true);

      const fd = new FormData();
      fd.append('titleData', JSON.stringify(titleData));
      fd.append('formatOptions', JSON.stringify(formatOptions));
      fd.append('tableRequests', JSON.stringify(state.repTableReqs));
      fd.append(
        'screenshotComments',
        JSON.stringify(state.repScreenshots.map((s) => s.comment || ''))
      );
      fd.append('taskText', taskText);
      fd.append('reportVolume', state.reportVolume);
      fd.append('includeCodeMode', state.includeCodeMode);
      fd.append('sourceUrl', sourceUrl);

      if (state.repTitleFile) fd.append('titleFile', state.repTitleFile);
      state.repScreenshots.forEach((s) => fd.append('screenshots', s.file));
      state.repSourceFiles.forEach((f) => fd.append('sourceFiles', f));

      const startJob = await apiFetch('/api/generate/report?async=1', {
        method: 'POST',
        body: fd,
      });

      const finalRes = startJob.jobId
        ? await waitForAsyncJob(startJob.jobId, 'Генерируем отчёт по ГОСТу...')
        : startJob;

      state.repTitleFile = null;
      document.getElementById('repTitleFileLabel').textContent =
        '📎 Загрузить другой титульник (.docx или фото)';

      openReadyOrderModal(finalRes.order);
    } catch (err) {
      if (err.code === 'NO_QUOTA') {
        document.getElementById('paywallModal').classList.remove('hidden');
      } else {
        showToast(err.message);
      }
    } finally {
      setLoading(false);
    }
  });

  // Submit Questions Generation (Async Pipeline!)
  document.getElementById('btnGenerateQuestions').addEventListener('click', async () => {
    const subject = document.getElementById('qSubject').value.trim();
    const questionsText = qQuestionsText.value.trim();
    const sourceUrl = document.getElementById('qSourceUrl').value.trim();

    if (!questionsText) {
      showToast('Вставьте список вопросов или загрузите файл');
      return;
    }

    setLoading(true, 'Готовим ответы на вопросы...', 'Запускаем генерацию...');

    try {
      const formatOptions = readFormatForm('ticketsFormatMount', false);
      const fd = new FormData();
      fd.append('subject', subject);
      fd.append('questionsText', questionsText);
      fd.append('answerVolume', state.answerVolume);
      fd.append('sourceUrl', sourceUrl);
      fd.append('formatOptions', JSON.stringify(formatOptions));
      state.qSourceFiles.forEach((f) => fd.append('sourceFiles', f));

      const startJob = await apiFetch('/api/generate/tickets?async=1', {
        method: 'POST',
        body: fd,
      });

      const finalRes = startJob.jobId
        ? await waitForAsyncJob(startJob.jobId, 'Готовим ответы на вопросы...')
        : startJob;

      openReadyOrderModal(finalRes.order);
    } catch (err) {
      if (err.code === 'NO_QUOTA') {
        document.getElementById('paywallModal').classList.remove('hidden');
      } else {
        showToast(err.message);
      }
    } finally {
      setLoading(false);
    }
  });

  document.getElementById('btnClosePaywall').addEventListener('click', () => {
    document.getElementById('paywallModal').classList.add('hidden');
  });

  document.getElementById('btnSendToChat').addEventListener('click', async () => {
    if (!state.activeOrder) return;
    try {
      const res = await apiFetch(`/api/orders/${state.activeOrder.id}/send-to-chat`, {
        method: 'POST',
      });
      showToast(
        res.sent ? '✅ Документ отправлен в чат с ботом!' : 'Скачайте файл по зелёной кнопке выше'
      );
    } catch (err) {
      showToast(err.message);
    }
  });

  async function buyPlan(plan, onSuccessCallback = null) {
    try {
      const res = await apiFetch('/api/billing/buy', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ plan }),
      });

      if (res.unlocked) {
        document.getElementById('paywallModal').classList.add('hidden');
        showToast(
          plan === 'subscription'
            ? '🌟 Подписка активирована!'
            : plan === 'revision'
            ? '✏️ +1 правка начислена!'
            : '⚡ +1 запрос начислен!'
        );
        await loadProfile();
        if (onSuccessCallback) await onSuccessCallback();
        return;
      }

      if (res.invoiceUrl) {
        if (tg?.openInvoice) {
          tg.openInvoice(res.invoiceUrl, async (status) => {
            if (status === 'paid') {
              document.getElementById('paywallModal').classList.add('hidden');
              showToast('🎉 Оплата прошла успешно!');
              await new Promise((r) => setTimeout(r, 900));
              await loadProfile();
              if (onSuccessCallback) await onSuccessCallback();
            }
          });
        } else {
          window.open(res.invoiceUrl, '_blank');
        }
      }
    } catch (err) {
      showToast(err.message);
    }
  }

  document.getElementById('btnBuySubTab').addEventListener('click', () => buyPlan('subscription'));
  document.getElementById('btnBuySingleTab').addEventListener('click', () => buyPlan('single'));
  document
    .getElementById('btnBuySubModal')
    .addEventListener('click', () => buyPlan('subscription'));
  document.getElementById('btnBuySingleModal').addEventListener('click', () => buyPlan('single'));

  function shareReferral() {
    const link = state.me?.referralLink || 'https://t.me';
    const text =
      'Бот «СтудГОСТ» за минуту делает готовые отчёты и лабы в Word со своим титульником ВУЗа, таблицами по ГОСТ и бесплатными правками! Первые 2 работы бесплатно 🔥';
    const shareUrl = `https://t.me/share/url?url=${encodeURIComponent(
      link
    )}&text=${encodeURIComponent(text)}`;
    if (tg?.openTelegramLink) tg.openTelegramLink(shareUrl);
    else window.open(shareUrl, '_blank');
  }

  document.getElementById('btnShareReferral').addEventListener('click', shareReferral);
  document.getElementById('btnReferModal').addEventListener('click', () => {
    document.getElementById('paywallModal').classList.add('hidden');
    shareReferral();
  });

  document.getElementById('btnCopyReferral').addEventListener('click', async () => {
    const link = state.me?.referralLink || '';
    try {
      await navigator.clipboard.writeText(link);
      showToast('Реферальная ссылка скопирована!');
    } catch {
      showToast(link);
    }
  });

  function openSupportChat() {
    const url = state.me?.supportContact?.url || 'https://t.me/ChopixQQ';
    if (tg?.openTelegramLink) tg.openTelegramLink(url);
    else window.open(url, '_blank');
  }
  document.getElementById('btnOpenSupportTab')?.addEventListener('click', openSupportChat);
  document.getElementById('btnOpenSupportFooter')?.addEventListener('click', openSupportChat);

  function formatOrderDate(raw) {
    if (!raw) return '';
    const d = new Date(raw.includes('T') ? raw : `${raw.replace(' ', 'T')}Z`);
    if (Number.isNaN(d.getTime())) return '';
    return d.toLocaleString('ru-RU', {
      day: '2-digit',
      month: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
    });
  }

  function renderOrders(orders = []) {
    const box = document.getElementById('ordersList');
    if (!orders.length) {
      box.innerHTML = '<p class="empty-state">У вас пока нет созданных документов.</p>';
      return;
    }
    box.innerHTML = '';
    orders.forEach((o) => {
      const row = document.createElement('div');
      row.className = 'order-row';
      const revInfo = o.revisionCount > 0 ? ` · правок: ${o.revisionCount}` : '';
      const icon = o.kind === 'report' ? '📄' : o.kind === 'tasks' ? '🧮' : '📝';
      const typeLabel =
        o.kind === 'report'
          ? `Отчёт Word (.docx)${revInfo}`
          : o.kind === 'tasks'
          ? 'Решение задач (.html)'
          : 'Билеты Word (.docx)';
      const dateStr = formatOrderDate(o.createdAt);

      row.innerHTML = `
        <div class="order-top">
          <div class="order-meta">
            <h4>${icon} ${esc(o.title)}</h4>
            <div class="order-sub-pills">
              <span class="order-type-pill">${typeLabel}</span>
              ${dateStr ? `<span class="order-date-lbl">${esc(dateStr)}</span>` : ''}
            </div>
          </div>
        </div>
        <div class="order-btns">
          ${
            o.canRevise
              ? `<button type="button" class="chip-btn btn-open-rev">✏️ Правка</button>`
              : ''
          }
          ${
            o.kind === 'tasks'
              ? `<a href="${o.fullDownloadUrl}&fmt=md" target="_blank" class="chip-btn" style="text-decoration:none;">.md</a>`
              : ''
          }
          <a href="${o.fullDownloadUrl}" target="_blank" class="chip-btn chip-accent" style="text-decoration:none;">${
            o.kind === 'tasks' ? '📱 Открыть' : '📥 Скачать'
          }</a>
        </div>
      `;
      const revBtn = row.querySelector('.btn-open-rev');
      if (revBtn) {
        revBtn.addEventListener('click', async () => {
          try {
            const det = await apiFetch(`/api/orders/${o.id}/detail`);
            openReadyOrderModal(det.order);
          } catch (err) {
            showToast(err.message);
          }
        });
      }
      box.appendChild(row);
    });
  }

  function populateSavedTitleFields(saved = {}) {
    if (!saved || typeof saved !== 'object') return;
    const map = {
      studentName: 'repStudentName',
      studentGroup: 'repStudentGroup',
      subject: 'repSubject',
      teacherName: 'repTeacherName',
      university: 'repUniversity',
      city: 'repCity',
      year: 'repYear',
    };
    for (const [k, elId] of Object.entries(map)) {
      if (saved[k]) document.getElementById(elId).value = saved[k];
    }
  }

  async function loadProfile() {
    try {
      const data = await apiFetch('/api/me');
      state.me = data;

      const u = data.user;
      const p = data.pricing;

      let badgeStr = `${u.freeCredits} запр.`;
      if (u.hasSubscription) badgeStr = '🌟 PRO';
      else if (u.isAdmin) badgeStr = `⚡ Админ (${u.freeCredits})`;

      document.getElementById('quotaBadgeText').textContent = badgeStr;
      document.getElementById('profileStatusBadge').textContent = u.hasSubscription
        ? `🌟 Подписка до ${new Date(u.subscriptionUntil).toLocaleDateString('ru-RU')}`
        : `Доступно запросов: ${u.freeCredits}`;

      document.getElementById('freeDocsLabel').textContent = u.hasSubscription
        ? 'Безлимит'
        : u.freeCredits;
      document.getElementById('refCountLabel').textContent = u.referralCount;

      document.querySelectorAll('.sub-price-lbl').forEach((el) => {
        el.textContent = p.subscriptionStars;
      });
      document.querySelectorAll('.single-price-lbl').forEach((el) => {
        el.textContent = p.singleRequestStars;
      });
      document.querySelectorAll('.ref-bonus-lbl').forEach((el) => {
        el.textContent = p.referralBonusRequests;
      });

      if (data.supportContact?.username) {
        document.querySelectorAll('.support-handle-lbl').forEach((el) => {
          el.textContent = data.supportContact.username;
        });
      }

      if (data.savedTitleFileName) {
        document.getElementById('savedTitleNameLabel').textContent = data.savedTitleFileName;
        document.getElementById('savedTitleBanner').classList.remove('hidden');
      } else {
        document.getElementById('savedTitleBanner').classList.add('hidden');
      }
      updateUniHintBadge();

      if (!loadProfile._loadedFields && data.savedTitle) {
        populateSavedTitleFields(data.savedTitle);
        loadProfile._loadedFields = true;
      }

      renderOrders(data.orders);

      // Show quick-revise banner for the latest report right on Tab 1
      const latestReport = (data.orders || []).find((o) => o.canRevise);
      const banner = document.getElementById('latestReportBanner');
      if (latestReport && banner) {
        document.getElementById('latestReportTitle').textContent = latestReport.title;
        banner.classList.remove('hidden');
        document.getElementById('btnQuickReviseLatest').onclick = async () => {
          try {
            const det = await apiFetch(`/api/orders/${latestReport.id}/detail`);
            openReadyOrderModal(det.order);
          } catch (err) {
            showToast(err.message);
          }
        };
      } else if (banner) {
        banner.classList.add('hidden');
      }
    } catch (err) {
      console.error('Load profile error:', err);
    }
  }

  // === CATEGORY TOGGLE: Tickets (Word) vs Task solving (Markdown/HTML) ===
  state.taskDetail = 'medium';
  state.taskPhotos = [];
  bindSegmented('qCategorySelector', (val) => {
    document.getElementById('tasksPanel').classList.toggle('hidden', val !== 'tasks');
    document.getElementById('ticketsPanel').classList.toggle('hidden', val === 'tasks');
  });
  bindSegmented('tDetailSelector', (val) => (state.taskDetail = val));

  document.getElementById('tPhotosInput').addEventListener('change', (e) => {
    state.taskPhotos = Array.from(e.target.files || []).slice(0, 6);
    document.getElementById('tPhotosLabel').textContent = state.taskPhotos.length
      ? `✅ Фото: ${state.taskPhotos.length} шт.`
      : '📷 Прикрепить фото задач (до 6)';
  });

  document.getElementById('btnSampleTasks').addEventListener('click', () => {
    document.getElementById('tSubject').value = 'Физика';
    document.getElementById('tTasksText').value = [
      '1. Тело массой 2 кг движется со скоростью 3 м/с. Найти кинетическую энергию.',
      '2. Какое количество теплоты нужно, чтобы нагреть 500 г воды от 20 °C до 100 °C?',
      '3. Сопротивление проводника 10 Ом, напряжение 220 В. Найти силу тока и мощность.',
    ].join('\n');
  });

  document.getElementById('btnSolveTasks').addEventListener('click', async () => {
    const subject = document.getElementById('tSubject').value.trim();
    const tasksText = document.getElementById('tTasksText').value.trim();
    if (!tasksText && state.taskPhotos.length === 0) {
      showToast('Вставьте условие задач или прикрепите фото');
      return;
    }
    setLoading(true, 'Решаем задачи...', 'Запуск...');
    try {
      const fd = new FormData();
      fd.append('subject', subject);
      fd.append('tasksText', tasksText);
      fd.append('detail', state.taskDetail);
      state.taskPhotos.forEach((f) => fd.append('taskPhotos', f));

      const start = await apiFetch('/api/generate/tasks?async=1', { method: 'POST', body: fd });
      const res = start.jobId ? await waitForAsyncJob(start.jobId, 'Решаем задачи...') : start;

      const card = document.getElementById('tasksResultCard');
      const body = document.getElementById('tasksResultBody');
      body.innerHTML = res.order.bodyHtml;
      document.getElementById('tHtmlLink').href = res.order.htmlUrl;
      document.getElementById('tMdLink').href = res.order.mdUrl;
      card.classList.remove('hidden');
      if (window.renderMathInElement) {
        window.renderMathInElement(body, {
          delimiters: [
            { left: '$$', right: '$$', display: true },
            { left: '$', right: '$', display: false },
          ],
          throwOnError: false,
        });
      }
      card.scrollIntoView({ behavior: 'smooth' });
      loadProfile();
      showToast('✅ Решение также отправлено в чат с ботом');
    } catch (err) {
      if (err.code === 'NO_QUOTA') {
        document.getElementById('paywallModal').classList.remove('hidden');
      } else {
        showToast(err.message);
      }
    } finally {
      setLoading(false);
    }
  });

  mountFormatForms();
  loadProfile().then(async () => {
    const params = new URLSearchParams(window.location.search);
    const tabParam = params.get('tab');
    const reviseId = params.get('revise');
    if (tabParam && ['report', 'tickets', 'history', 'profile'].includes(tabParam)) {
      switchTab(tabParam);
    }
    if (reviseId) {
      switchTab('history');
      try {
        const det = await apiFetch(`/api/orders/${reviseId}/detail`);
        openReadyOrderModal(det.order);
      } catch (err) {
        showToast(err.message);
      }
    }
  });
})();
