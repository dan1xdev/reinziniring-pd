'use strict';
const $ = id => document.getElementById(id);
let files = [], config = null, busy = false, currentJob = null, timer = null, registryTimer = null, licensesTimer = null;
const sheets = new Map();
let manualPending = 0;
let schoolIdentity = false;
let knownCards = [];
function showError(message) { $('error').textContent = message; $('error').hidden = !message; }
function setBusy(value) { busy = value; $('controls').disabled = value; updateButton(); }
function updateButton() {
  $('start').disabled = busy || !files.length || !config;
  $('check-dadata').disabled = busy || !files.length || !config;
  $('pending-dadata').disabled = busy;
  $('manual-file').disabled = busy || !currentJob || !manualPending;
}
function updateConnection() {
  $('connection').textContent = $('token').value.trim() ? 'Ключ для каскада введён'
    : config?.token_saved ? 'Ключ сохранён в системе'
    : config?.token_configured ? 'Ключ для каскада задан на сервере' : 'Без ключа: только локальные источники';
}
$('token').addEventListener('input', updateConnection);
async function addFiles(incoming) {
  if (busy) return;
  showError('');
  const next = [...files];
  for (const file of incoming) {
    if (!file.name.toLowerCase().endsWith('.xlsx') || file.name.startsWith('~$')) return showError('Выберите книгу Excel в формате .xlsx.');
    if (!next.some(x => x.name === file.name && x.size === file.size && x.lastModified === file.lastModified)) next.push(file);
  }
  if (next.length > 10 || next.reduce((n, file) => n + file.size, 0) > 100 * 1024 * 1024) return showError('Можно загрузить до 10 файлов общим размером не больше 100 МБ.');
  files = next; renderFiles();
  if (!config) return;
  setBusy(true);
  try {
    const pending = files.filter(file => !sheets.has(file));
    if (pending.length) {
      const info = await request('/api/sheets', {method:'POST', headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf}, body:JSON.stringify({files:await Promise.all(pending.map(encodeFile))})});
      for (const [index, file] of pending.entries()) {
        const entry = info[index];
        if (entry) sheets.set(file, {...entry, selected:''});
      }
    }
    renderFiles();
  } catch (error) { showError(error.message); }
  finally { setBusy(false); }
}
function renderFiles() {
  $('file-list').replaceChildren();
  files.forEach((file, index) => {
    const li = document.createElement('li'), name = document.createElement('span'), size = document.createElement('small'), remove = document.createElement('button');
    name.textContent = file.name; size.textContent = Math.max(1, Math.round(file.size / 1024)) + ' КБ';
    remove.type = 'button'; remove.className = 'remove'; remove.textContent = '×'; remove.setAttribute('aria-label', 'Убрать ' + file.name);
    remove.onclick = () => { sheets.delete(file); files.splice(index, 1); renderFiles(); };
    li.append(name, size, remove);
    const info = sheets.get(file);
    if (info) {
      const label = document.createElement('label'), select = document.createElement('select');
      label.textContent = 'Рабочий лист'; select.setAttribute('aria-label', 'Рабочий лист: ' + file.name);
      for (const title of ['', ...info.sheets]) {
        const option = document.createElement('option'); option.value = title; option.textContent = title || 'Определить автоматически'; select.append(option);
      }
      select.value = info.selected; select.onchange = () => { info.selected = select.value; };
      label.append(select); li.append(label);
    }
    $('file-list').append(li);
  });
  updateButton();
}
$('files').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
$('drop').onkeydown = e => { if (!busy && ['Enter', ' '].includes(e.key)) { e.preventDefault(); $('files').click(); } };
['dragenter', 'dragover'].forEach(event => $('drop').addEventListener(event, e => { e.preventDefault(); if (!busy) $('drop').classList.add('drag'); }));
['dragleave', 'drop'].forEach(event => $('drop').addEventListener(event, e => { e.preventDefault(); $('drop').classList.remove('drag'); }));
$('drop').addEventListener('drop', e => addFiles(e.dataTransfer.files));
async function request(path, options) {
  const response = await fetch(path, options);
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || 'Не удалось выполнить запрос.');
  return data;
}
function encodeFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve({name: file.name, data: reader.result.split(',')[1]});
    reader.onerror = () => reject(new Error('Не удалось прочитать ' + file.name));
    reader.readAsDataURL(file);
  });
}
$('form').onsubmit = async e => {
  e.preventDefault();
  if (busy || !files.length || !config) return;
  const mode = e.submitter?.id === 'check-dadata' ? 'dadata' : 'registry';
  if (mode === 'dadata' && !config.token_configured && !$('token').value.trim()) {
    $('settings').open = true; $('token').focus(); return showError('Введите API-ключ DaData в настройках подключения.');
  }
  showError(''); setBusy(true); currentJob = null; $('cancel').hidden = true;
  $('result').hidden = true; $('progress-card').hidden = false;
  $('phase').textContent = 'Загружаем файлы'; $('progress').value = 0; $('percentage').textContent = '0%'; $('progress-note').textContent = 'Подготавливаем таблицы…';
  try {
    const encoded = await Promise.all(files.map(encodeFile));
    const selected = files.map(file => sheets.get(file)?.selected || '');
    const payload = {files:encoded, sheets:selected, mode};
    if (mode === 'dadata') {
      payload.token = $('token').value;
      payload.save_token = $('save-token').checked;
    }
    const job = await request('/api/jobs', {method:'POST', headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf}, body:JSON.stringify(payload)});
    if (mode === 'dadata' && payload.token.trim()) {
      config.token_configured = true; config.token_saved ||= payload.save_token;
      $('token').value = '';
    }
    updateConnection(); updateTokenNote(); currentJob = job.id; sessionStorage.setItem('schools-job', currentJob); poll();
  } catch (error) { showError(error.message); $('progress-card').hidden = true; $('cancel').hidden = true; setBusy(false); }
};
async function cancelJob() {
  if (!currentJob || !busy) return;
  $('cancel').disabled = true;
  try {
    await request('/api/jobs/' + currentJob + '/cancel', {method:'POST', headers:{'X-CSRF-Token':config.csrf}});
    poll();
  } catch (error) { showError('Не удалось отменить обработку: ' + error.message); $('cancel').disabled = false; }
}
$('cancel').onclick = cancelJob;
async function poll() {
  clearTimeout(timer); $('retry').hidden = true;
  try {
    const job = await request('/api/jobs/' + currentJob);
    showError(''); $('progress-card').hidden = false;
    $('phase').textContent = job.phase; $('progress').value = job.progress; $('percentage').textContent = job.progress + '%';
    $('progress-note').textContent = job.total ? `Шагов поиска и сверки: ${job.done} из ${job.total}` : 'Подготавливаем данные…';
    if (job.status === 'running' || job.status === 'cancelling') {
      setBusy(true); $('cancel').hidden = false; $('cancel').disabled = job.status === 'cancelling';
      $('cancel').textContent = job.status === 'cancelling' ? 'Отменяем…' : 'Отменить обработку';
      timer = setTimeout(poll, 1000);
    } else {
      setBusy(false); $('cancel').hidden = true;
      if (job.status === 'cancelled') $('progress-note').textContent = 'Можно запустить новую обработку.';
      else if (job.status === 'error') { showError(job.error); $('progress-card').hidden = true; }
      else { $('progress-card').hidden = true; renderResult(job); }
    }
  } catch (error) { showError('Не удалось получить статус: ' + error.message); $('retry').hidden = false; }
}
$('retry').onclick = poll;
function updateTokenNote() {
  $('key-note').textContent = config?.token_saved
    ? 'Ключ сохранён в системном хранилище этого компьютера. Можно указать другой.'
    : 'Новый ключ можно сохранить в системном хранилище этого компьютера.';
  $('forget-token').hidden = !config?.token_saved;
  $('token').placeholder = config?.token_configured ? 'Ключ уже настроен' : 'Введите ключ';
}
function renderRegistry() {
  const state = config.registry_update;
  const date = config.registry_date;
  const dateText = date ? `${date.slice(6,8)}.${date.slice(4,6)}.${date.slice(0,4)}` : 'без даты';
  $('registry').textContent = config.registry_ready ? `Резервный снимок: ${dateText}` : 'Резервного снимка пока нет';
  $('registry').classList.toggle('bad', !config.registry_ready && state.phase === 'error');
  $('registry-progress').textContent = state.message + (config.registry_ready && ['checking','waiting','error'].includes(state.phase)
    ? ' Пока используется локальный снимок.' : '');
  $('registry-retry').hidden = !state.retry_available || state.phase === 'ready';
  clearTimeout(registryTimer);
  if (['checking','waiting'].includes(state.phase)) registryTimer = setTimeout(refreshRegistry, 1500);
}
function renderLicenses() {
  const state = config.licenses_update || {};
  const date = config.licenses_date;
  const dateText = date ? `${date.slice(6,8)}.${date.slice(4,6)}.${date.slice(0,4)}` : 'без даты';
  $('licenses').textContent = config.licenses_ready ? `Основной снимок: ${dateText}` : 'Основного снимка пока нет';
  $('licenses').classList.toggle('bad', !config.licenses_ready && state.phase === 'error');
  $('licenses-progress').textContent = state.message + (config.licenses_ready && ['checking','waiting','error'].includes(state.phase)
    ? ' Пока используется локальный снимок.' : '');
  $('licenses-retry').hidden = !state.retry_available || state.phase === 'ready';
  clearTimeout(licensesTimer);
  if (['checking','waiting'].includes(state.phase)) licensesTimer = setTimeout(refreshRegistry, 1500);
}
async function refreshRegistry() {
  try {
    const next = await request('/api/config');
    config = next;
    updateConnection(); updateTokenNote(); renderRegistry(); renderLicenses(); updateButton();
  } catch (error) {
    $('registry-progress').textContent = 'Нет связи с приложением. Обновите страницу, когда сервер снова заработает.';
  }
}
$('registry-retry').onclick = async () => {
  $('registry-retry').disabled = true;
  try {
    await request('/api/registry/retry', {method:'POST', headers:{'X-CSRF-Token':config.csrf}});
    await refreshRegistry();
  } catch (error) { $('registry-progress').textContent = 'Не удалось запустить проверку: ' + error.message; }
  finally { $('registry-retry').disabled = false; }
};
$('licenses-retry').onclick = async () => {
  $('licenses-retry').disabled = true;
  try {
    await request('/api/licenses/retry', {method:'POST', headers:{'X-CSRF-Token':config.csrf}});
    await refreshRegistry();
  } catch (error) { $('licenses-progress').textContent = 'Не удалось запустить проверку: ' + error.message; }
  finally { $('licenses-retry').disabled = false; }
};
$('forget-token').onclick = async () => {
  try {
    await request('/api/token/forget', {method:'POST', headers:{'X-CSRF-Token':config.csrf}});
    $('token').value = ''; await refreshRegistry();
  } catch (error) { showError(error.message); }
};
async function saveDecision(groupId, inn, comment, button, card, recipientCode, aliasCode, historicalCode, period) {
  button.disabled = true;
  try {
    const result = await request('/api/jobs/' + currentJob + '/decisions', {
      method:'POST', headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf},
      body:JSON.stringify({group_id:groupId, [schoolIdentity ? 'school_id' : 'inn']:inn, comment, recipient_code:recipientCode, alias_code:aliasCode, historical_code:historicalCode, period})
    });
    renderResult(result.job);
  } catch (error) { showError(error.message); button.disabled = false; }
}
function renderManualReview(items, selectionItems=[]) {
  const section = $('manual-review'), list = $('review-list');
  list.replaceChildren();
  const pending = (items || []).filter(item => item.status !== 'ПРОВЕРЕНО');
  section.hidden = false; // Очередь видна даже при недоступном реестре и пустом поиске.
  if (!pending.length && !selectionItems.length) {
    const note=document.createElement('p'); note.className='muted';
    note.textContent='Нет записей для ручной проверки в этом запуске.'; list.append(note);
  }
  selectionItems.forEach(item => {
    const card=document.createElement('article'); card.className='review-card';
    const heading=document.createElement('h4'); heading.textContent=item.name || 'Без названия'; card.append(heading);
    const explanation=document.createElement('p'); explanation.textContent='Проверка исходных данных: '+(item.reason || 'Недостаточно данных')+'. Вид образования: '+(item.education || 'не определён')+'. Уточните вид образования в исходном Excel и повторите обработку.'; card.append(explanation);
    list.append(card);
  });
  pending.forEach(item => {
    const card = document.createElement('article'); card.className = 'review-card';
    card.id = 'review-' + item.group_id;
    const title = document.createElement('h4'); title.textContent = item.source_name || 'Учреждение без названия'; card.append(title);
    const meta = document.createElement('p'); meta.className = 'muted'; meta.textContent = [item.region,item.city].filter(Boolean).join(' · '); card.append(meta);
    const reason = document.createElement('p'); reason.textContent = 'Причина проверки: ' + (item.reason || 'Требуется ручное решение'); card.append(reason);
    const sourceRows = document.createElement('ul');
    for (const source of item.source_rows || []) {
      const row = document.createElement('li'); row.id = 'review-row-' + source.record_id;
      row.tabIndex = -1;
      row.textContent = [source.record_id, source.source_file, source.source_sheet,
        source.source_row && 'строка ' + source.source_row, source.student_name,
        source.personal_file_number && 'дело ' + source.personal_file_number].filter(Boolean).join(' · ');
      sourceRows.append(row);
    }
    card.append(sourceRows);
    const select = document.createElement('select'); select.setAttribute('aria-label','Кандидат для подтверждения');
    const placeholder = document.createElement('option'); placeholder.value=''; placeholder.textContent='Выберите кандидата'; select.append(placeholder);
    (item.options || []).slice(0,3).forEach(c => {
      const option = document.createElement('option'); option.value=String(schoolIdentity ? (c.school_id || '') : (c.candidate_inn || ''));
      const details = schoolIdentity ? [c.institution_type, c.education_program, c.institution_number && '№ ' + c.institution_number, c.region, c.city].filter(Boolean).join(' · ') : '';
      option.textContent = `${schoolIdentity ? '[' + c.school_id + '] ' : ''}${c.candidate_name || 'Без названия'}${details ? ' — ' + details : ''} — ${c.address || 'адрес не указан'} — балл ${c.score ?? 'н/д'} — ${c.source || 'источник не указан'} — ${(c.reasons || []).join(', ') || 'требует подтверждения'}`;
      select.append(option);
    });
    card.append(select);
    if (!(item.options || []).length) {
      const note=document.createElement('p'); note.className='muted';
      note.textContent='Нет кандидатов для подтверждения. Уточните исходные данные или проверьте группу через другой источник.';
      card.append(note); select.disabled=true;
    }
    const dadata = document.createElement('button'); dadata.type='button'; dadata.className='secondary'; dadata.textContent='Проверить в DaData';
    dadata.onclick = async () => {
      const token = $('token').value.trim();
      if (!token && !config.token_configured) { $('settings').open = true; $('token').focus(); return showError('Введите ключ DaData в настройках.'); }
      dadata.disabled = true;
      try {
        const result = await request('/api/jobs/' + currentJob + '/dadata', {method:'POST',
          headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf},
          body:JSON.stringify({group_id:item.group_id, token})});
        renderResult(result.job);
      } catch (error) { showError(error.message); dadata.disabled = false; }
    };
    const lookups = document.createElement('div');
    lookups.className = 'review-lookups';
    const rusprofile = document.createElement('a');
    rusprofile.className = 'secondary';
    rusprofile.href = 'https://www.rusprofile.ru/';
    rusprofile.target = '_blank';
    rusprofile.rel = 'noopener noreferrer';
    rusprofile.textContent = 'Открыть Руспрофиль ↗';
    lookups.append(dadata, rusprofile);
    card.append(lookups);
    const comment = document.createElement('textarea'); comment.maxLength=1000; comment.placeholder='Комментарий (необязательно)'; comment.setAttribute('aria-label','Комментарий к решению'); card.append(comment);
    const recipient = document.createElement('input'), alias = document.createElement('input'), historical = document.createElement('input'), period = document.createElement('input');
    if (schoolIdentity) {
      const details = document.createElement('details');
      const summary = document.createElement('summary'); summary.textContent='Связать площадку или прежнее название'; details.append(summary);
      for (const [field, label, listId] of [[recipient, 'Код почтового получателя (или САМОСТОЯТЕЛЬНО)', 'recipient-codes'], [alias, 'Код прежней карточки', 'card-codes'], [historical, 'Историческое название: известная карточка (вместо кандидата)', 'card-codes'], [period, 'Период исторического названия (ГГГГ или ГГГГ-ГГГГ)', '']]) {
        const wrapper = document.createElement('label'); wrapper.textContent=label;
        if (listId) field.setAttribute('list', listId); field.placeholder=listId ? 'Введите или выберите код' : 'Год или интервал'; wrapper.append(field); details.append(wrapper);
      }
      const note = document.createElement('p'); note.className='muted'; note.textContent='Для связи укажите основание в комментарии. При отсутствии связи карточка остаётся отдельной; для филиала получатель обязателен.'; details.append(note);
      card.append(details);
    }
    const save = document.createElement('button'); save.type='button'; save.className='primary'; save.textContent='Подтвердить учреждение';
    const status = document.createElement('p'); status.className='decision-status muted';
    save.onclick = () => { if (!select.value && !historical.value.trim()) return showError('Выберите кандидата или известную историческую карточку.'); if (historical.value.trim() && (select.value || recipient.value.trim() || alias.value.trim())) return showError('Историческую связь подтверждайте отдельно от кандидата и других связей.'); saveDecision(item.group_id, select.value, comment.value, save, card, recipient.value.trim(), alias.value.trim(), historical.value.trim(), period.value.trim()); };
    if (!(item.options || []).length && (!schoolIdentity || !knownCards.length)) save.disabled=true;
    card.append(save,status); list.append(card);
  });
}
function renderForms(rows) {
  const form = $('form-review'), schools = $('form-school');
  form.hidden = !rows.length;
  schools.replaceChildren();
  if (!rows.length) return;
  for (const row of rows) {
    const code = row.school_id || row.inn;
    schools.add(new Option(row.official_name + ' · ' + code, code));
  }
  schools.onchange = () => {
    const row = rows[schools.selectedIndex];
    $('form-official').value = row.official_name;
    $('form-genitive').value = row.suggested_genitive_name;
    $('form-reasons').textContent = row.form_checks;
    $('form-official').readOnly = $('form-genitive').readOnly = Boolean(row.awaiting_site_choice);
    form.querySelector('button').disabled = Boolean(row.awaiting_site_choice);
    $('form-genitive').placeholder = row.suggested_genitive_name ? '' : 'Введите форму вручную';
  };
  schools.onchange();
  form.onsubmit = async event => {
    event.preventDefault();
    const button = form.querySelector('button');
    button.disabled = true;
    try {
      const response = await request('/api/jobs/' + currentJob + '/confirm-form', {
        method:'POST', headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf},
        body:JSON.stringify({[schoolIdentity ? 'school_id' : 'inn']:schools.value,
                             name_version:rows[schools.selectedIndex].name_version, official_name:$('form-official').value,
                             genitive_name:$('form-genitive').value})
      });
      renderResult(response.job);
      $('manual-status').textContent = 'Формы названия сохранены. Итоговый отчёт обновлён.';
    } catch (error) { showError(error.message); }
    finally { button.disabled = Boolean(rows[schools.selectedIndex]?.awaiting_site_choice); }
  };
}
function renderCardLinks(currentSites) {
  const form = $('card-link-form');
  form.hidden = !schoolIdentity || !currentSites.length;
  const cards = $('card-codes'), recipients = $('recipient-codes'), sites = $('link-site');
  cards.replaceChildren(); recipients.replaceChildren(); sites.replaceChildren();
  recipients.append(new Option('Отдельное письмо', 'САМОСТОЯТЕЛЬНО'));
  sites.append(new Option('Выберите площадку', ''));
  for (const card of knownCards) {
    const description = card.name + ' — ' + card.address + ' — ' + card.region + ' — ' + card.city;
    cards.append(new Option(description, card.code));
    if (card.independent) recipients.append(new Option(description, card.code));
    if (currentSites.includes(card.code)) sites.append(new Option(description + ' [' + card.code + ']', card.code));
  }
  form.onsubmit = async event => {
    event.preventDefault();
    const button = $('link-save'); button.disabled = true;
    try {
      const response = await request('/api/jobs/' + currentJob + '/card-link', {
        method:'POST', headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf},
        body:JSON.stringify({site_code:sites.value, recipient_code:$('link-recipient').value.trim(),
          alias_code:$('link-alias').value.trim(), comment:$('link-reason').value.trim()})
      });
      form.reset(); renderResult(response.job); $('manual-status').textContent='Связь карточек сохранена, отчёт пересчитан.';
    } catch (error) { showError(error.message); }
    finally { button.disabled=false; }
  };
}
function renderIncompleteLetters(letters) {
  const section = $('incomplete-letters'); section.replaceChildren();
  for (const letter of letters) {
    const details = document.createElement('details'); details.className = 'notice';
    const title = document.createElement('summary');
    title.textContent = `${letter.name}. Возможны пропуски — ${letter.count}`;
    details.append(title);
    for (const source of letter.rows) {
      const row = document.createElement('article'); row.className = 'review-card';
      const link = document.createElement('a'); link.href = '#review-row-' + source.record_id;
      link.textContent = [source.record_id, source.source_file, source.source_sheet,
        source.source_row && 'строка ' + source.source_row, source.student_name,
        source.personal_file_number && 'дело ' + source.personal_file_number].filter(Boolean).join(' · ');
      link.onclick = () => { const target = document.getElementById('review-row-' + source.record_id);
        if (target) { target.scrollIntoView({block:'center'}); target.focus(); } };
      const reason = document.createElement('p'); reason.textContent = source.reason;
      const site = document.createElement('select'); site.setAttribute('aria-label', 'Площадка исходной строки ' + source.record_id);
      if (source.options.length > 1) site.add(new Option('Выберите площадку', ''));
      for (const candidate of source.options) {
        site.add(new Option(`${candidate.name} — ${candidate.address} — ${candidate.source} [${candidate.candidate_code}]`, candidate.candidate_code));
      }
      const basis = document.createElement('textarea'); basis.maxLength = 1000;
      basis.placeholder = 'Основание подтверждения или отклонения связи (обязательно)';
      basis.setAttribute('aria-label', 'Основание решения по строке ' + source.record_id);
      const actions = document.createElement('div'); actions.className = 'review-lookups';
      for (const [action, label] of [['confirmed', 'Включить строку в письмо'], ['rejected', 'Отклонить связь']]) {
        const button = document.createElement('button'); button.type = 'button';
        button.className = 'secondary'; button.textContent = label;
        button.onclick = async () => {
          if (!basis.value.trim()) { basis.focus(); return showError('Укажите основание решения по исходной строке.'); }
          for (const control of section.querySelectorAll('button')) control.disabled = true;
          showError('');
          try {
            const response = await request('/api/jobs/' + currentJob + '/letter-link', {
              method:'POST', headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf},
              body:JSON.stringify({record_id:source.record_id, recipient_code:letter.recipient_code,
                candidate_code:site.value || null, action, basis:basis.value.trim()})
            });
            renderResult(response.job);
            $('manual-status').textContent = action === 'confirmed'
              ? 'Строка включена один раз. Письмо и отчёт пересчитаны.'
              : 'Связь отклонена с основанием. Другие варианты строки сохранены.';
          } catch (error) {
            showError(error.message);
            for (const control of section.querySelectorAll('button')) control.disabled = false;
          }
        };
        actions.append(button);
      }
      row.append(link, reason, site, basis, actions); details.append(row);
    }
    section.append(details);
  }
}
function renderResult(job) {
  schoolIdentity = job.identity === 'school';
  knownCards = job.known_cards || [];
  renderCardLinks(job.current_sites || []);
  renderForms(job.form_review || []);
  renderManualReview(job.review || [], job.selection_review || []);
  $('result').hidden = false; $('download').href = job.download;
  renderIncompleteLetters(job.incomplete_letters || []);
  $('filled-downloads').replaceChildren();
  for (const source of job.filled_sources || []) {
    const link = document.createElement('a');
    link.href = source.url;
    link.download = source.source;
    link.textContent = `Скачать заполненную копию: ${source.source}`;
    $('filled-downloads').append(link, document.createElement('br'));
  }
  $('journal').href = job.journal; $('journal').hidden = !job.journal;
  $('manual-review').hidden = !job.manual_template;
  $('manual-template').href = job.manual_template;
  manualPending = job.manual_pending || 0;
  $('review-actions').hidden = !schoolIdentity || !manualPending;
  $('manual-status').textContent = manualPending
    ? `Групп для ручного решения: ${manualPending}. В шаблоне указаны до трёх кандидатов и причины проверки.`
    : 'Неподтверждённых групп сопоставления нет. Поля писем и причины отбора проверяйте в итоговом Excel.';
  updateButton();
  $('result-title').textContent = job.partial ? 'Таблица готова частично' : 'Таблица готова';
  $('metrics').replaceChildren();
  for (const [value, label] of [[job.summary.rows,'строк обработано'],[job.summary.schools,'учреждений объединено'],[job.summary.students,'поступивших по ФИО'],[job.summary.files,'пар ФИО и номер дела'],[job.summary.review,'строк требуют проверки']]) {
    const box = document.createElement('div'), number = document.createElement('strong'), text = document.createElement('span');
    box.className = 'metric'; number.textContent = value; text.textContent = label; box.append(number, text); $('metrics').append(box);
  }
  $('warnings').replaceChildren();
  const warnings = [...job.warnings];
  if (job.summary.review) warnings.push('Неоднозначные записи сохранены отдельно. Посмотрите лист «Ручная проверка» и причины отбора на листе «Исходные записи».');
  if (job.summary.excluded) warnings.push(`Исключено по правилам отбора: ${job.summary.excluded}. Причины сохранены на листе «Исходные записи».`);
  for (const warning of warnings) { const p = document.createElement('p'); p.className = 'notice'; p.textContent = warning; $('warnings').append(p); }
  $('preview').replaceChildren();
  $('preview-caption').textContent = job.preview.length ? `Показано ${job.preview.length} из ${job.summary.schools}. Все записи — в скачиваемом Excel.` : 'Учреждения не сопоставлены. Скачайте Excel, чтобы посмотреть причины и кандидатов.';
  for (const school of job.preview) {
    const tr = document.createElement('tr');
    for (const key of ['school_name','genitive_name','address','students','files']) { const td = document.createElement('td'); td.textContent = school[key] || '—'; tr.append(td); }
    $('preview').append(tr);
  }
}
$('manual-file').onchange = async e => {
  const file = e.target.files[0];
  if (!file || busy || !currentJob) return;
  if (!file.name.toLowerCase().endsWith('.xlsx') || file.size > 6 * 1024 * 1024) {
    e.target.value = ''; return showError('Выберите заполненный шаблон .xlsx размером до 6 МБ.');
  }
  showError(''); setBusy(true); $('manual-status').textContent = 'Проверяем решения и обновляем Excel…';
  try {
    const encoded = await encodeFile(file);
    const response = await request('/api/jobs/' + currentJob + '/decisions-import', {
      method:'POST', headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf},
      body:JSON.stringify({data:encoded.data})
    });
    renderResult(response.job);
    $('manual-status').textContent = `Применено решений: ${response.imported}. Итоговый отчёт и журнал обновлены.`;
  } catch (error) {
    showError(error.message); $('manual-status').textContent = 'Импорт не завершён. Проверьте сообщение об ошибке.';
  } finally { e.target.value = ''; setBusy(false); }
};
async function checkPending() {
  const token = $('token').value.trim();
  if (!token && !config.token_configured) {
    $('settings').open = true; $('token').focus(); return showError('Введите ключ DaData в настройках.');
  }
  showError(''); setBusy(true); $('manual-status').textContent = 'Проверяем оставшиеся группы…';
  try {
    const result = await request('/api/jobs/' + currentJob + '/check-pending', {
      method:'POST', headers:{'Content-Type':'application/json','X-CSRF-Token':config.csrf},
      body:JSON.stringify({source:'dadata', token})
    });
    renderResult(result.job);
  } catch (error) {
    showError(error.message); $('manual-status').textContent = 'Проверка остатка не завершена.';
  } finally { setBusy(false); }
}
$('pending-dadata').onclick = checkPending;
async function init() {
  try {
    config = await request('/api/config');
    updateConnection();
    updateTokenNote(); renderRegistry(); renderLicenses();
    if (files.length) await addFiles([]);
    updateButton();
    currentJob = sessionStorage.getItem('schools-job');
    if (currentJob) { const previous = await request('/api/jobs/' + currentJob).catch(() => null); if (previous) { setBusy(['running','cancelling'].includes(previous.status)); poll(); } else sessionStorage.removeItem('schools-job'); }
  } catch (error) { showError('Сервер недоступен. Запустите приложение по инструкции и обновите страницу.'); }
}
init();
