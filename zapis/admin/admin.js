(function () {
  'use strict';
  // Keep the dashboard independent of the booking app and external JS libraries.
  const byId = id => document.getElementById(id);
  const primary = 'https://zapis.ohtapark-event.ru/api/lunch';
  const reserve = 'https://rxiofatznihosafwfcmk.supabase.co/functions/v1/lunch-read';
  const alternate = 'https://okhta-lunch-booking.bakedalbum.chatgpt.site/api/lunch';
  const xlsxType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const offline = 'Основное и резервное подключения недоступны. Попробуйте раздать интернет с телефона и повторить вход.';
  let host = location.search === '?reserve=1' ? reserve : primary, code = '', calendar, dates = [], rows = [], file, version = 0;
  let daily = false, busy = false;
  function message(id, text) {
    byId(id).textContent = text;
    byId(id).hidden = !text;
  }
  function element(tag, parent, text, cls) {
    const node = document.createElement(tag);
    if (text !== undefined) node.textContent = text;
    if (cls) node.className = cls;
    parent.appendChild(node);
    return node;
  }
  function dateLabel(iso, full) {
    return new Date(iso + 'T12:00:00Z').toLocaleDateString('ru-RU', full
      ? {day:'numeric', month:'long', year:'numeric', timeZone:'UTC'}
      : {weekday:'short', day:'2-digit', month:'2-digit', timeZone:'UTC'});
  }
  function normalize(value) { return value.toLowerCase().replace(/ё/g, 'е').trim(); }
  function setBusy(value) {
    busy = value;
    byId('enter').disabled = byId('code').disabled = value;
    byId('enter').textContent = value ? 'Проверяем…' : 'Войти';
    document.querySelectorAll('.toolbar button, .toolbar input, .daily-row button, #logout').forEach(el => {
      el.disabled = value;
    });
  }
  // An interrupted write may have succeeded. Never retry a deletion automatically.
  function request(endpoint, body, timeout) {
    return new Promise((resolve, reject) => {
      const xhr = new XMLHttpRequest();
      xhr.open('POST', endpoint, true);
      xhr.timeout = timeout;
      xhr.setRequestHeader('Content-Type', 'text/plain;charset=UTF-8');
      xhr.onerror = xhr.onabort = xhr.ontimeout = () => reject(new Error(offline));
      xhr.onload = () => {
        let data;
        try { data = JSON.parse(xhr.responseText); } catch (e) { reject(new Error(offline)); return; }
        if (!data || typeof data !== 'object' || xhr.status >= 500) reject(new Error(offline));
        else resolve({ok: xhr.status >= 200 && xhr.status < 300, data: data});
      };
      xhr.send(body);
    });
  }
  function setHost(endpoint) {
    if (endpoint === host && endpoint !== reserve) return;
    const wasReserve = host === reserve;
    host = endpoint;
    const readOnly = host === reserve;
    message('backupNotice',readOnly ? 'Резервное подключение. Доступны просмотр и скачивание. Для удаления записей нужно основное подключение.' : '');
    byId('daily').textContent = readOnly ? 'По дням' : 'По дням / удаление';
    if (wasReserve !== readOnly && daily) render();
  }
  async function api(action, params) {
    const body = JSON.stringify(Object.assign({code:code, action:action}, params));
    const write = action === 'delete';
    if (write && host === reserve) throw new Error('В резервном режиме удаление недоступно.');
    const endpoints = write ? [host] : Array.from(new Set([host, primary, reserve, alternate]));
    const atStart = version;
    for (const endpoint of endpoints) {
      if (action === 'xlsx' && version !== atStart) throw new Error('Период изменился.');
      if (action === 'init' || (action === 'list' && byId('admin').hidden)) {
        byId('enter').textContent = endpoint === reserve ? 'Подключаем резерв…' : 'Проверяем…';
      }
      let result;
      try {
        result = await request(endpoint, body, action === 'xlsx' || write ? 20000 : endpoint === reserve ? 17000 : 5500);
      } catch (e) { continue; }
      if (!result.ok || result.data.error) throw new Error(result.data.error || 'Сервер отклонил запрос.');
      if (action !== 'xlsx' || atStart === version) setHost(endpoint);
      return result.data;
    }
    throw new Error(action === 'delete' ? 'Ответ не получен. Обновите ведомость перед повторным удалением.' : offline);
  }
  function clearFiles() {
    version++;
    file = null;
    for (const id of ['excel', 'csv']) {
      const link = byId(id);
      link.hidden = true;
      if (link.hasAttribute('href')) URL.revokeObjectURL(link.href);
      link.removeAttribute('href');
      link.removeAttribute('download');
    }
    byId('share').hidden = byId('retry').hidden = true;
    message('status', '');
  }
  function attach(id, blob, name) {
    const link = byId(id);
    link.download = name;
    link.href = URL.createObjectURL(blob);
    link.hidden = false;
  }
  function decodeWorkbook(encoded) {
    const bad = 'Сервер не вернул файл Excel. Повторите подготовку ведомости.';
    let data;
    try { data = atob(encoded); } catch (e) { throw new Error(bad); }
    // Reject redirects, HTML error pages and truncated ZIPs disguised as Excel.
    const end = data.lastIndexOf('PK\x05\x06');
    if (data.slice(0,4) !== 'PK\x03\x04' || data.indexOf('xl/workbook.xml') < 0 ||
        data.indexOf('xl/worksheets/') < 0 || end < Math.max(0, data.length - 65557) || end + 22 > data.length) throw new Error(bad);
    const bytes = new Uint8Array(data.length);
    for (let i=0; i<data.length; i++) bytes[i] = data.charCodeAt(i);
    return bytes;
  }
  // Prepare the server's original template before the click. Both download and
  // native file sharing must run within the user's own click in mobile browsers.
  async function prepareExcel() {
    const generation = ++version;
    byId('retry').hidden = true;
    message('status','Готовим файл Excel…');
    try {
      const result = await api('xlsx', {start: dates[0]});
      if (generation !== version) return;
      const bytes = decodeWorkbook(result.file);
      const name = 'ИП Павлов АА_' + dates[0] + '_' + dates[6] + '.xlsx';
      file = typeof File === 'function' ? new File([bytes], name, {type:xlsxType}) : new Blob([bytes], {type:xlsxType});
      attach('excel', file, name);
      try {
        byId('share').hidden = !(navigator.share && navigator.canShare && navigator.canShare({files:[file]}));
      } catch (e) { byId('share').hidden = true; }
      message('status', name + ' · ' + Math.ceil(file.size/1024) + ' КБ');
    } catch (e) {
      if (generation !== version) return;
      byId('retry').hidden = false;
      message('status', 'Excel пока недоступен. ' + e.message);
    }
  }
  byId('share').onclick = async function () {
    const current = version;
    try { await navigator.share({files:[file]}); }
    catch (e) {
      if (current === version && e.name !== 'AbortError') message('status','Скачайте файл Excel и прикрепите его к сообщению.');
    }
  };
  byId('excel').onclick = function () {
    message('status', 'Если файл не открылся, проверьте папку «Загрузки». На телефоне сохраните его в «Файлы».');
  };
  byId('retry').onclick = prepareExcel;
  function names() {
    return Array.from(new Set(rows.map(r => r.name))).sort((a,b) => a.localeCompare(b,'ru'));
  }
  function counts() {
    return dates.map(date => rows.filter(row => row.date === date).length).concat(rows.length);
  }
  function exportCsv() {
    const lines = [['ФИО'].concat(dates.map(date => date.split('-').reverse().join('.')), 'Итого')];
    for (const name of names()) {
      const selected = rows.filter(r => r.name === name).map(r => r.date);
      const safe = /^\s*[=+@-]/.test(name) ? "'" + name : name;
      lines.push([safe].concat(dates.map(date => selected.includes(date) ? 1 : ''), selected.length));
    }
    lines.push(['Итого'].concat(counts()));
    const text = lines.map(line => line.map(value => '"' + String(value).replace(/"/g,'""') + '"').join(';')).join('\r\n');
    attach('csv', new Blob(['\ufeff', text], {type:'text/csv;charset=utf-8'}), 'Обеды_' + dates[0] + '.csv');
  }
  function render() {
    const report = byId('report');
    report.textContent = '';
    if (!dates.length) return;
    const search = normalize(byId('search').value);
    const people = names().filter(name => normalize(name).includes(search));
    if (daily) {
      const grid = element('div', report, '', 'daily');
      for (const date of dates) {
        const panel = element('section', grid);
        element('h3', panel, dateLabel(date));
        const matched = rows.filter(row => row.date === date && people.includes(row.name));
        if (!matched.length) element('small', panel, 'Нет записей');
        for (const row of matched) {
          const line = element('div', panel, '', 'daily-row');
          element('span', line, row.name);
          if (host === reserve) continue;
          const btn = element('button', line, 'Удалить', 'textbtn danger');
          btn.disabled = busy;
          btn.onclick = () => removeBooking(row);
        }
      }
      return;
    }
    if (!people.length) {
      element('p', report, search ? 'Ничего не найдено' : 'Записей пока нет', 'empty');
      return;
    }
    const table = element('table', element('div', report, '', 'table-scroll'));
    const head = element('tr', element('thead', table));
    for (const title of ['ФИО инструктора'].concat(dates.map(d => dateLabel(d)), 'Итого')) element('th', head, title);
    const body = element('tbody', table);
    for (const name of people) {
      const line = element('tr', body);
      element('td', line, name);
      const booked = rows.filter(r => r.name === name).map(r => r.date);
      for (const day of dates) {
        const td = element('td', line);
        if (booked.includes(day)) element('span', td, '✓', 'tick');
        else td.textContent = '—';
      }
      element('td', line, booked.length);
    }
    const foot = element('tr', element('tfoot', table));
    for (const total of ['Всего за неделю'].concat(counts())) element('th', foot, total);
  }
  function present(data) {
    if (!Array.isArray(data.dates) || data.dates.length !== 7 || !Array.isArray(data.rows) ||
        data.dates.some(d => !/^\d{4}-\d{2}-\d{2}$/.test(d)) ||
        data.rows.some(row => typeof row.name !== 'string' || !data.dates.includes(row.date))) {
      throw new Error('Сервер вернул неполную ведомость. Обновите страницу.');
    }
    dates = data.dates;
    rows = data.rows;
    byId('start').value = dates[0];
    byId('period').textContent = dateLabel(dates[0], true) + ' — ' + dateLabel(dates[6], true);
    for (const id of ['current','next','booking']) byId(id).setAttribute('aria-pressed', String(begin(id) === dates[0]));
    byId('summary').textContent = '';
    counts().forEach((total, index) => {
      const box = element('div', byId('summary'), '', index === 7 ? 'total' : '');
      element('small', box, index === 7 ? 'Всего' : dateLabel(dates[index]));
      element('strong', box, total);
      element('small', box, total % 100 >= 11 && total % 100 <= 14 ? 'обедов' :
        total % 10 === 1 ? 'обед' : total % 10 >= 2 && total % 10 <= 4 ? 'обеда' : 'обедов');
    });
    render();
    exportCsv();
    prepareExcel();
  }
  function begin(id) {
    if (id === 'current') return calendar.currentMonday;
    if (id === 'next') return calendar.upcomingMonday;
    if (id === 'booking') return calendar.dates[0];
    return byId('start').value || calendar.upcomingMonday;
  }
  async function load(start, deletion) {
    if (busy) return;
    setBusy(true);
    clearFiles();
    message('error','');
    message('status','Обновляем ведомость…');
    try {
      if (deletion) await api('delete', {name:deletion.name,date:deletion.date});
      present(await api('list', {start:start}));
    } catch (e) {
      message('status','');
      message('error', e.message + ' Нажмите «Обновить», чтобы загрузить записи заново.');
      dates = []; rows = [];
      byId('start').value = start;
      byId('period').textContent = byId('summary').textContent = byId('report').textContent = '';
    } finally { setBusy(false); }
  }
  function removeBooking(row) {
    if (!busy && host !== reserve && confirm('Удалить запись: ' + row.name + ', ' + dateLabel(row.date, true) + '?')) load(dates[0], row);
  }
  function view(showDaily) {
    daily = showDaily;
    for (const id of ['matrix','daily']) {
      const on = (id === 'daily') === daily;
      byId(id).className = on ? 'on' : '';
      byId(id).setAttribute('aria-pressed', String(on));
    }
    render();
  }
  byId('search').oninput = render;
  byId('matrix').onclick = () => view(false);
  byId('daily').onclick = () => view(true);
  for (const id of ['current','next','booking','refresh']) byId(id).onclick = () => load(begin(id));
  byId('start').onchange = function () {
    if (this.value && this.validity.valid) load(this.value);
    else this.value = dates[0] || '';
  };
  byId('reveal').onclick = function () {
    const visible = byId('code').type === 'password';
    byId('code').type = visible ? 'text' : 'password';
    this.setAttribute('aria-label', visible ? 'Скрыть код' : 'Показать код');
    this.setAttribute('aria-pressed', String(visible));
    byId('slash').setAttribute('visibility', visible ? 'visible' : 'hidden');
  };
  byId('logout').onclick = function () {
    clearFiles();
    code = ''; rows = []; dates = []; calendar = null;
    byId('report').textContent = byId('search').value = byId('summary').textContent = '';
    location.reload();
  };
  byId('auth').onsubmit = async function (event) {
    event.preventDefault();
    if (busy) return;
    code = byId('code').value.trim();
    if (!code) { message('authError','Введите код администратора.'); return; }
    setBusy(true);
    message('authError','');
    try {
      const info = await api('init');
      if (!info.admin) throw new Error('Для ведомости нужен код администратора. Проверьте код и повторите вход.');
      calendar = info;
      present(await api('list', {start:calendar.upcomingMonday}));
      byId('code').value = '';
      byId('head').className = 'compact';
      byId('login').hidden = byId('winter').hidden = byId('back').hidden = true;
      byId('admin').hidden = byId('logout').hidden = false;
    } catch (e) {
      code = '';
      message('authError', e.message);
    } finally { setBusy(false); }
  };
  if (host === reserve) byId('login').querySelector('p').textContent = 'Резервный вход для просмотра и скачивания Excel. Введите обычный код администратора.';
  byId('boot').hidden = true;
  byId('enter').disabled = false;
})();
