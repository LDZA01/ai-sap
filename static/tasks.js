'use strict';

(() => {
  const formats = {paper: 'Paper Y/N', vendor: 'Vendor', country_region: 'Country/Region Key', melamine_color: 'Melamine Color', bom: 'SAP BOM Upload'};
  const columns = {paper: 'Paper', vendor: 'Vendor code', country_region: 'Country code', melamine_color: 'Melamine Color'};
  const stateLabels = {queued: 'รอคิว', running: 'กำลังรัน', stopping: 'กำลังหยุด…', completed: 'เสร็จแล้ว', stopped: 'หยุดแล้ว', cancelled: 'ยกเลิกแล้ว', failed: 'เกิดข้อผิดพลาด', interrupted: 'งานถูกขัดจังหวะ'};
  const activeStates = new Set(['queued', 'running', 'stopping']);
  const cards = {mm02: new Map(), bom: new Map()};
  const historyCursor = {mm02: null, bom: null};
  const historyLoaded = {mm02: false, bom: false};
  const template = document.getElementById('task-template');
  const pageError = document.getElementById('page-error');
  let refreshInFlight = false;
  let refreshAgain = false;
  let refreshTimer;
  let socket;

  async function api(url, options = {}) {
    const response = await fetch(url, options);
    const body = await response.json().catch(() => ({}));
    if (!response.ok) {
      const detail = body.detail;
      const error = new Error(typeof detail === 'string' ? detail : 'เกิดข้อผิดพลาด กรุณาตรวจไฟล์และลองใหม่');
      error.status = response.status;
      throw error;
    }
    return body;
  }

  function showError(error) {
    pageError.textContent = error.message || String(error);
    pageError.hidden = false;
  }

  function notice(form, message, isError = false) {
    const element = form.querySelector('.form-notice');
    element.textContent = message;
    element.classList.toggle('error', isError);
    element.hidden = false;
  }

  function selectTab(kind, focus = false) {
    document.querySelectorAll('[data-tab]').forEach(button => {
      const selected = button.dataset.tab === kind;
      button.classList.toggle('active', selected);
      button.setAttribute('aria-selected', String(selected));
      button.tabIndex = selected ? 0 : -1;
      if (selected && focus) button.focus();
    });
    document.getElementById('panel-mm02').hidden = kind !== 'mm02';
    document.getElementById('panel-bom').hidden = kind !== 'bom';
    if (location.hash !== '#' + kind) history.replaceState(null, '', '#' + kind);
  }

  document.querySelectorAll('[data-tab]').forEach(button => {
    button.addEventListener('click', () => selectTab(button.dataset.tab));
    button.addEventListener('keydown', event => {
      if (['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) {
        event.preventDefault();
        const kind = event.key === 'Home' ? 'mm02' : event.key === 'End' ? 'bom' : button.dataset.tab === 'mm02' ? 'bom' : 'mm02';
        selectTab(kind, true);
      }
    });
  });
  window.addEventListener('hashchange', () => selectTab(location.hash === '#bom' ? 'bom' : 'mm02'));
  selectTab(location.hash === '#bom' ? 'bom' : 'mm02');

  document.querySelectorAll('form[data-kind]').forEach(form => {
    const kind = form.dataset.kind;
    form.addEventListener('change', () => {
      form.querySelector('.form-notice').hidden = true;
      if (kind === 'mm02') {
        document.getElementById('mm02-columns').textContent = 'คอลัมน์: Item, ' + columns[form.elements.format_name.value] + ', Status';
      }
    });
    form.querySelector('.validate-button').addEventListener('click', async event => {
      if (!form.reportValidity()) return;
      const button = event.currentTarget;
      button.disabled = true;
      notice(form, 'กำลังตรวจไฟล์…');
      try {
        const data = new FormData(form);
        if (data.get('row_limit') === '') data.delete('row_limit');
        const body = await api(kind === 'mm02' ? '/characteristic/validate' : '/validate', {method: 'POST', body: data});
        notice(form, body.ok ? 'ไฟล์พร้อมใช้งาน · ' + body.total + (kind === 'mm02' ? ' แถว' : ' กลุ่ม BOM') : body.errors.join('\n'), !body.ok);
      } catch (error) { notice(form, error.message, true); }
      finally { button.disabled = false; }
    });
    form.addEventListener('submit', async event => {
      event.preventDefault();
      if (!form.reportValidity()) return;
      const button = form.querySelector('.add-button');
      if (button.disabled) return;
      button.disabled = true;
      button.textContent = 'กำลังเพิ่ม…';
      try {
        const data = new FormData(form);
        if (data.get('row_limit') === '') data.delete('row_limit');
        const body = await api('/api/tasks/' + kind, {method: 'POST', body: data});
        upsertCard(body.task);
        updateList(kind);
        notice(form, 'เพิ่ม task #' + body.task.seq + ' แล้ว เพิ่มงานถัดไปได้เลย');
        await refresh();
      } catch (error) { notice(form, error.message, true); }
      finally { button.disabled = false; button.textContent = '＋ เพิ่มเข้าคิว'; }
    });
  });

  function updateQueue(queue) {
    document.getElementById('queue-title').textContent = queue.paused ? 'พักคิวอยู่' : queue.running ? 'กำลังทำงาน · รออีก ' + queue.waiting + ' tasks' : queue.waiting ? 'กำลังเตรียมงานถัดไป · รอ ' + queue.waiting + ' tasks' : 'คิวพร้อมรับงาน';
    document.getElementById('queue-subtitle').textContent = queue.paused ? (queue.running ? 'งานปัจจุบันทำต่อ งานถัดไปรอจนกดเริ่มคิว' : 'เพิ่ม task ได้ และกดเริ่มคิวเมื่อพร้อม') : 'MM02 และ BOM ใช้คิวเดียวกัน เรียงตามลำดับที่เพิ่ม';
    document.getElementById('queue-pause').hidden = queue.paused;
    document.getElementById('queue-resume').hidden = !queue.paused;
    document.getElementById('queue-dot').classList.toggle('paused', queue.paused);
    const reason = document.getElementById('queue-reason');
    reason.textContent = queue.reason;
    reason.hidden = !queue.paused || !queue.reason;
  }

  for (const action of ['pause', 'resume']) {
    document.getElementById('queue-' + action).addEventListener('click', async event => {
      const button = event.currentTarget;
      button.disabled = true;
      try { await api('/api/queue/' + action, {method: 'POST'}); await refresh(); }
      catch (error) { showError(error); }
      finally { button.disabled = false; }
    });
  }

  function formatTime(timestamp) {
    return new Date(timestamp * 1000).toLocaleString('th-TH', {day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit'});
  }

  async function loadRows(record) {
    if (record.loadingRows) return;
    record.loadingRows = true;
    const signature = record.task.processed + ':' + record.task.state;
    try {
      const data = await api('/api/tasks/' + record.task.id + '/rows');
      const body = record.element.querySelector('tbody');
      const fragment = document.createDocumentFragment();
      for (const row of data.rows) {
        const tr = document.createElement('tr');
        for (const value of [row.row_number, row.material, row.status]) {
          const td = document.createElement('td');
          td.textContent = value;
          tr.appendChild(td);
        }
        const status = row.status.toLowerCase();
        tr.lastChild.className = status.startsWith('success') ? 'row-success' : status.includes('skip') || status.startsWith('warning') ? 'row-skipped' : 'row-error';
        fragment.appendChild(tr);
      }
      if (!data.rows.length) {
        const tr = document.createElement('tr');
        const td = document.createElement('td');
        td.colSpan = 3;
        td.textContent = 'ยังไม่มีรายการที่ทำเสร็จ';
        tr.appendChild(td);
        fragment.appendChild(tr);
      }
      body.replaceChildren(fragment);
      record.rowsSignature = signature;
    } catch (error) { showError(error); }
    finally { record.loadingRows = false; }
  }

  function upsertCard(task) {
    const map = cards[task.kind];
    let record = map.get(task.id);
    if (!record) {
      const element = template.content.firstElementChild.cloneNode(true);
      element.dataset.taskId = task.id;
      record = {element, task, rowsSignature: null, loadingRows: false};
      map.set(task.id, record);
      element.querySelector('details').addEventListener('toggle', () => {
        if (element.querySelector('details').open) loadRows(record);
      });
      element.querySelector('.stop-button').addEventListener('click', async event => {
        const button = event.currentTarget;
        button.disabled = true;
        try {
          const body = await api('/api/tasks/' + task.id + '/stop', {method: 'POST'});
          upsertCard(body.task);
          updateList(task.kind);
          await refresh();
        } catch (error) { showError(error); button.disabled = false; }
      });
      element.querySelector('.delete-button').addEventListener('click', async event => {
        if (!window.confirm('ลบ task นี้พร้อมไฟล์ต้นฉบับ Excel ผลลัพธ์ และ log? กรุณาดาวน์โหลดไฟล์ที่ต้องการเก็บก่อน')) return;
        const button = event.currentTarget;
        button.disabled = true;
        try {
          await api('/api/tasks/' + task.id, {method: 'DELETE'});
          element.remove(); map.delete(task.id); updateList(task.kind); await refresh();
        } catch (error) { showError(error); button.disabled = false; }
      });
    }
    record.task = task;
    const element = record.element;
    element.className = 'task-card state-' + task.state;
    element.querySelector('.task-type').textContent = formats[task.format_name];
    element.querySelector('.task-filename').textContent = task.filename;
    element.querySelector('.task-meta').textContent = 'Task #' + task.seq + ' · เพิ่มเมื่อ ' + formatTime(task.created_at) + (task.row_limit ? ' · จำกัด ' + task.row_limit + ' แถว' : ' · ทั้งหมด') + (task.finished_at ? ' · จบเมื่อ ' + formatTime(task.finished_at) : '');
    element.querySelector('.task-state').textContent = stateLabels[task.state] + (task.state === 'queued' && task.queue_position ? ' #' + task.queue_position : task.state === 'completed' && task.error ? ' · มี Error' : '');
    const percent = task.total > 0 ? Math.min(100, Math.round(task.processed / task.total * 100)) : 0;
    element.querySelector('.progress-text').textContent = task.processed + ' / ' + task.total + (task.kind === 'mm02' ? ' แถว' : ' กลุ่ม BOM');
    element.querySelector('.progress-percent').textContent = percent + '%';
    element.querySelector('.progress-fill').style.width = percent + '%';
    element.querySelector('.progress-track').setAttribute('aria-valuenow', String(percent));
    for (const counter of ['success', 'error', 'skipped']) element.querySelector('[data-counter="' + counter + '"]').textContent = task[counter];
    element.querySelector('.task-message').textContent = task.message || (task.state === 'queued' ? 'รอให้งานก่อนหน้าเสร็จ จะเริ่มให้อัตโนมัติ' : '');
    for (const [selector, url] of [['.result-link', task.result_url], ['.log-link', task.log_url]]) {
      const link = element.querySelector(selector);
      link.hidden = !url;
      if (url) link.href = url;
      else link.removeAttribute('href');
    }
    const stop = element.querySelector('.stop-button');
    stop.hidden = !activeStates.has(task.state);
    stop.disabled = task.state === 'stopping';
    stop.textContent = task.state === 'queued' ? 'ยกเลิก' : task.state === 'stopping' ? 'กำลังหยุด…' : 'หยุด';
    element.querySelector('.delete-button').hidden = activeStates.has(task.state);
    const signature = task.processed + ':' + task.state;
    if (element.querySelector('details').open && record.rowsSignature !== signature) loadRows(record);
  }

  function updateList(kind) {
    const list = document.getElementById(kind + '-cards');
    const records = [...cards[kind].values()];
    const rank = task => task.state === 'running' || task.state === 'stopping' ? 0 : task.state === 'queued' ? 1 : 2;
    records.sort((a, b) => rank(a.task) - rank(b.task) || (rank(a.task) === 2 ? b.task.seq - a.task.seq : a.task.seq - b.task.seq));
    records.forEach((record, index) => {
      if (list.children[index] !== record.element) list.insertBefore(record.element, list.children[index] || null);
    });
    document.getElementById(kind + '-empty').hidden = records.length > 0;
    document.getElementById(kind + '-count').textContent = records.length;
  }

  async function refresh() {
    if (refreshInFlight) { refreshAgain = true; return; }
    refreshInFlight = true;
    try {
      const snapshots = await Promise.all(['mm02', 'bom'].map(kind => api('/api/tasks?kind=' + kind)));
      const missingActive = [];
      snapshots.forEach((snapshot, index) => {
        const kind = index === 0 ? 'mm02' : 'bom';
        for (const id of snapshot.deleted_ids || []) {
          const deleted = cards[kind].get(id);
          if (deleted) { deleted.element.remove(); cards[kind].delete(id); }
        }
        const incomingIds = new Set(snapshot.tasks.map(task => task.id));
        for (const record of cards[kind].values()) {
          // A just-finished old task may be outside the newest history page.
          if (activeStates.has(record.task.state) && !incomingIds.has(record.task.id)) missingActive.push(record);
        }
        snapshot.tasks.forEach(upsertCard);
        if (!historyLoaded[kind]) historyCursor[kind] = snapshot.next_cursor;
        document.getElementById(kind + '-more').hidden = !historyCursor[kind];
        updateList(kind);
      });
      await Promise.all(missingActive.map(async record => {
        try { upsertCard(await api('/api/tasks/' + record.task.id)); }
        catch (error) {
          if (error.status !== 404) throw error;
          record.element.remove(); cards[record.task.kind].delete(record.task.id);
        }
      }));
      updateList('mm02'); updateList('bom');
      updateQueue(snapshots[0].queue);
      pageError.hidden = true;
    } catch (error) { showError(error); }
    finally {
      refreshInFlight = false;
      if (refreshAgain) { refreshAgain = false; scheduleRefresh(); }
    }
  }

  function scheduleRefresh() {
    clearTimeout(refreshTimer);
    refreshTimer = setTimeout(refresh, 150);
  }

  for (const kind of ['mm02', 'bom']) {
    document.getElementById(kind + '-more').addEventListener('click', async event => {
      const button = event.currentTarget;
      button.disabled = true;
      try {
        const snapshot = await api('/api/tasks?kind=' + kind + '&before=' + historyCursor[kind]);
        snapshot.tasks.forEach(upsertCard);
        updateList(kind);
        historyCursor[kind] = snapshot.next_cursor;
        historyLoaded[kind] = true;
        button.hidden = !historyCursor[kind];
      } catch (error) { showError(error); }
      finally { button.disabled = false; }
    });
  }

  function connect() {
    socket = new WebSocket((location.protocol === 'https:' ? 'wss://' : 'ws://') + location.host + '/ws/tasks');
    const label = document.getElementById('connection-label');
    socket.onopen = () => { label.textContent = '● อัปเดตสด'; label.classList.add('connected'); scheduleRefresh(); };
    socket.onmessage = scheduleRefresh;
    socket.onclose = () => { label.textContent = 'กำลังเชื่อมต่อใหม่…'; label.classList.remove('connected'); setTimeout(connect, 3000); };
    socket.onerror = () => socket.close();
  }
  refresh();
  connect();
  setInterval(() => { if (!socket || socket.readyState !== WebSocket.OPEN) refresh(); }, 3000);
})();
