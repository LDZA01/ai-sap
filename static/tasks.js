'use strict';

(() => {
  const formats = {paper: 'Paper Y/N', vendor: 'Vendor', raw_paper_vendor: 'Raw Paper Vendor', raw_paper_country: 'Raw Paper Country', edgeband_vendor: 'Edgeband Vendor', country_region: 'Country/Region Key', melamine_color: 'Melamine Color', hpl_color_code: 'HPL Color code', info_record_tolerance: 'Info Record - Tolerance · ME12', info_record_flag: 'Info Record - Flag · ME15', min_max_stock: 'Min-Max Stock', bom: 'SAP BOM Upload'};
  const inputTemplates = JSON.parse(document.getElementById('input-template-specs').textContent);
  const flagActionLabels = {on: 'ตั้ง Flag', off: 'ยกเลิก Flag', keep: 'ไม่เปลี่ยน'};
  const stateLabels = {queued: 'รอคิว', running: 'กำลังทำ', stopping: 'กำลังหยุด…', completed: 'เสร็จแล้ว', stopped: 'หยุดแล้ว', cancelled: 'ยกเลิกแล้ว', failed: 'เกิดข้อผิดพลาด', interrupted: 'งานถูกขัดจังหวะ'};
  const activeStates = new Set(['queued', 'running', 'stopping']);
  formats.zp02 = 'ZP02 – Customer / Your Reference / Material · VK11';
  formats.zpd6 = 'ZPD6 – Customer / Your Reference · VK11';
  formats.zpda = 'ZPDA – Customer / Material · VK11';
  formats.zpl3_material = 'ZPL3 – Material · VK11';
  formats.zpdi = 'ZPDI – Price Grp / Cust.Group / Prd.Type / Prd.Cat / Emission / Color.Grp · VK11';
  formats.zpl1 = 'ZPL1 – HPL-Prd.Type / Plate / Thickness / Width(Ft) / Length(Ft) / ColorGrp · VK11';
  formats.zpl1_mfb = 'ZPL1 – Prd.Type / Prd.Cat / Emission / Thickness / W.(FT) / L.(FT) / Col.Grp · VK11';
  formats.zpl3 = 'ZPL3 – HPL-Cust / Your Ref. / Prd.Type / Plate / Thick / W / L / ColGrp / SPC · VK11';
  formats.zpl3_mfb = 'ZPL3 – Cust / Your Ref. / Prd.Type / Prd.Cat / Emis / Thick / W. / L. / Col.Grp / SPC · VK11';
  formats.miro_simulate = 'MIRO · Simulate';
  formats.miro_post = 'MIRO · Post';
  const miroForm = document.getElementById('form-miro');
  const pploadingdateForm = document.getElementById('pploadingdate-config-form');
  formats.pploadingdate = 'PPLoadingDate · Webapp + SAP Update';
  const kinds = ['mm02', 'bom', 'pricing', ...(miroForm ? ['miro'] : []), ...(pploadingdateForm ? ['pploadingdate'] : [])];
  const tabHashes = {mm02: '#updates', bom: '#bom', pricing: '#pricing', miro: '#miro', pploadingdate: '#pploadingdate'};
  const cards = Object.fromEntries(kinds.map(kind => [kind, new Map()]));
  const historyCursor = Object.fromEntries(kinds.map(kind => [kind, null]));
  const historyLoaded = Object.fromEntries(kinds.map(kind => [kind, false]));
  const template = document.getElementById('task-template');
  const pageError = document.getElementById('page-error');
  const deleteDialog = document.getElementById('delete-dialog');
  const deleteConfirm = document.getElementById('delete-dialog-confirm');
  const deleteError = document.getElementById('delete-dialog-error');
  let pendingDelete = null;
  let deletingTask = false;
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

  function closeDeleteDialog() {
    if (deletingTask) return;
    deleteDialog.close();
    pendingDelete = null;
    document.body.classList.remove('modal-open');
  }

  function openDeleteDialog(record) {
    if (deleteDialog.open || activeStates.has(record.task.state)) return;
    pendingDelete = record;
    const task = record.task;
    document.getElementById('delete-task-meta').textContent = 'Task #' + task.seq + ' · ' + formats[task.format_name];
    document.getElementById('delete-task-filename').textContent = task.filename;
    document.getElementById('delete-dialog-note').textContent = task.kind === 'pploadingdate'
      ? 'ลบไฟล์ผลและ Log ของ Task นี้ · ไฟล์ต้นฉบับยังอยู่ใน Source Folder'
      : 'รวมไฟล์ต้นฉบับ Excel ผลลัพธ์ รายละเอียดทุกรายการ และ log · ดาวน์โหลดไฟล์ที่ต้องการเก็บก่อนยืนยันลบ';
    deleteError.hidden = true;
    deleteError.textContent = '';
    deleteConfirm.textContent = 'ลบงานและไฟล์';
    deleteDialog.showModal();
    document.body.classList.add('modal-open');
  }

  deleteDialog.querySelectorAll('[data-delete-cancel]').forEach(button => {
    button.addEventListener('click', closeDeleteDialog);
  });
  deleteDialog.addEventListener('cancel', event => {
    event.preventDefault();
    closeDeleteDialog();
  });
  deleteDialog.addEventListener('click', event => {
    if (event.target !== deleteDialog) return;
    const bounds = deleteDialog.getBoundingClientRect();
    if (event.clientX < bounds.left || event.clientX > bounds.right || event.clientY < bounds.top || event.clientY > bounds.bottom) closeDeleteDialog();
  });
  deleteConfirm.addEventListener('click', async () => {
    if (deletingTask || !pendingDelete) return;
    const record = pendingDelete;
    const task = record.task;
    const cardButton = record.element.querySelector('.delete-button');
    let deleted = false;
    deletingTask = true;
    cardButton.disabled = true;
    deleteDialog.setAttribute('aria-busy', 'true');
    deleteDialog.querySelectorAll('button').forEach(button => { button.disabled = true; });
    deleteConfirm.textContent = 'กำลังลบ…';
    deleteError.hidden = true;
    try {
      await api('/api/tasks/' + task.id, {method: 'DELETE'});
      record.element.remove();
      cards[task.kind].delete(task.id);
      updateList(task.kind);
      deleted = true;
    } catch (error) {
      deleteError.textContent = error.message;
      deleteError.hidden = false;
    } finally {
      deletingTask = false;
      cardButton.disabled = false;
      deleteDialog.removeAttribute('aria-busy');
      deleteDialog.querySelectorAll('button').forEach(button => { button.disabled = false; });
      deleteConfirm.textContent = 'ลบงานและไฟล์';
      if (deleted) closeDeleteDialog();
    }
    if (deleted) {
      // The opener was removed; return keyboard focus to its task list heading.
      const heading = document.querySelector('#panel-' + task.kind + ' .task-list-heading h3');
      heading.tabIndex = -1;
      heading.focus({preventScroll: true});
      await refresh();
    }
  });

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
    kinds.forEach(name => { document.getElementById('panel-' + name).hidden = name !== kind; });
    const hash = tabHashes[kind];
    if (location.hash !== hash) history.replaceState(null, '', hash);
  }

  document.querySelectorAll('[data-tab]').forEach(button => {
    button.addEventListener('click', () => selectTab(button.dataset.tab));
    button.addEventListener('keydown', event => {
      if (['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) {
        event.preventDefault();
        const index = kinds.indexOf(button.dataset.tab);
        const kind = event.key === 'Home' ? kinds[0] : event.key === 'End' ? kinds[kinds.length - 1]
          : kinds[(index + (event.key === 'ArrowRight' ? 1 : -1) + kinds.length) % kinds.length];
        selectTab(kind, true);
      }
    });
  });
  function selectTabFromHash() {
    // The first tab covers MM02, ME12 and ME15; legacy #mm02 links also open it.
    selectTab(kinds.find(kind => tabHashes[kind] === location.hash) || 'mm02');
  }
  window.addEventListener('hashchange', selectTabFromHash);
  selectTabFromHash();

  document.querySelectorAll('form[data-kind]').forEach(form => {
    const kind = form.dataset.kind;
    const validateButton = form.querySelector('.validate-button');
    const addButton = form.querySelector('.add-button');
    const fields = [...form.querySelectorAll('input, select')];
    const rowLimit = form.elements.namedItem('row_limit');
    const flagFields = [...form.querySelectorAll('[name="flag_complete"], [name="flag_purchasing_org"]')];
    let revision = 0;
    let validatedRevision = null;
    let validating = false;
    let submitting = false;

    function isPreviewFormat() {
      return kind === 'pricing' && form.elements.format_name.selectedOptions[0].dataset.preview === 'true';
    }

    function updateColumns() {
      if (kind === 'mm02') {
        const format = form.elements.format_name.value;
        const isInfoRecord = format === 'info_record_tolerance';
        const isInfoRecordFlag = format === 'info_record_flag';
        const flagSettings = document.getElementById('me15-flag-actions');
        flagSettings.hidden = !isInfoRecordFlag;
        flagSettings.disabled = !isInfoRecordFlag || submitting;
        const isMinMaxStock = format === 'min_max_stock';
        const spec = inputTemplates[format];
        document.getElementById('mm02-columns').textContent = 'คอลัมน์: ' + spec.headers.join(', ');
        const templateLink = document.getElementById('mm02-template-download');
        templateLink.href = '/api/templates/' + encodeURIComponent(format);
        templateLink.textContent = '↓ ดาวน์โหลด Template · ' + spec.title;
        document.getElementById('update-title').textContent = isInfoRecord || isInfoRecordFlag ? spec.title : isMinMaxStock ? 'Min-Max Stock' : 'Characteristic Update';
        document.getElementById('update-transaction').textContent = isInfoRecordFlag ? 'ME15' : isInfoRecord ? 'ME12' : 'MM02';
        document.getElementById('update-file-label').textContent = isInfoRecord || isInfoRecordFlag ? 'Info Record Excel' : isMinMaxStock ? 'Min-Max Stock Excel' : 'Characteristic Excel';
        document.getElementById('update-description').textContent = isInfoRecordFlag
          ? 'ตั้งหรือยกเลิก Deletion Flag ตามตัวเลือกของ task · Info Rec. และ POrg จำเป็น · Material / Supplier / Plnt เว้นว่างได้'
          : isInfoRecord
          ? 'อัปเดต tolerance และ Tax Code จาก Excel · Plnt เว้นว่างได้ · Tax Code ว่างจะคงค่าเดิมใน SAP'
          : isMinMaxStock ? 'อัปเดต Min และ Max ของ Material โดยใช้ Plant ของแต่ละแถวจากไฟล์ Excel'
          : 'อัปเดตค่า classification จาก Excel เพิ่มงาน type เดิมเข้าคิวได้ระหว่างรัน';
      } else if (kind === 'pricing') {
        const selected = form.elements.format_name.selectedOptions[0];
        const zpd6 = selected.value === 'zpd6';
        const zpl1 = selected.value === 'zpl1';
        const zpl3 = selected.value === 'zpl3';
        const mfb = selected.value === 'zpl3_mfb';
        const zpl1mfb = selected.value === 'zpl1_mfb';
        const zpdi = selected.value === 'zpdi';
        const zpda = selected.value === 'zpda';
        const material = selected.value === 'zpl3_material';
        const pricingFormat = material ? 'zpl3_material' : zpda ? 'zpda' : zpdi ? 'zpdi' : zpl1mfb ? 'zpl1_mfb' : mfb ? 'zpl3_mfb' : zpl3 ? 'zpl3' : zpl1 ? 'zpl1' : zpd6 ? 'zpd6' : 'zp02';
        const pricingLabel = material ? 'ZPL3 Material' : zpl1mfb ? 'ZPL1 MFB' : mfb ? 'ZPL3 MFB' : pricingFormat.toUpperCase();
        document.getElementById('pricing-file-label').textContent = pricingLabel + ' Excel';
        const template = document.getElementById('pricing-template-download');
        template.href = '/api/templates/' + pricingFormat;
        template.textContent = '↓ ดาวน์โหลด Template · ' + pricingLabel;
        document.getElementById('pricing-layout-guide').textContent = material
          ? 'ชีต ZPL3-material · ข้อมูลเริ่ม A2 · Material / Amount / วันที่จำเป็น · THB / 1 PC · ไม่ใช้ Customer/Ref'
          : zpda
          ? 'ชีต ZPDA · Customer B4 จำเป็น · ไม่ใช้ Agent · ข้อมูลเริ่มแถว 11 · Amount 5 = ส่วนลด 5% (SAP ใส่เครื่องหมายลบให้)'
          : zpdi
          ? 'ชีต ZPDI · คีย์ 6 ช่อง · ข้อมูลเริ่มแถว 11 · Amount 30 = ส่วนลด 30% (SAP ใส่เครื่องหมายลบให้)'
          : zpl1mfb
          ? 'ชีต ZPL1 · คีย์ 7 ช่อง · THB / 1 PC · ไม่ใช้ Customer/Ref/Special · ข้อมูลเริ่มแถว 11'
          : mfb
          ? 'Template ใหม่: Customer B1 / Ref B2 · ข้อมูลเริ่ม A4 · รองรับไฟล์เดิมที่เริ่ม F4 · Special เว้นว่างได้'
          : zpl3
          ? 'ชีต adjust HPL · Customer B1 / Ref B2 จำเป็น (ไฟล์เดิม G1/G2) · ข้อมูลเริ่ม A4 · PF Grade ว่างใช้ 0 · Special เว้นว่างได้ · THB / 1 PC'
          : zpl1
          ? 'ชีต ZPL1 · คีย์ HPL 6 ช่อง · ราคา 1 PC · ข้อมูลเริ่มแถว 11'
          : zpd6
          ? 'ชีต ZPD6 - Cust - Ref · Customer ที่ B1 · Reference แต่ละแถว · amount เช่น 5 = 5% · ข้อมูลเริ่มแถว 4'
          : 'ชีต ZP02_Upload · Customer ที่ B1 · Reference ที่ B2 · ข้อมูลเริ่มแถว 4';
        const preview = isPreviewFormat();
        document.getElementById('pricing-combination').textContent = 'Key Combination: ' + selected.dataset.combination;
        form.elements.format_name.title = selected.textContent;
        document.getElementById('pricing-preview').hidden = !preview;
        document.getElementById('pricing-input-guide').hidden = preview;
        document.getElementById('pricing-template-download').hidden = preview;
        document.getElementById('pricing-template-preview').hidden = !preview;
        form.elements.pricing_file.disabled = preview || submitting;
        rowLimit.disabled = preview || submitting;
      }
      updateButtons();
    }

    function updateButtons() {
      const ready = validatedRevision === revision;
      const limitValid = !rowLimit || rowLimit.validity.valid;
      const flagActive = kind === 'mm02' && form.elements.format_name.value === 'info_record_flag';
      const flagsValid = !flagActive || flagFields.some(field => field.value !== 'keep');
      const preview = isPreviewFormat();
      if (flagFields.length) flagFields[0].setCustomValidity(flagsValid ? '' : 'กรุณาเลือกตั้งหรือยกเลิก Flag อย่างน้อยหนึ่งช่อง');
      form.setAttribute('aria-busy', String(validating || submitting));
      validateButton.disabled = preview || validating || submitting;
      validateButton.title = preview ? 'Key Combination นี้อยู่ระหว่างเตรียมรองรับ' : '';
      validateButton.textContent = validating ? 'กำลังตรวจ…' : 'ตรวจไฟล์';
      addButton.disabled = preview || !ready || !limitValid || !flagsValid || validating || submitting;
      addButton.textContent = submitting ? 'กำลังเพิ่ม…' : '＋ เพิ่มเข้าคิว';
      addButton.title = preview ? 'Key Combination นี้อยู่ระหว่างเตรียมรองรับ'
        : !ready ? 'ตรวจไฟล์ให้ผ่านก่อนเพิ่มเข้าคิว'
        : !limitValid ? 'Row Limit ต้องเป็นจำนวนเต็มตั้งแต่ 1 ขึ้นไป หรือเว้นว่างเพื่อทำทั้งหมด'
        : !flagsValid ? 'กรุณาเลือกตั้งหรือยกเลิก Flag อย่างน้อยหนึ่งช่อง' : '';
    }

    function invalidateValidation() {
      revision += 1;
      validatedRevision = null;
      form.querySelector('.form-notice').hidden = true;
      updateButtons();
    }

    for (const eventName of ['input', 'change']) {
      form.addEventListener(eventName, event => {
        if (event.target === rowLimit || flagFields.includes(event.target)) {
          updateButtons();
          return;
        }
        if (rowLimit) rowLimit.value = '';
        invalidateValidation();
        updateColumns();
      });
    }
    form.addEventListener('reset', () => {
      invalidateValidation();
      // The reset event runs before the controls return to their default values.
      queueMicrotask(updateColumns);
    });
    updateButtons();
    updateColumns();

    validateButton.addEventListener('click', async () => {
      if (isPreviewFormat() || validating || submitting) return;
      validatedRevision = null;
      updateButtons();
      // Check the workbooks independently of the editable run limit.
      if (!fields.filter(field => field !== rowLimit).every(field => field.reportValidity())) return;
      const checkingRevision = revision;
      validating = true;
      updateButtons();
      notice(form, 'กำลังตรวจไฟล์…');
      try {
        const data = new FormData(form);
        // Count the entire workbook even if a smaller limit was entered earlier.
        data.delete('row_limit');
        const validateUrl = {mm02: '/characteristic/validate', bom: '/validate', pricing: '/pricing/validate'}[kind];
        const body = await api(validateUrl, {method: 'POST', body: data});
        if (checkingRevision !== revision) {
          notice(form, 'ข้อมูลมีการเปลี่ยนแปลง กรุณาตรวจไฟล์อีกครั้ง', true);
          return;
        }
        if (body.ok === true) {
          if (rowLimit) rowLimit.value = String(body.total);
          validatedRevision = checkingRevision;
          notice(form, 'ตรวจไฟล์ผ่าน · ' + body.total + (kind !== 'bom'
            ? ' แถว · เติม Row Limit แล้ว แก้จำนวนและเพิ่มเข้าคิวได้เลย'
            : ' กลุ่ม BOM · เพิ่มเข้าคิวได้'));
        } else {
          notice(form, body.errors.join('\n'), true);
        }
      } catch (error) { notice(form, error.message, true); }
      finally { validating = false; updateButtons(); }
    });
    form.addEventListener('submit', async event => {
      event.preventDefault();
      if (isPreviewFormat() || validating || submitting) return;
      if (validatedRevision !== revision) {
        notice(form, 'กรุณาตรวจไฟล์ให้ผ่านก่อนเพิ่มเข้าคิว', true);
        validateButton.focus();
        return;
      }
      if (!form.reportValidity()) return;
      // Capture the validated controls before disabling them during the upload.
      const data = new FormData(form);
      if (data.get('row_limit') === '') data.delete('row_limit');
      const disabledFields = fields.map(field => field.disabled);
      submitting = true;
      fields.forEach(field => { field.disabled = true; });
      updateButtons();
      try {
        const body = await api('/api/tasks/' + kind, {method: 'POST', body: data});
        form.reset();
        updateColumns();
        upsertCard(body.task);
        updateList(kind);
        notice(form, 'เพิ่ม task #' + body.task.seq + ' แล้ว เพิ่มงานถัดไปได้เลย');
        await refresh();
      } catch (error) {
        validatedRevision = null;
        notice(form, error.message, true);
      } finally {
        submitting = false;
        fields.forEach((field, index) => { field.disabled = disabledFields[index]; });
        updateColumns();
        updateButtons();
      }
    });
  });

  if (miroForm) {
    const settingsForm = document.getElementById('miro-settings-form');
    const profileForm = document.getElementById('sap-profile-form');
    const profileTable = document.getElementById('sap-profile-table');
    const profileTableBody = profileTable.querySelector('tbody');
    const profileEmpty = document.getElementById('sap-profile-empty');
    const sapConfigDialog = document.getElementById('sap-config-dialog');
    const sapConfigOpen = document.getElementById('sap-config-open');
    const sapConfigClose = document.getElementById('sap-config-close');
    const jobForm = document.getElementById('miro-job-form');
    const jobsDialog = document.getElementById('jobs-dialog');
    const jobsOpen = document.getElementById('jobs-open');
    const jobsClose = document.getElementById('jobs-close');
    const jobsProgram = document.getElementById('jobs-program');
    const jobTable = document.getElementById('miro-job-table');
    const disableJob = document.getElementById('miro-disable-job');
    const addButton = miroForm.querySelector('.add-button');
    const runProfile = miroForm.elements.profile_id;
    const editProfile = profileForm.elements.id;
    let profiles = [];
    let jobs = [];
    let sourceConfigured = false;
    let submittingMiro = false;
    let miroRequestKey = null;
    let savingJob = false;
    let loadingCentralProfiles = false;

    const jsonOptions = (method, value) => ({method, headers: {'Content-Type': 'application/json'}, body: JSON.stringify(value)});
    const setMiroButton = () => { addButton.disabled = submittingMiro || !sourceConfigured || !runProfile.value; };

    function showJobProgram() {
      const selected = jobsProgram.value;
      document.getElementById('jobs-miro-panel').hidden = selected !== 'miro';
      document.getElementById('jobs-pploadingdate-panel').hidden = selected !== 'pploadingdate';
      if (selected === 'miro') refreshJobs();
      else window.dispatchEvent(new Event('pploadingdate-jobs-refresh'));
    }

    jobsOpen.addEventListener('click', () => {
      if (!jobsDialog.open) jobsDialog.showModal();
      showJobProgram();
    });
    jobsClose.addEventListener('click', () => jobsDialog.close());
    jobsDialog.addEventListener('click', event => {
      if (event.target === jobsDialog) jobsDialog.close();
    });
    jobsProgram.addEventListener('change', showJobProgram);

    sapConfigOpen.addEventListener('click', async () => {
      if (!sapConfigDialog.open) sapConfigDialog.showModal();
      if (loadingCentralProfiles) return;
      loadingCentralProfiles = true;
      profileForm.querySelector('button[type="submit"]').disabled = true;
      const currentProfile = editProfile.value;
      try {
        const result = await api('/api/sap/profiles');
        refreshMiroProfiles(result.profiles || [], currentProfile || undefined);
        renderSapProfileTable(result.profiles || []);
      } catch (error) {
        notice(profileForm, error.message, true);
      } finally {
        loadingCentralProfiles = false;
        profileForm.querySelector('button[type="submit"]').disabled = false;
      }
    });
    sapConfigClose.addEventListener('click', () => sapConfigDialog.close());
    sapConfigDialog.addEventListener('click', event => {
      if (event.target === sapConfigDialog) sapConfigDialog.close();
    });


    function updateInvoiceLimit(form) {
      const {invoice_scope: scope, row_limit: limit} = form.elements;
      limit.disabled = scope.value === 'all';
      limit.closest('label').hidden = limit.disabled;
    }

    function miroRunData(form) {
      const {invoice_scope: scope, row_limit: limit, ...data} = Object.fromEntries(new FormData(form));
      data.row_limit = scope === 'all' ? null : Number(limit);
      return data;
    }

    const describeInvoiceScope = limit => limit === null ? 'สำหรับใบที่ยังไม่มีผลทั้งหมดในไฟล์' : `สูงสุด ${limit} ใบ`;
    for (const form of [miroForm, jobForm]) {
      form.elements.invoice_scope.addEventListener('change', () => updateInvoiceLimit(form));
      updateInvoiceLimit(form);
    }

    function refreshMiroSettings(settings) {
      settingsForm.elements.source_folder.value = settings.source_folder;
      settingsForm.elements.destination_folder.value = settings.destination_folder;
      settingsForm.elements.sharepoint_output_url.value = settings.sharepoint_output_url || '';
      settingsForm.elements.webhook_url.value = '';
      settingsForm.elements.webhook_url.placeholder = settings.teams_configured ? 'บันทึกแล้ว · เว้นว่างเพื่อใช้ค่าเดิม' : 'วาง Webhook จาก Teams Workflows';
      settingsForm.elements.clear_webhook.checked = false;
      sourceConfigured = Boolean(settings.source_folder && settings.destination_folder);
      document.getElementById('miro-source-display').textContent = sourceConfigured
        ? settings.source_folder + '\\STOInvoice.xlsx' : 'บันทึกโฟลเดอร์ใน MIRO Config ก่อนเพิ่มเข้าคิว';
      setMiroButton();
    }

    function loadMiroProfile() {
      const profile = profiles.find(item => item.id === editProfile.value);
      for (const name of ['display_name', 'sap_logon_path', 'connection_name', 'environment', 'client', 'username', 'language', 'credential_mode']) {
        profileForm.elements[name].value = profile?.[name] ?? ({environment: 'PRD', client: '240', language: 'EN', credential_mode: 'windows_credential_manager'}[name] || '');
      }
      profileForm.elements.password.value = '';
      profileForm.elements.password.disabled = profileForm.elements.credential_mode.value === 'prompt_each_run';
    }

    function renderSapProfileTable(items) {
      profileTableBody.replaceChildren();
      profileTable.hidden = !items.length;
      profileEmpty.hidden = items.length > 0;
      const newestFirst = [...items].sort((first, second) =>
        (Number(second.created_at) || 0) - (Number(first.created_at) || 0));
      for (const item of newestFirst) {
        const row = document.createElement('tr');
        const name = document.createElement('td');
        const system = document.createElement('td');
        const user = document.createElement('td');
        const added = document.createElement('td');
        const status = document.createElement('td');
        const action = document.createElement('td');
        name.textContent = item.display_name;
        system.textContent = item.environment + ' / ' + item.client;
        user.textContent = item.username;
        added.textContent = item.created_at
          ? new Date(item.created_at * 1000).toLocaleString('th-TH', {
            year: 'numeric', month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit',
          })
          : 'ข้อมูลเดิม · ไม่ทราบวันที่';
        status.textContent = item.ready ? 'พร้อมใช้' : item.credential_mode === 'prompt_each_run'
          ? 'ถามรหัสผ่านที่ Worker' : 'ตรวจ Config';
        const editButton = document.createElement('button');
        editButton.type = 'button';
        editButton.className = 'button secondary sap-profile-edit';
        editButton.textContent = 'แก้ไข';
        editButton.addEventListener('click', () => {
          editProfile.value = item.id;
          loadMiroProfile();
          profileForm.scrollIntoView({behavior: 'smooth', block: 'start'});
          profileForm.elements.display_name.focus({preventScroll: true});
        });
        action.append(editButton);
        row.append(name, system, user, added, status, action);
        profileTableBody.append(row);
      }
    }

    function refreshMiroProfiles(items, selected) {
      profiles = items;
      const current = runProfile.value;
      runProfile.replaceChildren(new Option('เลือก SAP Profile', ''));
      editProfile.replaceChildren(new Option('เพิ่ม SAP Profile ใหม่', ''));
      for (const item of profiles) {
        const label = `${item.display_name} · ${item.environment}/${item.client}`;
        runProfile.add(new Option(label, item.id));
        editProfile.add(new Option(label, item.id));
      }
      runProfile.value = selected || current || '';
      editProfile.value = selected || '';
      loadMiroProfile();
      setMiroButton();
      const jobProfile = jobForm.elements.profile_id;
      const selectedJobProfile = jobProfile.value;
      const schedulable = profiles.filter(item => item.credential_mode === 'windows_credential_manager');
      jobProfile.replaceChildren(new Option('เลือก Profile ที่บันทึกรหัสผ่าน', ''), ...schedulable.map(item =>
        new Option(`${item.display_name} · ${item.environment}/${item.client}`, item.id)));
      jobProfile.value = selectedJobProfile;
    }

    editProfile.addEventListener('change', loadMiroProfile);
    profileForm.elements.credential_mode.addEventListener('change', () => {
      profileForm.elements.password.disabled = profileForm.elements.credential_mode.value === 'prompt_each_run';
    });
    miroForm.addEventListener('input', () => { miroRequestKey = null; setMiroButton(); });

    settingsForm.addEventListener('submit', async event => {
      event.preventDefault();
      const button = event.submitter;
      button.disabled = true;
      const data = Object.fromEntries(new FormData(settingsForm));
      data.clear_webhook = settingsForm.elements.clear_webhook.checked;
      try {
        refreshMiroSettings(await api('/api/miro/config', jsonOptions('PUT', data)));
        notice(settingsForm, 'บันทึก MIRO Config แล้ว');
      } catch (error) { notice(settingsForm, error.message, true); }
      finally { button.disabled = false; }
    });

    profileForm.addEventListener('submit', async event => {
      event.preventDefault();
      const button = event.submitter;
      button.disabled = true;
      const data = Object.fromEntries(new FormData(profileForm));
      try {
        const profile = await api('/api/sap/profiles', jsonOptions('PUT', data));
        const updatedProfiles = [...profiles.filter(item => item.id !== profile.id), profile];
        refreshMiroProfiles(updatedProfiles, profile.id);
        renderSapProfileTable(updatedProfiles);
        window.dispatchEvent(new CustomEvent('sap-profiles-updated', {detail: updatedProfiles}));
        miroRequestKey = null;
        notice(profileForm, 'บันทึก SAP Profile แล้ว');
      } catch (error) {
        profileForm.elements.password.value = '';
        notice(profileForm, error.message, true);
      } finally { button.disabled = false; }
    });

    miroForm.addEventListener('submit', async event => {
      event.preventDefault();
      if (submittingMiro || addButton.disabled || !miroForm.reportValidity()) return;
      const data = miroRunData(miroForm);
      if (data.mode === 'miro_post') {
        const label = runProfile.selectedOptions[0].textContent;
        const scope = describeInvoiceScope(data.row_limit);
        if (!window.confirm(`เพิ่มงาน Post เอกสารจริงใน ${label} ${scope} ใช่ไหม?\n\nเมื่อบันทึกผลครบตามที่เลือก โปรแกรมจะลบ STOInvoice.xlsx จาก Source Folder และเก็บสำเนาทั้งไฟล์ไว้ใน Destination Folder`)) return;
        data.post_confirmed = true;
      }
      if (!miroRequestKey) {
        const randomBytes = crypto.getRandomValues(new Uint8Array(16));
        miroRequestKey = Array.from(randomBytes, byte => byte.toString(16).padStart(2, '0')).join('');
      }
      data.request_key = miroRequestKey;
      submittingMiro = true;
      setMiroButton();
      try {
        const body = await api('/api/tasks/miro', jsonOptions('POST', data));
        miroRequestKey = null;
        upsertCard(body.task);
        updateList('miro');
        notice(miroForm, 'เพิ่ม MIRO Task #' + body.task.seq + ' เข้าคิวแล้ว');
        await refresh();
      } catch (error) { notice(miroForm, error.message, true); }
      finally { submittingMiro = false; setMiroButton(); }
    });

    api('/api/miro/config').then(({settings, profiles}) => {
      refreshMiroSettings(settings);
      refreshMiroProfiles(profiles);
    }).catch(error => notice(miroForm, error.message, true));

    const jobDate = new Intl.DateTimeFormat('th-TH', {
      timeZone: 'Asia/Bangkok', dateStyle: 'medium', timeStyle: 'short', hourCycle: 'h23',
    });
    const weekdays = ['จ.', 'อ.', 'พ.', 'พฤ.', 'ศ.', 'ส.', 'อา.'];

    function loadJob() {
      const saved = jobs.find(job => job.id === jobForm.elements.id.value);
      jobForm.elements.name.value = saved?.name || '';
      jobForm.elements.profile_id.value = saved?.profile_id || '';
      jobForm.elements.time.value = saved?.time || '';
      jobForm.elements.mode.value = saved?.mode || 'miro_simulate';
      jobForm.elements.invoice_scope.value = saved?.row_limit === null ? 'all' : 'limited';
      jobForm.elements.row_limit.value = saved?.row_limit ?? 3;
      updateInvoiceLimit(jobForm);
      jobForm.elements.enabled.checked = Boolean(saved?.enabled);
      const days = new Set(saved?.days || [0, 1, 2, 3, 4]);
      for (const input of jobForm.querySelectorAll('[name="days"]')) input.checked = days.has(Number(input.value));
      disableJob.hidden = !saved?.enabled;
    }

    function addJobCell(row, title, detail) {
      const cell = row.insertCell();
      const primary = document.createElement('span');
      primary.className = 'miro-job-primary';
      primary.textContent = title;
      cell.append(primary);
      if (detail) {
        const secondary = document.createElement('span');
        secondary.className = 'miro-job-detail';
        secondary.textContent = detail;
        cell.append(secondary);
      }
    }

    function showJobs(updated, selection) {
      const select = jobForm.elements.id;
      const current = selection ?? select.value;
      const listChanged = JSON.stringify(jobs) !== JSON.stringify(updated);
      if (JSON.stringify(jobs.map(({id, name}) => [id, name])) !== JSON.stringify(updated.map(({id, name}) => [id, name]))) {
        select.replaceChildren(new Option('เพิ่ม MIRO Job ใหม่', ''), ...updated.map(job => new Option(job.name, job.id)));
      } else if (!select.options.length) {
        select.add(new Option('เพิ่ม MIRO Job ใหม่', ''));
      }
      jobs = updated;
      select.value = current;
      if (selection !== undefined) loadJob();
      disableJob.hidden = !jobs.find(job => job.id === select.value)?.enabled;
      if (!listChanged) return;

      const rows = updated.map(job => {
        const row = document.createElement('tr');
        const lastStatus = {queued: 'เพิ่มเข้าคิวแล้ว', waiting: 'รอไฟล์หรือการตั้งค่า', missed: 'ข้ามรอบนี้', cancelled: 'หยุด Job'}[job.last_status];
        const last = [job.last_slot ? jobDate.format(job.last_slot * 1000) : '',
          job.last_task_seq ? 'Task #' + job.last_task_seq : '', job.last_detail].filter(Boolean).join(' · ');
        const scope = job.row_limit === null ? 'ทั้งหมด' : `${job.row_limit} ใบ`;
        addJobCell(row, job.name, `${job.days.map(day => weekdays[day]).join(' ')} · ${job.time} น.`);
        addJobCell(row, job.profile_name || 'ไม่พบ Profile', `${job.mode === 'miro_post' ? 'Post เอกสารจริง' : 'Simulate'} · ${scope}`);
        addJobCell(row, job.next_at ? `${jobDate.format(job.next_at * 1000)} น.` : 'ปิดใช้งาน');
        addJobCell(row, lastStatus || 'ยังไม่มีผล', last);

        const edit = document.createElement('button');
        edit.type = 'button';
        edit.className = 'button secondary miro-job-edit';
        edit.textContent = 'แก้ไข';
        edit.setAttribute('aria-label', `แก้ไข Job ${job.name}`);
        edit.addEventListener('click', () => {
          select.value = job.id;
          loadJob();
          jobForm.elements.time.focus();
        });
        row.insertCell().append(edit);
        return row;
      });
      jobTable.querySelector('tbody').replaceChildren(...rows);
      jobTable.hidden = !updated.length;
    }

    async function refreshJobs() {
      if (savingJob || !jobsDialog.open || jobsProgram.value !== 'miro') return;
      try {
        const data = await api('/api/miro/schedules');
        if (!savingJob) showJobs(data.jobs);
      } catch (error) { notice(jobForm, error.message, true); }
    }

    setInterval(refreshJobs, 10000);
    jobForm.elements.id.addEventListener('change', loadJob);
    jobForm.addEventListener('submit', async event => {
      event.preventDefault();
      if (savingJob || !jobForm.reportValidity()) return;
      const data = miroRunData(jobForm);
      const selectedDays = Array.from(jobForm.querySelectorAll('[name="days"]:checked'));
      data.days = selectedDays.map(input => Number(input.value));
      if (!data.days.length) { notice(jobForm, 'เลือกอย่างน้อยหนึ่งวันสำหรับ MIRO Job', true); return; }
      data.enabled = jobForm.elements.enabled.checked;
      if (data.enabled && data.mode === 'miro_post') {
        const profile = jobForm.elements.profile_id.selectedOptions[0].textContent;
        const scope = describeInvoiceScope(data.row_limit);
        if (!window.confirm(`เปิด Job เพื่อ Post เอกสารจริงอัตโนมัติใน ${profile} ${scope} เวลา ${data.time} ตามวันที่เลือกหรือไม่?\n\nเมื่อบันทึกผลครบตามที่เลือก โปรแกรมจะลบไฟล์จาก Input`)) return;
        data.post_confirmed = true;
      }
      savingJob = true;
      event.submitter.disabled = true;
      try {
        const saved = await api('/api/miro/schedules', jsonOptions('PUT', data));
        showJobs(saved.jobs, saved.id);
        notice(jobForm, data.enabled ? 'เปิด MIRO Job ตามเวลาที่เลือกแล้ว' : 'บันทึก MIRO Job แล้ว · ปิดใช้งานอยู่');
      } catch (error) { notice(jobForm, error.message, true); }
      finally { savingJob = false; event.submitter.disabled = false; }
    });

    disableJob.addEventListener('click', async () => {
      if (savingJob || !jobForm.elements.id.value) return;
      savingJob = true;
      disableJob.disabled = true;
      const selected = jobForm.elements.id.value;
      try {
        const data = await api(`/api/miro/schedules/${selected}/disable`, {method: 'POST'});
        showJobs(data.jobs, selected);
        notice(jobForm, 'หยุดเพิ่มงานตามเวลาแล้ว งานที่อยู่ในคิวตรวจได้จากการ์ดงาน');
      } catch (error) { notice(jobForm, error.message, true); }
      finally { savingJob = false; disableJob.disabled = false; }
    });
  }

  function updateQueue(queue) {
    document.getElementById('queue-title').textContent = queue.paused ? 'พักคิวอยู่' : queue.running ? 'กำลังทำงาน · รออีก ' + queue.waiting + ' tasks' : queue.waiting ? 'กำลังเตรียมงานถัดไป · รอ ' + queue.waiting + ' tasks' : 'คิวพร้อมรับงาน';
    document.getElementById('queue-subtitle').textContent = queue.paused ? (queue.running ? 'งานปัจจุบันทำต่อ งานถัดไปรอจนกดเริ่มคิว' : 'เพิ่ม task ได้ และกดเริ่มคิวเมื่อพร้อม') : 'ทุกโปรแกรมใช้คิวเดียวกัน เรียงตามลำดับที่เพิ่ม';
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

  async function loadRows(record, query = record.rowQuery) {
    if (record.loadingRows) return;
    record.loadingRows = true;
    const pageChanged = query !== record.rowQuery || record.rowsSignature === null;
    const navigation = record.element.querySelector('.row-navigation');
    navigation.querySelectorAll('button').forEach(button => { button.disabled = true; });
    const signature = record.task.processed + ':' + record.task.state;
    try {
      const data = await api('/api/tasks/' + record.task.id + '/rows' + query);
      const body = record.element.querySelector('tbody');
      const fragment = document.createDocumentFragment();
      for (const row of data.rows) {
        const tr = document.createElement('tr');
        const identifier = record.task.format_name === 'info_record_flag' ? (row.info_record || '—') : row.material;
        for (const value of [row.row_number, identifier, row.status]) {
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
      record.previousRowsCursor = data.previous_cursor;
      record.nextRowsCursor = data.next_cursor;
      record.rowQuery = data.next_cursor === null ? '' : query;
      const first = data.rows[0];
      const last = data.rows[data.rows.length - 1];
      record.element.querySelector('.details-note').textContent = first
        ? 'แถว ' + first.row_number + '–' + last.row_number + ' · ' + data.rows.length + ' รายการในหน้านี้ · เก็บผลทุกรายการจนกดลบงาน'
        : 'ยังไม่มีรายการที่ทำเสร็จ · เก็บผลทุกรายการจนกดลบงาน';
      if (pageChanged) record.element.querySelector('.table-wrap').scrollTop = 0;
      record.rowsSignature = signature;
    } catch (error) { showError(error); }
    finally {
      record.loadingRows = false;
      navigation.querySelector('.rows-older').disabled = record.previousRowsCursor === null;
      navigation.querySelector('.rows-newer').disabled = record.nextRowsCursor === null;
      navigation.querySelector('.rows-latest').disabled = record.rowQuery === '';
    }
  }

  function upsertCard(task) {
    const map = cards[task.kind];
    let record = map.get(task.id);
    if (!record) {
      const element = template.content.firstElementChild.cloneNode(true);
      element.dataset.taskId = task.id;
      record = {element, task, rowsSignature: null, loadingRows: false, rowQuery: '',
        previousRowsCursor: null, nextRowsCursor: null};
      map.set(task.id, record);
      element.querySelector('details').addEventListener('toggle', () => {
        if (element.querySelector('details').open) loadRows(record);
      });
      element.querySelector('.rows-older').addEventListener('click', () => {
        if (record.previousRowsCursor !== null) loadRows(record, '?before=' + record.previousRowsCursor);
      });
      element.querySelector('.rows-newer').addEventListener('click', () => {
        if (record.nextRowsCursor !== null) loadRows(record, '?after=' + record.nextRowsCursor);
      });
      element.querySelector('.rows-latest').addEventListener('click', () => loadRows(record, ''));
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
      element.querySelector('.delete-button').addEventListener('click', () => openDeleteDialog(record));
      element.querySelector('.miro-retry-teams').addEventListener('click', async event => {
        const button = event.currentTarget;
        button.disabled = true;
        try {
          const route = task.kind === 'pploadingdate' ? '/api/pploadingdate/tasks/' : '/api/miro/tasks/';
          await api(route + task.id + '/teams', {method: 'POST'});
          await refresh();
        } catch (error) { showError(error); }
        finally { button.disabled = false; }
      });
    }
    record.task = task;
    const element = record.element;
    element.className = 'task-card state-' + task.state;
    element.classList.toggle('has-errors', task.state === 'completed' && task.error > 0);
    element.querySelector('.task-number').textContent = 'Task #' + task.seq;
    element.querySelector('.task-type').textContent = formats[task.format_name];
    const identifierLabel = task.kind === 'pploadingdate' ? 'Production Order' : task.kind === 'miro' ? 'Billing Document' : task.format_name === 'info_record_flag' ? 'Info Rec.' : task.format_name === 'zpdi' ? 'Pricing Key' : ['zpl1_mfb', 'zpl3_mfb'].includes(task.format_name) ? 'MFB Key' : ['zpl1', 'zpl3'].includes(task.format_name) ? 'HPL Key' : task.format_name === 'zpd6' ? 'Reference' : 'Material';
    element.querySelector('.row-identifier-heading').textContent = identifierLabel;
    element.querySelector('.row-columns').textContent = 'Row · ' + identifierLabel + ' · Status';
    const flagSummary = element.querySelector('.task-flag-actions');
    flagSummary.hidden = task.format_name !== 'info_record_flag';
    if (!flagSummary.hidden) {
      flagSummary.textContent = 'Complete: ' + flagActionLabels[task.flag_complete || 'on']
        + ' · Purch. org.: ' + flagActionLabels[task.flag_purchasing_org || 'on'];
    }
    element.querySelector('.task-filename').textContent = task.filename;
    element.querySelector('.task-filename').id = 'task-name-' + task.id;
    element.setAttribute('aria-labelledby', 'task-name-' + task.id);
    element.querySelector('.task-meta').textContent = 'เพิ่มเมื่อ ' + formatTime(task.created_at) + (task.row_limit ? ' · จำกัด ' + task.row_limit + (task.kind === 'miro' ? ' ใบ' : ' แถว') : ' · ทั้งหมด') + (task.schedule_name ? ' · Job ' + task.schedule_name : '') + (task.started_at ? ' · เริ่ม ' + formatTime(task.started_at) : '') + (task.finished_at ? ' · จบ ' + formatTime(task.finished_at) : '');
    element.querySelector('.task-state').textContent = stateLabels[task.state] + (task.state === 'queued' && task.queue_position ? ' · ลำดับ ' + task.queue_position : task.state === 'completed' && task.error ? ' · มีข้อผิดพลาด' : '');
    const percent = task.total > 0 ? Math.min(100, Math.round(task.processed / task.total * 100)) : 0;
    element.querySelector('.progress-text').textContent = task.processed + ' / ' + task.total + (task.kind === 'bom' ? ' กลุ่ม BOM' : ' แถว');
    element.querySelector('.progress-percent').textContent = percent + '%';
    element.querySelector('.progress-fill').style.width = percent + '%';
    element.querySelector('.progress-track').setAttribute('aria-valuenow', String(percent));
    element.querySelector('.progress-track').setAttribute('aria-label', 'ความคืบหน้า Task #' + task.seq);
    for (const counter of ['success', 'error', 'skipped']) element.querySelector('[data-counter="' + counter + '"]').textContent = task[counter];
    const message = element.querySelector('.task-message');
    message.textContent = task.message || (task.state === 'queued' ? 'รอให้งานก่อนหน้าเสร็จ จะเริ่มให้อัตโนมัติเมื่อคิวพร้อม' : '');
    message.hidden = !message.textContent;
    const teams = element.querySelector('.miro-teams-status');
    teams.hidden = !task.teams_status;
    if (!teams.hidden) {
      teams.textContent = ({ready: 'พร้อมส่งลิงก์ผลเข้า Teams', pending: 'รอส่งเข้า Teams', sending: 'กำลังส่งเข้า Teams',
        sent: 'Teams Workflow รับคำขอแล้ว', failed: 'ส่งเข้า Teams ไม่สำเร็จ',
        unconfirmed: 'ตรวจแชตหรือประวัติ Workflow ก่อนส่งซ้ำ'}[task.teams_status] || '')
        + (task.teams_status !== 'sent' && task.teams_detail ? ' · ' + task.teams_detail : '');
      if (task.kind === 'pploadingdate' && task.teams_status === 'ready' && !task.teams_configured) {
        teams.textContent = 'บันทึก Teams Webhook ก่อนส่งผลเข้า Teams';
      }
    }
    element.querySelector('.miro-retry-teams').hidden = !['ready', 'failed', 'unconfirmed'].includes(task.teams_status)
      || (task.kind === 'pploadingdate' && task.teams_status === 'ready' && !task.teams_configured);
    for (const [selector, url] of [['.result-link', task.result_url], ['.log-link', task.log_url]]) {
      const link = element.querySelector(selector);
      link.hidden = !url;
      if (url) link.href = url;
      else link.removeAttribute('href');
    }
    const stop = element.querySelector('.stop-button');
    stop.hidden = !activeStates.has(task.state);
    stop.disabled = task.state === 'stopping';
    stop.textContent = task.state === 'queued' ? 'ยกเลิกงาน' : task.state === 'stopping' ? 'กำลังหยุด…' : 'หยุดงาน';
    element.querySelector('.delete-button').hidden = activeStates.has(task.state);
    const signature = task.processed + ':' + task.state;
    if (element.querySelector('details').open && record.rowsSignature !== signature) loadRows(record);
  }

  function updateList(kind) {
    const zones = document.getElementById(kind + '-cards');
    const records = [...cards[kind].values()];
    const groups = {running: [], queued: [], finished: []};
    for (const record of records) {
      const state = record.task.state;
      const group = state === 'running' || state === 'stopping' ? 'running' : state === 'queued' ? 'queued' : 'finished';
      groups[group].push(record);
    }
    const focusedControl = document.activeElement;
    const restoreFocus = zones.contains(focusedControl);
    for (const [name, groupRecords] of Object.entries(groups)) {
      const zone = zones.querySelector('[data-group="' + name + '"]');
      const list = zone.querySelector('.task-list');
      groupRecords.sort((a, b) => name === 'finished' ? b.task.seq - a.task.seq : a.task.seq - b.task.seq);
      groupRecords.forEach((record, index) => {
        // Keep the same card and its expanded row details when its status changes.
        if (list.children[index] !== record.element) list.insertBefore(record.element, list.children[index] || null);
      });
      zone.querySelector('[data-group-count]').textContent = groupRecords.length;
      zone.querySelector('[data-group-empty]').hidden = groupRecords.length > 0;
    }
    zones.hidden = records.length === 0;
    document.getElementById(kind + '-empty').hidden = records.length > 0;
    document.getElementById(kind + '-count').textContent = records.length;
    if (restoreFocus && focusedControl.isConnected && !focusedControl.hidden && document.activeElement !== focusedControl) {
      focusedControl.focus({preventScroll: true});
    }
  }

  async function refresh() {
    if (refreshInFlight) { refreshAgain = true; return; }
    refreshInFlight = true;
    try {
      const snapshots = await Promise.all(kinds.map(kind => api('/api/tasks?kind=' + kind)));
      const missingActive = [];
      snapshots.forEach((snapshot, index) => {
        const kind = kinds[index];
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
      kinds.forEach(updateList);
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

  for (const kind of kinds) {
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

  if (pploadingdateForm) {
    const filesSummary = document.getElementById('pploadingdate-files-summary');
    const filesTable = document.getElementById('pploadingdate-files-table');
    const filesBody = filesTable.querySelector('tbody');
    const filesEmpty = document.getElementById('pploadingdate-files-empty');
    const filesNotice = document.getElementById('pploadingdate-files-notice');
    const refreshFilesButton = document.getElementById('pploadingdate-refresh');
    const enqueueFilesButton = document.getElementById('pploadingdate-enqueue');
    const configNotice = pploadingdateForm.querySelector('.form-notice');
    const sapProfileSelect = pploadingdateForm.elements.namedItem('sap_profile_id');
    let pploadingdateConfig = null;
    let pploadingdateFiles = [];
    let loadingFiles = false;
    let savingConfig = false;
    let submittingFiles = false;
    const pploadingdateJobForm = document.getElementById('pploadingdate-job-form');
    const pploadingdateJobConfig = document.getElementById('pploadingdate-job-config');
    const pploadingdateJobTable = document.getElementById('pploadingdate-job-table');
    const pploadingdateDisableJob = document.getElementById('pploadingdate-disable-job');
    const pploadingdateJobProfile = pploadingdateJobForm.elements.profile_id;
    let pploadingdateJobs = [];
    let savingPploadingdateJob = false;

    function setPploadingdateNotice(element, message, isError = false) {
      element.textContent = message;
      element.classList.toggle('error', isError);
      element.hidden = !message;
    }

    function updatePploadingdateButtons() {
      const selectedSapProfile = pploadingdateConfig?.sap_profiles?.find(profile => profile.id === sapProfileSelect.value);
      const configReady = Boolean(pploadingdateConfig?.has_password && selectedSapProfile?.ready
        && pploadingdateConfig.sap_profile_id === sapProfileSelect.value);
      pploadingdateForm.setAttribute('aria-busy', String(savingConfig));
      pploadingdateForm.querySelector('button[type="submit"]').disabled = savingConfig
        || Boolean(sapProfileSelect.value && !selectedSapProfile?.ready);
      refreshFilesButton.disabled = loadingFiles || submittingFiles;
      enqueueFilesButton.disabled = (loadingFiles || submittingFiles || !pploadingdateFiles.length
        || !configReady);
      enqueueFilesButton.textContent = submittingFiles ? 'กำลังเพิ่มเข้าคิว…' : '＋ เพิ่มไฟล์ทั้งหมดเข้าคิว';
    }

    function updatePploadingdateJobConfig() {
      if (!pploadingdateConfig) {
        pploadingdateJobConfig.textContent = 'บันทึก PPLoadingDate Config ก่อนเปิด Job';
        return;
      }
      pploadingdateJobConfig.textContent = `Source: ${pploadingdateConfig.source_folder} · SAP Profile ของ Job เลือกแยกได้ · Webapp ${pploadingdateConfig.has_password ? 'พร้อม' : 'ยังไม่ได้บันทึกรหัสผ่าน'}`;
    }

    function loadPploadingdateJob() {
      const saved = pploadingdateJobs.find(item => item.id === pploadingdateJobForm.elements.id.value);
      pploadingdateJobForm.elements.name.value = saved?.name || '';
      pploadingdateJobProfile.value = saved?.profile_id || pploadingdateConfig?.sap_profile_id || '';
      pploadingdateJobForm.elements.time.value = saved?.time || '';
      pploadingdateJobForm.elements.enabled.checked = Boolean(saved?.enabled);
      const days = new Set(saved?.days || [0, 1, 2, 3, 4]);
      for (const input of pploadingdateJobForm.querySelectorAll('[name="days"]')) input.checked = days.has(Number(input.value));
      pploadingdateDisableJob.hidden = !saved?.enabled;
    }

    function renderPploadingdateJobs(updated, selection) {
      const select = pploadingdateJobForm.elements.id;
      const current = selection ?? select.value;
      if (JSON.stringify(pploadingdateJobs.map(({id, name}) => [id, name]))
          !== JSON.stringify(updated.map(({id, name}) => [id, name]))) {
        select.replaceChildren(new Option('เพิ่ม PP Loading Date Job ใหม่', ''), ...updated.map(job => new Option(job.name, job.id)));
      } else if (!select.options.length) {
        select.add(new Option('เพิ่ม PP Loading Date Job ใหม่', ''));
      }
      pploadingdateJobs = updated;
      select.value = current;
      if (selection !== undefined) loadPploadingdateJob();
      pploadingdateDisableJob.hidden = !pploadingdateJobs.find(job => job.id === select.value)?.enabled;

      const jobDate = new Intl.DateTimeFormat('th-TH', {
        timeZone: 'Asia/Bangkok', dateStyle: 'medium', timeStyle: 'short', hourCycle: 'h23',
      });
      const weekdays = ['จ.', 'อ.', 'พ.', 'พฤ.', 'ศ.', 'ส.', 'อา.'];
      const rows = updated.map(job => {
        const row = document.createElement('tr');
        const addCell = (title, detail) => {
          const cell = row.insertCell();
          const primary = document.createElement('span');
          primary.className = 'miro-job-primary';
          primary.textContent = title;
          cell.append(primary);
          if (detail) {
            const secondary = document.createElement('span');
            secondary.className = 'miro-job-detail';
            secondary.textContent = detail;
            cell.append(secondary);
          }
        };
        const lastStatus = {queued: 'เพิ่มเข้าคิวแล้ว', waiting: 'รอไฟล์หรือการตั้งค่า', missed: 'ข้ามรอบนี้', cancelled: 'หยุด Job'}[job.last_status];
        const last = [job.last_slot ? jobDate.format(job.last_slot * 1000) : '',
          job.last_task_seq ? 'Task #' + job.last_task_seq : '', job.last_detail].filter(Boolean).join(' · ');
        addCell(job.name, `${job.days.map(day => weekdays[day]).join(' ')} · ${job.time} น.`);
        addCell(job.profile_name || 'ไม่พบ Profile', 'Profile ของ Job');
        addCell(job.next_at ? `${jobDate.format(job.next_at * 1000)} น.` : 'ปิดใช้งาน');
        addCell(lastStatus || 'ยังไม่มีผล', last);
        const edit = document.createElement('button');
        edit.type = 'button';
        edit.className = 'button secondary miro-job-edit';
        edit.textContent = 'แก้ไข';
        edit.setAttribute('aria-label', `แก้ไข Job ${job.name}`);
        edit.addEventListener('click', () => {
          select.value = job.id;
          loadPploadingdateJob();
          pploadingdateJobForm.elements.time.focus();
        });
        row.insertCell().append(edit);
        return row;
      });
      pploadingdateJobTable.querySelector('tbody').replaceChildren(...rows);
      pploadingdateJobTable.hidden = !updated.length;
    }

    async function refreshPploadingdateJobs() {
      const dialog = document.getElementById('jobs-dialog');
      if (savingPploadingdateJob || !dialog.open || document.getElementById('jobs-program').value !== 'pploadingdate') return;
      try {
        const data = await api('/api/pploadingdate/schedules');
        if (!savingPploadingdateJob) renderPploadingdateJobs(data.jobs || []);
      } catch (error) { setPploadingdateNotice(pploadingdateJobForm.querySelector('.form-notice'), error.message, true); }
    }

    pploadingdateJobForm.elements.id.addEventListener('change', loadPploadingdateJob);
    window.addEventListener('pploadingdate-jobs-refresh', refreshPploadingdateJobs);
    setInterval(refreshPploadingdateJobs, 10000);
    pploadingdateJobForm.addEventListener('submit', async event => {
      event.preventDefault();
      if (savingPploadingdateJob || !pploadingdateJobForm.reportValidity()) return;
      const data = Object.fromEntries(new FormData(pploadingdateJobForm));
      data.days = [...pploadingdateJobForm.querySelectorAll('[name="days"]:checked')].map(input => Number(input.value));
      data.enabled = pploadingdateJobForm.elements.enabled.checked;
      if (!data.days.length) { setPploadingdateNotice(pploadingdateJobForm.querySelector('.form-notice'), 'เลือกอย่างน้อยหนึ่งวัน', true); return; }
      savingPploadingdateJob = true;
      event.submitter.disabled = true;
      try {
        const saved = await api('/api/pploadingdate/schedules', {
          method: 'PUT', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(data),
        });
        renderPploadingdateJobs(saved.jobs || [], saved.id);
        setPploadingdateNotice(pploadingdateJobForm.querySelector('.form-notice'),
          data.enabled ? 'เปิด PP Loading Date Job ตามเวลาที่เลือกแล้ว' : 'บันทึก Job แล้ว · ปิดใช้งานอยู่');
      } catch (error) { setPploadingdateNotice(pploadingdateJobForm.querySelector('.form-notice'), error.message, true); }
      finally { savingPploadingdateJob = false; event.submitter.disabled = false; }
    });

    pploadingdateDisableJob.addEventListener('click', async () => {
      if (savingPploadingdateJob || !pploadingdateJobForm.elements.id.value) return;
      savingPploadingdateJob = true;
      pploadingdateDisableJob.disabled = true;
      const selected = pploadingdateJobForm.elements.id.value;
      try {
        const data = await api(`/api/pploadingdate/schedules/${selected}/disable`, {method: 'POST'});
        renderPploadingdateJobs(data.jobs || [], selected);
        setPploadingdateNotice(pploadingdateJobForm.querySelector('.form-notice'), 'หยุดเพิ่มไฟล์ตามเวลาแล้ว · งานที่อยู่ในคิวยังทำต่อได้');
      } catch (error) { setPploadingdateNotice(pploadingdateJobForm.querySelector('.form-notice'), error.message, true); }
      finally { savingPploadingdateJob = false; pploadingdateDisableJob.disabled = false; }
    });

    function refreshPploadingdateSapProfiles(profiles, selectedProfile = sapProfileSelect.value) {
      sapProfileSelect.replaceChildren();
      const chooseProfile = document.createElement('option');
      chooseProfile.value = '';
      chooseProfile.textContent = 'เลือก SAP Profile';
      chooseProfile.disabled = true;
      sapProfileSelect.append(chooseProfile);
      for (const profile of profiles || []) {
        const option = document.createElement('option');
        option.value = profile.id;
        option.textContent = profile.display_name + ' · ' + profile.environment + '/' + profile.client
          + (profile.ready ? '' : ' · ตั้งค่าใน SAP Config ก่อน');
        option.disabled = !profile.ready;
        sapProfileSelect.append(option);
      }
      sapProfileSelect.value = selectedProfile || '';
      const savedJobProfile = pploadingdateJobs.find(job => job.id === pploadingdateJobForm.elements.id.value)?.profile_id;
      refreshPploadingdateJobProfiles(profiles, pploadingdateJobProfile.value || savedJobProfile || pploadingdateConfig?.sap_profile_id || '');
    }

    function refreshPploadingdateJobProfiles(profiles, selectedProfile = pploadingdateJobProfile.value) {
      pploadingdateJobProfile.replaceChildren(new Option('เลือก SAP Profile', ''));
      for (const profile of profiles || []) {
        const option = new Option(`${profile.display_name} · ${profile.environment}/${profile.client}${profile.ready ? '' : ' · ตั้งค่าใน SAP Config ก่อน'}`, profile.id);
        option.disabled = !profile.ready;
        pploadingdateJobProfile.add(option);
      }
      pploadingdateJobProfile.value = selectedProfile || '';
    }

    async function loadPploadingdateConfig() {
      try {
        const config = await api('/api/pploadingdate/config');
        pploadingdateConfig = config;
        updatePploadingdateJobConfig();
        refreshPploadingdateSapProfiles(config.sap_profiles, config.sap_profile_id);
        for (const name of ['source_folder', 'success_folder', 'webapp_url', 'webapp_username']) {
          pploadingdateForm.elements.namedItem(name).value = config[name] || '';
        }
        pploadingdateForm.elements.namedItem('password').value = '';
        pploadingdateForm.elements.namedItem('clear_password').checked = false;
        const webhookField = pploadingdateForm.elements.namedItem('webhook_url');
        webhookField.value = '';
        webhookField.placeholder = config.teams_configured ? 'บันทึกแล้ว · เว้นว่างเพื่อใช้ค่าเดิม' : 'วาง Webhook จาก Teams Workflows';
        pploadingdateForm.elements.namedItem('clear_webhook').checked = false;
        setPploadingdateNotice(configNotice, !config.sap_profiles?.some(profile => profile.ready)
          ? 'ไม่พบ SAP Profile ที่พร้อมใช้ ไปตั้งค่า SAP Profile และรหัสผ่านใน SAP Config ก่อน'
          : !config.has_password ? 'กรุณาบันทึก Webapp Username และรหัสผ่านก่อนเพิ่มงาน'
            : config.sap_profile_id ? 'เลือก SAP Profile นี้สำหรับทำ CO02, ZPPPN002 และ Save SAP' : 'เลือก SAP Profile แล้วกดบันทึก Config');
      } catch (error) {
        setPploadingdateNotice(configNotice, error.message, true);
      }
      updatePploadingdateButtons();
    }

    async function loadPploadingdateFiles() {
      loadingFiles = true;
      setPploadingdateNotice(filesNotice, '');
      filesSummary.textContent = 'กำลังอ่านรายการไฟล์…';
      updatePploadingdateButtons();
      try {
        const result = await api('/api/pploadingdate/files');
        pploadingdateFiles = result.files || [];
        filesBody.replaceChildren();
        for (const file of pploadingdateFiles) {
          const row = document.createElement('tr');
          const name = document.createElement('td');
          const size = document.createElement('td');
          const modified = document.createElement('td');
          name.textContent = file.filename;
          size.textContent = Number(file.size).toLocaleString() + ' B';
          modified.textContent = file.modified_at ? new Date(file.modified_at).toLocaleString() : '—';
          row.append(name, size, modified);
          filesBody.append(row);
        }
        filesTable.hidden = !pploadingdateFiles.length;
        filesEmpty.hidden = pploadingdateFiles.length > 0;
        filesSummary.textContent = pploadingdateFiles.length
          ? 'พบ ' + pploadingdateFiles.length + ' ไฟล์ .xlsx · เข้าคิวเรียงตามวันที่แก้ไขไฟล์ จากเก่าไปใหม่'
          : 'ยังไม่พบไฟล์ .xlsx ใน Source Folder';
      } catch (error) {
        pploadingdateFiles = [];
        filesTable.hidden = true;
        filesEmpty.hidden = true;
        filesSummary.textContent = 'อ่านรายการไฟล์ไม่สำเร็จ';
        setPploadingdateNotice(filesNotice, error.message, true);
      } finally {
        loadingFiles = false;
        updatePploadingdateButtons();
      }
    }

    pploadingdateForm.addEventListener('submit', async event => {
      event.preventDefault();
      if (savingConfig) return;
      savingConfig = true;
      updatePploadingdateButtons();
      setPploadingdateNotice(configNotice, 'กำลังบันทึก Config…');
      const body = Object.fromEntries(new FormData(pploadingdateForm).entries());
      body.clear_password = pploadingdateForm.elements.namedItem('clear_password').checked;
      body.clear_webhook = pploadingdateForm.elements.namedItem('clear_webhook').checked;
      try {
        const saved = await api('/api/pploadingdate/config', {
          method: 'PUT', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(body),
        });
        pploadingdateConfig = saved;
        updatePploadingdateJobConfig();
        pploadingdateForm.elements.namedItem('password').value = '';
        pploadingdateForm.elements.namedItem('clear_password').checked = false;
        const webhookField = pploadingdateForm.elements.namedItem('webhook_url');
        webhookField.value = '';
        webhookField.placeholder = saved.teams_configured ? 'บันทึกแล้ว · เว้นว่างเพื่อใช้ค่าเดิม' : 'วาง Webhook จาก Teams Workflows';
        pploadingdateForm.elements.namedItem('clear_webhook').checked = false;
        const configMessage = !saved.has_password
          ? 'บันทึก Config แล้ว กรุณาบันทึกรหัสผ่าน Webapp ก่อนเพิ่มงาน'
          : saved.sap_profile_id
            ? 'บันทึก Config แล้ว · SAP Profile พร้อมทำ CO02, ZPPPN002 และ Save SAP'
            : 'บันทึก Config แล้ว · เลือก SAP Profile ใน Job หรือใน Config ก่อนเพิ่มงานด้วยตนเอง';
        setPploadingdateNotice(configNotice, configMessage + (saved.teams_configured
          ? ' · Teams Webhook พร้อมใช้งาน' : ' · ยังไม่ได้ตั้งค่า Teams Webhook'));
      } catch (error) {
        setPploadingdateNotice(configNotice, error.message, true);
      } finally {
        savingConfig = false;
        updatePploadingdateButtons();
        await loadPploadingdateFiles();
      }
    });

    sapProfileSelect.addEventListener('change', updatePploadingdateButtons);
    window.addEventListener('sap-profiles-updated', event => {
      if (!pploadingdateConfig) return;
      pploadingdateConfig.sap_profiles = event.detail;
      refreshPploadingdateSapProfiles(event.detail, sapProfileSelect.value);
      updatePploadingdateButtons();
    });

    refreshFilesButton.addEventListener('click', loadPploadingdateFiles);
    enqueueFilesButton.addEventListener('click', async () => {
      if (submittingFiles || !pploadingdateFiles.length) return;
      submittingFiles = true;
      setPploadingdateNotice(filesNotice, 'กำลังเพิ่มไฟล์เข้าคิว…');
      updatePploadingdateButtons();
      try {
        const result = await api('/api/tasks/pploadingdate/import', {method: 'POST'});
        (result.tasks || []).forEach(upsertCard);
        updateList('pploadingdate');
        const added = (result.tasks || []).length;
        const existing = (result.already_queued || []).length;
        let message = added ? 'เพิ่ม ' + added + ' ไฟล์เข้าคิวแล้ว' : 'ไม่มีไฟล์ใหม่ที่ต้องเพิ่มเข้าคิว';
        if (existing) message += ' · ' + existing + ' ไฟล์มีงานในระบบอยู่แล้ว';
        if (result.errors?.length) message += ' · มี ' + result.errors.length + ' ไฟล์ที่ยังไม่พร้อม';
        setPploadingdateNotice(filesNotice, message, Boolean(result.errors?.length));
        await refresh();
        await loadPploadingdateFiles();
      } catch (error) {
        setPploadingdateNotice(filesNotice, error.message, true);
      } finally {
        submittingFiles = false;
        updatePploadingdateButtons();
      }
    });

    loadPploadingdateConfig();
    loadPploadingdateFiles();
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
