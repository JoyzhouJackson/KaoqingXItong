import { request } from './client.js';

const get = (id) => document.getElementById(id);
const pageLabels = {
  dashboard: '审核看板', imports: '导入与核对', records: '考勤记录',
  issues: '异常核实', exports: '导出与备份', guide: '使用流程',
};
const kinds = {
  people: '人员名单', gates: '闸机基础表', punches: '2.1 原始打卡',
  makeup: '3.1 补卡', overtime: '6.4 加班', leave: '请假', outings: '外出报备',
};
const statuses = { pending: '待核实', excluded: '已排除', confirmed: '确认异常' };
const recordFields = {
  people: [['person_type', '人员类别']],
  gates: [['at', '闸机时间'], ['channel', '通道'], ['direction', '方向'], ['result', '结果']],
  punches: [['day', '日期'], ['times', '原始打卡时间'], ['shift', '班次']],
  makeup: [['day', '考勤日期'], ['at', '补卡时间'], ['submitted', '提交时间'], ['notes', '说明']],
  overtime: [['start', '开始时间'], ['end', '结束时间']],
  leave: [['start', '开始时间'], ['end', '结束时间']],
  outings: [['start', '外出时间'], ['end', '实际返回时间'], ['reason', '事由'], ['supervisor', '负责人']],
};
const fieldLabels = {
  ...Object.fromEntries(Object.values(recordFields).flat()),
  employee: '工号', name: '姓名', response_id: '报备编号', _ref: '来源位置',
  _source: '来源位置', notes: '说明', stamp: '时间', reviewer: '核实人', note: '依据', file: '文件',
};
const dateKeys = new Set(['start', 'end', 'at', 'submitted', 'stamp', 'created', 'reviewed_at']);
const state = {
  page: 'dashboard', runId: '', runs: [], recordsRun: '', overviewRequest: 0,
  listings: {
    records: { revision: 0, rows: [], page: 1, kind: 'people' },
    issues: { revision: 0, rows: [], page: 1, runId: '' },
  },
};

function make(tag, content, className) {
  const item = document.createElement(tag);
  if (content != null) item.textContent = content;
  if (className) item.className = className;
  return item;
}

function makeButton(label, className, name, value) {
  const item = make('button', label, className);
  item.type = 'button';
  if (name) item.dataset[name] = value;
  return item;
}

function appendOptions(select, entries) {
  for (const [value, label] of Object.entries(entries)) select.add(new Option(label, value));
}

function formValues(form) {
  return Object.fromEntries(new FormData(form));
}

function currentMonth() {
  const calendar = new Intl.DateTimeFormat('zh-CN', { year: 'numeric', month: '2-digit', timeZone: 'Asia/Shanghai' });
  const parts = calendar.formatToParts(new Date());
  const year = parts.find((part) => part.type === 'year').value;
  const month = parts.find((part) => part.type === 'month').value;
  return year + '-' + month;
}

function number(value) {
  return value == null ? '—' : Number(value).toLocaleString('zh-CN');
}

function stamp(value) {
  if (!value) return '—';
  return String(value).replace('T', ' ').replace(/(?:\+08:00|Z)$/, '');
}

function display(value, key) {
  if (value == null || value === '') return '—';
  if (key === 'person_type') return { 1: '车间', 2: '办公室' }[value] || String(value);
  if (key === 'direction') return { in: '进', out: '出' }[value] || String(value);
  if (Array.isArray(value)) return value.length ? value.map((item) => display(item, key === 'times' ? 'at' : '')).join('、') : '—';
  if (typeof value === 'object') return JSON.stringify(value, null, 2);
  if (dateKeys.has(key)) return stamp(value);
  return String(value);
}

function showMessage(target, message = '', error = false) {
  target.hidden = !message;
  target.textContent = message;
  target.classList.toggle('error', error);
}

function notice(text, error = false) {
  showMessage(get('notice'), text, error);
}

function apiMessages(data, fallback) {
  return data.messages?.length ? data.messages.join('\n') : fallback;
}

async function withControl(button, text, action, target = get('notice')) {
  const initial = button.textContent;
  button.disabled = true;
  button.textContent = text;
  showMessage(target);
  try {
    await action();
  } catch (error) {
    showMessage(target, error.message, true);
  } finally {
    button.disabled = false;
    button.textContent = initial;
  }
}

function uploadData(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener('load', () => {
      const value = String(reader.result);
      resolve({ name: file.name, base64: value.slice(value.indexOf(',') + 1) });
    });
    reader.addEventListener('error', () => reject(new Error('无法读取文件 ' + file.name + '。')));
    reader.readAsDataURL(file);
  });
}

function periodLabel(run) {
  return run.start + ' 至 ' + run.end;
}

function runOption(run) {
  return periodLabel(run) + ' · ' + stamp(run.at).slice(0, 16) + ' · #' + run.id;
}

function updateRunSelectors(runs, selected) {
  for (const select of document.querySelectorAll('.run-picker')) {
    select.replaceChildren();
    if (!runs.length) select.add(new Option('暂无已审核时间段', ''));
    for (const run of runs) select.add(new Option(runOption(run), run.id));
    select.disabled = !runs.length;
    select.value = selected;
  }
  get('download-run').disabled = !runs.length;
  get('preview-email').disabled = !runs.length;
  get('download-email').disabled = !runs.length;
}

function statistic(label, count, name, value, className = '') {
  const option = makeButton('', ('stat ' + className).trim(), name, value);
  option.append(make('span', label), make('strong', number(count)));
  return option;
}

function rowMessage(body, columns, message, error = false) {
  const row = make('tr');
  const cell = make('td', message, error ? 'table-message error' : 'table-message');
  cell.colSpan = columns;
  row.append(cell);
  body.replaceChildren(row);
}

function renderUploadTable(target, files, emptyMessage) {
  if (!files.length) {
    rowMessage(target, 4, emptyMessage);
    return;
  }
  const rows = files.map((file) => {
    const row = make('tr');
    const title = make('td');
    if (file.file_id) title.append(makeButton(file.filename, 'text-button', 'source', file.file_id));
    else title.textContent = file.filename;
    row.append(
      make('td', stamp(file.created)),
      title,
      make('td', (file.kinds || []).map((kind) => kinds[kind]).filter(Boolean).join('、') || '—'),
      make('td', number(file.rows), 'right'),
    );
    return row;
  });
  target.replaceChildren(...rows);
}

function renderOverview(data) {
  const { run, runs, stats, batches } = data;
  const month = currentMonth();
  state.runId = run ? String(run.id) : '';
  state.runs = runs;
  updateRunSelectors(runs, state.runId);
  get('run-metadata').textContent = run ? ('运行时间 ' + stamp(run.at)) : '';
  get('dashboard-empty').hidden = Boolean(run);
  get('dashboard-empty-action').hidden = Boolean(run);
  get('dashboard-empty-title').textContent = '还没有核对结果';
  get('dashboard-empty-help').textContent = '导入考勤文件，选择起止日期并运行核对。';
  get('dashboard-data').hidden = !run;
  get('dashboard-action').hidden = !run;
  if (run) {
    get('people-stats').replaceChildren(
      statistic('总人数', stats.people, 'records', 'people'),
      statistic('2.1 有原始打卡的人数', stats.with_attendance, 'records', 'punches'),
    );
    get('issue-stats').replaceChildren(...Object.entries(statuses).map(([status, label]) =>
      statistic(label, stats.issues[status], 'issues', status, status)));
  }
  get('import-month').textContent = month;
  const current = batches.filter((file) => (file.month || String(file.created).slice(0, 7)) === month);
  const history = batches.filter((file) => (file.month || String(file.created).slice(0, 7)) !== month);
  renderUploadTable(get('current-uploads'), current, '本月暂无导入文件。');
  renderUploadTable(get('past-uploads'), history, '暂无历史导入文件。');
  get('history-count').textContent = history.length + ' 个文件';
}

async function loadOverview(runId = state.runId) {
  const revision = ++state.overviewRequest;
  const data = await request('overview', { params: runId ? { run_id: runId } : {} });
  if (revision === state.overviewRequest) renderOverview(data);
}

function reportError(error) {
  notice(error.message, true);
}

function selectPage(page, anchor) {
  if (!Object.hasOwn(pageLabels, page)) return;
  state.page = page;
  for (const name of Object.keys(pageLabels)) get(name).hidden = name !== page;
  for (const nav of document.querySelectorAll('[data-page]')) {
    if (nav.dataset.page === page) nav.setAttribute('aria-current', 'page');
    else nav.removeAttribute('aria-current');
  }
  get('breadcrumb').textContent = pageLabels[page];
  notice();
  if (anchor) get(anchor)?.scrollIntoView({ block: 'start' });
  else window.scrollTo(0, 0);
  if (page === 'records' || page === 'issues') void loadListing(page);
}

function setRecordsScope(runId = '') {
  state.recordsRun = runId;
  const run = state.runs.find((item) => String(item.id) === runId);
  get('records-scope').hidden = !run;
  get('records-scope-text').textContent = run ? '本次核对 ' + periodLabel(run) : '';
}

function columnFor(kind) {
  return recordFields[kind] || recordFields.people;
}

function recordHeader(kind) {
  const keys = ['人员', ...columnFor(kind).map(([, label]) => label), '操作'];
  const row = make('tr');
  for (const label of keys) {
    const heading = make('th', label);
    heading.scope = 'col';
    row.append(heading);
  }
  get('records-head').replaceChildren(row);
  return keys.length;
}

function personCell(record) {
  const td = make('td', record.name || record.employee || '—');
  if (record.name && record.employee) td.append(make('span', record.employee, 'quiet'));
  return td;
}

function renderRecords({ rows, kind }) {
  const body = get('records-body');
  const keys = columnFor(kind);
  if (!rows.length) {
    rowMessage(body, keys.length + 2, '未找到符合条件的记录。');
    return;
  }
  body.replaceChildren(...rows.map((entry, index) => {
    const row = make('tr');
    row.append(personCell(entry));
    for (const [key] of keys) {
      const cell = make('td');
      if (kind === 'outings' && key === 'end' && !entry.end) cell.append(make('span', '待补实际返回', 'tag pending'));
      else cell.textContent = display(entry[key], key);
      row.append(cell);
    }
    const action = make('td');
    action.append(makeButton('查看来源', 'text-button', 'record', index));
    row.append(action);
    return row;
  }));
}

function renderIssues({ rows }) {
  const body = get('issues-body');
  if (!rows.length) {
    rowMessage(body, 6, state.runId ? '未找到符合条件的异常。' : '暂无已审核时间段。');
    return;
  }
  body.replaceChildren(...rows.map((entry, index) => {
    const row = make('tr', null, 'issue-row');
    const status = make('td');
    const key = Object.hasOwn(statuses, entry.status) ? entry.status : 'pending';
    status.append(make('span', statuses[key], 'tag ' + key));
    const action = make('td');
    const editor = makeButton('查看与核实', 'text-button', 'issue', index);
    editor.setAttribute('aria-expanded', 'false');
    row.addEventListener('click', (event) => {
      if (!event.target.closest('button, a')) toggleIssue(editor, index);
    });
    action.append(editor);
    row.append(
      make('td', entry.day || '—'), personCell(entry), make('td', kinds[entry.kind] || '—'),
      make('td', entry.title || '—'), status, action,
    );
    return row;
  }));
}

function renderPager(view, total, page, size) {
  const pages = Math.max(1, Math.ceil(total / size));
  const controls = make('div');
  for (const [label, next, disabled] of [
    ['上一页', page - 1, page <= 1], ['下一页', page + 1, page >= pages],
  ]) {
    const button = makeButton(label, 'secondary', 'pagination', view);
    button.dataset.number = next;
    button.disabled = disabled;
    controls.append(button);
  }
  get(view + '-pager').replaceChildren(make('span', '共 ' + number(total) + ' 条 · 第 ' + page + ' / ' + pages + ' 页'), controls);
}

async function loadListing(view, page = 1) {
  const listing = state.listings[view];
  const revision = ++listing.revision;
  const params = { ...formValues(get(view + '-filter')), page };
  if (view === 'records' && state.recordsRun) params.run_id = state.recordsRun;
  const cols = view === 'records' ? recordHeader(params.kind) : 6;
  const body = get(view + '-body');
  rowMessage(body, cols, '正在读取…');
  get(view + '-pager').replaceChildren();
  try {
    const data = await request(view, { params });
    if (listing.revision !== revision) return;
    const last = Math.max(1, Math.ceil(data.total / data.page_size));
    if (page > last) {
      await loadListing(view, last);
      return;
    }
    Object.assign(listing, { rows: data.rows, page: data.page, kind: params.kind, runId: params.run_id || '' });
    if (view === 'records') renderRecords(listing);
    else renderIssues(listing);
    renderPager(view, data.total, data.page, data.page_size);
  } catch (error) {
    if (listing.revision === revision) rowMessage(body, cols, error.message, true);
  }
}

function detailsList(entries) {
  const list = make('dl', null, 'details-list');
  for (const [key, value] of entries) list.append(make('dt', key), make('dd', value));
  return list;
}

function showRecord(index) {
  const { rows, kind } = state.listings.records;
  const row = rows[index];
  if (!row) return;
  get('record-dialog-title').textContent = kinds[kind] + '详情';
  get('record-dialog-meta').textContent = [row.name, row.employee].filter(Boolean).join(' · ');
  const fields = new Map(columnFor(kind));
  const entries = Object.entries(row).filter(([key]) => key !== 'name' && key !== 'employee').map(([key, value]) => [
    fields.get(key) || fieldLabels[key] || key,
    kind === 'outings' && key === 'end' && !value ? '待补实际返回' : display(value, key),
  ]);
  get('record-detail').replaceChildren(detailsList(entries));
  get('record-dialog').showModal();
}

function createEvidence(evidence) {
  const details = make('details', null, 'evidence');
  details.open = true;
  const content = make('div');
  for (const source of Array.isArray(evidence) ? evidence : []) {
    content.append(make('p', display(source), 'evidence-line'));
  }
  if (!content.childElementCount) content.append(make('p', '无附带记录。', 'quiet'));
  details.append(make('summary', '核对证据'), content);
  return details;
}

function reviewHistory(entries) {
  const details = make('details', null, 'evidence');
  const content = make('div');
  for (const entry of entries) {
    content.append(make('p', [stamp(entry.stamp), statuses[entry.status], entry.reviewer, entry.note].filter(Boolean).join(' · '), 'evidence-line'));
  }
  details.append(make('summary', '核实历史'), content);
  return details;
}

function labelControl(title, control) {
  const label = make('label');
  label.append(make('span', title), control);
  return label;
}

function createReviewForm(issue, runId) {
  const form = make('form');
  const fields = make('div', null, 'review-fields');
  const status = make('select');
  status.add(new Option('请选择', ''));
  appendOptions(status, { excluded: statuses.excluded, confirmed: statuses.confirmed });
  status.value = issue.status === 'pending' ? '' : issue.status;
  status.required = true;
  const note = make('textarea', issue.note || '');
  note.value = issue.note || '';
  note.required = true;
  note.rows = 2;
  note.maxLength = 2500;
  note.placeholder = '填写排除或确认异常的依据';
  const save = make('button', '保存核实结论', 'primary');
  save.type = 'submit';
  fields.append(labelControl('核实结论', status), labelControl('核实依据', note), save);
  const message = make('div', null, 'notice inline');
  message.hidden = true;
  message.setAttribute('role', 'status');
  form.append(fields, message);
  form.addEventListener('submit', (event) => {
    event.preventDefault();
    if (!note.value.trim()) {
      showMessage(message, '请填写核实依据。', true);
      note.focus();
      return;
    }
    const body = { id: issue.id, run_id: runId, status: status.value, note: note.value.trim(), fingerprint: issue.fingerprint };
    void withControl(save, '保存中…', async () => {
      await request('review', { method: 'POST', body });
      hideEmail();
      await loadOverview();
      if (state.page === 'issues') {
        await loadListing('issues', state.listings.issues.page);
        notice('核实结论已保存。');
      }
    }, message);
  });
  return form;
}

function toggleIssue(button, index) {
  const listing = state.listings.issues;
  const issue = listing.rows[index];
  if (!issue) return;
  const opened = button.getAttribute('aria-expanded') === 'true';
  const body = get('issues-body');
  body.querySelector('.review-row')?.remove();
  body.querySelector('[aria-expanded="true"]')?.setAttribute('aria-expanded', 'false');
  if (opened) return;
  const row = make('tr', null, 'review-row');
  const cell = make('td');
  cell.colSpan = 6;
  if (issue.detail) cell.append(make('p', issue.detail, 'review-detail'));
  cell.append(createEvidence(issue.evidence));
  if (issue.review_history?.length) cell.append(reviewHistory(issue.review_history));
  cell.append(createReviewForm(issue, listing.runId));
  row.append(cell);
  button.closest('tr').after(row);
  button.setAttribute('aria-expanded', 'true');
}

function saveFile({ name, blob }) {
  const url = URL.createObjectURL(blob);
  const link = make('a');
  link.download = name;
  link.href = url;
  link.hidden = true;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 15000);
}

function exportFile(type) {
  return request('export', { params: { type, run_id: get('exports-run').value } });
}

function hideEmail() {
  get('email-content').hidden = true;
  get('email-text').value = '';
}

async function copyText() {
  const field = get('email-text');
  try {
    await navigator.clipboard.writeText(field.value);
    notice('已复制邮件正文。');
  } catch {
    field.focus();
    field.select();
    notice('邮件正文已选中，请按 Ctrl+C 复制。');
  }
}

function validateDates(form) {
  const start = form.elements.start;
  const end = form.elements.end;
  end.setCustomValidity(start.value && end.value && start.value > end.value ? '结束日期不得早于开始日期。' : '');
  return form.reportValidity();
}

function resetFilters(page) {
  get(page + '-filter').reset();
  if (page === 'issues') get('issues-run').value = state.runId;
  if (page === 'records') get('records-kind').value = 'people';
}

function bindForms() {
  const importForm = get('import-form');
  importForm.addEventListener('submit', (event) => {
    event.preventDefault();
    const files = [...importForm.elements.files.files];
    const kind = importForm.elements.kind.value;
    const feedback = get('import-result');
    if (files.length > 25) {
      showMessage(feedback, '每次最多选择 25 个文件。', true);
      return;
    }
    void withControl(event.submitter, '导入中…', async () => {
      const result = await request('import', { method: 'POST', body: { files: await Promise.all(files.map(uploadData)), kind } });
      showMessage(feedback, apiMessages(result, '文件已导入。'));
      if ([...importForm.elements.files.files].every((file, index) => file === files[index]) &&
          importForm.elements.files.files.length === files.length) importForm.elements.files.value = '';
      await loadOverview();
    }, feedback);
  });

  const auditForm = get('audit-form');
  auditForm.addEventListener('submit', (event) => {
    event.preventDefault();
    if (!validateDates(auditForm)) return;
    const body = formValues(auditForm);
    get('open-run').hidden = true;
    const feedback = get('audit-result');
    void withControl(event.submitter, '正在核对…', async () => {
      const result = await request('audit', { method: 'POST', body });
      get('open-run').dataset.runId = result.id;
      get('open-run').hidden = false;
      showMessage(feedback, apiMessages(result, '核对已完成。'));
      hideEmail();
      await loadOverview(result.id);
    }, feedback);
  });

  for (const form of [auditForm, get('records-filter')]) {
    form.addEventListener('input', (event) => {
      if (event.target.name === 'start' || event.target.name === 'end') form.elements.end.setCustomValidity('');
    });
  }
  for (const view of ['records', 'issues']) {
    get(view + '-filter').addEventListener('submit', (event) => {
      event.preventDefault();
      if (view !== 'records' || validateDates(event.currentTarget)) void loadListing(view);
    });
  }

  const restoreForm = get('restore-form');
  restoreForm.addEventListener('submit', (event) => {
    event.preventDefault();
    const file = restoreForm.elements.file.files[0];
    const mode = restoreForm.elements.mode.value;
    if (mode === 'replace' && !window.confirm('替换会清除当前工作区的数据。请确认已保存所需备份，并使用选中的文件恢复。是否继续？')) return;
    void withControl(event.submitter, '恢复中…', async () => {
      const { base64 } = await uploadData(file);
      const result = await request('restore', { method: 'POST', body: { base64, mode, confirm: true } });
      restoreForm.reset();
      hideEmail();
      if (mode === 'replace') setRecordsScope();
      await loadOverview(mode === 'replace' ? '' : state.runId);
      notice(apiMessages(result, '已恢复本地工作区。'));
    });
  });
}

function bindNavigation() {
  document.addEventListener('click', (event) => {
    const button = event.target.closest('button');
    if (!button) return;
    const { page, go, anchor, records, issues, record, issue, pagination, reset, source, runId } = button.dataset;
    if (runId) {
      void withControl(button, '读取中…', async () => {
        await loadOverview(runId);
        selectPage('dashboard');
      });
    } else if (page || go) {
      selectPage(page || go, anchor);
    } else if (records) {
      resetFilters('records');
      setRecordsScope(state.runId);
      get('records-kind').value = records;
      selectPage('records');
    } else if (issues !== undefined) {
      resetFilters('issues');
      get('issues-status').value = issues;
      selectPage('issues');
    } else if (reset) {
      resetFilters(reset);
      void loadListing(reset);
    } else if (pagination) {
      void loadListing(pagination, Number(button.dataset.number));
    } else if (record !== undefined) {
      showRecord(Number(record));
    } else if (issue !== undefined) {
      toggleIssue(button, Number(issue));
    } else if (source) {
      void withControl(button, '读取中…', async () => {
        saveFile(await request('source', { params: { id: source } }));
      });
    }
  });

  for (const select of document.querySelectorAll('.run-picker')) {
    select.addEventListener('change', async () => {
      hideEmail();
      try {
        await loadOverview(select.value);
        if (state.page === 'issues') await loadListing('issues');
      } catch (error) {
        reportError(error);
      }
    });
  }
  get('clear-records-scope').addEventListener('click', () => {
    setRecordsScope();
    void loadListing('records');
  });
  get('record-close').addEventListener('click', () => get('record-dialog').close());
  get('import-kind').addEventListener('change', (event) => {
    get('import-help').textContent = event.target.value === 'outings'
      ? '外出报备表使用实际返回时间。留空时会标记待补。'
      : '建议保留原表头。支持 Excel（.xlsx、.xlsm）。';
  });
}

function bindExports() {
  for (const [id, type] of [['download-run', 'run'], ['download-email', 'email'], ['download-backup', 'backup']]) {
    get(id).addEventListener('click', (event) => {
      void withControl(event.currentTarget, '生成中…', async () => saveFile(await exportFile(type)));
    });
  }
  get('preview-email').addEventListener('click', (event) => {
    const run = get('exports-run').value;
    void withControl(event.currentTarget, '生成中…', async () => {
      const { blob } = await exportFile('email');
      const text = await blob.text();
      if (get('exports-run').value !== run) return;
      get('email-text').value = text;
      get('email-content').hidden = false;
    });
  });
  get('copy-email').addEventListener('click', copyText);
}

appendOptions(get('import-kind'), kinds);
appendOptions(get('records-kind'), kinds);
appendOptions(get('issues-kind'), Object.fromEntries(Object.entries(kinds).filter(([kind]) => kind !== 'people')));
appendOptions(get('issues-status'), statuses);
updateRunSelectors([], '');
bindForms();
bindNavigation();
bindExports();
rowMessage(get('current-uploads'), 4, '正在读取…');
rowMessage(get('past-uploads'), 4, '正在读取…');
void loadOverview().then(() => {
  if (state.page === 'issues') void loadListing('issues');
}).catch((error) => {
  get('dashboard-empty').hidden = true;
  get('dashboard-action').hidden = false;
  reportError(error);
});
