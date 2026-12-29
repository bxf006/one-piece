(function () {
  'use strict';
  const C = window.CurveCore;
  const XLSX = window.SheetReader;
  const R = window.CurveConfigStore, configStore = R?.create(window.indexedDB);
  const $ = id => {
    const element = document.getElementById(id);
    if (!element) throw new Error(`页面元素 #${id} 不存在`);
    return element;
  };
  const CONFIG_LABELS = { base: '基础', selection: '序列' };
  const state = { workbook: null, data: null, selected: new Set(), configs: [], active: null, baseActive: null, dirty: false, baseDirty: false, configType: 'selection', configNames: { base: '', selection: '' }, headerRule: null, averageDecimals: null, filename: '', zoom: [0, 100], axes: [], axisLimits: {}, axisAssignments: {}, axisRegions: {}, busy: false, storageWarning: false };
  Object.assign(state, { cloudConfigs: [], activeSources: {}, lastChoices: {}, loadingConfigs: true, configBusy: false, storageReady: false, storageError: '', cloudMessage: '正在读取云端配置…' });
  let configsReady;
  const activeKey = type => type === 'base' ? 'baseActive' : 'active';
  const dirtyKey = type => type === 'base' ? 'baseDirty' : 'dirty';
  const hover = { following: true, crosshair: true, labels: true, point: null };
  const interval = { enabled: false, bounds: null, metrics: new Set(), drag: null, cache: null, pending: false };
  const intervalLayout = { collapsed: false, width: null, columns: {}, customColumns: false };
  let intervalCopyPending = false;
  const INTERVAL_METRICS = { max: '最大值', min: '最小值', mean: '平均值' };
  let hoverPending = false, hoverEpoch = 0, pointer = null;
  let seriesFocusInside = false, activeHoverRow = null, hoverCardData = null, hoverCardSeries = [], hoverCardTime = null;
  const hoverCardRows = new Map();
  let toastTimer;
  function notify(message, error = false) {
    const box = $('toast'); box.textContent = message; box.classList.toggle('error', error); box.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(() => { box.hidden = true; }, error ? 9000 : 5000);
  }
  function busy(value) {
    state.busy = value; $('loading').hidden = !(value || state.configBusy); $('clear-data').disabled = value || !state.data;
    $('export-data').disabled = value || !state.data || !state.workbook;
    $('axis-region-settings').disabled = $('regex-settings').disabled = value; renderConfigs();
  }
  function configBusy(value) { state.configBusy = value; $('loading').hidden = !(state.busy || value); renderConfigs(); }
  function configLocked() { return state.configBusy || state.loadingConfigs; }
  function download(blob, filename) {
    const url = URL.createObjectURL(blob), a = document.createElement('a');
    a.href = url; a.download = filename; document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }
  async function exportData() {
    if (state.busy) return;
    if (!state.workbook || !state.data) return notify('请先载入数据，再导出 Excel。', true);
    const workbook = state.workbook;
    const base = Array.from(String(state.filename || '数据').replace(/\.[^.]+$/, '').replace(/[<>:"/\\|?*\u0000-\u001f]/g, '_').replace(/[. ]+$/g, '')).slice(0, 120).join('') || '数据';
    busy(true);
    try {
      const formatHeader = C.createHeaderFormatter(state.headerRule);
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      const bytes = await XLSX.writeExcelFile(workbook, { formatHeader });
      download(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${base}_导出.xlsx`);
      notify(`已导出 Excel，共 ${workbook.SheetNames.length} 个工作表。`);
    } catch (error) { console.error('[曲线分析工作台：Excel 导出]', error); notify(`Excel 导出失败：${error.message}`, true); }
    finally { busy(false); }
  }
  function reconcileProfiles(source) {
    const profiles = source === 'cloud' ? state.cloudConfigs : state.configs;
    for (const type of C.CONFIG_TYPES) {
      const active = state[activeKey(type)];
      if (!active || state.activeSources[type] !== source) continue;
      const current = profiles.find(c => c.type === type && c.name === active.name);
      if (!current) { state[activeKey(type)] = null; state.activeSources[type] = null; state[dirtyKey(type)] = false; }
      else if (JSON.stringify(current) !== JSON.stringify(active)) state[dirtyKey(type)] = true;
    }
  }
  async function reloadLocalProfiles() {
    const snapshot = await configStore.snapshot(); state.configs = snapshot.configs; state.lastChoices = snapshot.last;
    state.storageReady = true; state.storageError = ''; reconcileProfiles('local'); return snapshot;
  }
  function restoreChoices() {
    for (const type of C.CONFIG_TYPES) {
      const ref = state.lastChoices[type];
      if (!ref) continue;
      const profiles = ref.source === 'cloud' ? state.cloudConfigs : state.configs;
      const active = profiles.find(c => c.type === type && c.name === ref.name);
      if (!active) continue;
      state[activeKey(type)] = active; state.activeSources[type] = ref.source; state.configNames[type] = active.name;
    }
    $('config-name').value = state.configNames[state.configType];
    if (!C.defaultsReady) return;
    const axes = state.baseActive || C.getDefaults('base');
    $('time-mode').value = $('paste-time-mode').value = axes.timeMode; state.axisLimits = C.validateAxisLimits(axes.axisLimits); state.axisRegions = C.validateAxisRegions(axes.axisRegions);
    state.headerRule = C.validateHeaderRule(axes.headerRule); state.averageDecimals = C.validateAverageDecimals(axes.averageDecimals);
  }
  async function refreshCloud(initial = false) {
    if (!initial) { await configsReady; if (state.busy || configLocked()) return; configBusy(true); }
    try {
      if (window.location?.protocol === 'file:') throw new Error('当前通过 file:// 本地文件打开，浏览器不允许自动读取相邻 JSON。请将 index.html、vendor 和 configs 部署到静态网站，通过 HTTP/HTTPS 网址访问');
      const controller = new AbortController(), timer = setTimeout(() => controller.abort(), 8000);
      let profiles;
      try { profiles = await R.loadCloud((url, options) => window.fetch(url, { ...options, signal: controller.signal }), document.baseURI || window.location?.href); }
      finally { clearTimeout(timer); }
      C.configureDefaults(profiles.defaults); state.cloudConfigs = profiles.configs; reconcileProfiles('cloud');
      if (!initial && !state.data) restoreChoices();
      state.cloudMessage = `已读取默认值及 ${profiles.configs.length} 项云端配置 · 只读`;
      if (!initial) notify('云端配置已刷新；点击对应配置应用。');
    } catch (error) { state.cloudMessage = `云端读取失败：${error.message}；${C.defaultsReady ? '已保留原默认值和列表' : '默认配置尚未载入'}。`; console.error('[曲线查看：云端配置读取]', error); if (!initial) notify(state.cloudMessage, true); }
    finally { if (!initial) configBusy(false); renderConfigs(); }
  }
  async function initializeConfigs() {
    const local = async () => {
      try { await reloadLocalProfiles(); }
      catch (error) { state.storageError = `本地 IndexedDB 不可用：${error.message}`; }
    };
    await Promise.all([local(), refreshCloud(true)]);
    restoreChoices(); state.loadingConfigs = false; renderConfigs();
  }
  async function refreshLocal() {
    await configsReady; if (state.busy || configLocked()) return;
    try { await reloadLocalProfiles(); renderConfigs(); }
    catch (error) { state.storageError = `本地配置读取失败：${error.message}`; renderConfigs(); }
  }
  const chart = window.CurvePlot?.init($('chart'));
  if (!chart || !XLSX || !window.JSZip || !R) { notify('组件未能加载，请保留 HTML 同目录下完整的 vendor 文件夹。', true); return; }
  function activateTab(name, focus = false) {
    for (const key of ['view', 'paste']) {
      const selected = key === name, tab = $('tab-' + key);
      tab.setAttribute('aria-selected', String(selected)); tab.tabIndex = selected ? 0 : -1;
      $(key + '-panel').hidden = !selected;
    }
    cancelHoverMove();
    if (name !== 'view') hideHover();
    if (focus) $('tab-' + name).focus();
    if (name === 'view') resizeIntervalChart(true);
  }
  function setSidebarCollapsed(collapsed) {
    $('series-sidebar').hidden = collapsed;
    $('view-panel').classList.toggle('sidebar-collapsed', collapsed);
    const button = $('toggle-sidebar');
    button.setAttribute('aria-expanded', String(!collapsed));
    button.title = collapsed ? '展开序列与配置' : '收起序列与配置'; button.setAttribute('aria-label', button.title);
    cancelHoverMove();
    resizeIntervalChart(true);
  }
  function pasteStatus(message, error = false) {
    $('paste-status').textContent = message;
    $('paste-status').classList.toggle('error', error);
    $('paste-input').setAttribute('aria-invalid', String(error));
  }
  function resetPastePreview() {
    $('paste-preview').hidden = true;
    $('paste-preview-table').replaceChildren();
    pasteStatus('粘贴后可先预览，再载入曲线。支持最多 250,000 行数据、512 列。');
  }
  function renderPastePreview(workbook) {
    const sheet = workbook.Sheets['粘贴数据'], bounds = XLSX.utils.decode_range(sheet['!ref']);
    const rows = XLSX.utils.sheet_to_json(sheet, { range: { s: { r: 0, c: 0 }, e: { r: Math.min(8, bounds.e.r), c: Math.min(7, bounds.e.c) } } });
    const head = document.createElement('thead'), body = document.createElement('tbody');
    rows.forEach((row, index) => {
      const tr = document.createElement('tr');
      row.forEach(value => { const cell = document.createElement(index ? 'td' : 'th'); cell.textContent = value == null || value === '' ? '—' : index ? String(value) : C.normalizeHeader(value, state.headerRule); if (!index) cell.scope = 'col'; tr.append(cell); });
      (index ? body : head).append(tr);
    });
    $('paste-preview-table').replaceChildren(head, body);
    $('paste-preview-summary').textContent = `${bounds.e.r.toLocaleString('zh-CN')} 行数据 · ${bounds.e.c + 1} 列（含时间列）· 预览前 8 行、8 列，载入时使用全部数据。`;
    $('paste-preview').hidden = false;
  }
  async function processPaste(load = false) {
    await configsReady; if (state.busy || configLocked()) return;
    let stage = '读取表格';
    busy(true);
    try {
      C.requireDefaults();
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      const workbook = XLSX.readPasted($('paste-input').value);
      stage = '生成预览';
      renderPastePreview(workbook);
      if (!load) { pasteStatus('已识别表格。确认列名与数据后，点击“载入曲线”。'); return; }
      const mode = $('paste-time-mode').value;
      stage = '载入曲线';
      replaceData(workbook, '粘贴数据', 'Excel 粘贴数据', false, mode);
      $('time-mode').value = mode;
      if (state.baseActive && state.baseActive.timeMode !== mode) { state.baseDirty = true; renderConfigs(); }
      $('series-search').value = ''; renderSeries();
      const missing = state.active ? state.active.selectedSeries.filter(s => !findConfigSeries(s)).length : 0;
      pasteStatus(`已载入 ${state.data.rows.length.toLocaleString('zh-CN')} 个时间点。粘贴内容保留，可修改后再次载入。`);
      activateTab('view', true);
      notify(`已载入粘贴数据，共 ${state.data.rows.length} 个时间点。${missing ? ` 当前配置有 ${missing} 条序列未匹配。` : ''}`, missing > 0);
    } catch (error) {
      console.error(`[曲线查看：${stage}]`, error);
      pasteStatus(`${stage}失败：${String(error.message || '请检查表格内容').replace(/[。.]$/, '')}。粘贴内容已保留。`, true);
    } finally { busy(false); }
  }
  function selectedSeries() { return state.data ? state.data.series.filter(s => state.selected.has(s.key)) : []; }
  function timeText(row, short = false) {
    if (!row) return '—';
    return state.data.kind === 'time' ? C.formatTime(row.x, short) : state.data.kind === 'value' ? C.formatNumber(row.x) : row.label;
  }
  function matchedSeries() {
    const q = $('series-search').value.trim().toLocaleLowerCase();
    return (state.data?.series || []).filter(s => s.label.toLocaleLowerCase().includes(q));
  }
  function renderSeries() {
    const fragment = document.createDocumentFragment(), list = matchedSeries();
    $('selection-count').textContent = `${state.selected.size} / ${state.data?.series.length || 0}`;
    for (const id of ['series-search', 'select-all', 'select-none', 'sheet-select', 'time-mode', 'reset-zoom']) $(id).disabled = !state.data;
    $('clear-data').disabled = state.busy || !state.data;
    $('export-data').disabled = state.busy || !state.data || !state.workbook;
    $('series-axis-settings').disabled = !state.data?.series.some(s => s.count);
    $('axis-region-settings').disabled = state.busy;
    $('series-count').textContent = $('series-search').value ? `匹配 ${list.length} 条` : `全部 ${list.length} 条`;
    $('select-all').textContent = $('series-search').value ? '选中匹配' : '全选';
    $('select-none').textContent = $('series-search').value ? '清空匹配' : '清空';
    for (const s of list) {
      const label = document.createElement('label'); label.className = 'series-item';
      const input = document.createElement('input'); input.type = 'checkbox'; input.checked = state.selected.has(s.key); input.setAttribute('aria-label', s.label);
      input.addEventListener('change', () => { input.checked ? state.selected.add(s.key) : state.selected.delete(s.key); state.dirty = true; renderSeries(); renderConfigs(); renderChart(); });
      const content = document.createElement('div'); content.className = 'series-content';
      const title = document.createElement('div'); title.className = 'series-name';
      const swatch = document.createElement('span'); swatch.className = 'swatch'; swatch.style.background = s.color;
      const name = document.createElement('strong'); name.textContent = s.label;
      const group = C.AXIS_GROUPS.find(g => g.id === C.axisIdFor(s, state.axisAssignments));
      name.title = s.count ? `${s.label}｜数据 ${C.formatNumber(s.min)} ~ ${C.formatNumber(s.max)}｜${C.axisGroupLabel(group, state.axisRegions)}` : `${s.label}｜无有效数值`;
      title.append(swatch, name);
      const meta = document.createElement('div'); meta.className = 'series-meta';
      const minmax = document.createElement('span'); minmax.textContent = s.count ? `${C.formatNumber(s.min)} ~ ${C.formatNumber(s.max)}` : '无有效数值';
      const range = document.createElement('span'); range.className = 'range'; range.textContent = s.count ? `${group.label} · ${group.side}` : '无坐标轴';
      meta.append(minmax, range); content.append(title, meta); label.append(input, content); fragment.append(label);
    }
    if (!list.length) { const p = document.createElement('p'); p.className = 'empty-list'; p.textContent = state.data ? '没有匹配的序列' : '上传或粘贴数据后，序列将显示在这里。'; fragment.append(p); }
    $('series-list').replaceChildren(fragment);
  }
  function hideHover() { $('hover-card').hidden = $('cursor-line').hidden = $('cursor-horizontal').hidden = $('cursor-label').hidden = true; }
  function clearSeriesFocus() {
    seriesFocusInside = false;
    activeHoverRow?.classList.toggle('hover-row-active', false); activeHoverRow = null;
  }
  function cancelHoverMove() { hoverEpoch++; hoverPending = false; pointer = null; clearSeriesFocus(); }
  function clearHover() {
    cancelHoverMove(); hover.point = null; hideHover();
    hoverCardData = hoverCardTime = null; hoverCardSeries = []; hoverCardRows.clear(); $('hover-card').replaceChildren();
  }
  function updateHoverStatus() { $('hover-status').textContent = `跟随：${hover.following ? '开' : '关'} · 十字线：${hover.crosshair ? '开' : '关'} · 标签：${hover.labels ? '开' : '关'}`; }
  function axisPosition(index) {
    const side = state.axes[index].side, number = state.axes.slice(0, index + 1).filter(axis => axis.side === side).length;
    return `${side === 'L' ? '左' : '右'}${number}`;
  }
  let axisEditors = [], resetAllLimits = false, axisAssignmentDraft = {}, regionEditors = [];
  function clearAxisError() {
    $('axis-error').textContent = '';
    for (const editor of axisEditors) for (const input of [editor.min, editor.max]) input.setAttribute('aria-invalid', 'false');
  }
  function resetAxisEditor(editor) {
    editor.min.value = String(editor.automatic.min); editor.max.value = String(editor.automatic.max);
    editor.manual = false; editor.status.textContent = '自动';
  }
  function openAxisSettings(focusId) {
    if (!state.axes.length) return;
    const automatic = C.axesFor(selectedSeries(), {}, state.axisAssignments, state.axisRegions), fragment = document.createDocumentFragment();
    resetAllLimits = false;
    axisEditors = state.axes.map((axis, index) => {
      const row = document.createElement('fieldset'); row.className = 'axis-editor';
      const heading = document.createElement('legend'); heading.style.color = axis.color;
      const status = document.createElement('span'); status.className = 'axis-mode'; status.textContent = axis.manual ? '手动' : '自动';
      heading.append(`${axisPosition(index)} · ${C.axisGroupLabel(axis, state.axisRegions)}`, status);
      const names = document.createElement('p'); names.className = 'axis-series';
      names.textContent = selectedSeries().filter(s => s.count && C.axisIdFor(s, state.axisAssignments) === axis.id).map(s => s.label).join('、'); names.title = names.textContent;
      const fields = document.createElement('div'); fields.className = 'axis-fields';
      const editor = { id: axis.id, position: axisPosition(index), automatic: automatic.find(a => a.id === axis.id), manual: !!axis.manual, status };
      for (const [key, label] of [['min', '下限'], ['max', '上限']]) {
        const field = document.createElement('label'), input = document.createElement('input');
        input.id = `axis-${key}-${axis.id}`; input.type = 'number'; input.step = 'any'; input.value = String(axis[key]);
        input.setAttribute('aria-label', `${editor.position} ${label}`); input.setAttribute('aria-describedby', 'axis-error');
        input.oninput = () => { editor.manual = true; status.textContent = '手动'; clearAxisError(); };
        field.append(label, input); fields.append(field); editor[key] = input;
      }
      const reset = document.createElement('button'); reset.type = 'button'; reset.textContent = '恢复自动';
      reset.setAttribute('aria-label', `${editor.position} 恢复自动`);
      reset.onclick = () => { resetAxisEditor(editor); clearAxisError(); };
      fields.append(reset); row.append(heading, names, fields); fragment.append(row);
      return editor;
    });
    $('axis-fields').replaceChildren(fragment); clearAxisError();
    $('axis-dialog').showModal();
    if (focusId) axisEditors.find(editor => editor.id === focusId)?.min.focus();
  }
  function applyAxisSettings(event) {
    event.preventDefault(); clearAxisError();
    const limits = resetAllLimits ? {} : { ...state.axisLimits };
    for (const editor of axisEditors) {
      if (!editor.manual) { delete limits[editor.id]; continue; }
      const min = C.numeric(editor.min.value), max = C.numeric(editor.max.value);
      try { Object.assign(limits, C.validateAxisLimits({ [editor.id]: { min, max } })); }
      catch (error) {
        $('axis-error').textContent = `${editor.position}：${error.message}`;
        editor.min.setAttribute('aria-invalid', 'true'); editor.max.setAttribute('aria-invalid', 'true');
        (min === null || min >= max ? editor.min : editor.max).focus(); return;
      }
    }
    const changed = [...new Set([...Object.keys(state.axisLimits), ...Object.keys(limits)])].some(id => state.axisLimits[id]?.min !== limits[id]?.min || state.axisLimits[id]?.max !== limits[id]?.max);
    state.axisLimits = limits; if (changed) state.baseDirty = true;
    renderChart(); renderConfigs(); $('axis-dialog').close();
    notify('坐标范围已更新。');
  }
  function renderSeriesAxes() {
    const query = $('series-axis-search').value.trim().toLocaleLowerCase(), fragment = document.createDocumentFragment();
    const list = (state.data?.series || []).filter(s => s.count && s.label.toLocaleLowerCase().includes(query));
    for (const s of list) {
      const row = document.createElement('label'); row.className = 'series-axis-row';
      const description = document.createElement('span'), name = document.createElement('strong'), status = document.createElement('small');
      name.textContent = s.label; name.title = s.label; status.textContent = state.selected.has(s.key) ? '已显示' : '未勾选'; description.append(name, status);
      const select = document.createElement('select'); select.className = 'select-control'; select.setAttribute('aria-label', `${s.label} 坐标系`);
      const automatic = C.AXIS_GROUPS.find(group => group.id === (s.range?.id || 'auto'));
      const choices = [{ id: '', label: `自动匹配（${C.axisGroupLabel(automatic, state.axisRegions)}）` }, ...C.AXIS_GROUPS.map(group => ({ id: group.id, label: C.axisGroupLabel(group, state.axisRegions) }))];
      select.replaceChildren(...choices.map(choice => Object.assign(document.createElement('option'), { value: choice.id, textContent: choice.label })));
      select.value = axisAssignmentDraft[s.key] || '';
      select.onchange = () => { if (select.value) axisAssignmentDraft[s.key] = select.value; else delete axisAssignmentDraft[s.key]; };
      row.append(description, select); fragment.append(row);
    }
    if (!list.length) { const empty = document.createElement('p'); empty.className = 'empty-list'; empty.textContent = '没有匹配的数值序列'; fragment.append(empty); }
    $('series-axis-list').replaceChildren(fragment);
  }
  function openSeriesAxes() {
    if (!state.data?.series.some(s => s.count)) return;
    axisAssignmentDraft = { ...state.axisAssignments }; $('series-axis-search').value = '';
    renderSeriesAxes(); $('series-axis-dialog').showModal();
  }
  function applySeriesAxes(event) {
    event.preventDefault();
    if (!state.data) return;
    const keys = new Set([...Object.keys(state.axisAssignments), ...Object.keys(axisAssignmentDraft)]);
    if ([...keys].some(key => state.axisAssignments[key] !== axisAssignmentDraft[key])) state.dirty = true;
    state.axisAssignments = { ...axisAssignmentDraft };
    renderSeries(); renderChart(); renderConfigs(); $('series-axis-dialog').close(); notify('曲线坐标系已更新；保存序列配置后可复用。');
  }
  function clearRegionError() {
    $('axis-region-error').textContent = '';
    for (const editor of regionEditors) for (const key of ['start', 'end']) editor[key].setAttribute('aria-invalid', 'false');
  }
  function resetRegionEditor(editor) {
    const defaults = C.axisRegionFor(editor.group);
    editor.start.value = String(defaults.start); editor.end.value = String(defaults.end);
  }
  function openAxisRegions() {
    if (state.busy || configLocked() || !C.defaultsReady) return;
    const fragment = document.createDocumentFragment();
    regionEditors = C.AXIS_GROUPS.map(group => {
      const row = document.createElement('fieldset'); row.className = 'axis-editor';
      const legend = document.createElement('legend'); legend.textContent = C.axisGroupLabel(group, state.axisRegions);
      const fields = document.createElement('div'); fields.className = 'axis-fields';
      const editor = { group }, region = C.axisRegionFor(group, state.axisRegions);
      for (const [key, label] of [['start', '起始比例 (%)'], ['end', '终止比例 (%)']]) {
        const field = document.createElement('label'), input = document.createElement('input');
        input.id = `axis-region-${key}-${group.id}`; input.type = 'number'; input.min = '0'; input.max = '100'; input.step = 'any'; input.value = String(region[key]);
        input.setAttribute('aria-label', `${C.axisGroupLabel(group)} ${label}`); input.setAttribute('aria-describedby', 'axis-region-error');
        input.oninput = clearRegionError; field.append(label, input); fields.append(field); editor[key] = input;
      }
      const reset = document.createElement('button'); reset.type = 'button'; reset.textContent = '恢复默认';
      reset.setAttribute('aria-label', `${C.axisGroupLabel(group)} 恢复默认`);
      reset.onclick = () => { resetRegionEditor(editor); clearRegionError(); };
      fields.append(reset); row.append(legend, fields); fragment.append(row); return editor;
    });
    $('axis-region-fields').replaceChildren(fragment); clearRegionError(); $('axis-region-dialog').showModal();
  }
  function applyAxisRegions(event) {
    event.preventDefault(); if (state.busy) return; clearRegionError();
    const regions = {};
    for (const editor of regionEditors) {
      const { group } = editor, start = C.numeric(editor.start.value), end = C.numeric(editor.end.value);
      try { C.validateAxisRegions({ [group.id]: { start, end } }); }
      catch (error) {
        $('axis-region-error').textContent = `${C.axisGroupLabel(group)}：${error.message}`;
        editor.start.setAttribute('aria-invalid', 'true'); editor.end.setAttribute('aria-invalid', 'true');
        (start === null || start < 0 || start >= end ? editor.start : editor.end).focus(); return;
      }
      const defaults = C.axisRegionFor(group);
      if (start !== defaults.start || end !== defaults.end) regions[group.id] = { start, end };
    }
    if (C.AXIS_GROUPS.some(group => {
      const previous = C.axisRegionFor(group, state.axisRegions), next = C.axisRegionFor(group, regions);
      return previous.start !== next.start || previous.end !== next.end;
    })) state.baseDirty = true;
    state.axisRegions = regions; renderSeries(); renderChart(); renderConfigs(); $('axis-region-dialog').close();
    notify('坐标区域已应用；保存为基础配置后可在下次加载时复用。');
  }
  function intervalTime(x) {
    const data = state.data;
    if (data.kind === 'time') return C.formatTime(x);
    if (data.kind === 'category') return data.rows[Math.round(x)]?.label ?? '—';
    return C.formatNumber(x);
  }
  function resetInterval(clear = false) {
    interval.bounds = interval.cache = interval.drag = null;
    if (clear) { interval.enabled = false; interval.metrics.clear(); }
  }
  function initializeInterval() {
    if (!interval.enabled || !state.data || interval.bounds) return;
    const { left, right } = state.plot, width = chart.getWidth() - left - right;
    interval.bounds = [.25, .75].map(ratio => {
      const x = chart.convertFromPixel({ xAxisIndex: 0 }, left + width * ratio);
      return state.data.rows[C.nearest(state.data.rows, x)].x;
    }).sort((a, b) => a - b);
  }
  let intervalResizePending = false, intervalRefreshPending = false;
  function intervalPanelLimits() {
    const width = $('chart-body').clientWidth || chart.getWidth();
    return [220, Math.max(220, width - 320)];
  }
  function syncIntervalPanel() {
    const panel = $('interval-results'), toggle = $('interval-panel-toggle'), grip = $('interval-panel-resizer');
    const collapsed = intervalLayout.collapsed, [min, max] = intervalPanelLimits();
    panel.classList.toggle('interval-collapsed', collapsed); $('interval-results-content').hidden = collapsed;
    toggle.textContent = collapsed ? '统计' : '收起'; toggle.title = collapsed ? '展开区间统计' : '收起区间统计';
    toggle.setAttribute('aria-label', toggle.title); toggle.setAttribute('aria-expanded', String(!collapsed));
    $('interval-copy').hidden = collapsed;
    $('interval-copy').disabled = intervalCopyPending || !interval.enabled || !state.data || !interval.bounds;
    grip.hidden = collapsed || (window.innerWidth || 1280) <= 1100;
    if (intervalLayout.width !== null) panel.style.width = `${intervalLayout.width}px`;
    grip.setAttribute('aria-valuemin', min); grip.setAttribute('aria-valuemax', max);
    const current = panel.getBoundingClientRect().width || intervalLayout.width || Math.min(600, ($('chart-body').clientWidth || chart.getWidth()) * .38);
    grip.setAttribute('aria-valuenow', Math.round(Math.max(min, Math.min(max, current))));
  }
  function resizeIntervalChart(refresh = false) {
    intervalRefreshPending ||= refresh;
    if (intervalResizePending) return;
    intervalResizePending = true;
    requestAnimationFrame(() => {
      const refreshOverlays = intervalRefreshPending; intervalRefreshPending = false;
      intervalResizePending = false; syncIntervalPanel();
      if (!$('view-panel').hidden && (chart.resize() || refreshOverlays)) {
        cancelHoverMove(); refreshHover(); refreshInterval();
      }
    });
  }
  function bindIntervalResize(grip, options) {
    let drag = null;
    function apply(value) {
      const [min, max] = options.limits();
      options.set(Math.max(min, Math.min(max, Math.round(value))));
    }
    grip.onpointerdown = event => {
      if (event.button !== 0) return;
      event.preventDefault(); event.stopPropagation(); options.prepare?.(); grip.focus();
      drag = { x: event.clientX, width: options.get(), pointerId: event.pointerId };
      grip.setPointerCapture?.(event.pointerId);
    };
    grip.onpointermove = event => {
      if (!drag || drag.pointerId !== event.pointerId) return;
      event.preventDefault(); event.stopPropagation();
      apply(drag.width + (event.clientX - drag.x) * options.direction);
    };
    const release = event => {
      if (!drag || drag.pointerId !== event.pointerId) return;
      drag = null;
      if (grip.hasPointerCapture?.(event.pointerId)) grip.releasePointerCapture(event.pointerId);
    };
    grip.onpointerup = grip.onpointercancel = grip.onlostpointercapture = release;
    grip.onkeydown = event => {
      if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return;
      event.preventDefault(); event.stopPropagation(); options.prepare?.();
      const [min, max] = options.limits();
      apply(event.key === 'Home' ? min : event.key === 'End' ? max : options.get() + (event.key === 'ArrowRight' ? 20 : -20) * options.direction);
    };
  }
  function intervalColumnWidth(key) {
    return intervalLayout.columns[key] || ({ name: 100, a: 120, b: 120, max: 80, min: 80, mean: 100 })[key];
  }
  function applyIntervalColumnWidths(keys) {
    const columns = $('interval-table-columns').children, headers = $('interval-table-head').children[0]?.children;
    let width = 0;
    keys.forEach((key, index) => {
      const value = intervalColumnWidth(key); width += value;
      if (columns[index]) columns[index].style.width = `${value}px`;
      const grip = headers?.[index]?.children[0];
      if (grip) grip.setAttribute('aria-valuenow', value);
    });
    $('interval-table').style.width = `${width}px`;
    $('interval-table').classList.toggle('interval-table-custom', intervalLayout.customColumns);
  }
  function freezeIntervalColumns(keys) {
    if (intervalLayout.customColumns) return;
    const headers = $('interval-table-head').children[0]?.children;
    keys.forEach((key, index) => {
      intervalLayout.columns[key] = Math.max(key === 'name' ? 80 : 48, Math.round(headers?.[index]?.getBoundingClientRect().width || intervalColumnWidth(key)));
    });
    intervalLayout.customColumns = true; applyIntervalColumnWidths(keys);
  }
  function appendIntervalTime(cell, x) {
    const value = intervalTime(x), parts = state.data.kind === 'time' && /^(\d{4}-\d{2}-\d{2}) (.+)$/.exec(value);
    cell.setAttribute('data-copy-value', value);
    if (parts) {
      const date = document.createElement('span'), clock = document.createElement('span');
      date.className = 'interval-date'; date.textContent = parts[1]; clock.className = 'interval-clock'; clock.textContent = parts[2];
      cell.append(date, document.createTextNode('\n'), clock);
    } else cell.textContent = value;
    cell.title = value;
  }
  function copyTextFallback(text) {
    const focused = document.activeElement, input = document.createElement('textarea');
    input.value = text; input.readOnly = true; input.tabIndex = -1; input.setAttribute('aria-hidden', 'true');
    input.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0'; document.body.append(input);
    try {
      input.select();
      if (!document.execCommand?.('copy')) throw new Error('浏览器未允许写入剪贴板');
    } finally { input.remove(); focused?.focus?.({ preventScroll: true }); }
  }
  async function copyIntervalTable() {
    if (intervalCopyPending || !interval.enabled || !state.data || !interval.bounds || intervalLayout.collapsed) return;
    // Capture every row, including scrolled-out rows, before the asynchronous clipboard call.
    renderIntervalResults();
    const rows = [...Array.from($('interval-table-head').children), ...Array.from($('interval-table-body').children)];
    const cellText = cell => {
      const value = cell.getAttribute('data-copy-value') ?? cell.textContent;
      return /[\t\r\n"]/.test(value) ? '"' + value.replace(/"/g, '""') + '"' : value;
    };
    const text = rows.map(row => Array.from(row.children, cellText).join('\t')).join('\r\n');
    intervalCopyPending = true; syncIntervalPanel();
    try {
      if (window.navigator?.clipboard?.writeText) {
        try { await window.navigator.clipboard.writeText(text); }
        catch { copyTextFallback(text); }
      } else copyTextFallback(text);
      notify('区间统计表已复制，可直接粘贴到 Excel。');
    } catch (error) { notify(`复制失败：${error.message}。请允许剪贴板访问，或手动选择表格复制。`, true); }
    finally { intervalCopyPending = false; syncIntervalPanel(); }
  }
  function renderIntervalResults() {
    const metrics = Object.keys(INTERVAL_METRICS).filter(key => interval.metrics.has(key));
    const visible = interval.enabled && !!state.data && !!interval.bounds;
    const panel = $('interval-results');
    const changed = panel.hidden === visible; panel.hidden = !visible;
    if (changed) resizeIntervalChart();
    syncIntervalPanel();
    if (!visible || intervalLayout.collapsed) return;
    const data = state.data, series = selectedSeries(), columns = series.map(s => data.series.indexOf(s));
    const endpoints = interval.bounds.map(x => data.rows[C.nearest(data.rows, x)]);
    const key = [...interval.bounds].sort((a, b) => a - b).join(':') + '|' + columns.join(':');
    if (metrics.length && (interval.cache?.data !== data || interval.cache?.key !== key)) {
      interval.cache = { data, key, stats: C.intervalStats(data.rows, columns, ...interval.bounds) };
    }
    $('interval-results-range').textContent = 'A、B 列显示对应游标处各序列的数值';
    const head = document.createElement('tr'), columnKeys = ['name', 'a', 'b', ...metrics], columnGroup = document.createDocumentFragment();
    for (const [index, title] of ['序列', 'A 处值', 'B 处值', ...metrics.map(key => INTERVAL_METRICS[key])].entries()) {
      const th = document.createElement('th'); th.scope = 'col'; th.textContent = title;
      if (index === 1 || index === 2) th.className = index === 1 ? 'interval-point-a' : 'interval-point-b';
      const key = columnKeys[index], min = key === 'name' ? 80 : 48, grip = document.createElement('span');
      grip.className = 'interval-column-resizer'; grip.tabIndex = 0; grip.setAttribute('role', 'separator'); grip.setAttribute('aria-orientation', 'vertical');
      grip.setAttribute('aria-label', `调整${title}列宽`); grip.setAttribute('aria-valuemin', min); grip.setAttribute('aria-valuemax', 1000);
      grip.title = `拖动调整${title}列宽；左右方向键微调`;
      bindIntervalResize(grip, {
        direction: 1, limits: () => [min, 1000], prepare: () => freezeIntervalColumns(columnKeys), get: () => intervalColumnWidth(key),
        set: width => { intervalLayout.columns[key] = width; applyIntervalColumnWidths(columnKeys); }
      });
      th.append(grip); columnGroup.append(document.createElement('col'));
      head.append(th);
    }
    $('interval-table-head').replaceChildren(head); $('interval-table-columns').replaceChildren(columnGroup); applyIntervalColumnWidths(columnKeys);
    const body = document.createDocumentFragment();
    const timeRow = document.createElement('tr'), timeName = document.createElement('th');
    timeRow.className = 'interval-time-row'; timeName.scope = 'row'; timeName.textContent = data.timeName || '时间';
    timeName.title = '横轴时间，仅显示 A、B 时刻，不参与区间数值统计'; timeRow.append(timeName);
    endpoints.forEach((point, endpoint) => {
      const cell = document.createElement('td'); cell.className = endpoint ? 'interval-point-b' : 'interval-point-a';
      appendIntervalTime(cell, point.x); timeRow.append(cell);
    });
    for (const metric of metrics) {
      const cell = document.createElement('td'); cell.setAttribute('aria-label', '时间不参与' + INTERVAL_METRICS[metric] + '统计');
      cell.textContent = ''; timeRow.append(cell);
    }
    body.append(timeRow);
    series.forEach((s, index) => {
      const row = document.createElement('tr'), name = document.createElement('th'), swatch = document.createElement('span');
      name.scope = 'row'; name.title = s.label; swatch.className = 'swatch'; swatch.style.background = s.color;
      name.append(swatch, document.createTextNode(s.label)); row.append(name);
      endpoints.forEach((point, endpoint) => {
        const cell = document.createElement('td'), value = point.values[columns[index]];
        cell.className = endpoint ? 'interval-point-b' : 'interval-point-a'; cell.textContent = C.formatNumber(value);
        cell.title = `${cell.textContent} · ${endpoint ? 'B' : 'A'} ${intervalTime(point.x)} · 第 ${point.sourceRow} 行${Number.isFinite(value) ? '' : ' · 无有效数值'}`;
        row.append(cell);
      });
      const stat = metrics.length ? interval.cache.stats[index] : null;
      for (const key of metrics) {
        const cell = document.createElement('td'); cell.textContent = key === 'mean' ? C.formatAverage(stat.mean, state.averageDecimals) : C.formatNumber(stat[key]);
        cell.title = stat.count ? `${cell.textContent} · ${stat.count.toLocaleString('zh-CN')} 个有效采样点` : '区间内无有效数值'; row.append(cell);
      }
      body.append(row);
    });
    $('interval-table-body').replaceChildren(body); $('interval-empty').hidden = series.length > 0;
  }
  function refreshInterval() {
    const enabled = interval.enabled && !!state.data;
    $('interval-duration').hidden = !enabled;
    $('interval-enabled').disabled = !state.data; $('interval-enabled').checked = interval.enabled;
    for (const key of Object.keys(INTERVAL_METRICS)) {
      const input = $('interval-' + key); input.disabled = !enabled; input.checked = interval.metrics.has(key);
    }
    $('interval-reset').disabled = !enabled;
    for (const id of ['interval-start', 'interval-end', 'interval-band']) $(id).hidden = true;
    if (!enabled) {
      $('interval-duration').textContent = '';
      $('interval-summary').textContent = state.data ? '启用后在表格中显示 A、B 处各序列的数值' : '载入数据后可启用区间游标';
      return;
    }
    initializeInterval();
    const bounds = interval.bounds, grid = state.plot, width = chart.getWidth(), height = chart.getHeight() - grid.top - grid.bottom;
    const duration = $('interval-duration'), span = Math.abs(bounds[1] - bounds[0]);
    duration.textContent = `A–B 时长 ${state.data.kind === 'category' ? '—' : C.formatDuration(state.data.kind === 'time' ? span : span * 1000)}`;
    duration.title = state.data.kind === 'category' ? '文本顺序没有时间单位，请选择日期或时间格式以显示时长' : state.data.kind === 'value' ? '格式为时:分:秒；普通数值时间按秒换算' : '格式为时:分:秒，有毫秒时保留三位；超过 24 小时不回绕';
    $('interval-summary').textContent = '拖动 A、B 竖线调整区间';
    const pixels = bounds.map(x => chart.convertToPixel({ xAxisIndex: 0 }, x));
    ['interval-start', 'interval-end'].forEach((id, index) => {
      const handle = $(id), x = pixels[index];
      handle.hidden = $('view-panel').hidden || !Number.isFinite(x) || x < grid.left - .5 || x > width - grid.right + .5;
      handle.style.left = `${x}px`; handle.style.top = `${grid.top}px`; handle.style.height = `${Math.max(0, height)}px`;
      handle.setAttribute('aria-valuemin', state.data.domain[0]);
      handle.setAttribute('aria-valuemax', state.data.domain[1]);
      handle.setAttribute('aria-valuenow', bounds[index]); handle.setAttribute('aria-valuetext', intervalTime(bounds[index]));
      handle.classList.toggle('coincident', Math.abs(pixels[0] - pixels[1]) < 20);
    });
    const left = Math.max(grid.left, Math.min(...pixels)), right = Math.min(width - grid.right, Math.max(...pixels));
    const band = $('interval-band'); band.hidden = $('view-panel').hidden || !Number.isFinite(left + right) || right <= left;
    band.style.left = `${left}px`; band.style.top = `${grid.top}px`; band.style.width = `${Math.max(0, right - left)}px`; band.style.height = `${Math.max(0, height)}px`;
  }
  function moveInterval(index, x) {
    if (!interval.enabled || !state.data || !interval.bounds) return;
    const snapped = state.data.rows[C.nearest(state.data.rows, x)].x;
    interval.bounds[index] = snapped;
    refreshInterval();
    if (!interval.pending) {
      interval.pending = true;
      requestAnimationFrame(() => { interval.pending = false; renderIntervalResults(); });
    }
  }
  function bindIntervalHandle(id, index) {
    const button = $(id);
    button.onpointerdown = event => {
      if (event.button !== 0 || !interval.enabled) return;
      event.preventDefault(); event.stopPropagation(); cancelHoverMove(); button.focus();
      interval.drag = { index, pointerId: event.pointerId }; button.setPointerCapture?.(event.pointerId);
    };
    button.onpointermove = event => {
      if (interval.drag?.index !== index || interval.drag.pointerId !== event.pointerId) return;
      event.preventDefault(); event.stopPropagation();
      moveInterval(index, chart.convertFromPixel({ xAxisIndex: 0 }, plotPointer(event).offsetX));
    };
    const release = event => {
      if (interval.drag?.index !== index || interval.drag.pointerId !== event.pointerId) return;
      interval.drag = null;
      if (button.hasPointerCapture?.(event.pointerId)) button.releasePointerCapture(event.pointerId);
    };
    button.onpointerup = button.onpointercancel = button.onlostpointercapture = release;
    button.onkeydown = event => {
      if (!interval.enabled || !state.data || !interval.bounds) return;
      const current = interval.bounds[index], domain = state.data.domain;
      let next = current;
      if (event.key === 'Home') next = domain[0];
      else if (event.key === 'End') next = domain[1];
      else if (['ArrowLeft', 'ArrowDown', 'ArrowRight', 'ArrowUp'].includes(event.key)) {
        const forward = event.key === 'ArrowRight' || event.key === 'ArrowUp';
        let closest = forward ? Infinity : -Infinity;
        for (const row of state.data.rows) {
          if (forward ? row.x > current && row.x < closest : row.x < current && row.x > closest) closest = row.x;
        }
        if (Number.isFinite(closest)) next = closest;
      } else return;
      event.preventDefault(); event.stopPropagation(); moveInterval(index, next);
    };
  }
  function renderChart() {
    cancelHoverMove();
    if (!state.data) {
      clearHover();
      state.axes = []; chart.clear(); $('axis-legend').replaceChildren(); $('axis-legend').hidden = true; $('axis-settings').disabled = true;
      $('chart-empty').hidden = false;
      $('chart-empty').textContent = '请上传 Excel、CSV、JSON、TXT、PMSD 文件，或在“粘贴数据”中载入数据';
      refreshInterval(); renderIntervalResults();
      return;
    }
    const { data } = state, series = selectedSeries();
    const axes = C.axesFor(series, state.axisLimits, state.axisAssignments, state.axisRegions); state.axes = axes; $('axis-settings').disabled = !axes.length; $('axis-legend').hidden = !axes.length;
    // Share a column only with separated bands; touching bands would overlap boundary labels.
    const lanes = { L: [], R: [] }, placements = axes.map(axis => {
      const columns = lanes[axis.side], overlaps = band => axis.band[0] <= band[1] && band[0] <= axis.band[1];
      let lane = columns.findIndex(bands => !bands.some(overlaps));
      if (lane < 0) { lane = columns.length; columns.push([]); }
      columns[lane].push(axis.band); return lane;
    });
    const leftCount = lanes.L.length, rightCount = lanes.R.length;
    const grid = { top: 32 + Math.max(0, leftCount - 1, rightCount - 1) * 14, bottom: 66, left: 58 + Math.max(0, leftCount - 1) * 69, right: 28 + rightCount * 66 };
    $('plot-wrap').style.minWidth = `${Math.max(620, grid.left + grid.right + 300)}px`;
    $('chart-empty').hidden = series.length > 0 && axes.length > 0;
    $('chart-empty').textContent = series.length ? '所选序列没有有效数值' : '勾选左侧序列，开始查看曲线';
    const legend = document.createDocumentFragment();
    const caption = document.createElement('span'); caption.className = 'axis-caption'; caption.textContent = '纵轴范围'; legend.append(caption);
    axes.forEach((a, i) => {
      const tag = document.createElement('button'); tag.type = 'button'; tag.className = 'axis-tag';
      tag.title = `${C.axisGroupLabel(a, state.axisRegions)}；点击调整上下限`; tag.setAttribute('aria-label', `${axisPosition(i)}，${tag.title}，当前 ${a.label}${a.manual ? '，手动' : '，自动'}`);
      tag.onclick = () => openAxisSettings(a.id);
      const dot = document.createElement('i'); dot.style.background = a.color;
      tag.append(dot, document.createTextNode(`${C.axisGroupLabel(a, state.axisRegions)}：${a.label}${a.manual ? ' · 手动' : ''}`)); legend.append(tag);
    });
    $('axis-legend').replaceChildren(legend);
    const allAxes = axes.length ? axes : [{ ...C.RANGES[0], id: 'empty', band: [0, 1] }];
    chart.setOption({
      animation: false, useUTC: true, textStyle: { fontFamily: 'Segoe UI, Microsoft YaHei, sans-serif' },
      grid, domain: data.domain, tooltip: { show: false },
      xAxis: { type: data.kind, ...(data.kind === 'category' ? { data: data.rows.map(r => r.label), boundaryGap: false } : { min: 'dataMin', max: 'dataMax' }),
        axisLine: { lineStyle: { color: '#dfe5ef' } }, axisTick: { show: false }, splitLine: { show: true, lineStyle: { color: '#f1f3f8', type: 'dashed' } },
        axisLabel: { color: '#929caf', fontSize: 11, margin: 13, hideOverlap: true, ...(data.kind === 'time' ? { formatter: value => C.formatTime(value, data.domain[1] - data.domain[0] < 86400000) } : {}) },
        axisPointer: { show: false } },
      yAxis: allAxes.map((a, i) => ({ type: 'value', min: a.min, max: a.max, name: `${a.label} · ${a.side}`, band: a.band || [0, 1], nameLocation: 'end', nameGap: 15 + (placements[i] || 0) * 14,
        nameTextStyle: { color: a.color, fontSize: 10 }, position: a.side === 'L' ? 'left' : 'right', offset: (placements[i] || 0) * 69, splitNumber: 5,
        axisLine: { show: true, lineStyle: { color: '#e0e5ef' } }, axisTick: { show: false },
        axisLabel: { color: a.color, fontSize: 11, formatter: value => C.formatNumber(value) },
        splitLine: { show: i === 0, lineStyle: { color: '#edf0f6', type: 'dashed' } } })),
      dataZoom: [
        { type: 'inside', xAxisIndex: 0, filterMode: 'none', start: state.zoom[0], end: state.zoom[1], zoomOnMouseWheel: 'ctrl', moveOnMouseMove: true },
        { type: 'slider', xAxisIndex: 0, filterMode: 'none', start: state.zoom[0], end: state.zoom[1], bottom: 20, height: 25, borderColor: '#e5e9f3', backgroundColor: '#f6f8fc', fillerColor: '#5465e81a', dataBackground: { lineStyle: { color: '#bcc5e9' }, areaStyle: { color: '#e4e8f6' } }, selectedDataBackground: { lineStyle: { color: '#8c9ae6' }, areaStyle: { color: '#cdd4f4' } }, handleStyle: { color: '#fff', borderColor: '#b5bfe4' }, moveHandleSize: 0, showDetail: false, brushSelect: false }
      ],
      series: series.filter(s => s.count).map(s => {
        const column = data.series.indexOf(s), axisIndex = axes.findIndex(a => a.id === C.axisIdFor(s, state.axisAssignments));
        return { id: s.key, name: s.label, type: 'line', yAxisIndex: axisIndex, showSymbol: data.rows.length < 2, symbolSize: 5, connectNulls: false, clip: true,
          lineStyle: { width: 1.8, color: s.color }, itemStyle: { color: s.color }, emphasis: { disabled: true },
          data: data.rows.map((row, index) => [data.kind === 'category' ? index : row.x, row.values[column]]) };
      })
    }, { notMerge: true });
    state.plot = grid;
    refreshHover(); refreshInterval(); renderIntervalResults();
  }
  function updateSummary() {
    const d = state.data;
    const filename = d ? state.filename : '';
    $('current-file').textContent = filename; $('current-file').title = filename; $('current-file').hidden = !filename;
    if (!d) {
      $('chart-subtitle').textContent = '等待上传或粘贴数据';
      $('time-summary').textContent = '暂无数据';
      $('data-notice').textContent = ''; $('data-notice').hidden = true;
      return;
    }
    const labels = { excel: 'Excel 日期', date: '日期 / 时间', number: '数值时间', text: '文本顺序', 'unix-s': 'Unix 秒', 'unix-ms': 'Unix 毫秒' };
    $('chart-subtitle').textContent = `${d.sheetName} · ${d.timeName} · ${labels[d.detected]}`;
    $('time-summary').textContent = `原始首行 ${timeText(d.rows[0])} · 末行 ${timeText(d.rows.at(-1))} · ${d.rows.length.toLocaleString('zh-CN')} 个时间点`;
    const warnings = [];
    if (d.skipped) warnings.push(`${d.skipped} 行因时间为空或无效而跳过`);
    if (d.missing) warnings.push(`${d.missing} 个空白或非数值单元格按缺失值处理，曲线保留断点`);
    if (state.workbook?.ImportInfo?.timeZoneSource === 'local') warnings.push('PMSD 文件名未能识别原时区，时间按浏览器本地时区显示');
    if (d.detected === 'text') warnings.push('时间未转为数值，当前按文本原始顺序等距显示，可手动更改时间格式');
    $('data-notice').textContent = warnings.join('；'); $('data-notice').hidden = !warnings.length;
  }
  function replaceData(workbook, sheet, filename, keepSelection = false, mode = keepSelection ? $('time-mode').value : state.baseActive?.timeMode || $('time-mode').value) {
    const data = C.readSheet(workbook, sheet, XLSX, mode, state.headerRule); // Parse before changing current state.
    clearHover(); resetInterval();
    const oldSelection = state.selected;
    if (!keepSelection) { const axes = state.baseActive || C.getDefaults('base'); state.axisLimits = C.validateAxisLimits(axes.axisLimits); state.axisRegions = C.validateAxisRegions(axes.axisRegions); state.axisAssignments = {}; state.dirty = false; state.baseDirty ||= !!state.baseActive && state.baseActive.timeMode !== mode; }
    state.workbook = workbook; state.data = data; state.filename = filename; state.zoom = [0, 100]; state.lastMode = mode;
    state.selected = keepSelection ? new Set(data.series.filter(s => oldSelection.has(s.key)).map(s => s.key)) : new Set();
    $('time-mode').value = mode;
    $('sheet-select').replaceChildren(...workbook.SheetNames.map(name => Object.assign(document.createElement('option'), { value: name, textContent: name, selected: name === sheet })));
    $('sheet-select').hidden = workbook.SheetNames.length < 2;
    if (!keepSelection) matchConfig(state.active || C.getDefaults('selection'), false);
    updateSummary(); renderSeries(); renderChart(); renderConfigs();
  }
  function clearData() {
    if (state.busy || configLocked()) return;
    clearHover(); resetInterval(true);
    state.workbook = state.data = null;
    state.selected = new Set(); state.axes = []; state.axisLimits = {}; state.axisAssignments = {}; state.axisRegions = {}; state.zoom = [0, 100];
    state.filename = ''; state.dirty = state.baseDirty = false; state.lastMode = state.baseActive?.timeMode || (C.defaultsReady ? C.getDefaults('base').timeMode : '');
    if (C.defaultsReady) {
      const base = state.baseActive || C.getDefaults('base');
      state.axisLimits = C.validateAxisLimits(base.axisLimits); state.axisRegions = C.validateAxisRegions(base.axisRegions);
      state.headerRule = C.validateHeaderRule(base.headerRule); state.averageDecimals = base.averageDecimals;
    }
    hover.following = hover.crosshair = hover.labels = true;
    for (const id of ['series-search', 'data-input', 'paste-input']) $(id).value = '';
    $('config-name').value = state.configNames[state.configType];
    $('time-mode').value = $('paste-time-mode').value = state.lastMode;
    $('sheet-select').replaceChildren(); $('sheet-select').hidden = true;
    $('cursor-label').textContent = '';
    axisEditors = []; resetAllLimits = false; $('axis-fields').replaceChildren(); clearAxisError();
    if ($('axis-dialog').open) $('axis-dialog').close();
    axisAssignmentDraft = {}; $('series-axis-list').replaceChildren(); $('series-axis-search').value = '';
    if ($('series-axis-dialog').open) $('series-axis-dialog').close();
    regionEditors = []; $('axis-region-fields').replaceChildren(); clearRegionError();
    if ($('axis-region-dialog').open) $('axis-region-dialog').close();
    if ($('regex-dialog').open) $('regex-dialog').close();
    resetPastePreview(); updateSummary(); renderSeries(); renderChart(); renderConfigs(); updateHoverStatus();
    notify('数据已清空。');
  }
  async function loadDataFile(file) {
    await configsReady; if (!file || state.busy || configLocked()) return;
    if (!XLSX.supportsDataFile(file.name)) { $('data-input').value = ''; return notify('支持 Excel、CSV、JSON、TXT、PMSD 文件，请选择支持的扩展名。', true); }
    if (file.size > 50 * 1024 * 1024) return notify('文件超过 50 MB，请先减少行数或拆分工作表。', true);
    busy(true);
    try {
      const bytes = await file.arrayBuffer();
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      const workbook = await XLSX.readDataFile(bytes, file.name);
      if (!workbook.SheetNames.length) throw new Error('文件中没有工作表。');
      let firstError, loaded = false;
      for (const sheet of workbook.SheetNames) {
        try { replaceData(workbook, sheet, file.name, false); loaded = true; break; }
        catch (error) { firstError ??= error; }
      }
      if (!loaded) throw firstError;
      activateTab('view');
      const missing = state.active && !state.dirty ? state.active.selectedSeries.length - state.selected.size : 0;
      const timeZone = workbook.ImportInfo?.timeZone;
      notify(`已导入 ${file.name}，共 ${state.data.rows.length} 个时间点。${timeZone ? ` 时间：${timeZone}。` : ''}${missing ? ` 当前配置有 ${missing} 条序列未匹配。` : ''}`, missing > 0);
    } catch (error) {
      if (error.code === 'DISPLAY_CONFIG') await importConfigs([file]);
      else { console.error('[曲线查看：文件导入]', error); notify(`导入失败：${error.message || '无法解析此文件'}`, true); }
    }
    finally { busy(false); $('data-input').value = ''; }
  }
  function renderConfigs() {
    const type = state.configType, active = state[activeKey(type)], dirty = state[dirtyKey(type)];
    const configs = state.configs.filter(config => config.type === type);
    const cloud = state.cloudConfigs.filter(config => config.type === type), locked = state.busy || configLocked();
    $('config-count').textContent = configs.length + cloud.length;
    for (const category of C.CONFIG_TYPES) $('config-tab-' + category).setAttribute('aria-pressed', String(category === type));
    $('config-name').placeholder = `${CONFIG_LABELS[type]}配置名称`;
    $('save-config').disabled = locked || !state.storageReady || !C.defaultsReady || (type === 'selection' && !state.data);
    $('save-config').title = `保存到本地 IndexedDB：同类同名更新`;
    $('config-active').textContent = `当前：${active ? (state.activeSources[type] === 'cloud' ? '云端 · ' : '本地 · ') + active.name : '未选择'}${dirty ? ' · 已修改' : ''}`;
    $('config-storage-status').textContent = state.loadingConfigs ? '正在读取本地配置…' : state.storageError;
    $('config-storage-status').hidden = !state.loadingConfigs && !state.storageError;
    $('cloud-config-status').textContent = state.cloudMessage;
    for (const id of ['import-config', 'export-configs']) $(id).disabled = locked || !state.storageReady;
    $('export-configs').disabled ||= !C.defaultsReady;
    $('axis-region-settings').disabled = $('regex-settings').disabled = locked || !C.defaultsReady;
    $('refresh-cloud').disabled = locked;
    $('axis-region-settings').hidden = $('regex-settings').hidden = $('average-decimals-field').hidden = type !== 'base';
    $('average-decimals').disabled = $('average-decimals-reset').disabled = locked || !C.defaultsReady;
    $('average-decimals').value = state.averageDecimals === null ? '' : String(state.averageDecimals);
    $('average-decimals').setAttribute('aria-invalid', 'false'); $('average-decimals-error').textContent = '';
    function list(profiles, source, target) {
      const fragment = document.createDocumentFragment();
      for (const config of profiles) {
      const chosen = active?.name === config.name && state.activeSources[type] === source;
      const row = document.createElement('div'); row.className = 'config-row' + (chosen ? ' active' : '');
      const select = document.createElement('button'); select.className = 'config-choice';
      select.disabled = locked; select.setAttribute('aria-pressed', chosen ? 'true' : 'false');
      const name = document.createElement('span'); name.textContent = config.name + (chosen && dirty ? ' · 已修改' : ''); name.title = name.textContent;
      const count = document.createElement('small'); count.textContent = type === 'selection' ? `${config.selectedSeries.length} 勾选 · ${config.seriesAxes.length} 分配` : `均值 ${config.averageDecimals} 位`;
      select.append(name, count); select.addEventListener('click', () => applyConfig(config, source)); row.append(select);
      if (source === 'local') {
        const remove = document.createElement('button'); remove.className = 'remove-config'; remove.textContent = '×'; remove.disabled = locked || !state.storageReady; remove.setAttribute('aria-label', `删除本地配置 ${config.name}`); remove.title = '从本地 IndexedDB 删除此项';
        remove.addEventListener('click', () => removeLocalConfig(config)); row.append(remove);
      }
      fragment.append(row);
      }
      if (!profiles.length) { const p = document.createElement('p'); p.className = 'empty-list'; p.textContent = source === 'local' ? `暂无本地${CONFIG_LABELS[type]}配置。` : `暂无云端${CONFIG_LABELS[type]}配置。`; fragment.append(p); }
      $(target).replaceChildren(fragment);
    }
    list(configs, 'local', 'config-list'); list(cloud, 'cloud', 'cloud-config-list');
  }
  function switchConfigType(type) {
    state.configNames[state.configType] = $('config-name').value;
    state.configType = type; $('config-name').value = state.configNames[type]; renderConfigs();
  }
  function findConfigSeries(entry) {
    if (entry.sourceName !== undefined) {
      const original = state.data.series.find(s => s.sourceName === entry.sourceName && s.sourceOccurrence === entry.sourceOccurrence);
      if (original) return original;
    }
    const key = C.keyOf(entry.name, entry.occurrence);
    return state.data.series.find(s => s.key === key) || state.data.series.find(s => s.sourceName === entry.name && s.sourceOccurrence === entry.occurrence) || state.data.series.find(s => s.defaultName === entry.name && s.defaultOccurrence === entry.occurrence);
  }
  function matchConfig(config, report = true) {
    const missing = [], selected = new Set();
    for (const entry of config.selectedSeries) {
      const s = findConfigSeries(entry);
      if (!s) missing.push(entry.name); else { selected.add(s.key); if (entry.color) s.color = entry.color; }
    }
    state.selected = selected; matchSeriesAxes(config);
    if (missing.length && report) notify(`已匹配 ${selected.size} 条序列，${missing.length} 条未在当前工作表找到：${missing.slice(0, 4).join('、')}${missing.length > 4 ? '…' : ''}`, true);
    return missing;
  }
  function matchSeriesAxes(config) {
    state.axisAssignments = {};
    if (state.data) for (const entry of config.seriesAxes || []) { const s = findConfigSeries(entry); if (s) state.axisAssignments[s.key] = entry.axisId; }
  }
  function replaceCurrentHeaders(data) {
    const old = new Map(state.data.series.map(s => [s.column, { selected: state.selected.has(s.key), axis: state.axisAssignments[s.key], color: s.color }]));
    const selected = new Set(), assignments = {};
    for (const s of data.series) {
      const previous = old.get(s.column);
      if (previous?.selected) selected.add(s.key);
      if (previous?.axis) assignments[s.key] = previous.axis;
      if (previous) s.color = previous.color;
    }
    clearHover(); state.data = data; state.selected = selected; state.axisAssignments = assignments;
  }
  function applyHeaderRule(rule) {
    const validated = C.validateHeaderRule(rule);
    const renamed = state.data ? C.renameHeaders(state.data, validated) : null;
    if (renamed) replaceCurrentHeaders(renamed);
    state.headerRule = validated; resetPastePreview();
  }
  async function applyConfig(config, source = 'local') {
    await configsReady; if (state.busy || configLocked()) return;
    configBusy(true);
    try {
      config = C.validateProfile(config);
      const timeChanged = config.type === 'base' && state.data && config.timeMode !== state.lastMode;
      // Prepare every base field before committing a choice or mutating the current chart.
      const data = config.type === 'base' && state.data ? (timeChanged ? C.readSheet(state.workbook, state.data.sheetName, XLSX, config.timeMode, config.headerRule) : C.renameHeaders(state.data, config.headerRule)) : null;
      let remembered = false;
      if (state.storageReady) {
        try { await configStore.select(config.type, { source, name: config.name }); remembered = true; state.lastChoices[config.type] = { source, name: config.name }; }
        catch (error) { state.storageError = '无法记住配置选择：' + error.message; }
      }
      let missing = [];
      if (config.type === 'base') {
        if (data) replaceCurrentHeaders(data);
        if (timeChanged) { state.zoom = [0, 100]; resetInterval(); }
        state.axisLimits = config.axisLimits; state.axisRegions = config.axisRegions;
        state.headerRule = config.headerRule; state.averageDecimals = config.averageDecimals;
        $('time-mode').value = $('paste-time-mode').value = config.timeMode; state.lastMode = config.timeMode;
        resetPastePreview();
      } else if (state.data) missing = matchConfig(config);
      state[activeKey(config.type)] = config; state[dirtyKey(config.type)] = false;
      state.activeSources[config.type] = source;
      state.configNames[config.type] = config.name; $('config-name').value = config.name;
      updateSummary(); renderSeries(); renderChart(); renderConfigs();
      if (!missing.length) notify('已' + (state.data ? '应用' : '选择') + (source === 'cloud' ? '云端' : '本地') + CONFIG_LABELS[config.type] + '配置“' + config.name + '”。' + (remembered ? '' : '当前选择未能保存到本地数据库。'), !remembered);
    } catch (error) { notify('配置未应用：' + error.message, true); }
    finally { configBusy(false); }
  }
  async function saveLocalConfig() {
    await configsReady; if (state.busy || configLocked()) return;
    if (!state.storageReady) return notify('本地 IndexedDB 不可用，配置未保存。', true);
    if (!C.defaultsReady) return notify('请先成功读取 configs 中的默认配置。', true);
    const type = state.configType;
    if (type === 'base' && $('average-decimals').getAttribute('aria-invalid') === 'true') return notify('请先修正平均值小数位数。', true);
    if (type === 'selection' && !state.data) return notify('请先载入数据，再保存序列配置。', true);
    const name = $('config-name').value.trim() || `${CONFIG_LABELS[type]}配置 ${state.configs.filter(c => c.type === type).length + 1}`;
    const identity = s => ({ name: s.name, occurrence: s.occurrence, sourceName: s.sourceName, sourceOccurrence: s.sourceOccurrence });
    const fields = type === 'selection' ? {
      selectedSeries: selectedSeries().map(s => ({ ...identity(s), color: s.color })),
      seriesAxes: state.data.series.filter(s => state.axisAssignments[s.key]).map(s => ({ ...identity(s), axisId: state.axisAssignments[s.key] }))
    } : { timeMode: $('time-mode').value, axisLimits: state.axisLimits, axisRegions: state.axisRegions, headerRule: state.headerRule, averageDecimals: state.averageDecimals };
    let config;
    try { config = C.validateProfile({ schema: 'curve-viewer', version: 2, type, name, ...fields }); } catch (error) { notify(error.message, true); return; }
    configBusy(true);
    try {
      await configStore.putMany([config], true); await reloadLocalProfiles();
      state[activeKey(type)] = config; state.activeSources[type] = 'local'; state[dirtyKey(type)] = false; state.configNames[type] = name; $('config-name').value = name;
      notify(`${CONFIG_LABELS[type]}配置“${name}”已保存到本地 IndexedDB；同类同名项已更新。`);
    } catch (error) { state.storageError = `本地保存失败：${error.message}`; notify(state.storageError, true); }
    finally { configBusy(false); }
  }
  async function removeLocalConfig(config) {
    await configsReady; if (state.busy || configLocked() || !state.storageReady) return;
    if (!state.configs.includes(config)) return;
    configBusy(true);
    try { await configStore.remove(config.type, config.name); await reloadLocalProfiles(); notify(`已删除本地配置“${config.name}”。`); }
    catch (error) { state.storageError = `本地删除失败：${error.message}`; notify(state.storageError, true); }
    finally { configBusy(false); }
  }
  async function exportLocalType() {
    await configsReady; if (state.busy || configLocked() || !state.storageReady) return;
    const type = state.configType; configBusy(true);
    try {
      await reloadLocalProfiles(); const output = R.bundle(state.configs, type);
      download(new Blob([output.text], { type: 'application/json;charset=utf-8' }), output.filename);
      notify(`已导出本地全部 ${CONFIG_LABELS[type]}配置至 ${output.filename}，可手动替换 configs 中的同名文件。`);
    } catch (error) { notify(`导出失败：${error.message}`, true); }
    finally { configBusy(false); }
  }
  async function importConfigs(files) {
    await configsReady; if (configLocked()) return;
    if (!state.storageReady) return notify('本地 IndexedDB 不可用，无法导入本地配置。', true);
    const jsonFiles = Array.from(files).filter(f => /\.json$/i.test(f.name)).sort((a, b) => a.name.localeCompare(b.name));
    if (!jsonFiles.length) return notify('没有找到 JSON 配置文件。', true);
    let count = 0; const errors = []; configBusy(true);
    try {
    for (const file of jsonFiles) {
      try {
        if (file.size > R.MAX_BYTES) throw new Error('配置文件超过 10 MB');
        const configs = R.parseBundle(await file.text());
        await configStore.putMany(configs); count += configs.length;
      } catch (error) { errors.push(`${file.name}：${error.message}`); }
    }
    await reloadLocalProfiles();
    notify(`已导入 ${count} 个本地配置${errors.length ? `；${errors.length} 个文件失败。${errors[0]}` : '，点击列表中的配置即可应用。'}`, !!errors.length);
    } catch (error) { state.storageError = `本地配置读取失败：${error.message}`; notify(state.storageError, true); }
    finally { $('config-input').value = ''; configBusy(false); }
  }
  function applyAverageDecimals() {
    if (state.busy || configLocked() || !C.defaultsReady) return;
    const input = $('average-decimals');
    try {
      const decimals = C.validateAverageDecimals(input.value.trim() === '' ? NaN : Number(input.value));
      if (decimals !== state.averageDecimals) state.baseDirty = true;
      state.averageDecimals = decimals; input.setAttribute('aria-invalid', 'false'); $('average-decimals-error').textContent = '';
      renderIntervalResults(); renderConfigs();
    } catch (error) { input.setAttribute('aria-invalid', 'true'); $('average-decimals-error').textContent = error.message; }
  }
  function regexDraft() { return C.validateHeaderRule({ enabled: $('regex-enabled').checked, pattern: $('regex-pattern').value, flags: $('regex-flags').value, replacement: $('regex-replacement').value }); }
  function previewRegex() {
    try {
      const format = C.createHeaderFormatter(regexDraft());
      $('regex-preview').textContent = $('regex-sample').value.split(/\r?\n/).filter(Boolean).slice(0,12).map(text => `${text} → ${format(text)}`).join('\n') || '输入原始标题即可预览。';
      $('regex-error').textContent = ''; $('regex-apply').disabled = false;
    } catch (error) { $('regex-error').textContent = error.message; $('regex-preview').textContent = ''; $('regex-apply').disabled = true; }
  }
  function fillRegex(rule) {
    $('regex-enabled').checked = rule.enabled; $('regex-pattern').value = rule.pattern; $('regex-flags').value = rule.flags; $('regex-replacement').value = rule.replacement; previewRegex();
  }
  function openRegex() {
    if (state.busy || configLocked() || !C.defaultsReady) return;
    $('regex-sample').value = state.data ? [state.data.sourceTimeName, ...state.data.series.slice(0,5).map(s => s.sourceName)].join('\n') : '';
    fillRegex(state.headerRule); $('regex-dialog').showModal();
  }
  function applyRegex(event) {
    event.preventDefault(); if (state.busy) return;
    try {
      const rule = regexDraft(), changed = JSON.stringify(rule) !== JSON.stringify(state.headerRule);
      applyHeaderRule(rule); if (changed) state.baseDirty = true;
      updateSummary(); renderSeries(); renderChart(); renderConfigs(); $('regex-dialog').close();
      notify('标题规则已应用，保存为基础配置后可复用。');
    } catch (error) { $('regex-error').textContent = error.message; }
  }
  function insidePlot(event) {
    return state.axes.length > 0 && !$('view-panel').hidden && chart.containPixel({ gridIndex: 0 }, [event.offsetX, event.offsetY]);
  }
  function hoverPointAt(event) {
    const data = state.data;
    const x = chart.convertFromPixel({ xAxisIndex: 0 }, event.offsetX);
    const index = data.kind === 'category' ? Math.max(0, Math.min(data.rows.length - 1, Math.round(x))) : C.nearest(data.rows, x);
    const { top, bottom } = state.plot;
    return { data, index, yRatio: (event.offsetY - top) / Math.max(1, chart.getHeight() - top - bottom) };
  }
  function captureHover(event) {
    if (!insidePlot(event)) return;
    hover.point = hoverPointAt(event);
    refreshHover();
  }
  function refreshHover() {
    if (!state.data || !state.axes.length || $('view-panel').hidden) return hideHover();
    if (!hover.point || hover.point.data !== state.data) {
      const { left, right, top, bottom } = state.plot;
      hover.point = hoverPointAt({ offsetX: (left + chart.getWidth() - right) / 2, offsetY: (top + chart.getHeight() - bottom) / 2 });
    }
    const point = hover.point;
    const data = state.data, row = data.rows[point.index];
    const pixelX = chart.convertToPixel({ xAxisIndex: 0 }, data.kind === 'category' ? point.index : row.x);
    const { top, bottom, left, right } = state.plot, height = chart.getHeight(), width = chart.getWidth();
    if (!Number.isFinite(pixelX) || height <= top + bottom || pixelX < left - 1 || pixelX > width - right + 1) return hideHover();
    const line = $('cursor-line'); line.hidden = false; line.style.cssText = `left:${pixelX}px;top:${top}px;height:${height - top - bottom}px`;
    const pixelY = top + point.yRatio * (height - top - bottom), horizontal = $('cursor-horizontal');
    horizontal.hidden = !hover.crosshair;
    horizontal.style.cssText = `left:${left}px;top:${pixelY}px;width:${width - left - right}px`;
    const label = $('cursor-label'), card = $('hover-card');
    label.hidden = card.hidden = !hover.labels;
    if (!hover.labels) { clearSeriesFocus(); return; }
    label.textContent = timeText(row, true); label.style.left = `${Math.min(width - 95, Math.max(95, pixelX))}px`; label.style.top = `${height - bottom + 2}px`;
    card.style.maxHeight = `${height - 16}px`;
    const selected = selectedSeries();
    // Retain the same rows while the pointer moves so highlighting and scroll position survive value updates.
    if (hoverCardData !== data || selected.length !== hoverCardSeries.length || selected.some((s, i) => s.key !== hoverCardSeries[i].key)) {
      clearSeriesFocus(); hoverCardRows.clear(); hoverCardData = data; hoverCardSeries = selected;
      const fragment = document.createDocumentFragment();
      hoverCardTime = document.createElement('div'); hoverCardTime.className = 'hover-time'; fragment.append(hoverCardTime);
      for (const s of selected) {
        const element = document.createElement('div'); element.className = 'hover-row'; element.setAttribute('data-series-id', s.key);
        const swatch = document.createElement('span'), name = document.createElement('span'), value = document.createElement('strong');
        swatch.className = 'swatch'; name.className = 'hover-name';
        element.append(swatch, name, value); fragment.append(element);
        hoverCardRows.set(s.key, { element, swatch, name, value });
      }
      card.replaceChildren(fragment);
    }
    hoverCardTime.textContent = `${timeText(row)} · 第 ${row.sourceRow} 行`;
    for (const s of selected) {
      const entry = hoverCardRows.get(s.key);
      entry.swatch.style.background = s.color; entry.name.textContent = entry.name.title = s.label;
      entry.value.textContent = C.formatNumber(row.values[data.series.indexOf(s)]);
    }
    // Keep the saved data point anchored when resizing or changing the view.
    const cardWidth = card.offsetWidth;
    card.style.left = `${pixelX + cardWidth + 20 < width ? pixelX + 18 : Math.max(8, pixelX - cardWidth - 18)}px`;
    card.style.top = `${Math.max(6, Math.min(pixelY - 24, height - card.offsetHeight - 8))}px`;
  }
  function plotPointer(event) {
    const rect = $('chart').getBoundingClientRect();
    return { offsetX: event.clientX - rect.left, offsetY: event.clientY - rect.top };
  }
  function refreshSeriesFocus(position) {
    const card = $('hover-card');
    if (!seriesFocusInside || !hover.labels || card.hidden) return clearSeriesFocus();
    const series = chart.seriesAtPixel(position.offsetX, position.offsetY);
    const entry = series && hoverCardRows.get(series.id);
    if (!entry) return clearSeriesFocus();
    if (activeHoverRow !== entry.element) {
      activeHoverRow?.classList.toggle('hover-row-active', false);
      activeHoverRow = entry.element; activeHoverRow.classList.toggle('hover-row-active', true);
    }
    const top = entry.element.offsetTop, bottom = top + entry.element.offsetHeight, padding = 6;
    if (top < card.scrollTop) card.scrollTop = Math.max(0, top - padding);
    else if (bottom > card.scrollTop + card.clientHeight) card.scrollTop = Math.max(0, bottom - card.clientHeight + padding);
  }
  // Delegate to the wrapper so shortcuts also work over the retained value card.
  $('plot-wrap').addEventListener('mousemove', event => {
    const position = plotPointer(event);
    if (interval.drag || !insidePlot(position)) return clearSeriesFocus();
    if ($('hover-card').contains?.(event.target)) clearSeriesFocus();
    else seriesFocusInside = true;
    pointer = position;
    if (!hoverPending) {
      hoverPending = true; const epoch = hoverEpoch;
      requestAnimationFrame(() => {
        if (epoch !== hoverEpoch) return;
        hoverPending = false;
        if (pointer) {
          if (hover.following) captureHover(pointer);
          refreshSeriesFocus(pointer);
        }
      });
    }
  });
  $('plot-wrap').addEventListener('mouseleave', clearSeriesFocus);
  $('plot-wrap').addEventListener('click', event => {
    const position = plotPointer(event);
    if (!event.ctrlKey || event.button !== 0 || !insidePlot(position)) return;
    event.preventDefault(); cancelHoverMove(); hover.following = !hover.following;
    if (hover.following) captureHover(position);
    seriesFocusInside = true; refreshSeriesFocus(position);
    updateHoverStatus();
  });
  $('plot-wrap').addEventListener('mousedown', event => {
    const position = plotPointer(event);
    if (!event.ctrlKey || event.button !== 1 || !insidePlot(position)) return;
    event.preventDefault(); hover.crosshair = !hover.crosshair;
    if (hover.crosshair && hover.following) captureHover(position);
    else refreshHover();
    updateHoverStatus();
  });
  $('plot-wrap').addEventListener('auxclick', event => {
    if (event.ctrlKey && event.button === 1 && insidePlot(plotPointer(event))) event.preventDefault();
  });
  $('plot-wrap').addEventListener('contextmenu', event => {
    if (!event.ctrlKey || !insidePlot(plotPointer(event))) return;
    event.preventDefault(); hover.labels = !hover.labels; refreshHover(); updateHoverStatus();
  });
  chart.on('datazoom', event => { const z = event.batch?.[0] || event; state.zoom = [z.start ?? state.zoom[0], z.end ?? state.zoom[1]]; cancelHoverMove(); refreshHover(); refreshInterval(); });
  new ResizeObserver(() => { if (!$('view-panel').hidden) resizeIntervalChart(); }).observe($('chart'));
  window.addEventListener('resize', () => resizeIntervalChart());
  $('interval-panel-toggle').onclick = () => { intervalLayout.collapsed = !intervalLayout.collapsed; renderIntervalResults(); resizeIntervalChart(true); };
  $('interval-copy').onclick = copyIntervalTable;
  bindIntervalResize($('interval-panel-resizer'), {
    direction: -1, limits: intervalPanelLimits,
    get: () => $('interval-results').getBoundingClientRect().width || intervalLayout.width || Math.min(600, ($('chart-body').clientWidth || chart.getWidth()) * .38),
    set: width => { intervalLayout.width = width; $('interval-results').style.width = `${width}px`; resizeIntervalChart(); }
  });
  bindIntervalHandle('interval-start', 0); bindIntervalHandle('interval-end', 1);
  $('interval-enabled').onchange = () => {
    interval.enabled = $('interval-enabled').checked; interval.drag = null;
    refreshInterval(); renderIntervalResults();
  };
  for (const key of Object.keys(INTERVAL_METRICS)) $('interval-' + key).onchange = () => {
    $('interval-' + key).checked ? interval.metrics.add(key) : interval.metrics.delete(key);
    renderIntervalResults();
  };
  $('interval-reset').onclick = () => { resetInterval(); refreshInterval(); renderIntervalResults(); };
  for (const name of ['view', 'paste']) {
    $('tab-' + name).onclick = () => activateTab(name);
    $('tab-' + name).onkeydown = event => {
      if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return;
      event.preventDefault();
      activateTab(event.key === 'Home' ? 'view' : event.key === 'End' ? 'paste' : name === 'view' ? 'paste' : 'view', true);
    };
  }
  $('paste-time-mode').replaceChildren(...Array.from($('time-mode').options, option => option.cloneNode(true)));
  $('paste-input').oninput = resetPastePreview;
  $('paste-input').onkeydown = event => { if ((event.ctrlKey || event.metaKey) && event.key === 'Enter') { event.preventDefault(); processPaste(true); } };
  $('paste-clear').onclick = () => { $('paste-input').value = ''; resetPastePreview(); $('paste-input').focus(); };
  $('paste-preview-button').onclick = () => processPaste(false);
  $('paste-load').onclick = () => processPaste(true);
  $('upload-button').onclick = () => $('data-input').click();
  $('data-input').onchange = e => loadDataFile(e.target.files[0]);
  $('series-search').oninput = renderSeries;
  $('select-all').onclick = () => { matchedSeries().forEach(s => state.selected.add(s.key)); state.dirty = true; renderSeries(); renderChart(); renderConfigs(); };
  $('select-none').onclick = () => { matchedSeries().forEach(s => state.selected.delete(s.key)); state.dirty = true; renderSeries(); renderChart(); renderConfigs(); };
  $('sheet-select').onchange = () => {
    if (!state.data) return;
    const previous = state.data.sheetName;
    try { replaceData(state.workbook, $('sheet-select').value, state.filename); }
    catch (error) { $('sheet-select').value = previous; notify(error.message, true); }
  };
  $('time-mode').onchange = () => {
    if (!state.data) return;
    const previousMode = state.lastMode || 'auto', oldDirty = state.baseDirty;
    try { state.baseDirty = true; replaceData(state.workbook, state.data.sheetName, state.filename, true); state.lastMode = $('time-mode').value; }
    catch (error) { $('time-mode').value = previousMode; state.baseDirty = oldDirty; notify(error.message, true); }
  };
  $('reset-zoom').onclick = () => { if (!state.data) return; state.zoom = [0, 100]; chart.dispatchAction({ type: 'dataZoom', start: 0, end: 100 }); refreshHover(); };
  $('clear-data').onclick = clearData;
  $('export-data').onclick = exportData;
  $('toggle-sidebar').onclick = () => setSidebarCollapsed(!$('series-sidebar').hidden);
  $('series-sidebar').addEventListener('keydown', event => { if (event.key === 'Escape') { setSidebarCollapsed(true); $('toggle-sidebar').focus(); } });
  $('axis-settings').onclick = () => openAxisSettings();
  $('series-axis-settings').onclick = openSeriesAxes;
  $('series-axis-search').oninput = renderSeriesAxes;
  $('series-axis-form').onsubmit = applySeriesAxes;
  $('series-axis-cancel').onclick = () => $('series-axis-dialog').close();
  $('series-axis-reset').onclick = () => { axisAssignmentDraft = {}; renderSeriesAxes(); };
  $('axis-region-settings').onclick = openAxisRegions;
  $('axis-region-form').onsubmit = applyAxisRegions;
  $('axis-region-cancel').onclick = () => $('axis-region-dialog').close();
  $('axis-region-reset-all').onclick = () => { regionEditors.forEach(resetRegionEditor); clearRegionError(); };
  $('axis-form').onsubmit = applyAxisSettings;
  $('axis-cancel').onclick = () => $('axis-dialog').close();
  $('axis-reset-all').onclick = () => { resetAllLimits = true; axisEditors.forEach(resetAxisEditor); clearAxisError(); };
  $('save-config').onclick = saveLocalConfig;
  $('export-configs').onclick = exportLocalType;
  $('refresh-cloud').onclick = () => refreshCloud();
  for (const type of C.CONFIG_TYPES) $('config-tab-' + type).onclick = () => switchConfigType(type);
  $('average-decimals').onchange = applyAverageDecimals;
  $('average-decimals-reset').onclick = () => { $('average-decimals').value = String(C.getDefaults('base').averageDecimals); applyAverageDecimals(); };
  $('regex-settings').onclick = openRegex;
  $('regex-form').onsubmit = applyRegex;
  $('regex-cancel').onclick = () => $('regex-dialog').close();
  $('regex-reset').onclick = () => fillRegex(C.DEFAULT_HEADER_RULE);
  for (const id of ['regex-enabled', 'regex-pattern', 'regex-flags', 'regex-replacement', 'regex-sample']) $(id).oninput = previewRegex;
  $('config-name').addEventListener('keydown', e => { if (e.key === 'Enter') return saveLocalConfig(); });
  $('import-config').onclick = () => $('config-input').click();
  $('config-input').onchange = e => importConfigs(e.target.files);
  window.addEventListener('focus', refreshLocal);
  $('help-top').onclick = () => $('help-dialog').showModal();
  $('close-help').onclick = () => $('help-dialog').close();
  let dragDepth = 0;
  window.addEventListener('dragenter', e => { if (!e.dataTransfer?.types.includes('Files')) return; e.preventDefault(); dragDepth++; $('drop-overlay').hidden = false; });
  window.addEventListener('dragover', e => { if (e.dataTransfer?.types.includes('Files')) e.preventDefault(); });
  window.addEventListener('dragleave', e => { e.preventDefault(); if (--dragDepth <= 0) { dragDepth = 0; $('drop-overlay').hidden = true; } });
  window.addEventListener('drop', async e => {
    e.preventDefault(); dragDepth = 0; $('drop-overlay').hidden = true;
    const files = Array.from(e.dataTransfer?.files || []);
    for (const file of files) await loadDataFile(file);
  });
  updateSummary(); renderSeries(); renderConfigs(); renderChart(); updateHoverStatus();
  configsReady = initializeConfigs(); window.CurveAppReady = configsReady;
  $('sheet-select').hidden = true; setSidebarCollapsed((window.innerWidth || 1280) <= 800);
})();
