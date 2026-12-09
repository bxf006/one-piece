/* Curve Viewer — data and configuration helpers. */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) {
    api.configureDefaults(Object.fromEntries(api.CONFIG_TYPES.map(type => [type, require('../configs/' + type + '.json').defaults])));
    module.exports = api;
  }
  else root.CurveCore = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';
  const RANGE_IDS = ['small', 'thermal', 'medium', 'large'];
  const AXIS_IDS = [...RANGE_IDS, 'auto', 'auto-middle-left', 'auto-bottom-right', 'auto-full-left'];
  const PALETTE = [], RANGES = [], AXIS_GROUPS = [];
  let defaults = null, DEFAULT_HEADER_RULE;
  function requireDefaults() {
    if (!defaults) throw new Error('默认配置尚未载入，请检查 configs/base.json、selection.json 并刷新云端配置。');
    return defaults;
  }
  function getDefaults(type) {
    const value = requireDefaults();
    return JSON.parse(JSON.stringify(type ? value[type] : value));
  }
  function numeric(value) {
    if (typeof value === 'number') return Number.isFinite(value) ? value : null;
    if (typeof value !== 'string' || !value.trim()) return null;
    const s = value.trim();
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return null;
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
  }
  function rangeFor(min, max) {
    return RANGES.find(range => min >= range.min && max <= range.max) || null;
  }
  function colorAt(index) {
    const color = requireDefaults().selection.fallbackColor;
    return PALETTE[index] || `hsl(${Math.round(index * color.hueStep % 360)}, ${color.saturation}%, ${color.lightness}%)`;
  }
  function keyOf(name, occurrence = 1) { return JSON.stringify([name, occurrence]); }
  function validateHeaderRule(value = DEFAULT_HEADER_RULE) {
    if (!value || typeof value !== 'object' || Array.isArray(value) || typeof value.enabled !== 'boolean' || typeof value.pattern !== 'string' || !value.pattern || value.pattern.length > 1000 || typeof value.flags !== 'string' || !/^[gimsu]*$/.test(value.flags) || typeof value.replacement !== 'string' || value.replacement.length > 1000) throw new Error('标题规则需要启用状态、1～1000 字符的正则、g/i/m/s/u 标志及替换文本。');
    try { new RegExp(value.pattern, value.flags); } catch (error) { throw new Error(`正则表达式无效：${error.message}`); }
    return { enabled: value.enabled, pattern: value.pattern, flags: value.flags, replacement: value.replacement };
  }
  function createHeaderFormatter(value = DEFAULT_HEADER_RULE) {
    const rule = validateHeaderRule(value), regex = new RegExp(rule.pattern, rule.flags);
    return value => {
      const text = String(value ?? '').trim();
      if (!rule.enabled) return text;
      regex.lastIndex = 0;
      return text.replace(regex, rule.replacement).trim() || text;
    };
  }
  function normalizeHeader(value, rule = DEFAULT_HEADER_RULE) { return createHeaderFormatter(rule)(value); }
  function renameHeaders(data, rule) {
    const format = createHeaderFormatter(rule), occurrences = new Map();
    const series = data.series.map(s => {
      const name = format(s.sourceName), occurrence = (occurrences.get(name) || 0) + 1;
      occurrences.set(name, occurrence);
      return { ...s, name, occurrence, key: keyOf(name, occurrence), label: name + (occurrence > 1 ? ` (${occurrence})` : '') };
    });
    return { ...data, series, timeName: format(data.sourceTimeName) };
  }
  function parseTextTime(value) {
    if (value instanceof Date) return Number.isFinite(value.getTime()) ? value.getTime() : null;
    if (typeof value !== 'string') return null;
    const s = value.trim();
    const clock = /^(\d{1,3}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?$/.exec(s);
    if (clock) {
      const [, h, m, sec = '0', ms = '0'] = clock;
      if (+m > 59 || +sec > 59) return null;
      return ((+h * 60 + +m) * 60 + +sec) * 1000 + +ms.padEnd(3, '0');
    }
    const date = /^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:[ T](\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?)?$/.exec(s);
    if (date) {
      const [, y, mo, d, h = '0', m = '0', sec = '0', ms = '0'] = date;
      if (+mo < 1 || +mo > 12 || +d < 1 || +h > 23 || +m > 59 || +sec > 59) return null;
      const t = Date.UTC(+y, +mo - 1, +d, +h, +m, +sec, +ms.padEnd(3, '0'));
      const check = new Date(t);
      return check.getUTCMonth() === +mo - 1 && check.getUTCDate() === +d ? t : null;
    }
    if (/^\d{4}-\d{2}-\d{2}T.*(?:Z|[+-]\d{2}:?\d{2})$/i.test(s)) {
      const t = Date.parse(s); return Number.isFinite(t) ? t : null;
    }
    return null;
  }
  function excelTime(value, XLSX, date1904) {
    const n = numeric(value);
    if (n === null) return parseTextTime(value);
    const d = XLSX.SSF.parse_date_code(n, { date1904 });
    if (!d) return null;
    return Date.UTC(d.y, d.m - 1, d.d, d.H, d.M, d.S, Math.round((d.u || 0) * 1000));
  }
  function readSheet(workbook, sheetName, XLSX, mode = requireDefaults().base.timeMode, headerRule = DEFAULT_HEADER_RULE) {
    requireDefaults();
    const formatHeader = createHeaderFormatter(headerRule);
    const sheet = workbook.Sheets[sheetName];
    if (!sheet || !sheet['!ref']) throw new Error('工作表为空，请选择含有数据的工作表。');
    const bounds = XLSX.utils.decode_range(sheet['!ref']);
    if (bounds.e.r > 250000 || bounds.e.c > 511) throw new Error('单张工作表最多支持 250,000 行和 512 列，请先缩小数据范围。');
    const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: true, blankrows: true, range: { s: { r: 0, c: 0 }, e: bounds.e } });
    if (raw.length < 2 || raw[0].length < 2) throw new Error('需要至少两列：第一列为时间，第二列起为数值序列；第一行填写名称。');
    const headers = raw[0];
    const occurrences = new Map(), sourceOccurrences = new Map(), defaultOccurrences = new Map(), defaultFormat = createHeaderFormatter();
    const series = [];
    for (let c = 1; c <= bounds.e.c; c++) {
      if (headers[c] == null && !raw.slice(1).some(row => row[c] != null)) continue;
      const sourceName = String(headers[c] ?? `序列 ${c}`).trim() || `序列 ${c}`;
      const name = formatHeader(sourceName);
      const defaultName = defaultFormat(sourceName), defaultOccurrence = (defaultOccurrences.get(defaultName) || 0) + 1;
      defaultOccurrences.set(defaultName, defaultOccurrence);
      const sourceOccurrence = (sourceOccurrences.get(sourceName) || 0) + 1;
      sourceOccurrences.set(sourceName, sourceOccurrence);
      const occurrence = (occurrences.get(name) || 0) + 1;
      occurrences.set(name, occurrence);
      series.push({ key: keyOf(name, occurrence), name, occurrence, sourceName, sourceOccurrence, defaultName, defaultOccurrence, label: name + (occurrence > 1 ? ` (${occurrence})` : ''), column: c, color: colorAt(series.length), min: Infinity, max: -Infinity, count: 0 });
    }
    if (!series.length) throw new Error('没有找到数值序列。');
    const firstIndex = raw.findIndex((r, i) => i > 0 && r[0] != null && String(r[0]).trim() !== '');
    if (firstIndex < 0) throw new Error('第一列没有有效时间。');
    const first = raw[firstIndex][0];
    const firstCell = sheet[XLSX.utils.encode_cell({ r: firstIndex, c: 0 })];
    let detected = mode;
    if (mode === 'auto') {
      if (firstCell?.z && XLSX.SSF.is_date(firstCell.z) && typeof first === 'number') detected = 'excel';
      else if (numeric(first) !== null) detected = 'number';
      else if (parseTextTime(first) !== null) detected = 'date';
      else detected = 'text';
    }
    const date1904 = !!workbook.Workbook?.WBProps?.date1904;
    const kind = ['excel', 'date', 'unix-s', 'unix-ms'].includes(detected) ? 'time' : detected === 'text' ? 'category' : 'value';
    const rows = [];
    let skipped = 0, missing = 0, minX = Infinity, maxX = -Infinity;
    for (let r = 1; r < raw.length; r++) {
      const row = raw[r];
      if (row.every(v => v == null || v === '')) continue;
      let x = null;
      if (row[0] != null && String(row[0]).trim() !== '') {
        if (detected === 'text') x = rows.length;
        else if (detected === 'excel') x = excelTime(row[0], XLSX, date1904);
        else if (detected === 'date') x = parseTextTime(row[0]);
        else { x = numeric(row[0]); if (x !== null && detected === 'unix-s') x *= 1000; }
      }
      if (x === null || !Number.isFinite(x) || (kind === 'time' && Math.abs(x) > 8640000000000000)) { skipped++; continue; }
      const values = series.map(s => {
        const cell = sheet[XLSX.utils.encode_cell({ r, c: s.column })];
        const value = cell?.t === 'e' ? null : numeric(row[s.column]);
        if (value === null) missing++;
        else { s.min = Math.min(s.min, value); s.max = Math.max(s.max, value); s.count++; }
        return value;
      });
      rows.push({ x, label: firstCell && kind === 'time' ? formatTime(x, false) : String(row[0]), values, sourceRow: r + 1 });
      minX = Math.min(minX, x); maxX = Math.max(maxX, x);
    }
    if (!rows.length) throw new Error('没有可绘制的数据。请检查第一列，或更改时间格式。');
    if (!series.some(s => s.count)) throw new Error('第二列起没有有效数值。请检查单元格内容。');
    for (const s of series) { s.range = s.count ? rangeFor(s.min, s.max) : null; if (!s.count) s.min = s.max = null; }
    const sourceTimeName = String(headers[0] || '时间');
    return { rows, series, domain: [minX, maxX], kind, detected, skipped, missing, sourceTimeName, timeName: formatHeader(sourceTimeName), sheetName };
  }
  function formatNumber(n) {
    if (n == null || !Number.isFinite(n)) return '—';
    return new Intl.NumberFormat('zh-CN', { maximumSignificantDigits: 8 }).format(n);
  }
  function validateAverageDecimals(value) {
    if (!Number.isInteger(value) || value < 0 || value > 12) throw new Error('平均值小数位数须为 0～12 的整数。');
    return value;
  }
  function formatAverage(value, decimals = requireDefaults().base.averageDecimals) {
    const digits = validateAverageDecimals(decimals);
    if (!Number.isFinite(value)) return '—';
    return new Intl.NumberFormat('zh-CN', { minimumFractionDigits: digits, maximumFractionDigits: digits }).format(value);
  }
  function formatTime(t, short = false) {
    const d = new Date(t);
    const clock = d.toISOString().slice(11, 23).replace(/\.000$/, '');
    if (short || (t >= 0 && t < 86400000)) return clock;
    return d.toISOString().slice(0, 10) + ' ' + clock;
  }
  function formatDuration(milliseconds) {
    if (!Number.isFinite(milliseconds)) return '—';
    const total = Math.round(Math.abs(milliseconds)), seconds = Math.floor(total / 1000);
    const clock = [Math.floor(seconds / 3600), Math.floor(seconds / 60) % 60, seconds % 60].map(value => String(value).padStart(2, '0')).join(':');
    const fraction = total % 1000;
    return clock + (fraction ? '.' + String(fraction).padStart(3, '0') : '');
  }
  function dataRange(min, max) {
    const rule = requireDefaults().base.autoBounds, factor = rule.paddingPercent / 100, span = max - min;
    const padding = min === max ? Math.max(rule.minimumConstantPadding, Math.abs(min) * factor) : Number.isFinite(span) ? span * factor : max * factor - min * factor;
    const lower = Number.isFinite(min - padding) ? min - padding : min, upper = Number.isFinite(max + padding) ? max + padding : max;
    return { min: rule.roundOutward ? Math.floor(lower) : lower, max: rule.roundOutward ? Math.ceil(upper) : upper };
  }
  function validateAxisLimits(value = {}) {
    if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('坐标范围必须是对象。');
    const limits = {}, ids = new Set(AXIS_IDS);
    for (const [id, range] of Object.entries(value)) {
      if (!ids.has(id)) throw new Error('配置包含未知坐标轴。');
      if (!range || typeof range !== 'object' || Array.isArray(range) || !Number.isFinite(range.min) || !Number.isFinite(range.max)) throw new Error('坐标上下限必须是有效数字。');
      if (range.min >= range.max) throw new Error('坐标下限必须小于上限。');
      if (!Number.isFinite(range.max - range.min)) throw new Error('坐标范围过大，请缩小上下限。');
      limits[id] = { min: range.min, max: range.max };
    }
    return limits;
  }
  function axisIdFor(series, assignments = {}) { return assignments[series.key] || series.range?.id || 'auto'; }
  function validateAxisRegions(value = {}) {
    if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('坐标区域必须是对象。');
    const regions = {}, ids = new Set(AXIS_IDS);
    for (const [id, region] of Object.entries(value)) {
      if (!ids.has(id)) throw new Error('配置包含未知坐标组。');
      if (!region || typeof region !== 'object' || Array.isArray(region) || !Number.isFinite(region.start) || !Number.isFinite(region.end)) throw new Error('区域起始、终止比例必须是有效数字。');
      if (region.start < 0 || region.end > 100 || region.start >= region.end) throw new Error('区域比例须满足 0 ≤ 起始 < 终止 ≤ 100。');
      regions[id] = { start: region.start, end: region.end };
    }
    return regions;
  }
  function axisRegionFor(group, regions = {}) { return regions[group.id] || { start: group.band[0] * 100, end: group.band[1] * 100 }; }
  function axisRegionLabel(group, regions = {}) {
    const region = axisRegionFor(group, regions);
    return `${formatNumber(region.start)}%～${formatNumber(region.end)}%`;
  }
  function axisGroupLabel(group, regions = {}) {
    return `${group.groupLabel || group.label}组 · ${axisRegionLabel(group, regions)} · ${group.side}`;
  }
  function axesFor(series, limits = {}, assignments = {}, regions = {}) {
    return AXIS_GROUPS.flatMap(group => {
      const members = series.filter(s => s.count && axisIdFor(s, assignments) === group.id);
      if (!members.length) return [];
      const range = limits[group.id] || dataRange(Math.min(...members.map(s => s.min)), Math.max(...members.map(s => s.max)));
      const region = axisRegionFor(group, regions);
      return [{ ...group, ...range, band: [region.start / 100, region.end / 100], region: axisRegionLabel(group, regions), groupLabel: group.label, manual: !!limits[group.id], label: `${formatNumber(range.min)} ~ ${formatNumber(range.max)}` }];
    });
  }
  function nearest(rows, x) {
    let index = -1, distance = Infinity;
    for (let i = 0; i < rows.length; i++) {
      const current = Math.abs(rows[i].x - x);
      if (index < 0 || current < distance) { index = i; distance = current; }
    }
    return index;
  }
  // Inclusive sample statistics; source order and duplicate timestamps are preserved.
  function intervalStats(rows, columns, from, to) {
    const lo = Math.min(from, to), hi = Math.max(from, to);
    const result = columns.map(() => ({ count: 0, min: null, max: null, mean: null }));
    if (!Number.isFinite(lo) || !Number.isFinite(hi)) return result;
    for (const row of rows) {
      if (!Number.isFinite(row.x) || row.x < lo || row.x > hi) continue;
      columns.forEach((column, index) => {
        const value = row.values[column];
        if (!Number.isFinite(value)) return;
        const stat = result[index];
        stat.count++;
        stat.min = stat.min === null ? value : Math.min(stat.min, value);
        stat.max = stat.max === null ? value : Math.max(stat.max, value);
        if (stat.count === 1) stat.mean = value;
        else {
          const delta = value - stat.mean;
          stat.mean = Number.isFinite(delta) ? stat.mean + delta / stat.count : stat.mean * (1 - 1 / stat.count) + value / stat.count;
        }
      });
    }
    return result;
  }
  const TIME_MODES = ['auto', 'excel', 'date', 'number', 'text', 'unix-s', 'unix-ms'];
  const CONFIG_TYPES = ['base', 'selection'];
  function validateEntries(entries, axes = false) {
    if (!Array.isArray(entries) || entries.length > 512) throw new Error((axes ? 'seriesAxes' : 'selectedSeries') + ' 必须是最多 512 项的数组。');
    const keys = new Set();
    return entries.map(entry => {
      if (!entry || typeof entry.name !== 'string' || !entry.name || entry.name.length > 1000 || !Number.isInteger(entry.occurrence) || entry.occurrence < 1 || entry.occurrence > 512) throw new Error('配置中的序列名称或序号无效。');
      const key = keyOf(entry.name, entry.occurrence);
      if (keys.has(key)) throw new Error('配置中存在重复序列。'); keys.add(key);
      const value = { name: entry.name, occurrence: entry.occurrence };
      if (axes) {
        if (!AXIS_IDS.includes(entry.axisId)) throw new Error('配置中的曲线坐标分配无效。');
        value.axisId = entry.axisId;
      } else if (validColor(entry.color)) value.color = entry.color;
      if (entry.sourceName !== undefined || entry.sourceOccurrence !== undefined) {
        if (typeof entry.sourceName !== 'string' || !entry.sourceName || entry.sourceName.length > 1000 || !Number.isInteger(entry.sourceOccurrence) || entry.sourceOccurrence < 1 || entry.sourceOccurrence > 512) throw new Error('配置中的原始列名或序号无效。');
        value.sourceName = entry.sourceName; value.sourceOccurrence = entry.sourceOccurrence;
      }
      return value;
    });
  }
  function validateProfile(value) {
    if (!value || value.schema !== 'curve-viewer' || value.version !== 2 || !CONFIG_TYPES.includes(value.type)) throw new Error('需要基础配置或序列配置，旧版配置不再支持。');
    if (typeof value.name !== 'string' || !value.name.trim() || value.name.length > 120) throw new Error('配置名称应为 1～120 个字符。');
    const profile = { schema: 'curve-viewer', version: 2, type: value.type, name: value.name.trim() };
    const fields = { base: ['timeMode', 'axisLimits', 'axisRegions', 'headerRule', 'averageDecimals'], selection: ['selectedSeries', 'seriesAxes'] };
    for (const type of CONFIG_TYPES) if (type !== value.type) for (const field of fields[type]) {
      if (Object.hasOwn(value, field)) throw new Error('分类配置不能混入其他类型的字段：' + field);
    }
    if (value.type === 'selection') return { ...profile, selectedSeries: validateEntries(value.selectedSeries), seriesAxes: validateEntries(value.seriesAxes === undefined ? [] : value.seriesAxes, true) };
    if (!TIME_MODES.includes(value.timeMode)) throw new Error('基础配置中的时间格式无效。');
    return { ...profile, timeMode: value.timeMode, axisLimits: validateAxisLimits(value.axisLimits), axisRegions: validateAxisRegions(value.axisRegions), headerRule: validateHeaderRule(value.headerRule || null), averageDecimals: validateAverageDecimals(value.averageDecimals) };
  }
  function validateProfiles(values) {
    const keys = new Set();
    return values.map(value => {
      const profile = validateProfile(value), key = keyOf(profile.type, profile.name);
      if (keys.has(key)) throw new Error('同类配置名称重复：' + profile.name);
      keys.add(key); return profile;
    });
  }
  function validColor(value) {
    if (typeof value !== 'string') return false;
    if (/^#[0-9a-f]{6}$/i.test(value)) return true;
    const match = /^hsl\((\d+(?:\.\d+)?), (\d+(?:\.\d+)?)%, (\d+(?:\.\d+)?)%\)$/.exec(value);
    return !!match && +match[1] <= 360 && +match[2] <= 100 && +match[3] <= 100;
  }
  function validateDefaults(type, value) {
    if (!CONFIG_TYPES.includes(type) || !value || typeof value !== 'object' || Array.isArray(value)) throw new Error(`${type}.json 缺少有效的 defaults。`);
    if (type === 'selection') {
      const selection = validateProfile({ schema: 'curve-viewer', version: 2, type, name: 'defaults', selectedSeries: value.selectedSeries, seriesAxes: value.seriesAxes });
      if (!Array.isArray(value.palette) || !value.palette.length || value.palette.length > 512 || !value.palette.every(validColor)) throw new Error('selection.json 的默认配色 palette 无效。');
      const color = value.fallbackColor;
      if (!color || !Number.isFinite(color.hueStep) || color.hueStep <= 0 || color.hueStep > 360 || !Number.isFinite(color.saturation) || color.saturation < 0 || color.saturation > 100 || !Number.isFinite(color.lightness) || color.lightness < 0 || color.lightness > 100) throw new Error('selection.json 的 fallbackColor 无效。');
      return { selectedSeries: selection.selectedSeries, seriesAxes: selection.seriesAxes, palette: [...value.palette], fallbackColor: { hueStep: color.hueStep, saturation: color.saturation, lightness: color.lightness } };
    }
    if (!TIME_MODES.includes(value.timeMode)) throw new Error('base.json 的默认时间格式无效。');
    const axes = validateProfile({ schema: 'curve-viewer', version: 2, type, name: 'defaults', timeMode: value.timeMode, axisLimits: value.axisLimits, axisRegions: value.axisRegions, headerRule: value.headerRule, averageDecimals: value.averageDecimals });
    if (!AXIS_IDS.every(id => axes.axisRegions[id])) throw new Error('base.json 的 defaults.axisRegions 必须包含所有坐标组。');
    if (!Array.isArray(value.axisGroups) || value.axisGroups.length !== AXIS_IDS.length) throw new Error('base.json 的 defaults.axisGroups 必须包含所有坐标组。');
    const seen = new Set(), groups = value.axisGroups.map(group => {
      if (!group || !AXIS_IDS.includes(group.id) || seen.has(group.id) || typeof group.label !== 'string' || !group.label.trim() || group.label.length > 120 || !validColor(group.color)) throw new Error('默认坐标组的标识、名称或颜色无效。');
      seen.add(group.id);
      if (!['L', 'R'].includes(group.side)) throw new Error('默认坐标组的 side 必须为 L 或 R。');
      if (typeof group.autoMatch !== 'boolean' || (group.id === 'auto' && !group.autoMatch)) throw new Error('默认坐标组的 autoMatch 必须为布尔值，兜底自动组须参与自动匹配。');
      const ranged = RANGE_IDS.includes(group.id);
      if (ranged && (!Number.isFinite(group.min) || !Number.isFinite(group.max) || group.min >= group.max)) throw new Error('默认坐标组的范围无效。');
      if (!ranged && (group.min !== undefined || group.max !== undefined || (group.id !== 'auto' && group.autoMatch))) throw new Error('手动自动组不能设置匹配范围或参与自动匹配。');
      return { id: group.id, ...(ranged ? { min: group.min, max: group.max } : {}), label: group.label, color: group.color, side: group.side, autoMatch: group.autoMatch };
    });
    const bounds = value.autoBounds;
    if (!bounds || !Number.isFinite(bounds.paddingPercent) || bounds.paddingPercent < 0 || bounds.paddingPercent > 100 || !Number.isFinite(bounds.minimumConstantPadding) || bounds.minimumConstantPadding <= 0 || typeof bounds.roundOutward !== 'boolean') throw new Error('base.json 的默认自动上下限规则无效。');
    return { timeMode: axes.timeMode, axisLimits: axes.axisLimits, axisRegions: axes.axisRegions, headerRule: axes.headerRule, averageDecimals: axes.averageDecimals, axisGroups: groups,
      autoBounds: { paddingPercent: bounds.paddingPercent, minimumConstantPadding: bounds.minimumConstantPadding, roundOutward: bounds.roundOutward } };
  }
  function configureDefaults(value) {
    const next = Object.fromEntries(CONFIG_TYPES.map(type => [type, validateDefaults(type, value?.[type])]));
    const groups = next.base.axisGroups.map(group => ({ ...group, band: [next.base.axisRegions[group.id].start / 100, next.base.axisRegions[group.id].end / 100] }));
    defaults = next; DEFAULT_HEADER_RULE = Object.freeze({ ...next.base.headerRule });
    AXIS_GROUPS.splice(0, AXIS_GROUPS.length, ...groups); RANGES.splice(0, RANGES.length, ...groups.filter(g => g.autoMatch && RANGE_IDS.includes(g.id))); PALETTE.splice(0, PALETTE.length, ...next.selection.palette);
  }
  return { RANGES, AXIS_GROUPS, PALETTE, TIME_MODES, CONFIG_TYPES, get DEFAULT_HEADER_RULE() { return DEFAULT_HEADER_RULE; }, get defaultsReady() { return !!defaults; }, requireDefaults, getDefaults, configureDefaults, validateDefaults, validateHeaderRule, createHeaderFormatter, renameHeaders, validateProfile, validateProfiles, validateAverageDecimals, formatAverage, numeric, rangeFor, keyOf, normalizeHeader, colorAt, parseTextTime, readSheet, axesFor, axisIdFor, axisRegionFor, axisRegionLabel, axisGroupLabel, nearest, intervalStats, formatNumber, formatTime, formatDuration, validateAxisLimits, validateAxisRegions };
});
