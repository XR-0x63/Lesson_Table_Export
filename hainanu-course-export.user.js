// ==UserScript==
// @name         海大教务·选课列表一键导出（傻瓜版）
// @namespace    https://github.com/XR-0x63/Lesson_Table_Export
// @version      1.0.0
// @description  在海南大学教务系统“学生选课”页面一键抓取 5 个标签页的全部可选课程，自动翻页并导出 Excel(.xlsx) / CSV
// @author       XR-0x63
// @homepageURL  https://github.com/XR-0x63/Lesson_Table_Export
// @supportURL   https://github.com/XR-0x63/Lesson_Table_Export/issues
// @downloadURL  https://raw.githubusercontent.com/XR-0x63/Lesson_Table_Export/main/hainanu-course-export.user.js
// @updateURL    https://raw.githubusercontent.com/XR-0x63/Lesson_Table_Export/main/hainanu-course-export.user.js
// @match        https://jxgl.hainanu.edu.cn/jsxsd/xsxk/*
// @match        http://jxgl.hainanu.edu.cn/jsxsd/xsxk/*
// @run-at       document-idle
// @noframes
// @grant        none
// ==/UserScript==

(function () {
  'use strict';

  if (window.top !== window.self) return;
  if (document.getElementById('xk-export-panel')) return;

  // ============================================================
  // 纯数据处理 + XLSX/CSV 生成（无外部依赖）
  // ==CORE-BEGIN==
  // ============================================================

  const WEEKDAYS = { '1': '一', '2': '二', '3': '三', '4': '四', '5': '五', '6': '六', '7': '日' };
  const CAT_ORDER = { '必修选课': 0, '选修选课': 1, '公选课选课': 2, '专业内跨年级选课': 3, '跨专业选课': 4 };

  const COLUMNS = [
    { header: '选课类别', key: 'cat', width: 12 },
    { header: '课程编号', key: 'kch', width: 10 },
    { header: '课程名称', key: 'kcmc', width: 28 },
    { header: '课程性质', key: 'kcsxmc', width: 8 },
    { header: '课程类别', key: 'kcxzmc', width: 26 },
    { header: '学分', key: 'xf', width: 6 },
    { header: '总学时', key: 'zxs', width: 7 },
    { header: '开课单位', key: 'dwmc', width: 20 },
    { header: '分组名', key: 'fzmc', width: 20 },
    { header: '合班名称', key: 'ktmc', width: 22 },
    { header: '上课教师', key: 'skls', width: 20 },
    { header: '上课时间', key: 'sksj', width: 30 },
    { header: '上课地点', key: 'skdd', width: 26 },
    { header: '上课校区', key: 'xqmc', width: 10 },
    { header: '课程容量（xxrs）', key: 'xxrs', width: 10 },
    { header: '排课人数（pkrs）', key: 'pkrs', width: 10 },
    { header: '已选人数（xkrs）', key: 'xkrs', width: 10 },
    { header: '剩余容量（syrs）', key: 'syrs', width: 10 },
    { header: '是否已满', key: 'full', width: 8 },
    { header: '授课方式', key: 'skfsmc', width: 9 },
    { header: '考核方式', key: 'khfs', width: 7 },
    { header: '时间冲突', key: 'ctsm', width: 9 },
    { header: '性别要求', key: 'xbyqmc', width: 8 },
    { header: '选课备注', key: 'xkbzstr', width: 10 },
    { header: '是否网络课程', key: 'isnetworkcourse', width: 9 },
    { header: '上课安排明细', key: 'sched', width: 46 },
    { header: '课程简介', key: 'kcjj', width: 70 },
    { header: '教学班ID（jx0404id）', key: 'jx0404id', width: 34 },
    { header: '教学班模板ID（jx02id）', key: 'jx02id', width: 34 }
  ];

  const SUMMARY_COLUMNS = [
    { header: '选课类别', key: 'cat', width: 12 },
    { header: '课程编号', key: 'kch', width: 10 },
    { header: '课程名称', key: 'kcmc', width: 34 },
    { header: '课程性质', key: 'kcsxmc', width: 8 },
    { header: '课程类别', key: 'kcxzmc', width: 26 },
    { header: '学分', key: 'xf', width: 6 },
    { header: '总学时', key: 'zxs', width: 7 },
    { header: '教学班数', key: 'n_class', width: 8 },
    { header: '教师人数', key: 'n_teacher', width: 8 },
    { header: '开课单位', key: 'units', width: 26 },
    { header: '课程容量合计', key: 'pk', width: 10 },
    { header: '已选人数合计', key: 'xk', width: 11 },
    { header: '剩余容量合计', key: 'sy', width: 11 },
    { header: '已满教学班数', key: 'full', width: 11 }
  ];

  const INFO_COLUMNS = [
    { header: '项目', key: 'item', width: 20 },
    { header: '内容', key: 'value', width: 108 }
  ];

  // ---------- 文本清洗 ----------
  function decodeEntities(s) {
    const named = {
      nbsp: ' ', amp: '&', lt: '<', gt: '>', quot: '"', apos: "'",
      ldquo: '“', rdquo: '”', lsquo: '‘', rsquo: '’', hellip: '…',
      mdash: '—', ndash: '–', middot: '·', times: '×'
    };
    return String(s).replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z][a-zA-Z0-9]+);/g, function (m, ent) {
      if (ent.charAt(0) === '#') {
        const code = ent.charAt(1).toLowerCase() === 'x' ? parseInt(ent.slice(2), 16) : parseInt(ent.slice(1), 10);
        if (Number.isFinite(code) && code > 0 && code <= 0x10FFFF) {
          try { return String.fromCodePoint(code); } catch (e) { return m; }
        }
        return m;
      }
      const low = ent.toLowerCase();
      return Object.prototype.hasOwnProperty.call(named, low) ? named[low] : m;
    });
  }

  function clean(v) {
    if (v === null || v === undefined) return '';
    let s = String(v);
    if (/^(none|null|undefined)$/i.test(s.trim())) return '';
    s = s.replace(/<br\s*\/?>/gi, '；');
    s = s.replace(/<[^>]+>/g, '');
    s = decodeEntities(s);
    s = s.replace(/\u00a0/g, ' ').replace(/&nbsp;/g, ' ');
    s = s.replace(/\r\n?/g, '\n');
    s = s.replace(/[ \t\u3000]+/g, ' ');
    s = s.split('\n').map(function (line) { return line.trim(); }).filter(Boolean).join('；');
    s = s.replace(/\s*；\s*/g, '；').replace(/；{2,}/g, '；');
    return s.replace(/^[ ；;\n]+|[ ；;\n]+$/g, '');
  }

  const NUMBER_RE = /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/;

  function toInt(v, fallback) {
    const fb = fallback === undefined ? 0 : fallback;
    if (v === null || v === undefined) return fb;
    const s = String(v).trim();
    if (s === '' || !NUMBER_RE.test(s)) return fb;
    const n = Number(s);
    return Number.isFinite(n) ? Math.trunc(n) : fb;
  }

  function numOrStr(v) {
    if (v === null || v === undefined) return '';
    const s = String(v).trim();
    if (s === '') return '';
    if (NUMBER_RE.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) return n;
    }
    return clean(v);
  }

  // ---------- 上课安排 ----------
  function schedText(row) {
    const out = [];
    const seen = new Set();
    const list = row && Array.isArray(row.kkapList) ? row.kkapList : [];
    for (let i = 0; i < list.length; i++) {
      const item = list[i];
      if (!item || typeof item !== 'object') continue;
      let wd = clean(item.xq);
      if (Object.prototype.hasOwnProperty.call(WEEKDAYS, wd)) wd = WEEKDAYS[wd];
      const week = clean(item.kkzc);
      const seg = clean(item.skjcmc);
      const parts = [];
      if (week) parts.push(/周$/.test(week) ? week : week + '周');
      if (wd) parts.push('星期' + wd);
      if (seg) parts.push('第' + seg + '节');
      const keys = ['jgxm', 'jsmc'];
      for (let k = 0; k < keys.length; k++) {
        const val = clean(item[keys[k]]);
        if (val) parts.push(val);
      }
      const t1 = clean(item.kssj);
      const t2 = clean(item.jssj);
      if (t1 || t2) parts.push((t1 + '-' + t2).replace(/^-+|-+$/g, ''));
      const line = parts.join(' ');
      if (line && !seen.has(line)) { seen.add(line); out.push(line); }
    }
    return out.join('；');
  }

  // ---------- 统一记录 ----------
  function makeRecord(row, cat) {
    row = row || {};
    const pk = toInt(row.pkrs);
    const xk = toInt(row.xkrs);
    const sy = toInt(row.syrs, pk - xk);
    let gender = clean(row.xbyqmc);
    if (gender === '无' || gender === '不限') gender = '';
    return {
      cat: cat,
      kch: clean(row.kch),
      kcmc: clean(row.kcmc),
      kcsxmc: clean(row.kcsxmc),
      kcxzmc: clean(row.kcxzmc),
      xf: numOrStr(row.xf),
      zxs: toInt(row.zxs),
      dwmc: clean(row.dwmc),
      fzmc: clean(row.fzmc),
      ktmc: clean(row.ktmc),
      skls: clean(row.skls),
      sksj: clean(row.sksj),
      skdd: clean(row.skdd),
      xqmc: clean(row.xqmc),
      xxrs: toInt(row.xxrs, xk + sy),
      pkrs: pk,
      xkrs: xk,
      syrs: sy,
      full: sy <= 0 ? '是' : '否',
      skfsmc: clean(row.skfsmc),
      khfs: clean(row.khfs),
      ctsm: clean(row.ctsm),
      xbyqmc: gender,
      xkbzstr: clean(row.xkbzstr),
      isnetworkcourse: clean(row.isnetworkcourse),
      sched: schedText(row),
      kcjj: clean(row.kcjj),
      jx0404id: clean(row.jx0404id),
      jx02id: clean(row.jx02id)
    };
  }

  function buildRecords(rows, cat) {
    const out = [];
    if (!Array.isArray(rows)) return out;
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (r && typeof r === 'object') out.push(makeRecord(r, cat));
    }
    return out;
  }

  // ---------- 课程汇总 ----------
  function buildSummary(records) {
    const groups = new Map();
    for (let i = 0; i < records.length; i++) {
      const r = records[i];
      const key = [r.cat, r.kch, r.kcmc, r.kcsxmc, r.kcxzmc, String(r.xf), String(r.zxs)].join('\u0001');
      let g = groups.get(key);
      if (!g) {
        g = {
          cat: r.cat, kch: r.kch, kcmc: r.kcmc, kcsxmc: r.kcsxmc, kcxzmc: r.kcxzmc,
          xf: r.xf, zxs: r.zxs, n_class: 0, teachers: new Set(), units: new Set(),
          pk: 0, xk: 0, sy: 0, full: 0
        };
        groups.set(key, g);
      }
      g.n_class += 1;
      const names = String(r.skls).split(/[,，、/;；\s]+/);
      for (let k = 0; k < names.length; k++) {
        if (names[k] && names[k] !== '等') g.teachers.add(names[k]);
      }
      if (r.dwmc) g.units.add(r.dwmc);
      g.pk += toInt(r.xxrs);
      g.xk += toInt(r.xkrs);
      g.sy += toInt(r.syrs);
      if (r.full === '是') g.full += 1;
    }
    const out = [];
    groups.forEach(function (g) {
      out.push({
        cat: g.cat, kch: g.kch, kcmc: g.kcmc, kcsxmc: g.kcsxmc, kcxzmc: g.kcxzmc,
        xf: g.xf, zxs: g.zxs, n_class: g.n_class, n_teacher: g.teachers.size,
        units: Array.from(g.units).sort().join('/'),
        pk: g.pk, xk: g.xk, sy: g.sy, full: g.full
      });
    });
    out.sort(function (a, b) {
      const oa = Object.prototype.hasOwnProperty.call(CAT_ORDER, a.cat) ? CAT_ORDER[a.cat] : 9;
      const ob = Object.prototype.hasOwnProperty.call(CAT_ORDER, b.cat) ? CAT_ORDER[b.cat] : 9;
      if (oa !== ob) return oa - ob;
      if (a.kch !== b.kch) return a.kch < b.kch ? -1 : 1;
      if (a.kcmc !== b.kcmc) return a.kcmc < b.kcmc ? -1 : 1;
      return 0;
    });
    return out;
  }

  // ---------- 时间格式 ----------
  function pad2(n) { return n < 10 ? '0' + n : String(n); }

  function formatDateTime(d) {
    d = d instanceof Date ? d : new Date();
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()) + ' ' +
      pad2(d.getHours()) + ':' + pad2(d.getMinutes());
  }

  function stampFromDate(d) {
    d = d instanceof Date ? d : new Date();
    return '' + d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate()) + '_' +
      pad2(d.getHours()) + pad2(d.getMinutes()) + pad2(d.getSeconds());
  }

  // ---------- 说明 ----------
  function buildInfoRows(records, tabStats, generatedAt, nSummary) {
    records = records || [];
    tabStats = tabStats || [];
    const sum = function (key) {
      let s = 0;
      for (let i = 0; i < records.length; i++) s += Number(records[i][key]) || 0;
      return s;
    };
    const fullN = records.filter(function (r) { return r.full === '是'; }).length;
    const uniq = new Set(records.map(function (r) { return r.kch + '\u0001' + r.kcmc; })).size;
    const nNet = records.filter(function (r) { return r.isnetworkcourse === '是'; }).length;
    const nGender = records.filter(function (r) { return r.xbyqmc; }).length;

    const statLines = [];
    const sheetLines = ['全部可选课程（' + records.length + ' 条）'];
    for (let i = 0; i < tabStats.length; i++) {
      const s = tabStats[i];
      const rs = records.filter(function (r) { return r.cat === s.label; });
      if (s.skipped) {
        statLines.push(s.label + '：未抓取（本次只导出了当前标签页）');
        continue;
      }
      if (s.error) {
        statLines.push(s.label + '：抓取失败（' + s.error + '）');
        continue;
      }
      if (rs.length === 0) {
        statLines.push(s.label + '：0 条（本轮未开放，或没有符合条件的课程）');
        continue;
      }
      const f = rs.filter(function (r) { return r.full === '是'; }).length;
      statLines.push(s.label + '：' + rs.length + ' 条（已满 ' + f + ' 条）');
      sheetLines.push(s.label + '（' + rs.length + ' 条）');
    }
    sheetLines.push('课程汇总（' + (nSummary || 0) + ' 行）');
    sheetLines.push('说明（本表）');

    return [
      { item: '导出时间', value: formatDateTime(generatedAt) + '（本机时间）' },
      {
        item: '数据概况',
        value: '共 ' + records.length + ' 条教学班记录，去重后 ' + uniq + ' 门课程（按 课程编号+课程名称）。\n' +
          '课程容量合计 ' + sum('xxrs') + '，已选人数合计 ' + sum('xkrs') + '，剩余容量合计 ' + sum('syrs') + '；' +
          '已满教学班 ' + fullN + ' 条；网络课程 ' + nNet + ' 条；有性别要求的教学班 ' + nGender + ' 条。'
      },
      { item: '各标签页统计', value: statLines.join('\n') },
      {
        item: '数据来源',
        value: '教务系统 → 学生选课页面；在页面标签页的 iframe 内调用同款查询接口自动翻页抓取。' +
          '脚本只做查询与导出，不会提交选课、退课，也不会修改任何选课数据。'
      },
      {
        item: '口径说明',
        value: '课程容量=接口 xxrs；排课人数=接口 pkrs；已选人数=接口 xkrs；剩余容量=接口 syrs；' +
          '是否已满按 syrs<=0 判定。部分课程 xxrs 与 pkrs 不相等，容量以 xxrs 为准。'
      },
      {
        item: '清洗说明',
        value: '上课时间/地点中的 <br> 替换为“；”；去除 HTML 标签并还原实体；空值记为空白；' +
          '上课安排明细由 kkapList 拼接：周次 星期 第几节 教师 教室 起止时间。'
      },
      { item: '工作表', value: sheetLines.join('\n') },
      {
        item: '注意',
        value: '已选人数、剩余容量、是否已满为抓取时刻快照，会随选课进行实时变化；最终以教务系统为准。' +
          '本表由“选课列表一键导出”油猴脚本生成。'
      }
    ];
  }

  // ---------- 导出工作表定义 ----------
  function buildExportWorkbook(records, tabStats, generatedAt) {
    records = records || [];
    tabStats = tabStats || [];
    generatedAt = generatedAt instanceof Date ? generatedAt : new Date();
    const sheets = [];
    sheets.push({ name: '全部可选课程', columns: COLUMNS, rows: records, freeze: 'C2', autoFilter: true });

    for (let i = 0; i < tabStats.length; i++) {
      const s = tabStats[i];
      if (s.skipped || s.error) continue;
      const rs = records.filter(function (r) { return r.cat === s.label; });
      if (rs.length > 0) {
        sheets.push({ name: s.label, columns: COLUMNS, rows: rs, freeze: 'C2', autoFilter: true });
      }
    }

    const summary = buildSummary(records);
    let tClass = 0, tPk = 0, tXk = 0, tSy = 0, tFull = 0;
    for (let i = 0; i < summary.length; i++) {
      tClass += summary[i].n_class;
      tPk += summary[i].pk;
      tXk += summary[i].xk;
      tSy += summary[i].sy;
      tFull += summary[i].full;
    }
    summary.push({
      cat: '合计', kch: '', kcmc: '', kcsxmc: '', kcxzmc: '', xf: '', zxs: '',
      n_class: tClass, n_teacher: '', units: '', pk: tPk, xk: tXk, sy: tSy, full: tFull
    });
    sheets.push({ name: '课程汇总', columns: SUMMARY_COLUMNS, rows: summary, freeze: 'C2', autoFilter: true });

    const infoRows = buildInfoRows(records, tabStats, generatedAt, summary.length - 1);
    sheets.push({ name: '说明', columns: INFO_COLUMNS, rows: infoRows, freeze: '', autoFilter: false, info: true });

    return { sheets: sheets, generatedAt: generatedAt };
  }

  // ---------- CSV ----------
  function csvEscape(v) {
    if (v === null || v === undefined) return '';
    const s = String(v);
    if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
    return s;
  }

  function buildCsv(records, withBom) {
    records = records || [];
    const lines = [COLUMNS.map(function (c) { return csvEscape(c.header); }).join(',')];
    for (let i = 0; i < records.length; i++) {
      const r = records[i];
      lines.push(COLUMNS.map(function (c) { return csvEscape(r[c.key]); }).join(','));
    }
    return (withBom === false ? '' : '\uFEFF') + lines.join('\r\n');
  }

  // ---------- 纯 JS 生成 .xlsx（ZIP store + OOXML） ----------
  function xmlEsc(v) {
    return String(v)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }

  function xmlText(v) {
    let s = String(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
    if (s.length > 32700) s = s.slice(0, 32700);
    return s;
  }

  function colLetter(n) {
    let s = '';
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function colIndex(letters) {
    let n = 0;
    for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n;
  }

  function displayWidth(str) {
    let n = 0;
    for (let i = 0; i < str.length; i++) {
      const c = str.charCodeAt(i);
      if (c >= 0xD800 && c <= 0xDBFF) { n += 2; i++; continue; }
      if (c >= 0x1100 && (
        c <= 0x115F || c === 0x2329 || c === 0x232A ||
        (c >= 0x2E80 && c <= 0xA4CF) || (c >= 0xAC00 && c <= 0xD7A3) ||
        (c >= 0xF900 && c <= 0xFAFF) || (c >= 0xFE30 && c <= 0xFE6F) ||
        (c >= 0xFF00 && c <= 0xFF60) || (c >= 0xFFE0 && c <= 0xFFE6)
      )) n += 2;
      else n += 1;
    }
    return n;
  }

  function rowHeightFor(columns, row) {
    let maxLines = 1;
    for (let i = 0; i < columns.length; i++) {
      const col = columns[i];
      const v = row[col.key];
      if (v === null || v === undefined || v === '') continue;
      if (typeof v === 'number' || typeof v === 'boolean') continue;
      const s = String(v);
      const avail = Math.max(4, (Number(col.width) || 12) - 1);
      const paras = s.split('\n');
      let lines = 0;
      for (let p = 0; p < paras.length; p++) lines += Math.max(1, Math.ceil(displayWidth(paras[p]) / avail));
      if (lines > maxLines) maxLines = lines;
    }
    return Math.min(260, Math.max(18, maxLines * 13.5 + 4));
  }

  function safeSheetName(name, idx, used) {
    let n = String(name === null || name === undefined ? '' : name)
      .replace(/[\[\]:*?\/\\]/g, '_').replace(/^'+|'+$/g, '').slice(0, 31);
    if (!n) n = 'Sheet' + (idx + 1);
    const base = n;
    let k = 2;
    while (used.has(n.toLowerCase())) {
      const suffix = '_' + k;
      n = base.slice(0, 31 - suffix.length) + suffix;
      k++;
    }
    used.add(n.toLowerCase());
    return n;
  }

  function buildWorksheetXml(sheet, isFirst) {
    const columns = sheet.columns || [];
    const rows = sheet.rows || [];
    const nCols = Math.max(1, columns.length);
    const lastCol = colLetter(nCols);
    const totalRows = rows.length + 1;
    const parts = [];
    parts.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    parts.push('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">');
    parts.push('<dimension ref="A1:' + lastCol + totalRows + '"/>');

    // 冻结窗格
    let paneXml = '';
    let activePane = '';
    let topLeft = '';
    if (sheet.freeze) {
      const m = /^([A-Z]+)(\d+)$/.exec(String(sheet.freeze));
      if (m) {
        const xs = colIndex(m[1]) - 1;
        const ys = parseInt(m[2], 10) - 1;
        if (xs >= 0 && ys >= 0 && (xs > 0 || ys > 0)) {
          activePane = xs > 0 && ys > 0 ? 'bottomRight' : (ys > 0 ? 'bottomLeft' : 'topRight');
          topLeft = m[1] + m[2];
          paneXml = '<pane' + (xs > 0 ? ' xSplit="' + xs + '"' : '') + (ys > 0 ? ' ySplit="' + ys + '"' : '') +
            ' topLeftCell="' + topLeft + '" activePane="' + activePane + '" state="frozen"/>' +
            '<selection pane="' + activePane + '" activeCell="' + topLeft + '" sqref="' + topLeft + '"/>';
        }
      }
    }
    parts.push('<sheetViews><sheetView' + (isFirst ? ' tabSelected="1"' : '') + ' workbookViewId="0">' + paneXml + '</sheetView></sheetViews>');
    parts.push('<sheetFormatPr defaultRowHeight="18"/>');

    // 列宽
    parts.push('<cols>');
    for (let i = 0; i < columns.length; i++) {
      let w = Number(columns[i].width) || 12;
      w = Math.min(200, Math.max(4, w));
      parts.push('<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>');
    }
    parts.push('</cols>');

    // 数据区
    parts.push('<sheetData>');

    // 表头
    let headerCells = '';
    for (let c = 0; c < columns.length; c++) {
      const ref = colLetter(c + 1) + '1';
      headerCells += '<c r="' + ref + '" s="1" t="inlineStr"><is><t xml:space="preserve">' +
        xmlEsc(xmlText(columns[c].header || '')) + '</t></is></c>';
    }
    parts.push('<row r="1" ht="30" customHeight="1">' + headerCells + '</row>');

    // 数据行
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i] || {};
      const excelRow = i + 2;
      const useAlt = !sheet.info && (i % 2 === 1);
      const stringStyle = useAlt ? 3 : 2;
      const ht = rowHeightFor(columns, row);
      let cells = '';
      for (let c = 0; c < columns.length; c++) {
        const col = columns[c];
        const ref = colLetter(c + 1) + excelRow;
        const v = row[col.key];
        if (v === null || v === undefined || v === '') {
          cells += '<c r="' + ref + '" s="' + stringStyle + '"/>';
        } else if (typeof v === 'number' && Number.isFinite(v)) {
          cells += '<c r="' + ref + '" s="4"><v>' + (Object.is(v, -0) ? '0' : String(v)) + '</v></c>';
        } else if (typeof v === 'boolean') {
          cells += '<c r="' + ref + '" s="4" t="b"><v>' + (v ? '1' : '0') + '</v></c>';
        } else {
          cells += '<c r="' + ref + '" s="' + stringStyle + '" t="inlineStr"><is><t xml:space="preserve">' +
            xmlEsc(xmlText(v)) + '</t></is></c>';
        }
      }
      parts.push('<row r="' + excelRow + '" ht="' + ht.toFixed(1) + '" customHeight="1">' + cells + '</row>');
    }
    parts.push('</sheetData>');

    if (sheet.autoFilter && rows.length > 0 && columns.length > 0) {
      parts.push('<autoFilter ref="A1:' + lastCol + totalRows + '"/>');
    }
    parts.push('</worksheet>');
    return parts.join('');
  }

  function buildStylesXml() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2">' +
      '<font><sz val="10"/><color rgb="FF000000"/><name val="微软雅黑"/><family val="2"/></font>' +
      '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="微软雅黑"/><family val="2"/></font>' +
      '</fonts>' +
      '<fills count="4">' +
      '<fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F6FA"/><bgColor indexed="64"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="2">' +
      '<border><left/><right/><top/><bottom/><diagonal/></border>' +
      '<border><left style="thin"><color rgb="FFD9E2F3"/></left><right style="thin"><color rgb="FFD9E2F3"/></right>' +
      '<top style="thin"><color rgb="FFD9E2F3"/></top><bottom style="thin"><color rgb="FFD9E2F3"/></bottom><diagonal/></border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="5">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>';
  }

  // CRC32
  const CRC_TABLE = (function () {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(u8) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  // 生成不压缩的 ZIP（method 0），Excel/WPS 均可打开
  function zipStore(files) {
    const enc = new TextEncoder();
    const chunks = [];
    const central = [];
    let offset = 0;
    const now = new Date();
    const dosTime = ((now.getHours() & 31) << 11) | ((now.getMinutes() & 63) << 5) | ((now.getSeconds() & 63) >> 1);
    const dosDate = (((now.getFullYear() - 1980) & 127) << 9) | (((now.getMonth() + 1) & 15) << 5) | (now.getDate() & 31);

    for (let i = 0; i < files.length; i++) {
      const nameBytes = enc.encode(files[i].name);
      const data = typeof files[i].data === 'string' ? enc.encode(files[i].data) : files[i].data;
      const crc = crc32(data);

      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, data.length, true);
      lv.setUint32(22, data.length, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);
      chunks.push(lh, data);

      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, data.length, true);
      cv.setUint32(24, data.length, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      central.push(ch);
      offset += lh.length + data.length;
    }

    const cdStart = offset;
    let cdSize = 0;
    for (let i = 0; i < central.length; i++) { chunks.push(central[i]); cdSize += central[i].length; }

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, cdStart, true);
    ev.setUint16(20, 0, true);
    chunks.push(eocd);

    return new Blob(chunks, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  function buildXlsxBlob(rawSheets) {
    rawSheets = rawSheets || [];
    const used = new Set();
    const sheets = [];
    for (let i = 0; i < rawSheets.length; i++) {
      const s = rawSheets[i] || {};
      sheets.push({
        name: safeSheetName(s.name || ('Sheet' + (i + 1)), i, used),
        columns: s.columns || [],
        rows: s.rows || [],
        freeze: s.freeze || '',
        autoFilter: s.autoFilter !== false,
        info: !!s.info
      });
    }
    if (sheets.length === 0) {
      sheets.push({ name: 'Sheet1', columns: [{ header: '说明', key: 'a', width: 30 }], rows: [{ a: '无数据' }], freeze: '', autoFilter: false, info: true });
    }

    const files = [];
    const enc = new TextEncoder();
    const sheetOverrides = [];
    const sheetRels = [];
    for (let i = 0; i < sheets.length; i++) {
      const n = i + 1;
      files.push({
        name: 'xl/worksheets/sheet' + n + '.xml',
        data: enc.encode(buildWorksheetXml(sheets[i], i === 0))
      });
      sheetOverrides.push('<Override PartName="/xl/worksheets/sheet' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
      sheetRels.push('<Relationship Id="rId' + n + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + n + '.xml"/>');
    }
    const styleRelId = 'rId' + (sheets.length + 1);

    const contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      sheetOverrides.join('') +
      '</Types>';

    const rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    const workbookRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheetRels.join('') +
      '<Relationship Id="' + styleRelId + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    const workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<bookViews><workbookView activeTab="0"/></bookViews><sheets>' +
      sheets.map(function (s, i) {
        return '<sheet name="' + xmlEsc(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
      }).join('') +
      '</sheets></workbook>';

    files.unshift({ name: '[Content_Types].xml', data: enc.encode(contentTypes) });
    files.push({ name: '_rels/.rels', data: enc.encode(rootRels) });
    files.push({ name: 'xl/workbook.xml', data: enc.encode(workbook) });
    files.push({ name: 'xl/_rels/workbook.xml.rels', data: enc.encode(workbookRels) });
    files.push({ name: 'xl/styles.xml', data: enc.encode(buildStylesXml()) });

    return zipStore(files);
  }

  // ============================================================
  // ==CORE-END==
  // ============================================================

  // ---------- 选课系统配置（对应 5 个标签页） ----------
  const TABS = [
    {
      key: 'bxxksfkf', label: '必修选课', hint: 'xsxkkc/getBxxkxx',
      queries: ['/jsxsd/xsxkkc/xsxkBxxk?1=1&kcxx=&skls=&skfs=&kcxz=']
    },
    {
      key: 'xxxksfkf', label: '选修选课', hint: 'xsxkkc/getXxxk',
      queries: [
        '/jsxsd/xsxkkc/xsxkXxxk?1=1&kcxx=%&skls=&skfs=&kcxz=',
        '/jsxsd/xsxkkc/xsxkXxxk?1=1&kcxx=&skls=&skfs=&kcxz='
      ]
    },
    {
      key: 'ggksfkf', label: '公选课选课', hint: 'xsxkkc/getGgxxk',
      queries: [
        '/jsxsd/xsxkkc/xsxkGgxxkxk?kcxx=%&skls=&skxq=&skjc=&endJc=&sfym=false&sfct=false&szjylb=&sfxx=false&skfs=&kcxz='
      ]
    },
    {
      key: 'knjxksfkf', label: '专业内跨年级选课', hint: 'xsxkkc/getKnjxk',
      queries: [
        '/jsxsd/xsxkkc/xsxkKnjxk?kcxx=%&skls=&skxq=&skjc=&endJc=&sfym=false&sfct=false&sfxx=false&skfs=&kkdw=&kcxz=',
        '/jsxsd/xsxkkc/xsxkKnjxk?kcxx=&skls=&skxq=&skjc=&endJc=&sfym=false&sfct=false&sfxx=false&skfs=&kkdw=&kcxz='
      ]
    },
    {
      key: 'kzyxksfkf', label: '跨专业选课', hint: 'xsxkkc/getKzyxk',
      queries: [
        '/jsxsd/xsxkkc/xsxkFawxk?kcxx=%&skls=&skxq=&skjc=&endJc=&sfym=false&sfct=false&sfxx=false&skfs=&kkdw=&kcxz=',
        '/jsxsd/xsxkkc/xsxkFawxk?kcxx=&skls=&skxq=&skjc=&endJc=&sfym=false&sfct=false&sfxx=false&skfs=&kkdw=&kcxz='
      ]
    }
  ];

  const PAGE_SIZE = 2000;
  const sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };

  let busy = false;
  let lastData = null;
  let els = null;

  // ---------- 页面状态 ----------
  function getSelectBottom() {
    const cb = document.getElementById('selectBottom');
    if (!cb || !cb.contentWindow) return null;
    try {
      if (typeof cb.contentWindow.jpbxxk === 'function') return cb;
    } catch (e) {}
    return null;
  }

  async function waitForSelectBottom(timeout) {
    const limit = timeout || 20000;
    const t0 = Date.now();
    while (Date.now() - t0 < limit) {
      const cb = getSelectBottom();
      if (cb) return cb;
      await sleep(250);
    }
    throw new Error('未找到选课页面框架（#selectBottom / jpbxxk）。请先进入“学生选课”页面并完成登录，再刷新本页；若教务页面刚改版，请把页面地址告诉维护者更新脚本。');
  }

  async function detectCurrentTab(cb, timeout) {
    const limit = timeout || 12000;
    const t0 = Date.now();
    while (Date.now() - t0 < limit) {
      try {
        const doc = cb.contentDocument;
        const frame = doc && doc.getElementById('selectTable');
        const href = frame && frame.contentWindow && frame.contentWindow.location ? frame.contentWindow.location.href : '';
        for (let i = 0; i < TABS.length; i++) {
          if (href.indexOf(TABS[i].hint) !== -1) return TABS[i];
        }
      } catch (e) {}
      await sleep(200);
    }
    throw new Error('无法识别当前标签页。请先在教务页面点一下“必修/选修/公选/跨年级/跨专业”任意标签，再点“只导出当前标签”。');
  }

  // 切换到指定标签页，等它加载完成后返回内层 iframe 的 window（沿用已验证的调用方式）
  async function switchToTab(cb, tab) {
    try {
      cb.contentWindow.jpbxxk(tab.key);
    } catch (e) {
      console.warn('[选课导出] jpbxxk 调用失败，继续尝试当前内层页面：', e);
    }
    const t0 = Date.now();
    let lastWin = null;
    while (Date.now() - t0 < 20000) {
      try {
        const doc = cb.contentDocument;
        const frame = doc && doc.getElementById('selectTable');
        if (frame) {
          const w = frame.contentWindow;
          const d = frame.contentDocument;
          lastWin = w;
          const href = w && w.location ? w.location.href : '';
          if (href && href.indexOf(tab.hint) !== -1 && d && d.readyState === 'complete' && d.body && d.body.innerText.trim().length > 5) {
            await sleep(150);
            return w;
          }
        }
      } catch (e) {}
      await sleep(200);
    }
    if (lastWin) return lastWin;
    throw new Error('标签页“' + tab.label + '”加载超时');
  }

  // ---------- 接口抓取 ----------
  async function fetchAllPages(win, url, onProgress) {
    const all = [];
    let start = 0;
    let total = 0;

    for (let page = 0; page < 200; page++) {
      const body = new URLSearchParams();
      body.set('sEcho', String(page + 1));
      body.set('iDisplayStart', String(start));
      body.set('iDisplayLength', String(PAGE_SIZE));
      body.set('iColumns', '20');
      body.set('sSearch', '');
      body.set('bRegex', 'false');
      body.set('iSortingCols', '0');

      const AC = win.AbortController || window.AbortController;
      const ctrl = new AC();
      const timer = setTimeout(function () { try { ctrl.abort(); } catch (e) {} }, 30000);
      let res;
      try {
        res = await win.fetch(url, {
          method: 'POST',
          credentials: 'include',
          headers: {
            'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
            'X-Requested-With': 'XMLHttpRequest'
          },
          body: body.toString(),
          signal: ctrl.signal
        });
      } catch (e) {
        clearTimeout(timer);
        if (e && e.name === 'AbortError') throw new Error('请求超时（30 秒）；请检查网络或刷新页面重试');
        throw new Error('网络请求失败（可能是教务会话已过期，请刷新页面重新登录）');
      }
      clearTimeout(timer);

      const text = await res.text();
      if (!res.ok) throw new Error('HTTP ' + res.status + '：接口返回异常');

      let json;
      try {
        json = JSON.parse(text);
      } catch (e) {
        if (/登录|统一身份认证|CAS|login/i.test(text)) {
          throw new Error('教务会话已过期，请刷新页面重新登录');
        }
        throw new Error('接口返回的不是 JSON（可能页面已改版）：' + text.replace(/\s+/g, ' ').slice(0, 60));
      }

      if (!json || !Array.isArray(json.aaData)) {
        const msg = json && (json.message || json.msg || json.error) ? String(json.message || json.msg || json.error) : '返回格式异常';
        throw new Error(msg);
      }

      const rows = json.aaData;
      if (page === 0) total = Number(json.iTotalRecords || json.iTotalDisplayRecords || 0) || 0;
      if (rows.length > 0) {
        for (let i = 0; i < rows.length; i++) all.push(rows[i]);
      }
      start += rows.length;
      if (typeof onProgress === 'function') onProgress(all.length, total);

      if (rows.length === 0) break;
      if (total > 0 && all.length >= total) break;
      if (rows.length < PAGE_SIZE && total === 0) break;
      await sleep(120);
    }

    return all;
  }

  async function fetchAllForTab(win, tab, onProgress) {
    let lastZero = null;
    let firstErr = null;
    for (let i = 0; i < tab.queries.length; i++) {
      try {
        const rows = await fetchAllPages(win, tab.queries[i], onProgress);
        if (rows.length > 0) return rows;
        lastZero = rows;
      } catch (e) {
        if (!firstErr) firstErr = e;
        console.warn('[选课导出] 查询失败：', tab.label, tab.queries[i], e);
      }
    }
    if (lastZero !== null) return lastZero;
    throw firstErr || new Error('接口无响应');
  }

  // ---------- 下载 ----------
  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      try { a.remove(); } catch (e) {}
      try { URL.revokeObjectURL(url); } catch (e) {}
    }, 30000);
  }

  // ---------- 界面 ----------
  function createPanel() {
    const style = document.createElement('style');
    style.textContent = [
      '#xk-export-panel{position:fixed;right:18px;bottom:18px;z-index:2147483647;width:320px;max-width:calc(100vw - 24px);background:#fff;color:#1f2937;border-radius:12px;box-shadow:0 10px 35px rgba(15,23,42,.28);font:13px/1.55 "Microsoft YaHei","PingFang SC",sans-serif;overflow:hidden;text-align:left;box-sizing:border-box}',
      '#xk-export-panel *{box-sizing:border-box}',
      '#xk-export-panel .xk-head{display:flex;align-items:center;justify-content:space-between;background:linear-gradient(135deg,#1f4e78,#2f6fa3);color:#fff;padding:9px 12px;font-weight:700;font-size:14px}',
      '#xk-export-panel .xk-head button{background:transparent;border:0;color:#fff;font-size:18px;line-height:1;cursor:pointer;padding:0 4px}',
      '#xk-export-panel .xk-body{padding:10px 12px 12px}',
      '#xk-export-panel .xk-status{font-size:13px;font-weight:600;color:#1f4e78;min-height:20px;margin-bottom:8px;white-space:pre-wrap;word-break:break-word}',
      '#xk-export-panel .xk-status.err{color:#b91c1c}',
      '#xk-export-panel .xk-status.ok{color:#15803d}',
      '#xk-export-panel .xk-status.busy{color:#1d4ed8}',
      '#xk-export-panel button.xk-btn{display:block;width:100%;border:0;border-radius:8px;padding:9px 10px;font-size:13px;font-weight:700;cursor:pointer;transition:opacity .15s,filter .15s;font-family:inherit}',
      '#xk-export-panel button.xk-btn:disabled{opacity:.45;cursor:not-allowed}',
      '#xk-export-panel button.xk-primary{background:#1f4e78;color:#fff;margin-bottom:7px}',
      '#xk-export-panel button.xk-primary:hover:not(:disabled){filter:brightness(1.12)}',
      '#xk-export-panel .xk-row{display:flex;gap:7px}',
      '#xk-export-panel .xk-row button.xk-btn{flex:1;background:#e8f0f8;color:#1f4e78}',
      '#xk-export-panel .xk-row button.xk-btn:hover:not(:disabled){background:#dce8f4}',
      '#xk-export-panel .xk-log{margin-top:8px;padding-top:7px;border-top:1px dashed #d7e0eb;max-height:130px;overflow:auto;font-size:12px;line-height:1.5;color:#64748b;white-space:pre-wrap;word-break:break-word}',
      '#xk-export-panel.xk-collapsed{width:auto}',
      '#xk-export-panel.xk-collapsed .xk-body{display:none}'
    ].join('\n');
    document.head.appendChild(style);

    const panel = document.createElement('div');
    panel.id = 'xk-export-panel';
    panel.innerHTML = [
      '<div class="xk-head"><span>选课列表一键导出</span><button type="button" id="xk-toggle" title="折叠/展开">—</button></div>',
      '<div class="xk-body">',
      '  <div class="xk-status" id="xk-status">就绪：点下方按钮开始抓取</div>',
      '  <button type="button" class="xk-btn xk-primary" id="xk-all">一键导出全部标签（Excel）</button>',
      '  <div class="xk-row">',
      '    <button type="button" class="xk-btn" id="xk-cur">只导出当前标签</button>',
      '    <button type="button" class="xk-btn" id="xk-csv" disabled>下载 CSV</button>',
      '  </div>',
      '  <div class="xk-log" id="xk-log"></div>',
      '</div>'
    ].join('');
    document.body.appendChild(panel);

    els = {
      panel: panel,
      toggle: panel.querySelector('#xk-toggle'),
      status: panel.querySelector('#xk-status'),
      all: panel.querySelector('#xk-all'),
      cur: panel.querySelector('#xk-cur'),
      csv: panel.querySelector('#xk-csv'),
      log: panel.querySelector('#xk-log')
    };

    els.toggle.addEventListener('click', function () {
      panel.classList.toggle('xk-collapsed');
      els.toggle.textContent = panel.classList.contains('xk-collapsed') ? '+' : '—';
    });
    els.all.addEventListener('click', function () { runExport('all'); });
    els.cur.addEventListener('click', function () { runExport('current'); });
    els.csv.addEventListener('click', function () {
      if (!lastData || !lastData.csvText) return;
      downloadBlob(new Blob([lastData.csvText], { type: 'text/csv;charset=utf-8' }), '选课列表_' + lastData.stamp + '.csv');
    });

    // 等待选课框架加载（最多 20 秒）：加载完成后自动变为就绪，超时才提示
    const readyStartedAt = Date.now();
    const refreshReadyStatus = function () {
      if (busy || lastData) return;
      if (getSelectBottom()) {
        setStatus('就绪：点“一键导出全部标签”即可', '');
        return;
      }
      if (Date.now() - readyStartedAt < 20000) {
        setTimeout(refreshReadyStatus, 500);
        return;
      }
      setStatus('未检测到选课框架：请确认已进入“学生选课”页面并刷新本页', 'err');
    };
    setTimeout(refreshReadyStatus, 0);
  }

  function setStatus(text, kind) {
    if (!els) return;
    els.status.className = 'xk-status' + (kind ? ' ' + kind : '');
    els.status.textContent = text;
  }

  function clearLog() {
    if (els) els.log.textContent = '';
  }

  function logLine(msg) {
    if (!els) return;
    els.log.textContent += (els.log.textContent ? '\n' : '') + msg;
    els.log.scrollTop = els.log.scrollHeight;
  }

  function setButtonsDisabled(disabled) {
    if (!els) return;
    els.all.disabled = disabled;
    els.cur.disabled = disabled;
    els.csv.disabled = disabled ? true : !(lastData && lastData.csvText);
  }

  // ---------- 主流程 ----------
  async function runExport(mode) {
    if (busy) return;
    busy = true;
    setButtonsDisabled(true);
    clearLog();

    try {
      setStatus('正在定位选课页面…', 'busy');
      const cb = await waitForSelectBottom(20000);
      const targets = mode === 'current' ? [await detectCurrentTab(cb)] : TABS;
      const records = [];
      const tabStats = [];
      const errors = [];

      for (let i = 0; i < TABS.length; i++) {
        const tab = TABS[i];
        if (targets.indexOf(tab) === -1) {
          tabStats.push({ label: tab.label, count: 0, error: '', skipped: true });
          continue;
        }

        setStatus('正在抓取：' + tab.label + '（' + (i + 1) + '/' + TABS.length + '）', 'busy');
        logLine('→ ' + tab.label);
        const stat = { label: tab.label, count: 0, error: '', skipped: false };

        try {
          const win = await switchToTab(cb, tab);
          const rows = await fetchAllForTab(win, tab, function (got, total) {
            setStatus('正在抓取：' + tab.label + ' ' + got + (total ? ' / ' + total : '') + ' 条', 'busy');
          });
          const recs = buildRecords(rows, tab.label);
          for (let k = 0; k < recs.length; k++) records.push(recs[k]);
          stat.count = recs.length;
          logLine('  ✓ ' + recs.length + ' 条' + (rows.length !== recs.length ? '（原始 ' + rows.length + ' 条）' : ''));
        } catch (e) {
          stat.error = e && e.message ? e.message : String(e);
          errors.push(stat);
          logLine('  ✗ ' + stat.error);
          console.error('[选课导出] ' + tab.label, e);
        }

        tabStats.push(stat);
        await sleep(120);
      }

      if (records.length === 0 && errors.length > 0) {
        throw new Error('没有抓到任何课程，且有标签页抓取失败：' + errors.map(function (e) { return e.label + '（' + e.error + '）'; }).join('；'));
      }

      setStatus('正在生成 Excel…', 'busy');
      const generatedAt = new Date();
      const book = buildExportWorkbook(records, tabStats, generatedAt);
      const xlsxBlob = buildXlsxBlob(book.sheets);
      const stamp = stampFromDate(generatedAt);
      downloadBlob(xlsxBlob, '选课列表_' + stamp + '.xlsx');

      lastData = {
        records: records,
        tabStats: tabStats,
        generatedAt: generatedAt,
        stamp: stamp,
        csvText: buildCsv(records, true)
      };

      if (errors.length > 0) {
        setStatus('完成（部分标签失败）：共 ' + records.length + ' 条，已下载 Excel', 'ok');
        logLine('提示：' + errors.length + ' 个标签页失败，详见 Excel“说明”表。');
      } else {
        setStatus('完成：共 ' + records.length + ' 条课程，Excel 已下载', 'ok');
      }
      logLine('文件：选课列表_' + stamp + '.xlsx');
    } catch (e) {
      console.error('[选课导出]', e);
      const msg = e && e.message ? e.message : String(e);
      setStatus('失败：' + msg, 'err');
      logLine('✗ ' + msg);
    } finally {
      busy = false;
      setButtonsDisabled(false);
    }
  }

  // ---------- 入口 ----------
  function init() {
    if (!document.body) {
      setTimeout(init, 200);
      return;
    }
    if (document.getElementById('xk-export-panel')) return;
    createPanel();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init, { once: true });
  } else {
    init();
  }
})();
