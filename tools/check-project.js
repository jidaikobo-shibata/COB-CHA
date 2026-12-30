#!/usr/bin/env node

'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const projectRoot = path.resolve(__dirname, '..');
const rootFiles = fs.readdirSync(projectRoot, {withFileTypes: true});
const jsFiles = rootFiles
  .filter((entry) => entry.isFile() && entry.name.endsWith('.js'))
  .map((entry) => entry.name)
  .sort();
const htmlFiles = rootFiles
  .filter((entry) => entry.isFile() && entry.name.endsWith('.html'))
  .map((entry) => entry.name)
  .sort();

const errors = [];
const checks = [];

function read(relativePath) {
  return fs.readFileSync(path.join(projectRoot, relativePath), 'utf8');
}

function reportError(check, message) {
  errors.push(`${check}: ${message}`);
}

function runCheck(name, callback) {
  const before = errors.length;

  try {
    callback();
  } catch (error) {
    reportError(name, error.stack || error.message);
  }

  checks.push({name, passed: errors.length === before});
}

function stripHtmlScripts(html) {
  return html.replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '');
}

function extractInlineScripts(html) {
  const scripts = [];
  const pattern = /<script\b[^>]*>([\s\S]*?)<\/script>/gi;
  let match;

  while ((match = pattern.exec(html)) !== null) {
    scripts.push(match[1].replace(/<\?!=[\s\S]*?\?>/g, 'null'));
  }

  return scripts;
}

runCheck('GAS JavaScript syntax', () => {
  for (const file of jsFiles) {
    try {
      new vm.Script(read(file), {filename: file});
    } catch (error) {
      reportError('GAS JavaScript syntax', `${file}: ${error.message}`);
    }
  }
});

runCheck('No implicit loop globals or condition assignments', () => {
  const implicitLoopPattern = /\bfor\s*\(\s*[A-Za-z_$][\w$]*\s*=/;
  const conditionAssignmentPattern = /\b(?:if|while)\s*\([^)]*[^=!<>]=[^=]/;

  for (const file of jsFiles) {
    const lines = read(file).split(/\r?\n/);

    lines.forEach((line, index) => {
      if (implicitLoopPattern.test(line)) {
        reportError(
          'No implicit loop globals or condition assignments',
          `${file}:${index + 1}: loop counter must be declared`
        );
      }

      if (conditionAssignmentPattern.test(line)) {
        reportError(
          'No implicit loop globals or condition assignments',
          `${file}:${index + 1}: assignment inside condition`
        );
      }
    });
  }
});

runCheck('URL fetch helper behavior', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context, {filename: 'COB-CHA.js'});

  const validUrls = [
    'https://example.com/',
    'https://example.com:443/',
    'https://8.8.8.8/',
    'http://example.com/path?key=value',
    '  https://example.com/trimmed  '
  ];
  const invalidUrls = [
    '',
    'javascript:http://example.com',
    'data:text/html,http://example.com',
    'ftp://example.com/',
    'https://example.com/has space',
    'http://localhost/',
    'http://127.0.0.1/',
    'http://10.0.0.1/',
    'http://169.254.169.254/',
    'http://192.168.1.1/',
    'http://2130706433/',
    'http://0177.0.0.1/',
    'http://0x7f.0.0.1/',
    'http://999.1.1.1/',
    'http://[::1]/',
    'http://intranet/',
    'http://user:password@example.com/'
  ];

  validUrls.forEach((url) => {
    if (context.normalizeFetchUrl(url) === '') {
      reportError('URL fetch helper behavior', `valid URL rejected: ${url}`);
    }
  });

  invalidUrls.forEach((url) => {
    if (context.normalizeFetchUrl(url) !== '') {
      reportError('URL fetch helper behavior', `invalid URL accepted: ${url}`);
    }
  });

  const titleCases = [
    ['<title>Example</title>', 'Example'],
    ['<TITLE class="test"> Multi\n line </TITLE>', 'Multi line'],
    ['<html><body>No title</body></html>', '']
  ];

  titleCases.forEach(([html, expected]) => {
    const actual = context.extractHtmlTitle(html);
    if (actual !== expected) {
      reportError(
        'URL fetch helper behavior',
        `expected title "${expected}", received "${actual}"`
      );
    }
  });

  const redirectCases = [
    ['https://example.com/a/page', '/next', 'https://example.com/next'],
    ['https://example.com/a/page', '../next', 'https://example.com/next'],
    ['https://example.com/a/page', '?next=1', 'https://example.com/a/page?next=1'],
    ['https://example.com/a/page', '//other.example/path', 'https://other.example/path'],
    ['https://example.com/a/page', 'http://127.0.0.1/', '']
  ];
  redirectCases.forEach(([base, location, expected]) => {
    const actual = context.resolveFetchRedirectUrl(base, location);
    if (actual !== expected) {
      reportError(
        'URL fetch helper behavior',
        `redirect "${location}": expected "${expected}", received "${actual}"`
      );
    }
  });

  function fakeResponse(status, headers, content) {
    return {
      getResponseCode: () => status,
      getHeaders: () => headers,
      getContentText: () => content
    };
  }

  const responses = [
    fakeResponse(302, {Location: '/final'}, ''),
    fakeResponse(200, {'Content-Type': 'text/html; charset=UTF-8'}, '<title>Final</title>')
  ];
  const requests = [];
  context.UrlFetchApp = {
    fetch(url, options) {
      requests.push({url, options});
      return responses.shift();
    }
  };
  const fetched = context.getHtmlAndTitle('https://example.com/start');
  if (fetched.title !== 'Final' || requests.length !== 2) {
    reportError(
      'URL fetch helper behavior',
      'validated redirect was not fetched successfully'
    );
  }
  if (
    requests[0].options.followRedirects !== false ||
    requests[0].options.timeoutSeconds !== 30
  ) {
    reportError(
      'URL fetch helper behavior',
      'fetch must disable automatic redirects and use a bounded timeout'
    );
  }

  const nonHtml = fakeResponse(200, {'Content-Type': 'application/pdf'}, '%PDF');
  if (context.isHtmlFetchResponse(nonHtml)) {
    reportError('URL fetch helper behavior', 'non-HTML response was accepted');
  }
});

runCheck('Fetch failure diagnostics in record sheets', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context);
  vm.runInContext(read('sheet-record.js'), context);
  function verify(fetch, expected, expectHtml) {
    context.UrlFetchApp = {fetch};
    const result = context.getHtmlAndTitle('https://example.com/page');
    const written = {};
    context.setRecordSheetPageData({
      getRange: (row, col) => ({setValue: value => { written[`${row},${col}`] = value; }})
    }, 'https://example.com/page', result);
    if (written['1,6'] !== expected || written['3,2'] !== (expectHtml || expected)) {
      throw new Error(`unexpected diagnostic: ${JSON.stringify(written)}`);
    }
    if (!expectHtml && (result.html !== '' || result.title !== '')) {
      throw new Error('error response must not be stored as page HTML/title');
    }
  }
  function response(status, type, body, headers = {}) {
    return {getResponseCode: () => status,
      getHeaders: () => ({'Content-Type': type, ...headers}),
      getContentText: () => body};
  }
  [403, 429, 503, 404].forEach(status => {
    verify(() => response(status, 'text/html', '<title>Error page</title>'), `status: ${status}`);
  });
  verify(() => { throw new Error('connection failed with private details'); }, 'fetch error');
  let requests = 0;
  verify(() => {
    if (requests++ === 0) return response(302, 'text/html', '', {Location: '/next'});
    throw new Error('connection failed');
  }, 'fetch error');
  verify(() => response(200, 'application/pdf', '%PDF'), 'status: 200 (non-HTML response)');
  verify(() => response(200, 'text/html', ''), 'status: 200 (empty response)');
  verify(() => response(200, 'text/html', '<title>Page title</title>'),
    'Page title', '<title>Page title</title>');
});

runCheck('Spreadsheet formula injection protection', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context, {filename: 'COB-CHA.js'});

  const unsafeValues = ['=1+1', '+1+1', '-1+1', '@SUM(A1:A2)'];
  unsafeValues.forEach((value) => {
    if (context.toPlainTextCellValue(value) !== `'${value}`) {
      reportError(
        'Spreadsheet formula injection protection',
        `unsafe prefix was not escaped: ${value}`
      );
    }
  });

  const safeValues = ['', 'Example', ' https://example.com', 123, false];
  safeValues.forEach((value) => {
    if (context.toPlainTextCellValue(value) !== value) {
      reportError(
        'Spreadsheet formula injection protection',
        `safe value was changed: ${value}`
      );
    }
  });
});

runCheck('Cross-page result aggregation behavior', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context, {filename: 'COB-CHA.js'});
  vm.runInContext(read('sheet-result.js'), context, {filename: 'sheet-result.js'});
  const marks = ['?', '-', 'o', 'x'];
  const cases = [
    [['-', '-'], '-', 'o'],
    [['o', '-'], 'o', 'o'],
    [['o', ''], 'o', '?'],
    [['?', 'x'], 'o', 'x']
  ];
  cases.forEach(([values, applied, result]) => {
    const summary = context.summarizeCriterionAcrossPages(values, marks);
    if (summary.applied !== applied || summary.result !== result) {
      reportError(
        'Cross-page result aggregation behavior',
        `${JSON.stringify(values)}: expected ${applied}/${result}, ` +
          `received ${summary.applied}/${summary.result}`
      );
    }
  });
  context.getProp = () => marks;
  ['A', 'AA', 'AAA'].forEach((level) => {
    const formula = context.tabulateFormula(20, level);
    if (!formula.includes('COUNTIFS') || !formula.includes('"~?"') ||
        formula.indexOf('"A-"') > formula.indexOf('COUNTIFS')) {
      reportError(
        'Cross-page result aggregation behavior',
        `${level} formula must escape wildcard marks and test failures first`
      );
    }
    let balance = 0;
    for (const character of formula) {
      if (character === '(') balance++;
      if (character === ')') balance--;
      if (balance < 0) break;
    }
    if (balance !== 0) {
      reportError(
        'Cross-page result aggregation behavior',
        `${level} formula has unbalanced parentheses: ${balance}`
      );
    }
  });
});

runCheck('Japanese success criterion name sets', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context, {filename: 'COB-CHA.js'});
  vm.runInContext(read('vals-ja.js'), context, {filename: 'vals-ja.js'});

  const jisNames = context.getCriteriaNamesJaJis2016();
  if (Object.keys(jisNames).length !== 61) {
    reportError(
      'Japanese success criterion name sets',
      `expected 61 JIS names, received ${Object.keys(jisNames).length}`
    );
  }
  if (jisNames['1.2.6'] !== '手話(収録済み)の達成基準' ||
      jisNames['4.1.2'] !== '名前(name)，役割(role)及び値(value)の達成基準') {
    reportError(
      'Japanese success criterion name sets',
      'JIS level AAA or final criterion names do not match the source workbook'
    );
  }

  let nameSet = 'wcag-ja';
  context.getProp = (prop) => {
    if (prop === 'lang') return 'ja';
    if (prop === 'criteriaNameSet') return nameSet;
    return '';
  };
  let criteria = context.getAllCriteria('wcag20');
  let byNumber = Object.fromEntries(criteria.map((row) => [row[1], row[2]]));
  if (byNumber['1.3.2'] !== '意味のある順序' ||
      byNumber['3.3.4'] !== 'エラー回避 (法的、金融、データ)') {
    reportError(
      'Japanese success criterion name sets',
      'WCAG 2.0 must use the latest WCAG 2.0 translation column'
    );
  }

  criteria = context.getAllCriteria('wcag21');
  byNumber = Object.fromEntries(criteria.map((row) => [row[1], row[2]]));
  if (byNumber['1.3.2'] !== '意味のあるシーケンス' ||
      byNumber['2.5.5'] !== 'ターゲットのサイズ' ||
      byNumber['3.3.4'] !== '誤り防止 (法的、金融、データ)') {
    reportError(
      'Japanese success criterion name sets',
      'WCAG 2.1 must use the WCAG 2.1 translation column'
    );
  }

  criteria = context.getAllCriteria('wcag22');
  byNumber = Object.fromEntries(criteria.map((row) => [row[1], row[2]]));
  if (byNumber['1.3.2'] !== '意味をなすシーケンス' ||
      byNumber['3.3.4'] !== '誤り防止 (法的・金融・データ)') {
    reportError(
      'Japanese success criterion name sets',
      'WCAG 2.2 must use the current WCAG 2.2 translation column'
    );
  }

  nameSet = 'jis2016-ja';
  criteria = context.getAllCriteria('wcag20');
  byNumber = Object.fromEntries(criteria.map((row) => [row[1], row[2]]));
  if (byNumber['2.4.1'] !== 'ブロックスキップの達成基準') {
    reportError(
      'Japanese success criterion name sets',
      'JIS names must override the selected WCAG translation'
    );
  }

  criteria = context.getAllCriteria('wcag22');
  byNumber = Object.fromEntries(criteria.map((row) => [row[1], row[2]]));
  if (byNumber['2.4.1'] !== 'ブロックスキップの達成基準' ||
      byNumber['2.4.11'] !== '隠されないフォーカス (最低限)') {
    reportError(
      'Japanese success criterion name sets',
      'JIS names must override only criteria defined by JIS X 8341-3:2016'
    );
  }

  const configSource = read('sheet-config.js');
  const panelSource = read('ui-control-panel.html');
  if (!configSource.includes("getRange(6, 2).setValue(criteriaNameSet)") ||
      !panelSource.includes('id="use-jis-criteria-names"') ||
      !panelSource.includes("settings.criteriaNameSet === 'jis2016-ja'")) {
    reportError(
      'Japanese success criterion name sets',
      'the JIS name preference must be persisted and restored in the panel'
    );
  }
});

runCheck('Failed requests release controls and report errors locally', () => {
  const button = {dataset: {}};
  const box = {firstElementChild: {}, remove() {}, scrollIntoView() {},
    querySelector() { return this.retry; }};
  const runner = {
    withFailureHandler(fn) { this.fail = fn; return this; },
    withSuccessHandler(fn) { this.done = fn; return this; },
    showAlert() {}
  };
  const c = vm.createContext({window: {}, google: {script: {run: runner}},
    document: {getElementById: id => ({save: button, 'request-error': box})[id]}});
  vm.runInContext(extractInlineScripts(read('ui-common.html'))[0], c);
  let calls = 0;
  const send = () => { calls++; };
  c.runOnce('save', '', send);
  c.runOnce('save', '', send);
  assert.equal(calls, 1);
  runner.fail(new Error('offline'));
  assert.equal(button.disabled, false);
  assert.match(box.firstElementChild.textContent, /offline/);
  c.runOnce('save', '', send);
  runner.done();
  assert.equal(calls, 2);
  assert.equal(button.disabled, false);
  button.disabled = true;
  let result;
  c.document.createElement = () => ({setAttribute() {}, scrollIntoView() {}});
  c.document.body = {prepend: el => { result = el; }};
  c.showStatusAndFin('OK', 'save');
  runner.fail(new Error('alert unavailable'));
  assert.equal(button.disabled, false);
  assert.equal(result.textContent, 'OK');
  let retry;
  c.document.createElement = () => ({
    addEventListener: (_, fn) => { retry = fn; },
    setAttribute(key, value) { this[key] = value; },
    getAttribute(key) { return this[key]; },
    removeAttribute(key) { delete this[key]; }
  });
  box.append = el => { box.retry = el; };
  c.document.querySelector = () => null;
  button.focus = () => { c.document.activeElement = button; };
  let loaded;
  c.loadDialogData('save', send, value => { loaded = value; });
  runner.fail(new Error('no data'));
  assert.equal(button.disabled, true);
  assert.equal(loaded, undefined);
  c.document.activeElement = box.retry;
  retry();
  retry();
  assert.equal(calls, 4);
  runner.fail(new Error('still offline'));
  assert.equal(c.document.activeElement, box.retry);
  retry();
  runner.done('restored');
  assert.equal(c.document.activeElement, button);
  assert.equal(loaded, 'restored');
  assert.equal(button.disabled, false);
});

runCheck('Panel settings and visibility', () => {
  const elements = {};
  const icl = {};
  const element = id => elements[id] ||= {dataset: {}, replaceChildren() {}, append() {}};
  const context = vm.createContext({
    window: {}, Option: function() {},
    document: {getElementById: element, addEventListener() {}, querySelectorAll: () => [icl]}
  });
  vm.runInContext(extractInlineScripts(read('ui-control-panel.html'))[1], context);
  vm.runInContext(read('sheet-config.js'), context);
  for (const lang of ['ja', 'en']) {
    context.window.LANG = lang;
    context.getProp = key => ({lang, type: 'wcag22', level: 'AAA',
      criteriaNameSet: 'jis2016-ja', mark: ['NT']})[key];
    context.getLangSet = () => lang === 'ja' ? {Cobcha: {label: 'ICL'}} : undefined;
    context.getVersion = () => 60;
    context.initializePanel(context.getControlPanelSettings());
    assert.equal(element('use-jis-criteria-names').checked, true);
    assert.equal(element('mark').value, 'tf');
    assert.equal(element('set-additional-criteria').disabled, true);
    assert.equal(icl.hidden, lang !== 'ja');
    element('test-type').value = 'tt20';
    context.updatePanelControls();
    assert.equal(element('evaluate-level').value, 'AA');
    assert.equal(element('evaluate-level').disabled, true);
    assert.equal(icl.hidden, true);
    element('test-type').value = 'wcag20';
    context.updatePanelControls();
    assert.equal(icl.hidden, lang !== 'ja');
    assert.equal(element('set-additional-criteria').disabled, false);
  }
});

function recordContext() {
  const context = vm.createContext({});
  for (const file of ['vals-basic.js', 'COB-CHA.js', 'sheet-record.js',
    'sheet-result.js', 'input-utility.js', 'sheet-issue.js']) {
    vm.runInContext(read(file), context, {filename: file});
  }
  context.getUiLang = (_, fallback) => fallback;
  context.showConfirm = () => 'OK';
  const properties = new Map();
  context.PropertiesService = {getDocumentProperties: () => ({
    getProperty: key => properties.get(key),
    setProperty: (key, value) => properties.set(key, value),
    deleteProperty: key => properties.delete(key)
  })};
  return context;
}

runCheck('Registered pages and deletion boundaries', () => {
  const c = recordContext();
  const names = ['*URLs', '1', '2', '3', 'notes', '*Config'];
  const tabs = names.map((name, id) => ({
    getName: () => name, getSheetId: () => id, isSheetHidden: () => false,
    getRange: () => ({getValues: () => [['URL', 'url' + name], [], ['HTML']]})
  }));
  const rows = [[1, 'url1', '', '', ''], [2, ' ', '', '', 'o'],
    [3, 'url3', '', '', 'o'], ['notes', 'memo'], ['*Config', 'config']];
  tabs[0].getLastRow = () => rows.length + 1;
  tabs[0].getLastColumn = () => 5;
  tabs[0].getRange = (row) => ({getValues: () => row === 1 ?
    [['No.', 'URL', 'Title', 'Memo', 'Target']] : rows});
  const ss = {
    getSheets: () => tabs.slice(),
    getSheetByName: name => tabs.find(tab => tab.getName() === name),
    deleteSheet: tab => tabs.splice(tabs.indexOf(tab), 1),
    insertSheet(...args) {
      assert.equal(args.length, 0);
      tabs.push({getName: () => 'default', getSheetId: () => 99});
      return tabs[tabs.length - 1];
    }
  };
  c.getSpreadSheet = () => ss;
  const list = sheets => Array.from(sheets, tab => tab.getName());
  assert.deepEqual(list(c.getAllSheets()), ['1', '3']);
  assert.deepEqual(list(c.getSelectedSheets()), ['3']);
  c.showConfirm = () => 'CANCEL';
  c.resetSheets(false);
  assert.deepEqual(list(tabs), names);
  c.showConfirm = () => 'OK';
  c.resetSheets(false);
  assert.deepEqual(list(tabs), ['*URLs', '2', 'notes', '*Config']);
  tabs.shift();
  delete c.getAllSheets.ss;
  assert.match(c.resetSheets(false).msg, /[*]URLs/);
  assert.deepEqual(list(tabs), ['2', 'notes', '*Config']);
  c.resetSheets(true);
  assert.deepEqual(list(tabs), ['default']);
});

runCheck('Empty placeholder cleanup after successful configuration', () => {
  for (const scenario of ['new', 'reset', 'rename', 'replace', 'content', 'note',
    'extra', 'custom', 'failure', 'oldReset', 'protected']) {
    const c = recordContext();
    vm.runInContext(read('sheet-config.js'), c);
    c.SpreadsheetApp = {ProtectionType: {SHEET: 'SHEET', RANGE: 'RANGE'}};
    const tab = (name, id) => ({
      name, id, getName() { return this.name; }, getSheetId() { return this.id; },
      isSheetHidden: () => false, getLastRow: () => scenario === 'content' ? 1 : 0,
      getLastColumn: () => 0, getMaxRows: () => 1000, getMaxColumns: () => 26,
      getProtections: () => scenario === 'protected' ? [{}] : [],
      getCharts: () => [], getImages: () => [], getDrawings: () => [],
      getConditionalFormatRules: () => [], getFrozenRows: () => 0,
      getFrozenColumns: () => 0, getFilter: () => null,
      getRange: () => ({
        isBlank: () => true, isPartOfMerge: () => false,
        getNotes: () => [[scenario === 'note' ? 'memo' : '']],
        getDataValidations: () => [[null]], setValues() {}, setBackground() {}
      }),
      activate() {}, autoResizeColumn() {}, setColumnWidth() {
        if (scenario === 'failure') throw new Error('generation failed');
      }
    });
    const tabs = [tab(scenario === 'custom' ? 'Memo' :
      scenario === 'oldReset' ? 'シート14' : 'Sheet1', 0)];
    const ss = {
      getSheets: () => tabs.slice(),
      getSheetByName: name => tabs.find(t => t.name === name),
      insertSheet(name) {
        const added = tab(name || 'Feuille14', name ? 21 : 14);
        tabs.unshift(added);
        return added;
      },
      deleteSheet(sheet) { tabs.splice(tabs.indexOf(sheet), 1); }
    };
    c.getSpreadSheet = () => ss;
    if (['reset', 'rename', 'replace', 'content', 'note'].includes(scenario)) {
      c.resetSheets(true);
      assert.equal(tabs.length, 1);
      assert.equal(tabs[0].name, 'Feuille14');
    }
    if (scenario === 'rename') tabs[0].name = 'Sheet2';
    if (scenario === 'replace') tabs[0].id = 88;
    if (scenario === 'extra') tabs.push(tab('Sheet2', 2));
    const original = tabs.slice();
    const generate = () => c.generateConfigSheet('ja', 'wcag22', 'AA', 'ox', 'wcag-ja');
    if (scenario === 'failure') assert.throws(generate, /generation failed/);
    else generate();
    assert.equal(tabs[0].name, '*Config');
    const remove = ['new', 'reset', 'oldReset'].includes(scenario);
    assert.deepEqual(tabs.slice(1), remove ? [] : original, scenario);
  }
});

runCheck('Conflicting page numbers stop before creation, writeback or deletion', () => {
  for (const conflict of ['duplicate', 'custom', 'changed']) {
    const c = recordContext();
    const rows = [[1, 'new'], [2, ''], [3, 'url3'], ['3', conflict === 'duplicate' ? 'other' : '']];
    const list = {
      getName: () => '*URLs', getLastRow: () => 5,
      getRange: () => ({getValues: () => rows, setValues: () => assert.fail('write')})
    };
    const page = {
      getName: () => '3',
      getRange: () => ({getValues: () => [
        ['URL', conflict === 'changed' ? 'old' : 'url3'], [], [conflict === 'custom' ? '' : 'HTML']
      ]})
    };
    c.getSpreadSheet = () => ({
      getSheets: () => [list, page], getActiveSheet: () => list,
      getSheetByName: name => name === '*URLs' ? list : name === '3' ? page : null,
      insertSheet: () => assert.fail('insert'), deleteSheet: () => assert.fail('delete')
    });
    const reason = conflict === 'duplicate' ? /rows 4 and 5/ : /row 4/;
    assert.throws(() => c.generateSheets('*URLs'), reason);
    assert.throws(() => c.resetSheets(false), reason);
    assert.throws(() => c.getAllSheets(), reason);
  }
});

runCheck('URL list gaps and page flags', () => {
  const c = recordContext();
  const rows = [[1, 'url1', '', 'first', '', 'o'], [2, '', '', 'keep', 'o', ''],
    [3, 'url3', '', 'third', '', ''], [4, 'url4', '', 'fourth', '', 'o']];
  const list = {
    getLastRow: () => rows.length + 1,
    getRange: (row, col, count, width) => ({
      getValues: () => rows.map(r => r.slice(0, width)),
      setValues: values => values.forEach((value, index) =>
        rows[row - 2 + index].splice(col - 1, width, ...value))
    })
  };
  c.getSpreadSheet = () => ({
    getSheets: () => [],
    getActiveSheet: () => ({activate() {}}),
    getSheetByName: name => name === '*URLs' ? list : {getSheetId: () => name}
  });
  c.getUrlFromSheet = page => 'url' + page.getSheetId();
  c.getTitleFromSheet = page => 'title' + page.getSheetId();
  c.generateSheets('*URLs');
  assert.deepEqual(rows[1], [2, '', '', 'keep', 'o', '']);
  assert.deepEqual(rows.map(r => [r[2], r[3], r[5]]), [
    ['title1', 'first', 'o'], ['', 'keep', ''], ['title3', 'third', ''],
    ['title4', 'fourth', 'o']
  ]);
});

runCheck('Trusted Tester incomplete checks and append protection', () => {
  const c = recordContext();
  c.getUsingCriteria = () => ['4.A', '4.B'];
  for (const marks of [['?', '-', 'o', 'x'], ['NT', 'DNA', 'T', 'F']]) {
    const [unknown, na, pass, fail] = marks;
    const result = (a, b) => c.fetchEachResults('tt20', {
      getRange: () => ({getValues: () => [['4.A', a], ['4.B', b]]})
    }, [['A', '2.1.1']], marks)[0];
    assert.equal(result(pass, ''), unknown);
    assert.equal(result(unknown, na), unknown);
    assert.equal(result(unknown, fail), fail);
    assert.equal(result(na, na), na);
    assert.equal(result(pass, na), pass);
    let written;
    c.getProp = () => marks;
    c.getSelectedSheets = () => [{
      getMaxRows: () => 10, getMaxColumns: () => 10,
      getRange: () => ({
        getValues: () => [[...marks, '有', '']],
        setValues: values => { written = values[0]; }
      })
    }];
    c.doLumpEditWithFilter(1, 1, Array(6).fill('note').join(';;'), true);
    assert.deepEqual(written, [...marks, '有\nnote', 'note']);
  }
});

runCheck('Record sheet duplication behavior', () => {
  const context = {};
  const written = {};
  const fakeSheet = {
    getRange(row, col) {
      return {
        setValue(value) {
          written[`${row},${col}`] = value;
        }
      };
    }
  };

  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context, {filename: 'COB-CHA.js'});
  vm.runInContext(read('sheet-record.js'), context, {filename: 'sheet-record.js'});
  context.setRecordSheetPageData(fakeSheet, '=unsafe url', {
    title: '=unsafe title',
    html: '<html>Example</html>'
  });

  const expected = {
    '1,2': "'=unsafe url",
    '1,6': "'=unsafe title",
    '3,2': '<html>Example</html>'
  };
  Object.entries(expected).forEach(([cell, value]) => {
    if (written[cell] !== value) {
      reportError(
        'Record sheet duplication behavior',
        `cell ${cell}: expected "${value}", received "${written[cell]}"`
      );
    }
  });

  context.getUrlFromSheet = () => 'https://example.com/';
  context.getTitleFromSheet = () => 'Example title';
  const urlRows = Array.from(
    context.generateUrlsSheetValues(
      [],
      {getSheetId: () => 123},
      '1',
      true,
      '代表するページ'
    ),
    (row) => Array.from(row)
  );
  if (urlRows[0][3] !== '代表するページ' ||
      urlRows[0][2] !== 'Example title') {
    reportError(
      'Record sheet duplication behavior',
      'updating URL titles must preserve the existing memo column'
    );
  }

  const source = read('sheet-record.js');
  if (!source.includes('addSheet(targetSheetname, templateSheet);')) {
    reportError(
      'Record sheet duplication behavior',
      'new record sheets must be created from the reusable template sheet'
    );
  }
  if (source.includes('lastSheetKey')) {
    reportError(
      'Record sheet duplication behavior',
      'unreachable lastSheetKey loop must not be restored'
    );
  }
  if (!source.includes('lastRow - 1, 4') ||
      !source.includes('urls[i][3]')) {
    reportError(
      'Record sheet duplication behavior',
      'record generation must read and retain the URL memo column'
    );
  }
});

runCheck('Record criteria batch write behavior', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('sheet-record.js'), context, {filename: 'sheet-record.js'});

  const rows = Array.from(
    context.getRecordCriteriaRows([
      ['A', '1.1.1', 'Criterion one'],
      ['AA', '1.2.1', 'Criterion two']
    ]),
    (row) => Array.from(row)
  );
  const expected = [
    ['1.1.1', '', 'A'],
    ['1.2.1', '', 'AA']
  ];
  if (JSON.stringify(rows) !== JSON.stringify(expected)) {
    reportError(
      'Record criteria batch write behavior',
      `expected ${JSON.stringify(expected)}, received ${JSON.stringify(rows)}`
    );
  }

  const source = read('sheet-record.js');
  if (!source.includes('criteriaRange.setValues(criteriaRows)')) {
    reportError(
      'Record criteria batch write behavior',
      'record criteria must be written with one setValues call'
    );
  }
  if (source.includes('sheet.getRange(row, 1).setValue')) {
    reportError(
      'Record criteria batch write behavior',
      'per-row criterion value writes must not be restored'
    );
  }
  if (!source.includes('setChecklistBorders(') ||
      !source.includes('criteriaRows.length + 1, 4')) {
    reportError(
      'Record criteria batch write behavior',
      'the SC checklist must receive one batched A:D border grid'
    );
  }
});

runCheck('Standalone report creation preserves previous results', () => {
  const c = recordContext();
  c.capturePlaceholder_ = () => null;
  c.generateSheetIfNotExists = () => 'exists';
  c.getSpreadSheet = () => ({getSheetByName: () => ({})});
  const writes = [];
  c.updateReportSummaryValues = (_, level, result) => writes.push([level, result]);
  assert.equal(c.generateReportSheet('A', ''), 'exists');
  assert.deepEqual(writes, []);
  c.generateReportSheet('AA', 'AA-');
  assert.deepEqual(writes, [['AA', 'AA-']]);
});

runCheck('Maintenance boundary behavior', () => {
  const cobchaSource = read('COB-CHA.js');
  const inputSource = read('input-utility.js');
  const iclSource = read('sheet-icl.js');
  if (!cobchaSource.includes('if (lastCol < 5 || lastRow < 2) return [];') ||
      cobchaSource.includes('var url = getUrlFromSheet(allSheets[i]);') ||
      !inputSource.includes('Number.isInteger(row)') ||
      !inputSource.includes('cellCount > 10000') ||
      !iclSource.includes('Object.keys(iclSituation).length === 0')) {
    reportError(
      'Maintenance boundary behavior',
      'empty URL sheets, invalid bulk ranges, URL lookup, and empty ICL definitions must be guarded'
    );
  }

  const context = {};
  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context, {filename: 'COB-CHA.js'});
  vm.runInContext(read('sheet-result.js'), context, {filename: 'sheet-result.js'});
  context.getUiLang = (_key, fallback) => fallback;
  const written = {};
  const rows = [
    ['Accessibility Conformance Report', ''],
    ['Target level', 'A'],
    ['Gained level', 'A-'],
    ['User field', 'preserve me']
  ];
  const sheet = {
    getLastRow: () => rows.length,
    getRange(row, col, numRows, numCols) {
      if (numRows && numCols) return {getValues: () => rows};
      return {setValue: (value) => { written[`${row},${col}`] = value; }};
    }
  };
  context.updateReportSummaryValues(sheet, 'AA', 'AA-');
  if (written['2,2'] !== 'AA' || written['3,2'] !== 'AA-' ||
      written['4,2'] !== undefined) {
    reportError(
      'Maintenance boundary behavior',
      'existing reports must refresh generated summary cells only'
    );
  }
});

runCheck('Checklist border coverage', () => {
  const urlSource = read('sheet-urllist.js');
  const resultSource = read('sheet-result.js');
  if (!urlSource.includes('setChecklistBorders(') ||
      !urlSource.includes('defaults[0].length')) {
    reportError(
      'Checklist border coverage',
      'the URL list input range must receive a batched border grid'
    );
  }
  if (!resultSource.includes('vals.length + 2, maxCol') ||
      !resultSource.includes('rows.length + 2, 6')) {
    reportError(
      'Checklist border coverage',
      'the Result and Total used ranges must receive batched border grids'
    );
  }
});

runCheck('JIS 4.1.1 applicability defaults', () => {
  for (const type of ['wcag20', 'wcag21', 'wcag22']) {
    for (const nameSet of ['wcag-ja', 'jis2016-ja']) {
      for (const excludedMark of ['x', 'F']) {
        const written = [];
        const range = new Proxy({}, {get: (_, method) => (...args) => {
          if (method === 'setValues') written.push(...args[0]);
          return range;
        }});
        const context = {
          getProp: (key) => ({type, criteriaNameSet: nameSet,
            mark: ['?', '-', 'o', excludedMark]})[key],
          getUsingCriteria: () => [['A', '4.1.1', 'Parsing', '', 'parsing']],
          getLangSet: (key) => ({
            iclSituationCobcha: {'4.1.1': {parsing: ''}},
            iclTestCobcha: {parsing: [['H88', 'Parsing check']]},
            tech: {}
          })[key],
          gLabelColorDark: '', gLabelColorDarkText: '', gLabelColor: '',
          setCellConditionTF() {}, setRowConditionApplicability() {},
          setRowConditionNotYet() {}, setChecklistBorders() {}
        };
        vm.createContext(context);
        vm.runInContext(read('sheet-icl.js'), context);
        context.getIclCriterionHeadingRichText = () => '';
        context.getIclPassPulldownMenu = () => null;
        context.getIclApplyPulldownMenu = () => null;
        context.setIclTechniqueLinks = () => {};
        context.generateIcl({getRange: () => range,
          setColumnWidth() {}, getLastRow: () => 3}, 'Cobcha', type);
        const expected = type === 'wcag22' && nameSet !== 'jis2016-ja' ?
          excludedMark : '';
        if (written.length !== 1 || written[0][2] !== expected) {
          throw new Error(`Unexpected applicability: ${type}, ${nameSet}, ${excludedMark}`);
        }
      }
    }
  }
});

runCheck('ICL evaluation batch behavior', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context, {filename: 'COB-CHA.js'});
  vm.runInContext(read('sheet-icl.js'), context, {filename: 'sheet-icl.js'});

  const firstRow = context.findIclFirstResultRow([
    ['URL'],
    ['Date'],
    ['HTML'],
    ['Criterion'],
    [''],
    ['ICL-1']
  ]);
  if (firstRow !== 6) {
    reportError(
      'ICL evaluation batch behavior',
      `expected first ICL result row 6, received ${firstRow}`
    );
  }
  if (context.findIclFirstResultRow([['A'], ['B']]) !== 0) {
    reportError(
      'ICL evaluation batch behavior',
      'missing ICL separator must return 0'
    );
  }

  const objectOptions = context.getIclTestOptions([
    'G202',
    'Example',
    {defaultExcluded: true, criteria: '2.1.1,2.1.3', easy: true}
  ]);
  const legacyOptions = context.getIclTestOptions([
    'G202',
    'Example',
    true,
    '2.1.1,2.1.3'
  ]);
  if (!objectOptions.defaultExcluded || !objectOptions.easy ||
      objectOptions.criteria !== '2.1.1,2.1.3' ||
      !legacyOptions.defaultExcluded ||
      legacyOptions.criteria !== '2.1.1,2.1.3') {
    reportError(
      'ICL evaluation batch behavior',
      'ICL options must support object metadata and legacy definitions'
    );
  }

  const rows = Array.from(
    context.transposeIclResultColumns([
      [['o'], ['x'], ['-']],
      [['x'], ['o'], ['']]
    ]),
    (row) => Array.from(row)
  );
  const expected = [['o', 'x'], ['x', 'o'], ['-', '']];
  if (JSON.stringify(rows) !== JSON.stringify(expected)) {
    reportError(
      'ICL evaluation batch behavior',
      `expected ${JSON.stringify(expected)}, received ${JSON.stringify(rows)}`
    );
  }

  const markCases = [
    [[], '-'],
    [['-'], '-'],
    [['-', 'o'], 'o'],
    [['', 'o'], '?'],
    [['?', 'x'], 'x']
  ];
  for (const [values, expectedMark] of markCases) {
    const actualMark = context.summarizeIclMarks(
      values,
      ['?', '-', 'o', 'x']
    );
    if (actualMark !== expectedMark) {
      reportError(
        'ICL evaluation batch behavior',
        `expected ${JSON.stringify(values)} to summarize as ` +
          `${expectedMark}, received ${actualMark}`
      );
    }
  }

  const pageRows = [
    ['ID', 'Check', 'Excluded', 'Memo', 'Criterion', 'Level'],
    ['9.9.8: Shared check', '', '', '', '', ''],
    ['Shared situation', '', '', '', '', ''],
    ['9.9.8-1', 'o', '', 'memo', '9.9.8,9.9.9', 'A']
  ];
  const aggregated = Array.from(
    context.calculateIclPageResults(pageRows, ['?', '-', 'o', 'x']).output,
    (row) => Array.from(row)
  );
  if (aggregated[1][0] !== 'o' || aggregated[2][0] !== '') {
    reportError(
      'ICL evaluation batch behavior',
      'criterion headings must be aggregated without assigning results to situations'
    );
  }

  vm.runInContext(read('input-utility.js'), context, {
    filename: 'input-utility.js'
  });
  const transfer = context.getIclScTransferRows(
    pageRows,
    [['A', '9.9.8'], ['A', '9.9.9']],
    ['?', '-', 'o', 'x']
  );
  const transferredResults = Array.from(
    transfer.results,
    (row) => Array.from(row)
  );
  if (JSON.stringify(transferredResults) !== JSON.stringify([['o'], ['o']])) {
    reportError(
      'ICL evaluation batch behavior',
      `expected ICL-to-SC transfer [["o"],["o"]], received ` +
        JSON.stringify(transferredResults)
    );
  }
  const excludedMemoTransfer = context.getIclScTransferRows(
    [
      ['ID', 'Check', 'Excluded', 'Memo', 'Criterion', 'Level'],
      ['9.9.8-1', 'o', 'x', 'excluded memo', '9.9.8', 'A'],
      ['9.9.8-2', 'o', '', 'included memo', '9.9.8', 'A']
    ],
    [['A', '9.9.8']],
    ['?', '-', 'o', 'x']
  );
  if (excludedMemoTransfer.memos[0][0] !== 'included memo') {
    reportError(
      'ICL evaluation batch behavior',
      'memos from excluded ICL checks must not transfer to the SC checklist'
    );
  }

  const nestedCriteriaRows = [
    ['ID', 'Check', 'Excluded', 'Memo', 'Criterion', 'Level'],
    ['3.3.4: Error prevention', '', '', '', '', ''],
    ['3.3.4-A-1', 'o', '', '', '3.3.4,3.3.6', 'AA'],
    ['3.3.6: Error prevention all', '', '', '', '', ''],
    ['3.3.6-1', 'x', '', '', '3.3.6', 'AAA']
  ];
  const nestedResults = context.calculateIclPageResults(
    nestedCriteriaRows,
    ['?', '-', 'o', 'x']
  ).criteria;
  if (nestedResults['3.3.4'] !== 'o' || nestedResults['3.3.6'] !== 'x') {
    reportError(
      'ICL evaluation batch behavior',
      'shared lower-scope checks and higher-scope-only checks must aggregate independently'
    );
  }

  const source = read('sheet-icl.js');
  const evaluateSource = source.slice(
    source.indexOf('function evaluateIcl('),
    source.indexOf('\n}', source.indexOf('function evaluateIcl(')) + 2
  );
  if (evaluateSource.includes('gIclTplSheetName') ||
      evaluateSource.includes('iclTplSheet')) {
    reportError(
      'ICL evaluation batch behavior',
      'ICL evaluation must not depend on the disposable ICL template sheet'
    );
  }
  if (!evaluateSource.includes(
        '.getRange(iclFirstRow, 1, resultRowCount, 8)') ||
      !evaluateSource.includes('.copyTo(iclSheet.getRange(1, 1))') ||
      !evaluateSource.includes('iclSheet.deleteColumn(2)')) {
    reportError(
      'ICL evaluation batch behavior',
      'the result sheet must retain page 1 columns A, E, F, G and H'
    );
  }
  if (evaluateSource.includes('aggregateIclPageResults') ||
      !evaluateSource.includes(
        '.getRange(pageFirstRow, 2, copyRowCount, 1)') ||
      !evaluateSource.includes('.setValues(resultRows)')) {
    reportError(
      'ICL evaluation batch behavior',
      'the ICL list must place each page raw column B from column F onward'
    );
  }
  if (!evaluateSource.includes('iclSheet.setFrozenColumns(5)')) {
    reportError(
      'ICL evaluation batch behavior',
      'the five ICL heading columns must remain frozen'
    );
  }
  if (!evaluateSource.includes('requiredColumns - currentMaxColumns') ||
      !evaluateSource.includes('iclSheet.insertColumnsAfter(')) {
    reportError(
      'ICL evaluation batch behavior',
      'the result sheet must allocate enough columns for every page result'
    );
  }
  if (!evaluateSource.includes('baseStructure[row][5] === \'\'') ||
      !evaluateSource.includes('.setBackgrounds(resultBackgrounds)') ||
      !evaluateSource.includes('.setFontColors(resultFontColors)') ||
      !evaluateSource.includes('.setFontWeights(resultFontWeights)')) {
    reportError(
      'ICL evaluation batch behavior',
      'criterion and situation row styles must extend through page columns'
    );
  }
  if (!source.includes(
        'setChecklistBorders(sheet.getRange(1, 1, row - 1, 8))') ||
      !evaluateSource.includes('setChecklistBorders(')) {
    reportError(
      'ICL evaluation batch behavior',
      'ICL sheets and the ICL result must receive batched border grids'
    );
  }
});

runCheck('ICL technique link behavior', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('COB-CHA.js'), context, {filename: 'COB-CHA.js'});
  vm.runInContext(read('sheet-icl.js'), context, {filename: 'sheet-icl.js'});

  const cases = [
    ['ARIA16', 'WCAG21', 'aria'],
    ['G82', 'WCAG21', 'general'],
    ['H30', 'WCAG21', 'html'],
    ['C9', 'WCAG21', 'css'],
    ['F3', 'WCAG21', 'failures'],
    ['PDF1', 'WCAG21', 'pdf'],
    ['SCR20', 'WCAG21', 'client-side-script'],
    ['SVR1', 'WCAG21', 'server-side-script'],
    ['T1', 'WCAG21', 'text'],
    ['C41', 'WCAG22', 'css'],
    ['F108', 'WCAG22', 'failures'],
    ['G218', 'WCAG22', 'general'],
    ['H100', 'WCAG22', 'html']
  ];

  for (const [techniqueId, wcagVersion, directory] of cases) {
    const expected =
      `https://waic.jp/translations/${wcagVersion}/Techniques/` +
      `${directory}/${techniqueId}`;
    const actual = context.getIclTechniqueUrl(techniqueId);
    if (actual !== expected) {
      reportError(
        'ICL technique link behavior',
        `expected ${expected}, received ${actual}`
      );
    }
  }

  const w3cOnlyCases = [
    ['ARIA25', 'aria'],
    ['ARIA26', 'aria'],
    ['C44', 'css'],
    ['F113', 'failures'],
    ['G226', 'general'],
    ['SCR40', 'client-side-script']
  ];
  for (const [techniqueId, directory] of w3cOnlyCases) {
    const expected =
      `https://www.w3.org/WAI/WCAG22/Techniques/${directory}/${techniqueId}`;
    const actual = context.getIclTechniqueUrl(techniqueId);
    if (actual !== expected) {
      reportError(
        'ICL technique link behavior',
        `expected ${expected}, received ${actual}`
      );
    }
  }

  if (context.getIclTechniqueUrl('-') !== '') {
    reportError(
      'ICL technique link behavior',
      'non-technique markers must not receive links'
    );
  }

  const source = read('sheet-icl.js');
  const understandingUrl = context.getIclUnderstandingUrl(
    'error-prevention-all'
  );
  if (understandingUrl !==
      'https://waic.jp/translations/WCAG22/Understanding/' +
      'error-prevention-all') {
    reportError(
      'ICL technique link behavior',
      `unexpected Understanding URL: ${understandingUrl}`
    );
  }
  if (!source.includes('getIclCriterionHeadingRichText(') ||
      !source.includes('.setRichTextValue(') ||
      !source.includes('.setForegroundColor(gLabelColorDarkText)')) {
    reportError(
      'ICL technique link behavior',
      'criterion headings must link to WCAG 2.2 Understanding pages'
    );
  }
  const wcag22UnderstandingSlugs = [
    'focus-not-obscured-minimum',
    'focus-not-obscured-enhanced',
    'focus-appearance',
    'dragging-movements',
    'target-size-minimum',
    'consistent-help',
    'redundant-entry',
    'accessible-authentication-minimum',
    'accessible-authentication-enhanced'
  ];
  for (const dictionaryFile of ['vals-ja.js', 'vals-en.js']) {
    const dictionarySource = read(dictionaryFile);
    for (const slug of wcag22UnderstandingSlugs) {
      if (!dictionarySource.includes(`'${slug}'`)) {
        reportError(
          'ICL technique link behavior',
          `${dictionaryFile} must define the WCAG 2.2 slug ${slug}`
        );
      }
    }
  }
  if (!source.includes('range.setRichTextValues(richTextValues)')) {
    reportError(
      'ICL technique link behavior',
      'technique links must be written in one batch'
    );
  }
  if (!source.includes(".setForegroundColor('#000000')") ||
      !source.includes('.setUnderline(true)')) {
    reportError(
      'ICL technique link behavior',
      'applicable technique links must have a consistent visible style'
    );
  }
  if (!source.includes('.setForegroundColor(gLabelColor)') ||
      !source.includes('.setUnderline(false)')) {
    reportError(
      'ICL technique link behavior',
      'excluded technique links must follow the excluded row style'
    );
  }
  if (!source.includes("sheet.getName() !== gIclTplSheetName") ||
      !source.includes('firstColumn > 3 || lastColumn < 3')) {
    reportError(
      'ICL technique link behavior',
      'applicability edits must refresh only relevant ICL technique links'
    );
  }
});

runCheck('COB-CHA ICL other option behavior', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(
    read('vals-ja-icl-cobcha.js'),
    context,
    {filename: 'vals-ja-icl-cobcha.js'}
  );

  const situations = context.getIclSituationCobcha();
  const tests = context.getIclTestCobcha();
  const testsWithPdf = context.getIclTestCobcha(true);

  if (!tests['2.4.9'] || tests['2.4.9'].length !== 3 ||
      tests['2.4.4'].some((item) => item.length > 3)) {
    reportError(
      'COB-CHA ICL other option behavior',
      '2.4.4 and 2.4.9 must retain independent implementation rows'
    );
  }
  const sharedErrorPreventionRows = []
    .concat(tests['3.3.4-A'], tests['3.3.4-B'], tests['3.3.4-C']);
  if (sharedErrorPreventionRows.some((item) =>
      item[2].criteria !== '3.3.4,3.3.6') ||
      !tests['3.3.6'] || tests['3.3.6'].length !== 1 ||
      tests['3.3.6'][0][0] !== '-' ||
      tests['3.3.6-A'] || tests['3.3.6-B']) {
    reportError(
      'COB-CHA ICL other option behavior',
      '3.3.4 checks must be shared with 3.3.6 while broader forms remain independent'
    );
  }
  if (tests['2.1.1'].slice(0, 3).some((item) =>
      item[2].criteria !== '2.1.1,2.1.3') ||
      tests['2.1.1'][3][2].criteria !== undefined ||
      !tests['2.1.3'] || tests['2.1.3'].length !== 1 ||
      tests['2.1.3'][0][0] !== '-') {
    reportError(
      'COB-CHA ICL other option behavior',
      '2.1.1 keyboard checks must be shared while its exception remains specific to 2.1.1'
    );
  }
  if (tests['3.3.8'].slice(0, 3).some((item) =>
      item[2].criteria !== '3.3.8,3.3.9') ||
      tests['3.3.8'][4][2].criteria !== '3.3.8,3.3.9' ||
      tests['3.3.9'].length !== 1 || tests['3.3.9'][0][0] !== '-') {
    reportError(
      'COB-CHA ICL other option behavior',
      '3.3.8 checks must be shared while 3.3.9 retains its narrower exceptions'
    );
  }
  if (tests['1.4.5-B'][1][2].criteria !== '1.4.5,1.4.9' ||
      testsWithPdf['1.4.5-B'][2][2].criteria !== '1.4.5,1.4.9' ||
      tests['1.4.5-A'][0][2] !== undefined ||
      tests['1.4.9'].length !== 2) {
    reportError(
      'COB-CHA ICL other option behavior',
      '1.4.5 and 1.4.9 must share only checks with the same image-of-text scope'
    );
  }
  const commonSituations = situations['UI-Common'];
  const commonItems = []
    .concat(tests['UI-Common-A'], tests['UI-Common-B']);
  const expectedCommonItems = [
    ['G108/H44/ARIA6/ARIA10/ARIA14/ARIA16/PDF10', '1.1.1,1.3.1,4.1.2'],
    ['G108/H65', '1.1.1,1.3.1,4.1.2'],
    ['F111', '1.3.1,2.5.3,4.1.2'],
    ['G83/PDF5', '3.3.1,3.3.3']
  ];
  if (!commonSituations || commonSituations['UI-Common-Other'] ||
      tests['UI-Common-Other'] || commonItems.length !== 4 ||
      expectedCommonItems.some(([technique, criteria]) =>
        !commonItems.some((item) =>
          item[0] === technique && item[2].criteria === criteria))) {
    reportError(
      'COB-CHA ICL other option behavior',
      'shared user-interface checks must be visible and map to their criteria'
    );
  }
  for (const criterion of Object.keys(situations)) {
    if (!/^\d+\.\d+\.\d+$/.test(criterion)) continue;
    const otherId = `${criterion}-Other`;
    const situationIds = Object.keys(situations[criterion]);

    if (situationIds[situationIds.length - 1] !== otherId ||
        situations[criterion][otherId] !== 'その他') {
      reportError(
        'COB-CHA ICL other option behavior',
        `${criterion} must end with an Other situation`
      );
    }

    const otherIsApplicable = criterion === '1.3.1' || criterion === '4.1.2';
    const expectedOther = otherIsApplicable ?
      [['-', 'その他', {pdf: true}]] :
      [['-', 'その他', {defaultExcluded: true, pdf: true}]];
    if (JSON.stringify(tests[otherId]) !== JSON.stringify(expectedOther)) {
      reportError(
        'COB-CHA ICL other option behavior',
        otherIsApplicable ?
          `${criterion} Other must be applicable by default` :
          `${criterion} must have an initially excluded Other check item`
      );
    }
  }

  const obsolete412CatchAll = tests['4.1.2-A'].some(
    (item) => item[1].includes('4.1.2の趣旨に沿って')
  );
  if (obsolete412CatchAll) {
    reportError(
      'COB-CHA ICL other option behavior',
      'the former 4.1.2-A catch-all item must be removed'
    );
  }

  const imageAlternative = tests['1.1.1-A'];
  if (imageAlternative.some((item) => item[1].includes('iframeの内容が地図')) ||
      imageAlternative.length !== 2) {
    reportError(
      'COB-CHA ICL other option behavior',
      'the former 1.1.1-A iframe item must be removed'
    );
  }

  const interactiveAlternative = tests['1.1.1-C'];
  if (interactiveAlternative.length !== 3 ||
      interactiveAlternative[2][0] !== 'H24' ||
      interactiveAlternative[2][2].defaultExcluded !== true) {
    reportError(
      'COB-CHA ICL other option behavior',
      'shared form-control checks must leave the 1.1.1-C area check intact'
    );
  }

  const customControl = tests['4.1.2-B'][0];
  if (customControl[0] !== 'ARIA4/ARIA5/ARIA16/G202' ||
      !customControl[1].includes('役割に応じたキーボード操作およびフォーカス管理')) {
    reportError(
      'COB-CHA ICL other option behavior',
      '4.1.2-B-1 must cover custom control semantics and operation'
    );
  }

  const ariaHeading = tests['1.3.1-B'][1];
  if (ariaHeading[0] !== 'ARIA12' ||
      !ariaHeading[1].includes('見出し階層に対応した適切なaria-level')) {
    reportError(
      'COB-CHA ICL other option behavior',
      '1.3.1-B-2 must prefer native headings and require a proper aria-level'
    );
  }

  const ariaRegion = tests['1.3.1-B'][5];
  if (ariaRegion[0] !== 'ARIA20' ||
      !ariaRegion[1].includes('アクセシブルな名前を持つsection要素') ||
      !ariaRegion[1].includes('重要な領域に限って')) {
    reportError(
      'COB-CHA ICL other option behavior',
      '1.3.1-B-6 must limit named regions to important unmatched areas'
    );
  }

  const errorDialog = tests['3.3.1'][3];
  const correctionDialog = tests['3.3.3-B'][2];
  if (!errorDialog[1].includes('適切に実装されたalertdialog') ||
      !errorDialog[1].includes('エラー箇所を特定できる') ||
      !correctionDialog[1].includes('適切に実装されたalertdialog') ||
      !correctionDialog[1].includes('エラーの修正方法が提供されている')) {
    reportError(
      'COB-CHA ICL other option behavior',
      'ARIA18 checks must identify a proper alertdialog and its purpose'
    );
  }

  const allItems = Object.values(tests).flat();
  if (tests['3.3.2'].some((item) => item[0] === 'H65') ||
      allItems.some((item) => item[0] === 'F87')) {
    reportError(
      'COB-CHA ICL other option behavior',
      'obsolete H65 for 3.3.2 and F87 checks must be removed'
    );
  }

  if (tests['2.4.3'][0][0] !== 'G59/C27/PDF3' ||
      tests['2.4.8'][3][0] !== 'G127' ||
      tests['2.4.8'][3][1].includes('メタデータ') ||
      tests['3.1.3'][0][0] !== 'G101/G55/H40/G62') {
    reportError(
      'COB-CHA ICL other option behavior',
      'obsolete H4, H59, and H60 references must be removed'
    );
  }

  const expectedNewTechniques = [
    ['1.2.3', 'G226'],
    ['1.2.5', 'F113'],
    ['1.3.1-A', 'H101'],
    ['UI-Common-A', 'F111'],
    ['1.4.10', 'G224'],
    ['1.4.10', 'G225'],
    ['2.2.2', 'F112'],
    ['2.3.3', 'SCR40'],
    ['2.4.3', 'H102'],
    ['2.4.7', 'C45'],
    ['2.4.8', 'ARIA26'],
    ['2.5.5', 'C44'],
    ['4.1.3-A', 'ARIA25']
  ];
  for (const [situation, technique] of expectedNewTechniques) {
    if (!tests[situation].some((item) => item[0].split('/').includes(technique))) {
      reportError(
        'COB-CHA ICL other option behavior',
        `${situation} must include ${technique}`
      );
    }
  }

  if (tests['1.3.1-A'][5][0] !== 'H101' ||
      tests['1.3.1-B'][0][0] !== 'ARIA11') {
    reportError(
      'COB-CHA ICL other option behavior',
      'H101 must be 1.3.1-A-6 and ARIA11 must remain an independent B item'
    );
  }

  if (commonItems.filter((item) => item[0] === 'F111').length !== 1 ||
      allItems.filter((item) => item[0].split('/').includes('F111')).length !== 1) {
    reportError(
      'COB-CHA ICL other option behavior',
      'F111 must be one shared item for 1.3.1, 2.5.3, and 4.1.2'
    );
  }

  if (!tests['2.5.8'][0][1].includes('直径24 CSSピクセル') ||
      tests['2.5.8'][0][1].includes('44ピクセル') ||
      allItems.some((item) => item[0].split('/').includes('ARIA27'))) {
    reportError(
      'COB-CHA ICL other option behavior',
      'C42 must describe 24px spacing and experimental ARIA27 must stay excluded'
    );
  }
});

runCheck('COB-CHA PDF ICL adapter behavior', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(
    read('vals-ja-icl-cobcha.js'),
    context,
    {filename: 'vals-ja-icl-cobcha.js'}
  );
  vm.runInContext(
    read('vals-ja-icl-cobcha-pdf.js'),
    context,
    {filename: 'vals-ja-icl-cobcha-pdf.js'}
  );

  const situations = context.getIclSituationCobchaPdf();
  const tests = context.getIclTestCobchaPdf();
  const sourceSituations = context.getIclSituationCobcha();
  const sourceTests = context.getIclTestCobcha();
  const sourceTestsWithPdf = context.getIclTestCobcha(true);
  for (const criterion of Object.keys(sourceSituations)) {
    if (criterion === 'UI-Common') continue;
    if (!situations[criterion] || Object.keys(situations[criterion]).length === 0) {
      reportError(
        'COB-CHA PDF ICL adapter behavior',
        `${criterion} must retain at least one PDF check situation`
      );
    }
  }
  for (const criterion of Object.keys(situations)) {
    for (const situationId of Object.keys(situations[criterion])) {
      if (!tests[situationId] || tests[situationId].length === 0) {
        reportError(
          'COB-CHA PDF ICL adapter behavior',
          `${situationId} must have at least one extracted PDF check`
        );
      }
    }
  }

  const allItems = Object.values(tests).flat();
  const sourceItems = Object.values(sourceTests).flat();
  const sourceItemsWithPdf = Object.values(sourceTestsWithPdf).flat();
  if (!sourceItemsWithPdf.some((item) => item[2] && item[2].pdf === true) ||
      read('vals-ja-icl-cobcha-pdf.js').includes('getCobchaPdfTechniqueIds')) {
    reportError(
      'COB-CHA PDF ICL adapter behavior',
      'PDF inclusion must be controlled by the complete ICL options'
    );
  }
  if (sourceItems.some((item) => item[2] && item[2].pdfOnly === true) ||
      !sourceItemsWithPdf.some((item) => item[2] && item[2].pdfOnly === true)) {
    reportError(
      'COB-CHA PDF ICL adapter behavior',
      'PDF-only checks must be hidden from the complete COB-CHA ICL'
    );
  }
  if (!allItems.some((item) => item[0].split('/').includes('PDF1')) ||
      !allItems.some((item) => item[0].split('/').includes('PDF12')) ||
      allItems.some((item) => item[0].split('/').some((id) =>
        /^(ARIA|H|C|SCR|SVR|T)\d+$/.test(id)))) {
    reportError(
      'COB-CHA PDF ICL adapter behavior',
      'PDF checks must retain PDF techniques and exclude technology-specific web techniques'
    );
  }
  if (allItems.some((item) => item[2] && item[2].defaultExcluded === true)) {
    reportError(
      'COB-CHA PDF ICL adapter behavior',
      'selected PDF checks must not be excluded by default'
    );
  }
  if (!tests['UI-Common-A'] ||
      !tests['UI-Common-A'][0][1].includes('PDFフォームコントロール') ||
      !tests['1.1.1-A'][0][1].includes('Altエントリ') ||
      tests['2.4.2'][0][1].includes('ウェブページ')) {
    reportError(
      'COB-CHA PDF ICL adapter behavior',
      'PDF-specific terminology overrides must be applied'
    );
  }
  if (tests['4.1.2-B'] || tests['1.3.1-B']) {
    reportError(
      'COB-CHA PDF ICL adapter behavior',
      'mixed ARIA and general-technique HTML checks must not leak into the PDF ICL'
    );
  }
  if (tests['2.5.6'] ||
      tests['3.1.1'][0][1].includes('HTML') ||
      tests['3.1.2'][0][1].includes('lang属性')) {
    reportError(
      'COB-CHA PDF ICL adapter behavior',
      'web-only wording and planned JavaScript checks must not leak into the PDF ICL'
    );
  }

  const cobchaSource = read('COB-CHA.js');
  const jaSource = read('vals-ja.js');
  if (!cobchaSource.includes("case 'iclSituationCobchaPdf'") ||
      !cobchaSource.includes("case 'iclTestCobchaPdf'") ||
      !jaSource.includes("'CobchaPdf':")) {
    reportError(
      'COB-CHA PDF ICL adapter behavior',
      'the PDF adapter must be selectable and routed through getLangSet'
    );
  }
});

runCheck('COB-CHA easy ICL adapter behavior', () => {
  const context = {};
  vm.createContext(context);
  for (const file of [
    'vals-basic.js',
    'vals-ja-icl-cobcha.js',
    'vals-ja-icl-cobcha-easy.js'
  ]) {
    vm.runInContext(read(file), context, {filename: file});
  }

  const sourceTests = context.getIclTestCobcha();
  const situations = context.getIclSituationCobchaEasy();
  const tests = context.getIclTestCobchaEasy();
  const allItems = Object.values(tests).flat();

  if (allItems.length !== 52 || Object.keys(situations).length !== 33) {
    reportError(
      'COB-CHA easy ICL adapter behavior',
      'the easy ICL must retain the reviewed 52-check level-A selection'
    );
  }
  for (const criterion of context.gSingleACriteria) {
    if (!situations[criterion]) {
      reportError(
        'COB-CHA easy ICL adapter behavior',
        `level-A criterion ${criterion} must remain in the easy ICL`
      );
    }
  }
  if (!situations['3.2.6'] || !situations['3.3.7'] ||
      !situations['4.1.1'] || situations['2.4.11'] ||
      Object.keys(tests).some((id) => /-Other$/.test(id)) ||
      allItems.some((item) => /^PDF\d+(\/PDF\d+)*$/.test(item[0])) ||
      allItems.some((item) => /^T\d+(\/T\d+)*$/.test(item[0]))) {
    reportError(
      'COB-CHA easy ICL adapter behavior',
      'the easy ICL must include WCAG 2.2 level A and 4.1.1, without AA, Other, PDF-only, or plain-text-only checks'
    );
  }
  const selectedSourceCount = Object.values(sourceTests).flat().filter(
    (item) => item[2] && item[2].easy === true
  ).length;
  if (selectedSourceCount !== 52 ||
      tests['1.1.1-B'].length !== 1 ||
      tests['1.1.1-C'] || tests['1.1.1-F'] ||
      tests['2.5.2'].length !== 1 ||
      tests['3.3.2'].length !== 3) {
    reportError(
      'COB-CHA easy ICL adapter behavior',
      'easy flags must select exact checks even when techniques are shared'
    );
  }
  const sheetIclSource = read('sheet-icl.js');
  const jaSource = read('vals-ja.js');
  if (!sheetIclSource.includes(
        "iclType === 'CobchaEasy' ? 'wcag22' : type") ||
      !jaSource.includes("'label' : 'COB-CHA式（簡易）'")) {
    reportError(
      'COB-CHA easy ICL adapter behavior',
      'the easy ICL must always use WCAG 2.2 criteria and retain its published label'
    );
  }
});

runCheck('Issue page matching behavior', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('sheet-issue.js'), context, {filename: 'sheet-issue.js'});

  const targetUrl = 'https://example.com/page';
  const cases = [
    ['all', targetUrl, true],
    [' ALL ', targetUrl, true],
    [targetUrl, targetUrl, true],
    [`https://example.com/other, ${targetUrl}`, targetUrl, true],
    [`${targetUrl}, ${targetUrl}`, targetUrl, true],
    ['https://example.com/other', targetUrl, false],
    ['', targetUrl, false],
    ['all', '', false]
  ];

  cases.forEach(([places, url, expected]) => {
    const actual = context.issueAppliesToUrl(places, url);
    if (actual !== expected) {
      reportError(
        'Issue page matching behavior',
        `places="${places}", url="${url}": expected ${expected}, received ${actual}`
      );
    }
  });
  const rows = [['ID'], [8, 'Eight'], [2, 'Two']];
  context.getSheetIfExists = () => ({getDataRange: () => ({getValues: () => rows})});
  context.gIssueSheetName = '*Issue';
  context.getUiLang = (_, fallback) => fallback;
  let requested;
  context.showDialog = (...args) => { requested = args[5].issueId; };
  context.showEachIssue(8);
  assert.equal(requested, 8);
  rows.push(rows.splice(1, 1)[0]);
  assert.equal(context.readIssueById_(requested)[1], 'Eight');
  assert.throws(() => context.showEachIssue(1), /not found/);
  rows.push([8, 'duplicate']);
  assert.throws(() => context.showEachIssue(8), /Duplicate/);
});

runCheck('Issue URL compatibility and all-page selection', () => {
  const c = recordContext();
  c.getUrlFromSheet = value => value;
  const a = 'https://example.org/a,b';
  const b = 'https://example.org/b';
  const d = 'https://example.org/d';
  assert.equal(c.formatIssuePlaces([b, d], [a, b, d]), b + ',' + d);
  assert.equal(c.formatIssuePlaces([a], [a, b]), '"' + a + '"');
  assert.equal(c.formatIssuePlaces([b, a], [a, b]), 'all');
  assert.notEqual(c.formatIssuePlaces([b, b], [a, b]), 'all');
  assert.equal(c.formatIssuePlaces([], []), '');
  const mixed = c.formatIssuePlaces([b, a, d + '"q"'], []);
  assert.deepEqual(Array.from(c.parseIssuePlaces(mixed)), [b, a, d + '"q"']);
  assert.equal(c.issueAppliesToUrl(mixed, a), true);
  assert.equal(c.issueAppliesToUrl(mixed, 'https://example.org/a'), false);
});

runCheck('Issue edits preserve unchanged legacy places', () => {
  const c = recordContext();
  const original = 'https://example.org/a, https://example.org/b';
  const rows = [['ID'], [3, 'old', '', '', '', '', '', '', original, '']];
  const sheet = {
    getDataRange: () => ({getValues: () => rows}),
    getRange: row => ({setValues: values => { rows[row - 1] = values[0]; }})
  };
  c.getSpreadSheet = () => ({getSheetByName: () => sheet});
  c.LockService = {getDocumentLock: () => ({tryLock: () => true, releaseLock() {}})};
  c.ensureGlobalIssueRules = () => {};
  c.getAllSheets = () => ['https://example.org/a,b', 'https://example.org/b'];
  c.getUrlFromSheet = page => page;
  const edit = places => c.applyIssue([3, 'new', '', '', '', '', '', 'H44,H65, H44,H44', places, 'memo']);
  edit(null);
  assert.equal(rows[1][7], 'H44,H65');
  assert.equal(rows[1][8], original);
  assert.equal(rows[1][9], 'memo');
  edit(['https://example.org/a,b']);
  assert.equal(rows[1][8], '"https://example.org/a,b"');
  edit([]);
  assert.equal(rows[1][8], '');
});

runCheck('Issue ID allocation and edit targeting', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('sheet-issue.js'), context, {filename: 'sheet-issue.js'});

  const data = [
    ['ID', 'Name'],
    [1, 'First'],
    [5, 'Fifth'],
    [5, 'Duplicate fifth'],
    ['', 'No ID'],
    ['invalid', 'Invalid ID']
  ];
  const matchedRows = Array.from(context.getIssueRowsById(data, 5));
  if (JSON.stringify(matchedRows) !== JSON.stringify([3, 4])) {
    reportError(
      'Issue ID allocation and edit targeting',
      `expected duplicate ID rows [3,4], received ${JSON.stringify(matchedRows)}`
    );
  }
  if (context.getNextIssueId(data) !== 6) {
    reportError(
      'Issue ID allocation and edit targeting',
      `expected next Issue ID 6, received ${context.getNextIssueId(data)}`
    );
  }

  const source = read('sheet-issue.js');
  if (!source.includes('LockService.getDocumentLock()')) {
    reportError(
      'Issue ID allocation and edit targeting',
      'Issue writes must use a document lock'
    );
  }
  if (source.includes('targetRow = sheet.getActiveCell().getRow();')) {
    reportError(
      'Issue ID allocation and edit targeting',
      'Issue edits must not target the active row'
    );
  }
});

runCheck('Issue dialog checked ordering and page numbers', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('sheet-issue.js'), context, {filename: 'sheet-issue.js'});

  const pageNumbers = context.buildPageNumberMap([
    ['1', 'https://example.com/one'],
    [2, 'https://example.com/two'],
    [0, 'https://example.com/zero'],
    ['', '']
  ]);
  const pageNumberCases = [
    ['1', 'https://example.com/one', '1'],
    ['different-sheet', 'https://example.com/two', '2'],
    ['0', 'https://example.com/zero', '0'],
    ['1', 'https://example.com/changed', '1'],
    ['missing', 'https://example.com/missing', '']
  ];
  pageNumberCases.forEach(([sheetName, url, expected]) => {
    const actual = context.findPageNumber(pageNumbers, sheetName, url);
    if (actual === expected) return;
    reportError(
      'Issue dialog checked ordering and page numbers',
      `sheet="${sheetName}", url="${url}": expected "${expected}", received "${actual}"`
    );
  });

  const issueUi = read('ui-issue.html');
  const requiredUiFragments = [
    'function sortCheckedCriteria()',
    'function sortCheckedTechniques()',
    'dataset.originalIndex',
    'data-i18n="checked-items-move-note"',
    "pageNumberLabel.className = 'page-number'",
    "pageNumberLabel.setAttribute('aria-hidden', 'true')",
    "t('page-number-accessible-prefix', 'Page number')"
  ];
  requiredUiFragments.forEach((fragment) => {
    if (!issueUi.includes(fragment)) {
      reportError(
        'Issue dialog checked ordering and page numbers',
        `missing UI behavior: ${fragment}`
      );
    }
  });

  const dictionaryContext = {};
  vm.createContext(dictionaryContext);
  vm.runInContext(read('vals-basic.js'), dictionaryContext, {filename: 'vals-basic.js'});
  vm.runInContext(read('vals-ja.js'), dictionaryContext, {filename: 'vals-ja.js'});
  if (
    dictionaryContext.getUiJa()['page-number-accessible-prefix'] !==
    'ページ番号'
  ) {
    reportError(
      'Issue dialog checked ordering and page numbers',
      'Japanese accessible page number prefix is missing'
    );
  }
});

runCheck('UI inline JavaScript syntax', () => {
  for (const file of htmlFiles) {
    const scripts = extractInlineScripts(read(file));

    scripts.forEach((script, index) => {
      try {
        new vm.Script(script, {filename: `${file}#script-${index + 1}`});
      } catch (error) {
        reportError('UI inline JavaScript syntax', `${file}: ${error.message}`);
      }
    });
  }
});

runCheck('Duplicate static HTML ids', () => {
  for (const file of htmlFiles) {
    const markup = stripHtmlScripts(read(file));
    const ids = new Map();
    const pattern = /\bid\s*=\s*(["'])([^"']+)\1/gi;
    let match;

    while ((match = pattern.exec(markup)) !== null) {
      ids.set(match[2], (ids.get(match[2]) || 0) + 1);
    }

    for (const [id, count] of ids) {
      if (count > 1) {
        reportError('Duplicate static HTML ids', `${file}: id="${id}" appears ${count} times`);
      }
    }
  }
});

runCheck('Japanese UI translation keys', () => {
  const context = {};
  vm.createContext(context);
  vm.runInContext(read('vals-basic.js'), context, {filename: 'vals-basic.js'});
  vm.runInContext(read('vals-ja.js'), context, {filename: 'vals-ja.js'});

  const dictionary = context.getUiJa();
  const usedKeys = new Map();
  const pattern = /\bdata-i18n(?:-html|-href|-title|-aria-label|-value|-placeholder)?\s*=\s*(["'])([^"']+)\1/gi;

  for (const file of htmlFiles) {
    const markup = stripHtmlScripts(read(file));
    let match;

    while ((match = pattern.exec(markup)) !== null) {
      if (!usedKeys.has(match[2])) usedKeys.set(match[2], []);
      usedKeys.get(match[2]).push(file);
    }
  }

  for (const [key, files] of usedKeys) {
    if (!Object.prototype.hasOwnProperty.call(dictionary, key)) {
      reportError(
        'Japanese UI translation keys',
        `missing "${key}" used by ${[...new Set(files)].join(', ')}`
      );
    }
  }
});

runCheck('HTML template references', () => {
  const referencedTemplates = new Set();
  const pattern = /(?:createTemplateFromFile|createHtmlOutputFromFile|showDialog)\(\s*(["'])(ui-[^"']+)\1/g;

  for (const file of [...jsFiles, ...htmlFiles]) {
    const source = read(file);
    let match;

    while ((match = pattern.exec(source)) !== null) {
      referencedTemplates.add(match[2]);
    }
  }

  for (const template of referencedTemplates) {
    if (!htmlFiles.includes(`${template}.html`)) {
      reportError('HTML template references', `missing ${template}.html`);
    }
  }
});

runCheck('Spreadsheet menu handlers', () => {
  const functions = new Set();
  const functionPattern = /^function\s+([A-Za-z_$][\w$]*)\s*\(/gm;

  for (const file of jsFiles) {
    const source = read(file);
    let match;

    while ((match = functionPattern.exec(source)) !== null) {
      functions.add(match[1]);
    }
  }

  const menuPattern = /\.addItem\([\s\S]*?,\s*(["'])([A-Za-z_$][\w$]*)\1\s*\)/g;

  for (const file of jsFiles) {
    const source = read(file);
    let match;

    while ((match = menuPattern.exec(source)) !== null) {
      if (!functions.has(match[2])) {
        reportError('Spreadsheet menu handlers', `${file}: missing function ${match[2]}()`);
      }
    }
  }
});

runCheck('Deprecated client dependencies', () => {
  const forbidden = [
    {name: 'jQuery', pattern: /jquery|ajax\.googleapis\.com\/ajax\/libs\/jquery|\$\s*\(/i},
    {name: 'Font Awesome', pattern: /fontawesome|use\.fontawesome\.com|\bfa-(?:spin|spinner|external-link)\b/i}
  ];

  for (const file of htmlFiles) {
    const source = read(file);

    for (const dependency of forbidden) {
      if (dependency.pattern.test(source)) {
        reportError('Deprecated client dependencies', `${file}: ${dependency.name} reference found`);
      }
    }
  }
});

runCheck('Unsafe dynamic HTML sinks', () => {
  const sinkPattern = /(?:\.innerHTML\s*=|\.outerHTML\s*=|insertAdjacentHTML\s*\(|document\.write\s*\()/g;

  for (const file of htmlFiles) {
    let source = read(file);

    // This one sink is intentional: only trusted, repository-owned translations
    // referenced through data-i18n-html may contain markup.
    if (file === 'ui-common.html') {
      source = source.replace('el.innerHTML = dict[key];', '');
    }

    if (sinkPattern.test(source)) {
      reportError('Unsafe dynamic HTML sinks', `${file}: dynamic HTML sink found`);
    }
  }
});

runCheck('Issue dialog template escaping', () => {
  const issueServer = read('sheet-issue.js');
  const issueTemplate = read('ui-issue.html');

  if (/id=["']target-url["'][^\n]*\+/.test(issueServer)) {
    reportError(
      'Issue dialog template escaping',
      'target URL must not be concatenated into HTML'
    );
  }

  if (!/value=["']<\?=\s*TEMPLATE_VARS\.targetUrl\s*\|\|\s*["']["']\s*\?>["']/.test(issueTemplate)) {
    reportError(
      'Issue dialog template escaping',
      'target URL must use an escaped template expression'
    );
  }
});

runCheck('Lump edit dialog template escaping', () => {
  const lumpServer = read('input-utility.js');
  const lumpTemplate = read('ui-lump-edit.html');
  const fields = ['row', 'col', 'vals', 'isAppend'];

  if (/id=["']lump-(?:pos-row|pos-col|val|is_append)["'][^\n]*\+/.test(lumpServer)) {
    reportError(
      'Lump edit dialog template escaping',
      'lump edit values must not be concatenated into HTML'
    );
  }

  fields.forEach((field) => {
    const expression = `<?= TEMPLATE_VARS.${field} ?>`;
    if (!lumpTemplate.includes(expression)) {
      reportError(
        'Lump edit dialog template escaping',
        `${field} must use an escaped template expression`
      );
    }
  });
});

runCheck('clasp excludes maintenance tools', () => {
  const claspIgnore = read('.claspignore');

  if (!/^\*\*\/tools\/\*\*$/m.test(claspIgnore)) {
    reportError('clasp excludes maintenance tools', 'add **/tools/** to .claspignore');
  }
});

for (const check of checks) {
  const mark = check.passed ? 'PASS' : 'FAIL';
  process.stdout.write(`${mark} ${check.name}\n`);
}

if (errors.length > 0) {
  process.stderr.write('\n');
  errors.forEach((error) => process.stderr.write(`- ${error}\n`));
  process.exitCode = 1;
} else {
  process.stdout.write(`\nAll ${checks.length} checks passed.\n`);
}
