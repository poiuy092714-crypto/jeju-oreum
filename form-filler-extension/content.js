/*
 * 구글 폼 편집 화면에서 엑셀 양식(.xlsx) 또는 설문지.md 내용을 자동으로 입력합니다.
 *
 * 구글 폼 화면의 한국어 문구(질문 추가, 체크박스, 응답 확인 …)를 기준으로 버튼을 찾습니다.
 * 그래서 구글 계정의 언어가 한국어일 때만 동작하고, 구글이 화면을 바꾸면 고쳐야 할 수 있습니다.
 */
(function () {
  'use strict';
  if (window.__jejuFormFiller) return;

  // 버전을 올릴 때는 manifest.json 의 "version" 과 CHANGELOG.md 도 함께 고친다.
  var VERSION = '1.1.0';

  var L = {
    addQuestion: '질문 추가',
    addSection: '섹션 추가',
    typeList: '질문 유형',
    optionValue: '옵션 값',
    addOther: "'기타' 추가",
    required: '필수',
    more: '옵션 더보기',
    validation: '응답 확인',
    validationKind: '응답 확인 작업',
    number: '숫자',
    errorText: '맞춤 오류 텍스트',
    defaultSection: '제목 없는 섹션',
    docTitle: '문서 제목',
    types: { single: '객관식 질문', multi: '체크박스', text: '장문형' },
    atMost: '최대 선택 개수'
  };

  var stopFlag = false;
  var running = false;

  /* ---------------- 공통 도우미 ---------------- */

  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function all(sel) { return Array.prototype.slice.call(document.querySelectorAll(sel)); }

  function isVisible(el) {
    var r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }

  function visibleAll(sel) { return all(sel).filter(isVisible); }

  function lastOf(sel) {
    var a = visibleAll(sel);
    return a.length ? a[a.length - 1] : null;
  }

  function byLabel(label, extra) {
    return lastOf('[aria-label="' + label.replace(/"/g, '\\"') + '"]' + (extra || ''));
  }

  function textOf(el) { return (el.value != null && el.value !== '' ? el.value : el.textContent || '').trim(); }

  async function waitFor(fn, what, timeout) {
    var end = Date.now() + (timeout || 8000);
    while (Date.now() < end) {
      if (stopFlag) throw new Error('사용자가 중지했어요.');
      var v = fn();
      if (v) return v;
      await sleep(100);
    }
    throw new Error('"' + what + '" 을(를) 찾지 못했어요. 구글 폼 화면이 한국어가 아니거나 화면 구성이 바뀌었을 수 있어요.');
  }

  // 구글 폼 버튼은 마우스 이벤트 순서(pointerdown→mousedown→pointerup→mouseup→click)를 모두 받아야 반응하고,
  // 메뉴 항목은 겉 요소가 아니라 그 안쪽 요소가 이벤트를 받는다. 그래서 실제 마우스처럼
  // 클릭 지점(가운데)에 있는 가장 안쪽 요소로 이벤트를 보낸다.
  function press(el) {
    el.scrollIntoView({ block: 'center' });
    var r = el.getBoundingClientRect();
    var cx = r.left + r.width / 2, cy = r.top + r.height / 2;
    var target = document.elementFromPoint(cx, cy);
    if (!target || !el.contains(target)) target = el;
    var o = { bubbles: true, cancelable: true, view: window, button: 0, clientX: cx, clientY: cy };
    ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click'].forEach(function (t) {
      target.dispatchEvent(t.indexOf('pointer') === 0 ? new PointerEvent(t, o) : new MouseEvent(t, o));
    });
  }

  // 입력칸의 내용을 모두 지우고 새 글을 넣는다.
  function setText(el, text) {
    el.focus();
    // 이 칸에 실제로 입력 위치가 옮겨졌을 때만 execCommand를 쓴다.
    // (안 그러면 아직 포커스가 있는 다른 칸, 예: 앞 질문의 보기 칸에 글이 들어가 버린다.)
    var focused = document.activeElement === el || el.contains(document.activeElement);
    if (focused) {
      if (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA') {
        el.select();
      } else {
        document.execCommand('selectAll', false, null);
      }
      document.execCommand('insertText', false, text);
    }
    if (textOf(el) !== text) {
      // execCommand가 먹지 않는 칸은 값을 직접 넣고 입력 이벤트를 보낸다.
      if (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA') {
        var proto = el.tagName === 'INPUT' ? HTMLInputElement.prototype : HTMLTextAreaElement.prototype;
        Object.getOwnPropertyDescriptor(proto, 'value').set.call(el, text);
        el.dispatchEvent(new Event('input', { bubbles: true }));
      } else {
        el.textContent = text;
        el.dispatchEvent(new Event('input', { bubbles: true }));
      }
    }
    // 실제 클릭과 달리 코드 클릭은 입력 칸을 벗어나게 하지 않는다. 구글 폼은 칸을 벗어날 때 내용을 저장하므로 직접 벗어나게 한다.
    el.blur();
  }

  // 옵션 칸에 여러 줄을 붙여넣으면 줄마다 옵션이 하나씩 만들어진다.
  function pasteLines(input, lines) {
    input.focus();
    input.select();
    var dt = new DataTransfer();
    dt.setData('text/plain', lines.join('\n'));
    input.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
  }

  function optionByText(label) {
    var c = visibleAll('[role="option"]').filter(function (e) { return e.textContent.trim() === label; });
    return c.length ? c[0] : null;
  }

  function menuItemByText(label) {
    var c = visibleAll('[role="menuitemcheckbox"], [role="menuitem"]').filter(function (e) {
      return e.textContent.indexOf(label) !== -1;
    });
    return c.length ? c[0] : null;
  }

  /* ---------------- 구글 폼 조작 ---------------- */

  function countTypeLists() { return all('[role="listbox"][aria-label="' + L.typeList + '"]').length; }

  async function chooseType(kind) {
    if (kind === 'single') return; // 새 질문의 기본값이 객관식
    var list = await waitFor(function () { return byLabel(L.typeList, '[role="listbox"]'); }, L.typeList);
    press(list);
    var opt = await waitFor(function () { return optionByText(L.types[kind]); }, L.types[kind]);
    await sleep(300);
    press(opt);
    await sleep(400);
    closeMenu(); // 코드로 고른 목록은 저절로 닫히지 않아 뒤의 클릭을 가린다
    await sleep(300);
  }

  // 열려 있는 목록을 Escape로 닫는다.
  function closeMenu() {
    var targets = [document.activeElement || document.body].concat(visibleAll('[role="listbox"]'));
    targets.forEach(function (tgt) {
      ['keydown', 'keyup'].forEach(function (t) {
        tgt.dispatchEvent(new KeyboardEvent(t, { key: 'Escape', code: 'Escape', keyCode: 27, which: 27, bubbles: true, cancelable: true }));
      });
    });
  }

  async function setRequired(want) {
    var cb = await waitFor(function () { return byLabel(L.required, '[role="checkbox"]'); }, L.required);
    if ((cb.getAttribute('aria-checked') === 'true') !== want) {
      cb.click();
      await sleep(250);
    }
  }

  async function limitSelections(max) {
    var more = await waitFor(function () { return byLabel(L.more); }, L.more);
    press(more);
    var item = await waitFor(function () { return menuItemByText(L.validation); }, L.validation);
    await sleep(400); // 메뉴가 다 펼쳐진 뒤에 눌러야 한다
    press(item);
    var kind = await waitFor(function () { return byLabel(L.validationKind, '[role="listbox"]'); }, L.validationKind);
    await sleep(500);

    // 각 단계를 확인하면서 진행하고, 안 먹었으면 다시 한다.
    function kindIsAtMost() {
      var k = byLabel(L.validationKind, '[role="listbox"]');
      var sel = k && k.querySelector('[role="option"][aria-selected="true"]');
      return !!sel && sel.textContent.trim() === L.atMost;
    }
    for (var a = 0; a < 3 && !kindIsAtMost(); a++) {
      kind = byLabel(L.validationKind, '[role="listbox"]');
      press(kind);
      var opt = await waitFor(function () { return optionByText(L.atMost); }, L.atMost);
      await sleep(400);
      press(opt);
      await sleep(500);
      closeMenu();
      await sleep(400);
    }
    if (!kindIsAtMost()) throw new Error('"최대 선택 개수"를 고르지 못했어요.');

    var msg = '최대 ' + max + '개까지 선택할 수 있어요.';
    for (var b = 0; b < 3; b++) {
      var num = await waitFor(function () { return byLabel(L.number); }, L.number);
      setText(num, String(max));
      var err = await waitFor(function () { return byLabel(L.errorText); }, L.errorText);
      setText(err, msg);
      await sleep(500);
      if (byLabel(L.number).value === String(max) && byLabel(L.errorText).value === msg) return;
    }
    throw new Error('선택 개수 제한(' + max + ')을 저장하지 못했어요.');
  }

  // 질문 카드의 제목 칸 = '질문 유형' 목록에서 위로 올라가며 처음 만나는, 텍스트 칸을 품은 조상 안의 텍스트 칸.
  // (문서 순서로 "바로 앞 텍스트 칸"을 고르면 다른 카드의 칸을 잡을 수 있어서 카드 단위로 찾는다.)
  function cardTitleBox(listbox) {
    var n = listbox;
    while (n && n !== document.body) {
      var t = n.querySelector('[role="textbox"]');
      if (t) return t;
      n = n.parentElement;
    }
    return null;
  }

  // 새로 만든 빈 폼에는 비어 있는 기본 질문 1개가 들어 있다. 그 질문의 제목 칸을 돌려준다(없으면 null).
  function findBlankDefault() {
    var lists = all('[role="listbox"][aria-label="' + L.typeList + '"]');
    if (lists.length !== 1) return null;
    var inputs = visibleAll('input[aria-label="' + L.optionValue + '"]');
    if (inputs.length !== 1 || ['', '옵션 1'].indexOf(inputs[0].value) === -1) return null;
    var title = cardTitleBox(lists[0]);
    if (!title || ['', '제목 없는 질문'].indexOf(title.textContent.trim()) === -1) return null;
    return title;
  }

  async function addQuestion(q, opts, reuseTitleEl) {
    var titleEl;
    if (reuseTitleEl) {
      titleEl = reuseTitleEl;
    } else {
      var before = countTypeLists();
      var add = await waitFor(function () { return byLabel(L.addQuestion); }, L.addQuestion);
      press(add);
      await waitFor(function () { return countTypeLists() > before; }, '새 질문 카드');
      await sleep(900); // 카드가 다 만들어지기 전에 쓰면 구글 폼이 제목을 덮어쓴다

      // 코드로 보낸 클릭은 입력 위치를 옮기지 않으므로, 새 카드의 제목 칸을 직접 찾는다.
      var lists = all('[role="listbox"][aria-label="' + L.typeList + '"]');
      titleEl = cardTitleBox(lists[lists.length - 1]);
      if (!titleEl) throw new Error('새 질문의 제목 칸을 찾지 못했어요.');
    }
    // 쓴 뒤 잠시 기다렸다가 남아 있는지 확인하고, 사라졌으면 한 번 더 쓴다.
    for (var tries = 0; tries < 3; tries++) {
      setText(titleEl, q.title);
      await sleep(500);
      if (titleEl.isConnected && titleEl.textContent.trim() === q.title) break;
      if (!titleEl.isConnected) {
        var ls2 = all('[role="listbox"][aria-label="' + L.typeList + '"]');
        titleEl = cardTitleBox(ls2[ls2.length - 1]);
      }
    }
    if (!titleEl || titleEl.textContent.trim() !== q.title) throw new Error('질문 제목이 입력되지 않았어요: ' + q.title);

    await chooseType(q.kind);

    if (q.kind !== 'text') {
      var first = await waitFor(function () { return byLabel(L.optionValue); }, L.optionValue);
      if (q.options.length > 1) pasteLines(first, q.options);
      else if (q.options.length === 1) setText(first, q.options[0]);
      await sleep(500);

      if (q.options.length) {
        var vals = visibleAll('[aria-label="' + L.optionValue + '"]').map(function (e) { return e.value; });
        var tail = vals.slice(vals.length - q.options.length);
        if (tail.join('\n') !== q.options.join('\n')) {
          throw new Error('보기가 제대로 입력되지 않았어요: ' + q.title);
        }
      }
      if (q.other) {
        var other = await waitFor(function () { return byLabel(L.addOther); }, L.addOther);
        press(other);
        await sleep(300);
      }
      if (q.max) await limitSelections(q.max);
    }

    var isChoice = q.kind !== 'text';
    await setRequired(isChoice ? !!opts.requireChoice : !!opts.requireText);
  }

  async function addSection(title) {
    if (document.activeElement && document.activeElement !== document.body) document.activeElement.blur();
    var add = await waitFor(function () { return byLabel(L.addSection); }, L.addSection);
    press(add);
    await sleep(700);
    var field = await waitFor(function () {
      var c = visibleAll('[role="textbox"]').filter(function (e) { return e.textContent.trim() === L.defaultSection; });
      return c.length ? c[c.length - 1] : null;
    }, '새 섹션 제목 칸');
    setText(field, title);
    await sleep(300);
  }

  async function setHeader(data) {
    var boxes = visibleAll('[role="textbox"]').filter(function (e) {
      return e.getAttribute('aria-label') !== L.docTitle && e.tagName !== 'INPUT';
    });
    if (data.title && boxes[0]) setText(boxes[0], data.title);
    if (data.description && boxes[1]) setText(boxes[1], data.description);
    var docTitle = visibleAll('input[aria-label="' + L.docTitle + '"]')[0];
    if (docTitle && data.title) {
      setText(docTitle, data.title);
      docTitle.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true }));
      docTitle.blur();
    }
  }

  async function run(data, opts, log) {
    if (running) throw new Error('이미 입력 중이에요.');
    running = true;
    stopFlag = false;
    try {
      var done = 0;
      var hadBlank = !!findBlankDefault(); // 빈 기본 질문이 있으면 첫 문항으로 재사용
      if (opts.header) { log('제목·설명 입력 중…'); await setHeader(data); await sleep(800); }
      // 제목을 바꾸면 구글 폼이 카드를 다시 그리므로, 미리 잡아 둔 칸은 쓸 수 없다. 다시 찾는다.
      var blankTitle = hadBlank ? findBlankDefault() : null;
      for (var si = 0; si < data.sections.length; si++) {
        var s = data.sections[si];
        if (si > 0) { log('섹션 추가: ' + s.title); await addSection(s.title); }
        for (var qi = 0; qi < s.questions.length; qi++) {
          var q = s.questions[qi];
          log('(' + (done + 1) + '/' + data.questionCount + ') ' + q.title.slice(0, 28));
          await addQuestion(q, opts, done === 0 ? blankTitle : null);
          done++;
        }
      }
      log('끝! ' + done + '개 문항을 입력했어요. 아래로 스크롤해서 확인해 보세요.');
      return done;
    } finally {
      running = false;
    }
  }

  /* ---------------- 화면 패널 ---------------- */

  function buildPanel() {
    var host = document.createElement('div');
    host.id = 'jeju-form-filler-host';
    host.style.cssText = 'position:fixed;right:16px;bottom:16px;z-index:2147483647;';
    var root = host.attachShadow({ mode: 'open' });
    // 구글 폼은 Trusted Types 정책으로 innerHTML 대입을 막는다. 그래서 화면은 DOM API로만 만든다.
    function h(tag, attrs, kids) {
      var el = document.createElement(tag);
      Object.keys(attrs || {}).forEach(function (k) {
        if (k === 'text') el.textContent = attrs[k];
        else if (attrs[k] === true) el.setAttribute(k, '');
        else el.setAttribute(k, attrs[k]);
      });
      (kids || []).forEach(function (c) { el.appendChild(c); });
      return el;
    }
    var css =
      ':host{all:initial}' +
      '.card{width:300px;font:14px/1.5 "Malgun Gothic","Apple SD Gothic Neo",sans-serif;color:#2a2d30;background:#fffdf8;' +
      'border:2px solid #f28a1d;border-radius:14px;box-shadow:0 6px 24px rgba(0,0,0,.2);overflow:hidden}' +
      '.head{display:flex;align-items:center;justify-content:space-between;padding:10px 14px;background:#f28a1d;color:#2a2d30;font-weight:800;cursor:pointer}' +
      '.body{padding:12px 14px;display:none}.open .body{display:block}' +
      'input[type=file]{width:100%;margin:4px 0 8px}' +
      'label.ck{display:block;margin:4px 0}' +
      'button{font:inherit;font-weight:700;padding:9px 12px;border-radius:10px;border:0;cursor:pointer;margin:8px 6px 0 0}' +
      '#go{background:#0f5560;color:#fff}#go:disabled{background:#b9c4c6;cursor:not-allowed}' +
      '#stop{background:#fff;color:#0f5560;border:1px solid #c9bd9f}' +
      '.sum{margin:6px 0;color:#5f656b;font-size:13px;white-space:pre-wrap}' +
      '.log{margin-top:8px;padding:8px;background:#f4efe0;border-radius:8px;font-size:13px;min-height:20px;white-space:pre-wrap;max-height:120px;overflow:auto}' +
      '.warn{color:#b85c00;font-size:12px;margin-top:6px}';

    root.appendChild(h('style', { text: css }));
    root.appendChild(h('div', { 'class': 'card', id: 'card' }, [
      h('div', { 'class': 'head', id: 'head' }, [
        h('span', { text: '📄 설문지 자동 입력 v' + VERSION }),
        h('span', { id: 'arrow', text: '▲' })
      ]),
      h('div', { 'class': 'body' }, [
        h('button', { id: 'tpl', text: '엑셀 양식 받기' }),
        h('input', { type: 'file', id: 'file', accept: '.xlsx,.md,.markdown,.txt' }),
        h('div', { 'class': 'sum', id: 'sum', text: '작성한 엑셀(.xlsx) 또는 설문지 .md 파일을 선택해 주세요.' }),
        h('label', { 'class': 'ck' }, [h('input', { type: 'checkbox', id: 'header', checked: true }), document.createTextNode(' 폼 제목·설명도 입력')]),
        h('label', { 'class': 'ck' }, [h('input', { type: 'checkbox', id: 'reqChoice', checked: true }), document.createTextNode(' 객관식 문항을 필수로 설정')]),
        h('label', { 'class': 'ck' }, [h('input', { type: 'checkbox', id: 'reqText' }), document.createTextNode(' 주관식 문항도 필수로 설정')]),
        h('div', { 'class': 'warn', text: '현재 폼의 맨 끝에 문항이 추가돼요. 기존 문항은 지우지 않아요. 입력하는 동안 화면을 클릭하거나 입력하지 마세요.' }),
        h('button', { id: 'go', disabled: true, text: '폼에 입력하기' }),
        h('button', { id: 'stop', style: 'display:none', text: '중지' }),
        h('div', { 'class': 'log', id: 'log' })
      ])
    ]));

    var $ = function (id) { return root.getElementById(id); };
    var parsed = null;

    function setOpen(open) {
      $('card').classList.toggle('open', open);
      $('arrow').textContent = open ? '▼' : '▲';
    }
    setOpen(true);
    $('head').onclick = function () { setOpen(!$('card').classList.contains('open')); };

    function log(msg) { $('log').textContent = msg; }

    $('tpl').onclick = function () {
      try { window.downloadSurveyTemplate(); log('「설문지_양식.xlsx」를 내려받았어요. 다운로드 폴더를 확인해 주세요.'); }
      catch (e) { log('⚠ 양식을 만들지 못했어요: ' + e.message); }
    };

    function readFile(f, asBuffer) {
      return new Promise(function (resolve, reject) {
        var reader = new FileReader();
        reader.onload = function () { resolve(reader.result); };
        reader.onerror = function () { reject(new Error('파일을 열지 못했어요.')); };
        if (asBuffer) reader.readAsArrayBuffer(f); else reader.readAsText(f, 'UTF-8');
      });
    }

    $('file').onchange = async function () {
      var f = $('file').files[0];
      parsed = null;
      $('go').disabled = true;
      if (!f) return;
      try {
        if (/\.xlsx$/i.test(f.name)) {
          parsed = window.parseSurveyRows(await window.readXlsx(await readFile(f, true)));
        } else if (/\.xls$/i.test(f.name)) {
          throw new Error('.xls 는 읽을 수 없어요. 엑셀에서 "다른 이름으로 저장 → Excel 통합 문서(.xlsx)"로 저장해 주세요.');
        } else {
          parsed = window.parseSurveyMd(String(await readFile(f, false)));
        }
      } catch (e) {
        parsed = null;
        $('sum').textContent = '파일을 읽지 못했어요: ' + e.message;
        return;
      }
      if (!parsed.questionCount) {
        $('sum').textContent = '문항을 찾지 못했어요. 엑셀은 "설문지_양식.xlsx" 형식인지 확인해 주세요.' +
          (parsed.warnings.length ? '\n' + parsed.warnings.join('\n') : '');
        parsed = null;
        return;
      }
      var kinds = { single: 0, multi: 0, text: 0 };
      parsed.sections.forEach(function (s) { s.questions.forEach(function (q) { kinds[q.kind]++; }); });
      $('sum').textContent = '「' + (parsed.title || f.name) + '」 문항 ' + parsed.questionCount + '개 (하나 선택 ' + kinds.single +
        ' · 여러 개 선택 ' + kinds.multi + ' · 주관식 ' + kinds.text + '), 섹션 ' + parsed.sections.length + '개' +
        (parsed.warnings.length ? '\n⚠ ' + parsed.warnings.join('\n⚠ ') : '');
      $('go').disabled = false;
      log('');
    };

    $('go').onclick = async function () {
      if (!parsed) return;
      var ok = window.confirm('현재 열려 있는 폼의 맨 끝에 문항 ' + parsed.questionCount + '개를 추가합니다.\n기존 문항은 지우지 않습니다. 계속할까요?');
      if (!ok) return;
      $('go').disabled = true;
      $('stop').style.display = '';
      try {
        await run(parsed, {
          header: $('header').checked,
          requireChoice: $('reqChoice').checked,
          requireText: $('reqText').checked
        }, log);
      } catch (e) {
        log('⚠ 중단됨: ' + e.message);
      } finally {
        $('stop').style.display = 'none';
        $('go').disabled = false;
      }
    };
    $('stop').onclick = function () { stopFlag = true; };

    document.body.appendChild(host);
  }

  window.__jejuFormFiller = { run: run, press: press, setText: setText };

  if (document.body) buildPanel();
  else document.addEventListener('DOMContentLoaded', buildPanel);
})();
