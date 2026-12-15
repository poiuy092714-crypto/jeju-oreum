/*
 * 설문지.md 해석기
 *
 * 지원하는 마크다운 형식 (docs/설문지.md 와 같은 형식)
 *   # 제목                      → 폼 제목
 *   (제목 아래 ~ 첫 --- 까지)    → 폼 설명
 *   ## 1부. 기본 정보           → 섹션(페이지). 첫 섹션은 폼 머리말을 쓰므로 페이지 나누기를 만들지 않음
 *   **Q1. 질문 내용**           → 질문 제목
 *   - [ ] 보기                  → 객관식 보기
 *   - [ ] 기타 (직접 입력: ___) → '기타' 직접 입력 보기
 *   > ______                    → 주관식(장문형) 답변 칸
 *
 * 질문 종류 판정
 *   보기가 있고 제목에 "최대 N개" 또는 "모두 선택"이 있으면 체크박스(여러 개 선택),
 *   그렇지 않으면 객관식(하나만 선택). "최대 N개"는 선택 개수 제한(N)으로도 사용.
 *   보기가 없고 > 답변 칸이 있으면 장문형.
 */
(function (root) {
  function parseSurveyMd(src) {
    var lines = String(src).replace(/\r\n?/g, '\n').split('\n');
    var form = { title: '', description: '', sections: [], warnings: [], questionCount: 0 };
    var descLines = [];
    var inPreamble = true;
    var section = null;
    var q = null;

    function newSection(title) {
      section = { title: title, questions: [] };
      form.sections.push(section);
      q = null;
    }

    function newQuestion(title) {
      if (!section) newSection('');
      q = { title: title, options: [], other: false, answerBox: false };
      section.questions.push(q);
    }

    lines.forEach(function (raw) {
      var line = raw.trim();
      var m;

      if (!line) return;

      if ((m = line.match(/^##\s+(.+)$/))) {
        inPreamble = false;
        newSection(m[1].trim());
        return;
      }
      if ((m = line.match(/^#\s+(.+)$/))) {
        if (!form.title) form.title = m[1].trim();
        return;
      }
      if (/^-{3,}$/.test(line)) {
        inPreamble = false;
        return;
      }
      if ((m = line.match(/^\*\*(.+)\*\*$/))) {
        inPreamble = false;
        newQuestion(m[1].trim());
        return;
      }
      if (q && (m = line.match(/^[-*]\s+\[[ xX]?\]\s+(.+)$/))) {
        var opt = m[1].trim();
        if (/^기타(\s|\(|$)/.test(opt)) q.other = true;
        else q.options.push(opt);
        return;
      }
      if (q && /^>/.test(line)) {
        q.answerBox = true;
        return;
      }
      if (inPreamble && !section) descLines.push(line);
    });

    form.description = descLines.join(' ');

    var multiRe = /최대\s*\d+\s*개|모두\s*선택/;
    var maxRe = /최대\s*(\d+)\s*개/;

    form.sections.forEach(function (s) {
      s.questions = s.questions.filter(function (item) {
        var hasChoices = item.options.length > 0 || item.other;
        if (hasChoices) {
          item.kind = multiRe.test(item.title) ? 'multi' : 'single';
          var mm = item.title.match(maxRe);
          item.max = item.kind === 'multi' && mm ? parseInt(mm[1], 10) : 0;
        } else if (item.answerBox) {
          item.kind = 'text';
          item.max = 0;
        } else {
          form.warnings.push('보기도 답변 칸도 없어 건너뜀: ' + item.title);
          return false;
        }
        form.questionCount++;
        return true;
      });
    });

    form.sections = form.sections.filter(function (s) { return s.questions.length > 0; });
    return form;
  }

  /*
   * 엑셀 양식 해석기. sheets = [{ name, rows: string[][] }]
   *   "설문지" 시트: 머리글 행(섹션·질문·유형·최대선택수·기타·보기1…) 아래에 한 줄에 질문 하나
   *   "폼정보" 시트: 항목이 "제목" / "설명" 인 줄의 내용
   */
  function parseSurveyRows(sheets) {
    var form = { title: '', description: '', sections: [], warnings: [], questionCount: 0 };

    var infoSheet = sheets.filter(function (s) { return s.name === '폼정보'; })[0];
    if (infoSheet) {
      infoSheet.rows.forEach(function (r) {
        if (!r) return;
        if (r[0] === '제목') form.title = r[1] || '';
        if (r[0] === '설명') form.description = r[1] || '';
      });
    }

    function headerRow(rows) {
      for (var i = 0; i < rows.length; i++) {
        if (rows[i] && rows[i].indexOf('질문') !== -1) return i;
      }
      return -1;
    }
    var main = sheets.filter(function (s) { return s.name === '설문지'; })[0] ||
      sheets.filter(function (s) { return headerRow(s.rows) !== -1; })[0];
    if (!main) { form.warnings.push('"설문지" 시트를 찾지 못했어요.'); return form; }

    var hi = headerRow(main.rows);
    if (hi === -1) { form.warnings.push('머리글 행(섹션·질문·유형 …)을 찾지 못했어요.'); return form; }
    var head = main.rows[hi];
    var col = { section: -1, title: -1, kind: -1, max: -1, other: -1, opts: [] };
    head.forEach(function (h, i) {
      h = String(h || '').replace(/\s+/g, '');
      if (h === '섹션') col.section = i;
      else if (h === '질문') col.title = i;
      else if (h === '유형') col.kind = i;
      else if (/^최대/.test(h)) col.max = i;
      else if (h === '기타') col.other = i;
      else if (/^보기/.test(h)) col.opts.push(i);
    });

    var section = null;
    function get(r, i) { return i >= 0 && r[i] != null ? String(r[i]).trim() : ''; }

    for (var ri = hi + 1; ri < main.rows.length; ri++) {
      var r = main.rows[ri];
      if (!r) continue;
      var title = get(r, col.title);
      var secName = get(r, col.section);
      if (!title) {
        if (secName) { /* 질문 없이 섹션 이름만 있는 줄은 무시 */ }
        continue;
      }
      if (secName && (!section || section.title !== secName)) {
        section = { title: secName, questions: [] };
        form.sections.push(section);
      }
      if (!section) {
        section = { title: '', questions: [] };
        form.sections.push(section);
      }

      var options = col.opts.map(function (i) { return get(r, i); }).filter(Boolean);
      var otherCell = get(r, col.other).toLowerCase();
      var other = !!otherCell && ['x', '아니오', 'n', 'no', 'false', '0'].indexOf(otherCell) === -1;
      var kindText = get(r, col.kind);
      var kind;
      if (/주관|장문|서술/.test(kindText)) kind = 'text';
      else if (/여러|복수|체크/.test(kindText)) kind = 'multi';
      else if (/하나|객관|단일|선택/.test(kindText)) kind = 'single';
      else kind = options.length || other ? 'single' : 'text';

      if (kind !== 'text' && !options.length && !other) {
        form.warnings.push('보기가 없어 건너뜀: ' + title);
        continue;
      }
      var max = 0;
      if (kind === 'multi') {
        var n = parseInt(get(r, col.max), 10);
        if (n > 0) max = n;
        if (max && max > options.length + (other ? 1 : 0)) {
          form.warnings.push('최대선택수가 보기 수보다 커요: ' + title);
        }
      }
      section.questions.push({
        title: title, options: kind === 'text' ? [] : options, other: kind === 'text' ? false : other,
        answerBox: kind === 'text', kind: kind, max: max
      });
      form.questionCount++;
    }
    form.sections = form.sections.filter(function (s) { return s.questions.length > 0; });
    return form;
  }

  root.parseSurveyMd = parseSurveyMd;
  root.parseSurveyRows = parseSurveyRows;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { parseSurveyMd: parseSurveyMd, parseSurveyRows: parseSurveyRows };
  }
})(typeof window !== 'undefined' ? window : globalThis);
