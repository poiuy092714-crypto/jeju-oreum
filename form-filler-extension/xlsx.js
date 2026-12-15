/*
 * 엑셀(.xlsx) 읽기 + 설문 양식 만들기. 외부 라이브러리 없이 브라우저 기능만 씁니다.
 *   window.readXlsx(arrayBuffer)  → Promise<[{ name, rows: string[][] }]>
 *   window.buildSurveyTemplate()  → Uint8Array (양식 .xlsx 파일 내용)
 *   window.downloadSurveyTemplate() → 양식을 내려받기
 * .xlsx 는 zip 파일이라, zip 해제는 브라우저의 DecompressionStream 을 사용합니다.
 */
(function (root) {
  var enc = new TextEncoder();
  var dec = new TextDecoder('utf-8');
  var REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  /* ---------------- 읽기 ---------------- */

  function u16(d, o) { return d[o] | (d[o + 1] << 8); }
  function u32(d, o) { return (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0; }

  async function inflateRaw(bytes) {
    var stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  function unzip(buf) {
    var d = new Uint8Array(buf);
    var eocd = -1;
    for (var i = d.length - 22; i >= Math.max(0, d.length - 65557); i--) {
      if (u32(d, i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('엑셀(.xlsx) 파일이 아니에요. 양식을 내려받아 작성한 파일을 올려 주세요.');
    var count = u16(d, eocd + 10);
    var off = u32(d, eocd + 16);
    var files = {};
    for (var k = 0; k < count; k++) {
      if (u32(d, off) !== 0x02014b50) break;
      var method = u16(d, off + 10);
      var csize = u32(d, off + 20);
      var nlen = u16(d, off + 28), elen = u16(d, off + 30), clen = u16(d, off + 32);
      var lho = u32(d, off + 42);
      var name = dec.decode(d.subarray(off + 46, off + 46 + nlen));
      off += 46 + nlen + elen + clen;
      var start = lho + 30 + u16(d, lho + 26) + u16(d, lho + 28);
      files[name] = { method: method, data: d.subarray(start, start + csize) };
    }
    return files;
  }

  async function fileText(files, name) {
    var f = files[name];
    if (!f) return null;
    var bytes = f.method === 0 ? f.data : await inflateRaw(f.data);
    return dec.decode(bytes);
  }

  // 구글 폼 같은 사이트는 Trusted Types 때문에 DOMParser 를 막는다. 그래서 XML 은 직접 읽는다.
  // 노드: { name(접두사 뺀 이름), attrs(접두사 뺀 속성), kids, parent } 또는 { text }
  function decodeEntities(s) {
    return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|lt|gt|amp|quot|apos);/g, function (m, e) {
      if (e === 'lt') return '<';
      if (e === 'gt') return '>';
      if (e === 'amp') return '&';
      if (e === 'quot') return '"';
      if (e === 'apos') return "'";
      var code = e.charAt(1) === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return String.fromCodePoint(code);
    });
  }
  function localName(n) { return n.indexOf(':') === -1 ? n : n.split(':').pop(); }

  function parseXml(xml) {
    var root = { name: '#root', attrs: {}, kids: [], parent: null };
    var cur = root;
    var tok = /<!\[CDATA\[([\s\S]*?)\]\]>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!DOCTYPE[^>]*>|<\/([^\s>]+)\s*>|<([^\s\/>]+)((?:\s+[^\s=\/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
    var m;
    while ((m = tok.exec(xml))) {
      if (m[1] !== undefined) {
        cur.kids.push({ text: m[1] });
      } else if (m[2] !== undefined) {
        if (cur.parent) cur = cur.parent;
      } else if (m[3] !== undefined) {
        var node = { name: localName(m[3]), attrs: {}, kids: [], parent: cur };
        var am, are = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
        while ((am = are.exec(m[4] || ''))) {
          node.attrs[localName(am[1])] = decodeEntities(am[2] !== undefined ? am[2] : am[3]);
        }
        cur.kids.push(node);
        if (!m[5]) cur = node;
      } else if (m[6] !== undefined) {
        cur.kids.push({ text: decodeEntities(m[6]) });
      }
    }
    if (!root.kids.length) throw new Error('엑셀 파일 내용을 읽지 못했어요.');
    return root;
  }
  function els(node, local) {
    var out = [];
    (function walk(n) {
      (n.kids || []).forEach(function (k) {
        if (k.name) { if (k.name === local) out.push(k); walk(k); }
      });
    })(node);
    return out;
  }
  function nodeText(node) {
    return (node.kids || []).map(function (k) { return k.name ? nodeText(k) : k.text; }).join('');
  }
  function textOfT(node) {
    return els(node, 't')
      .filter(function (t) { return t.parent.name !== 'rPh'; })
      .map(nodeText).join('');
  }
  function colIndex(ref) {
    var letters = ref.replace(/[0-9]/g, '');
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }

  async function readXlsx(buf) {
    var files = await unzip(buf);
    var wbText = await fileText(files, 'xl/workbook.xml');
    if (!wbText) throw new Error('엑셀(.xlsx) 파일이 아니에요.');
    var wb = parseXml(wbText);
    var rels = parseXml(await fileText(files, 'xl/_rels/workbook.xml.rels'));
    var target = {};
    els(rels, 'Relationship').forEach(function (r) { target[r.attrs.Id] = r.attrs.Target; });

    var shared = [];
    var ssText = await fileText(files, 'xl/sharedStrings.xml');
    if (ssText) shared = els(parseXml(ssText), 'si').map(textOfT);

    var out = [];
    var sheets = els(wb, 'sheet');
    for (var s = 0; s < sheets.length; s++) {
      var rid = sheets[s].attrs.id;
      var path = target[rid] || '';
      path = path.charAt(0) === '/' ? path.slice(1) : 'xl/' + path;
      var xml = await fileText(files, path);
      var rows = [];
      if (xml) {
        els(parseXml(xml), 'row').forEach(function (row, rowPos) {
          var rIdx = row.attrs.r ? parseInt(row.attrs.r, 10) - 1 : rowPos;
          var cells = rows[rIdx] = rows[rIdx] || [];
          els(row, 'c').forEach(function (c, pos) {
            var ref = c.attrs.r;
            var ci = ref ? colIndex(ref) : pos;
            var t = c.attrs.t;
            var v = els(c, 'v')[0];
            var vt = v ? nodeText(v) : '';
            var val = '';
            if (t === 'inlineStr') val = textOfT(c);
            else if (t === 's') val = v ? (shared[parseInt(vt, 10)] || '') : '';
            else if (t === 'b') val = vt === '1' ? 'TRUE' : 'FALSE';
            else val = vt;
            cells[ci] = String(val).trim();
          });
        });
      }
      for (var r = 0; r < rows.length; r++) {
        rows[r] = rows[r] || [];
        for (var c2 = 0; c2 < rows[r].length; c2++) if (rows[r][c2] == null) rows[r][c2] = '';
      }
      out.push({ name: sheets[s].attrs.name, rows: rows });
    }
    return out;
  }

  /* ---------------- 양식 만들기 ---------------- */

  var crcTable = (function () {
    var t = [];
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(bytes) {
    var c = 0xffffffff;
    for (var i = 0; i < bytes.length; i++) c = crcTable[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }

  // 압축 없이(저장만) 묶는 가장 단순한 zip
  function zipStore(entries) {
    var chunks = [], central = [], offset = 0;
    entries.forEach(function (e) {
      var name = enc.encode(e.name), data = e.data, crc = crc32(data);
      var lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true);
      lh.setUint16(8, 0, true); lh.setUint16(10, 0, true); lh.setUint16(12, 33, true);
      lh.setUint32(14, crc, true); lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true);
      lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
      chunks.push(new Uint8Array(lh.buffer), name, data);

      var ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true);
      ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true); ch.setUint16(12, 0, true); ch.setUint16(14, 33, true);
      ch.setUint32(16, crc, true); ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true);
      ch.setUint16(28, name.length, true); ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), name);
      offset += 30 + name.length + data.length;
    });
    var cdSize = central.reduce(function (n, a) { return n + a.length; }, 0);
    var end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true);
    end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
    var all = chunks.concat(central, [new Uint8Array(end.buffer)]);
    var total = all.reduce(function (n, a) { return n + a.length; }, 0);
    var out = new Uint8Array(total), pos = 0;
    all.forEach(function (a) { out.set(a, pos); pos += a.length; });
    return out;
  }

  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function colName(i) { return String.fromCharCode(65 + i); } // A~Z 만 사용

  function sheetXml(rows, widths, opts) {
    opts = opts || {};
    var x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
    x += '<sheetViews><sheetView workbookViewId="0"' + (opts.first ? ' tabSelected="1"' : '') + '>' +
      (opts.freeze ? '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' : '') +
      '</sheetView></sheetViews>';
    x += '<cols>' + widths.map(function (w, i) {
      return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>';
    }).join('') + '</cols><sheetData>';
    rows.forEach(function (row, ri) {
      x += '<row r="' + (ri + 1) + '">';
      row.forEach(function (val, ci) {
        if (val === '' || val == null) return;
        var style = ri === 0 && opts.header ? 1 : 2;
        x += '<c r="' + colName(ci) + (ri + 1) + '" s="' + style + '" t="inlineStr"><is><t xml:space="preserve">' +
          esc(val) + '</t></is></c>';
      });
      x += '</row>';
    });
    x += '</sheetData>';
    if (opts.validations) x += opts.validations;
    return x + '</worksheet>';
  }

  function dv(sqref, list) {
    return '<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="' + sqref + '">' +
      '<formula1>"' + list + '"</formula1></dataValidation>';
  }

  function buildSurveyTemplate() {
    var head = ['섹션', '질문', '유형', '최대선택수', '기타'];
    for (var i = 1; i <= 10; i++) head.push('보기' + i);

    var main = [
      head,
      ['1부. 기본 정보', 'Q1. 제주에 누구와 함께 오셨나요?', '하나 선택', '', 'O', '혼자', '친구', '연인·부부', '가족'],
      ['', 'Q2. 제주를 몇 번째 방문하셨나요?', '하나 선택', '', '', '처음', '2~3번째', '4번 이상'],
      ['2부. 여행 중 경험', 'Q3. 이동하면서 어려움을 겪은 적이 있다면 선택해 주세요. (최대 2개)', '여러 개 선택', '2', '',
        '대중교통 배차 간격이 길다', '주차 공간을 찾기 어렵다', '이동 시간이 예상과 다르다', '해당 없음'],
      ['3부. 자유 의견', 'Q4. 어렵거나 아쉬웠던 순간을 적어 주세요.', '주관식']
    ];
    var info = [
      ['항목', '내용'],
      ['제목', '제주 여행 경험 설문지'],
      ['설명', '제주 여행 중의 경험을 알아보기 위한 설문입니다. 소요 시간은 약 3분입니다.']
    ];
    var help = [
      ['작성 방법'],
      ['1. "설문지" 시트의 예시 행을 지우고 내 문항으로 바꿔 쓰세요. (한 줄 = 질문 하나)'],
      ['2. 섹션: 새 페이지가 시작되는 줄에만 쓰고, 같은 섹션의 다음 줄은 비워 두세요. 맨 위 줄은 꼭 쓰지 않아도 됩니다.'],
      ['3. 유형: 하나 선택 / 여러 개 선택 / 주관식 중 고르세요. (칸을 누르면 목록이 나옵니다)'],
      ['4. 최대선택수: "여러 개 선택"일 때만 씁니다. 비워 두면 개수 제한이 없습니다.'],
      ['5. 기타: "직접 입력" 보기를 넣으려면 O 를 쓰세요.'],
      ['6. 보기1~보기10: 보기를 한 칸에 하나씩 쓰세요. "주관식"은 비워 두세요.'],
      ['7. "폼정보" 시트에는 구글 폼의 제목과 설명을 쓰세요.'],
      ['8. 파일을 저장한 뒤, 구글 폼 화면의 확장 프로그램 패널에서 이 파일을 올리면 됩니다.']
    ];

    var mainWidths = [20, 52, 14, 12, 8].concat([22, 22, 22, 22, 22, 22, 22, 22, 22, 22]);
    var validations = '<dataValidations count="3">' +
      dv('C2:C300', '하나 선택,여러 개 선택,주관식') +
      dv('E2:E300', 'O') +
      '<dataValidation type="whole" operator="between" allowBlank="1" showErrorMessage="1" sqref="D2:D300">' +
      '<formula1>1</formula1><formula2>10</formula2></dataValidation></dataValidations>';

    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="11"/><name val="맑은 고딕"/></font></fonts>' +
      '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFE3B3"/><bgColor indexed="64"/></patternFill></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

    var ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' + REL_NS + '"';
    var files = [
      ['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        [1, 2, 3].map(function (n) {
          return '<Override PartName="/xl/worksheets/sheet' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
        }).join('') +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
      ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="' + REL_NS + '/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook ' + ns + '><sheets>' +
        '<sheet name="설문지" sheetId="1" r:id="rId1"/><sheet name="폼정보" sheetId="2" r:id="rId2"/><sheet name="작성방법" sheetId="3" r:id="rId3"/>' +
        '</sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        [1, 2, 3].map(function (n) {
          return '<Relationship Id="rId' + n + '" Type="' + REL_NS + '/worksheet" Target="worksheets/sheet' + n + '.xml"/>';
        }).join('') +
        '<Relationship Id="rId4" Type="' + REL_NS + '/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml', styles],
      ['xl/worksheets/sheet1.xml', sheetXml(main, mainWidths, { header: true, freeze: true, first: true, validations: validations })],
      ['xl/worksheets/sheet2.xml', sheetXml(info, [14, 90], { header: true })],
      ['xl/worksheets/sheet3.xml', sheetXml(help, [110], { header: true })]
    ];
    return zipStore(files.map(function (f) { return { name: f[0], data: enc.encode(f[1]) }; }));
  }

  function downloadSurveyTemplate() {
    var blob = new Blob([buildSurveyTemplate()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = '설문지_양식.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  root.readXlsx = readXlsx;
  root.buildSurveyTemplate = buildSurveyTemplate;
  root.downloadSurveyTemplate = downloadSurveyTemplate;
})(typeof window !== 'undefined' ? window : globalThis);
