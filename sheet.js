// อ่านชุดคำถามจากไฟล์ที่ทำนอกระบบ: Excel (.xlsx), CSV (จาก Excel หรือ Google Sheets) และ JSON
// และเขียนชุดคำถามกลับเป็น CSV ในรูปแบบเดียวกับแบบฟอร์ม (quiz-template.xlsx) เพื่อนำกลับไปแก้แล้วนำเข้าใหม่ได้
// ไม่ใช้ไลบรารีภายนอก: .xlsx คือ zip ของ XML จึงแกะด้วย DecompressionStream ของเบราว์เซอร์
(() => {
  const TIMES = [5, 10, 20, 30, 45, 60, 90, 120];
  const LET = ['A', 'B', 'C', 'D'];

  /* ---------- .xlsx ---------- */
  async function unzip(buf) {
    const v = new DataView(buf), u8 = new Uint8Array(buf), files = {};
    let eocd = -1;
    for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 65557); i--) if (v.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error('ไฟล์ Excel เสียหรือไม่ใช่ .xlsx');
    let p = v.getUint32(eocd + 16, true);
    const n = v.getUint16(eocd + 10, true), dec = new TextDecoder();
    for (let k = 0; k < n; k++) {
      const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true);
      const nl = v.getUint16(p + 28, true), xl = v.getUint16(p + 30, true), cl = v.getUint16(p + 32, true);
      const off = v.getUint32(p + 42, true), name = dec.decode(u8.subarray(p + 46, p + 46 + nl));
      files[name] = { method, size, off };
      p += 46 + nl + xl + cl;
    }
    const read = async name => {
      const f = files[name]; if (!f) return null;
      const start = f.off + 30 + v.getUint16(f.off + 26, true) + v.getUint16(f.off + 28, true);
      const raw = u8.subarray(start, start + f.size);
      if (f.method === 0) return dec.decode(raw);
      if (f.method !== 8) throw new Error('ไฟล์ Excel ใช้การบีบอัดที่ไม่รองรับ');
      const s = new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return new Response(s).text();
    };
    return read;
  }
  const xml = s => new DOMParser().parseFromString(s, 'application/xml');
  const tags = (el, name) => [...el.getElementsByTagNameNS('*', name)];
  const colIdx = ref => { let n = 0; for (const ch of ref.replace(/\d+/g, '')) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };

  async function readXlsx(buf) {
    const read = await unzip(buf);
    const ss = await read('xl/sharedStrings.xml');
    const strings = ss ? tags(xml(ss), 'si').map(si => tags(si, 't').map(t => t.textContent).join('')) : [];
    const wb = xml(await read('xl/workbook.xml') || '<x/>');
    const rels = xml(await read('xl/_rels/workbook.xml.rels') || '<x/>');
    const target = Object.fromEntries(tags(rels, 'Relationship').map(r => [r.getAttribute('Id'), r.getAttribute('Target')]));
    const sheets = [];
    for (const s of tags(wb, 'sheet')) {
      const rid = s.getAttribute('r:id') || [...s.attributes].find(a => a.localName === 'id')?.value;
      let t = target[rid]; if (!t) continue;
      t = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
      const doc = await read(t); if (!doc) continue;
      const rows = [];
      for (const r of tags(xml(doc), 'row')) {
        const ri = Number(r.getAttribute('r')) - 1, row = [];
        for (const c of tags(r, 'c')) {
          const type = c.getAttribute('t'), vEl = tags(c, 'v')[0];
          let val = '';
          if (type === 's') val = strings[Number(vEl?.textContent)] ?? '';
          else if (type === 'inlineStr') val = tags(c, 't').map(x => x.textContent).join('');
          else if (type === 'b') val = vEl?.textContent === '1' ? 'TRUE' : 'FALSE';
          else val = vEl?.textContent ?? '';
          row[colIdx(c.getAttribute('r') || LET[row.length])] = val;
        }
        rows[ri] = Array.from(row, x => x ?? '');
      }
      sheets.push({ name: s.getAttribute('name'), rows: Array.from(rows, (x, i) => ({ n: i + 1, cells: x || [] })) });
    }
    return sheets;
  }

  /* ---------- .csv ---------- */
  function decode(buf) {
    const u8 = new Uint8Array(buf);
    try { return new TextDecoder('utf-8', { fatal: true }).decode(u8).replace(/^\uFEFF/, ''); }
    catch { return new TextDecoder('windows-874').decode(u8); } // Excel บน Windows ภาษาไทยที่บันทึกเป็น "CSV" ธรรมดา
  }
  function readCsv(text) {
    const first = text.split(/\r?\n/, 1)[0];
    const sep = [',', ';', '\t'].map(c => [c, first.split(c).length]).sort((a, b) => b[1] - a[1])[0][0];
    const rows = []; let row = [], cell = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) {
        if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
        else if (ch === '"') q = false;
        else cell += ch;
      } else if (ch === '"' && cell === '') q = true;
      else if (ch === sep) { row.push(cell); cell = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); rows.push(row); row = []; cell = '';
      } else cell += ch;
    }
    if (cell || row.length) { row.push(cell); rows.push(row); }
    return [{ name: 'CSV', rows: rows.map((cells, i) => ({ n: i + 1, cells })) }];
  }

  /* ---------- rows -> quiz ---------- */
  const clean = s => String(s ?? '').replace(/\s+/g, ' ').trim();
  const RX = {
    text: /^(คำถาม|โจทย์|question)/i,
    opt: /^(?:ตัวเลือก|ตัวเลือกที่|ช้อยส์|choice|option|answer)?\s*([a-dก-ง1-4])\s*(\(.*\))?$/i,
    correct: /(คำตอบที่ถูก|เฉลย|ข้อที่ถูก|correct)/i,
    time: /(เวลา|วินาที|time|sec)/i
  };
  const letter = s => { const c = s.toUpperCase(); return 'ABCD'.indexOf(c) >= 0 ? 'ABCD'.indexOf(c) : 'กขคง'.indexOf(c) >= 0 ? 'กขคง'.indexOf(c) : '1234'.indexOf(c); };

  function headerOf(cells) {
    const h = { text: -1, opts: [-1, -1, -1, -1], correct: -1, time: -1 };
    cells.forEach((c, i) => {
      const t = clean(c);
      if (!t) return;
      if (RX.correct.test(t)) { if (h.correct < 0) h.correct = i; }
      else if (RX.time.test(t)) { if (h.time < 0) h.time = i; }
      else if (RX.text.test(t)) { if (h.text < 0) h.text = i; }
      else { const m = t.match(RX.opt); if (m) { const k = letter(m[1]); if (k >= 0 && h.opts[k] < 0) h.opts[k] = i; } }
    });
    return h.text >= 0 && h.opts.filter(x => x >= 0).length >= 2 && h.correct >= 0 ? h : null;
  }

  function toQuiz(sheets, fallbackTitle) {
    for (const sh of sheets) {
      const hi = sh.rows.findIndex(r => headerOf(r.cells));
      if (hi < 0) continue;
      const h = headerOf(sh.rows[hi].cells), warn = [];
      let title = '';
      for (const r of sh.rows.slice(0, hi)) {
        const i = r.cells.findIndex(c => /ชื่อชุด|ชื่อแบบทดสอบ|title/i.test(clean(c)));
        if (i >= 0) { title = clean(r.cells.slice(i + 1).find(c => clean(c))); break; }
      }
      const questions = [];
      for (const r of sh.rows.slice(hi + 1)) {
        const g = i => (i >= 0 ? clean(r.cells[i]) : '');
        const text = g(h.text), options = h.opts.map(g);
        if (!text && options.every(o => !o)) continue; // แถวว่าง หรือมีแค่เลขข้อ
        const at = `แถว ${r.n} (ข้อ ${questions.length + 1})`;
        if (!text) warn.push(`${at}: ไม่มีคำถาม`);
        if (options.filter(Boolean).length < 2) warn.push(`${at}: ต้องมีตัวเลือกอย่างน้อย 2 ตัว`);
        let correct = -1;
        const a = g(h.correct);
        if (!a) warn.push(`${at}: ไม่ได้ระบุคำตอบที่ถูก จึงตั้งเป็น A ไว้ก่อน`);
        else {
          correct = a.length === 1 ? letter(a) : -1;
          if (correct < 0) correct = options.findIndex(o => o && o === a);
          if (correct < 0) warn.push(`${at}: คำตอบที่ถูก "${a}" ไม่ใช่ A–D จึงตั้งเป็น A ไว้ก่อน`);
          else if (!options[correct]) warn.push(`${at}: คำตอบที่ถูกคือ ${LET[correct]} แต่ช่อง ${LET[correct]} ว่าง`);
        }
        let time = 20;
        const tv = g(h.time).replace(/[^\d.]/g, '');
        if (tv) {
          const n = Number(tv);
          time = TIMES.reduce((b, x) => (Math.abs(x - n) <= Math.abs(b - n) ? x : b), TIMES[0]); // a tie rounds up: more time, not less
          if (time !== n) warn.push(`${at}: เวลา ${tv} วินาทีไม่มีให้เลือก จึงใช้ ${time} วินาที`);
        }
        questions.push({ text, options, correct: Math.max(0, correct), time });
      }
      if (!questions.length) throw new Error(`พบหัวตารางในชีต "${sh.name}" แต่ยังไม่มีคำถามสักข้อ`);
      return { quiz: { title: (title || fallbackTitle || 'ชุดคำถาม').slice(0, 80), questions }, warn };
    }
    throw new Error('ไม่พบหัวตาราง ต้องมีคอลัมน์ "คำถาม", "ตัวเลือก A", "ตัวเลือก B" และ "คำตอบที่ถูก" ดาวน์โหลดแบบฟอร์มจากการ์ดนี้แล้วกรอกตามนั้น');
  }

  // ไฟล์ใดก็ได้ที่ผู้จัดเลือก -> { quiz, warn } ; JSON ส่งกลับตามเดิมให้ normalizeQuiz ใน app.js
  async function read(file) {
    const name = file.name || '', base = name.replace(/\.[^.]+$/, '');
    const buf = await file.arrayBuffer();
    const head = new Uint8Array(buf.slice(0, 4));
    if (head[0] === 0x50 && head[1] === 0x4b) return toQuiz(await readXlsx(buf), base);
    if (/\.xls$/i.test(name) || (head[0] === 0xd0 && head[1] === 0xcf)) throw new Error('ไฟล์ .xls แบบเก่ายังไม่รองรับ ใน Excel ให้กด File > Save As แล้วเลือก Excel Workbook (.xlsx)');
    const text = decode(buf);
    if (/^\s*[{[]/.test(text)) return { json: JSON.parse(text), warn: [] };
    try { return toQuiz(readCsv(text), base); }
    catch (e) {
      // Excel's plain "CSV" on a non-Thai Windows writes every Thai letter as "?": the text is already gone
      if (/\?{4,}/.test(text)) throw new Error('ภาษาไทยในไฟล์ CSV นี้หายไปเป็น "????" ตั้งแต่ตอนบันทึก ใน Excel ให้กด Save As แล้วเลือก "CSV UTF-8" หรือ "Excel Workbook (.xlsx)" แล้วนำเข้าใหม่');
      throw e;
    }
  }

  // ชุดคำถาม -> CSV (UTF-8 มี BOM ให้ Excel เปิดภาษาไทยได้) ในรูปแบบเดียวกับแบบฟอร์ม
  function toCsv(quiz) {
    const q = s => /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    const rows = [['ชื่อชุดคำถาม', quiz.title || ''], [],
      ['ข้อ', 'คำถาม', 'ตัวเลือก A', 'ตัวเลือก B', 'ตัวเลือก C', 'ตัวเลือก D', 'คำตอบที่ถูก', 'เวลา (วินาที)'],
      ...quiz.questions.map((x, i) => [String(i + 1), x.text, ...x.options, LET[x.correct], String(x.time)])];
    return '\uFEFF' + rows.map(r => r.map(c => q(String(c ?? ''))).join(',')).join('\r\n') + '\r\n';
  }

  window.Sheet = { read, toCsv, readCsv, toQuiz };
})();
