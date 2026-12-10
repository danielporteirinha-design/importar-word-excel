/* core.js - leitura de relatorios Word (.doc/.docx) e preenchimento da planilha (.xlsx/.xlsm).
   Tudo roda no navegador; nenhum arquivo e enviado a servidor. Depende de JSZip (lib/jszip.min.js). */
(function (global) {
  'use strict';

  /* ---------------- Leitor minimo de arquivos OLE/CFB (.doc) ---------------- */
  function readCFB(buf) {
    const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
    const sig = [0xD0, 0xCF, 0x11, 0xE0];
    for (let i = 0; i < 4; i++) if (buf[i] !== sig[i]) throw new Error('Nao e um arquivo .doc valido.');
    const ssz = 1 << dv.getUint16(30, true), msz = 1 << dv.getUint16(32, true);
    const dirStart = dv.getUint32(48, true), cutoff = dv.getUint32(56, true);
    const miniFatStart = dv.getUint32(60, true);
    let difatSec = dv.getUint32(68, true);
    const off = id => (id + 1) * ssz;

    const fatSecs = [];
    for (let i = 0; i < 109; i++) { const s = dv.getUint32(76 + i * 4, true); if (s < 0xFFFFFFFA) fatSecs.push(s); }
    while (difatSec < 0xFFFFFFFA) {
      const o = off(difatSec);
      for (let i = 0; i < ssz / 4 - 1; i++) { const s = dv.getUint32(o + i * 4, true); if (s < 0xFFFFFFFA) fatSecs.push(s); }
      difatSec = dv.getUint32(o + ssz - 4, true);
    }
    const fat = [];
    fatSecs.forEach(s => { const o = off(s); for (let i = 0; i < ssz / 4; i++) fat.push(dv.getUint32(o + i * 4, true)); });

    function chain(start) {
      const out = []; let s = start, guard = 0;
      while (s < 0xFFFFFFFA && guard++ < 1e6) { out.push(s); s = fat[s]; }
      return out;
    }
    function readFat(start, size) {
      const secs = chain(start), out = new Uint8Array(secs.length * ssz);
      secs.forEach((s, i) => out.set(buf.subarray(off(s), off(s) + ssz), i * ssz));
      return size == null ? out : out.subarray(0, size);
    }

    const dir = readFat(dirStart);
    const ddv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
    const entries = [];
    for (let i = 0; i + 128 <= dir.length; i += 128) {
      const nl = ddv.getUint16(i + 64, true);
      let name = '';
      for (let k = 0; k < Math.max(0, nl / 2 - 1); k++) name += String.fromCharCode(ddv.getUint16(i + k * 2, true));
      entries.push({ name, type: dir[i + 66], start: ddv.getUint32(i + 116, true), size: ddv.getUint32(i + 120, true) });
    }
    const root = entries[0];
    const mini = root.size ? readFat(root.start, root.size) : new Uint8Array(0);
    const mfatBytes = miniFatStart < 0xFFFFFFFA ? readFat(miniFatStart) : new Uint8Array(0);
    const mdv = new DataView(mfatBytes.buffer, mfatBytes.byteOffset, mfatBytes.byteLength);
    const miniFat = []; for (let i = 0; i + 4 <= mfatBytes.length; i += 4) miniFat.push(mdv.getUint32(i, true));

    function stream(name) {
      const e = entries.find(x => x.type === 2 && x.name === name);
      if (!e) return null;
      if (e.size < cutoff) {
        const out = new Uint8Array(e.size); let s = e.start, p = 0, g = 0;
        while (s < 0xFFFFFFFA && p < e.size && g++ < 1e6) {
          const chunk = mini.subarray(s * msz, s * msz + msz);
          out.set(chunk.subarray(0, Math.min(msz, e.size - p)), p); p += msz; s = miniFat[s];
        }
        return out;
      }
      return readFat(e.start, e.size);
    }
    return { stream };
  }

  /* ---------------- Texto de um .doc (Word 97-2003) ---------------- */
  function docText(buf) {
    const cfb = readCFB(buf);
    const wd = cfb.stream('WordDocument');
    if (!wd) throw new Error('Fluxo WordDocument nao encontrado.');
    const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
    if (dv.getUint16(0, true) !== 0xA5EC) throw new Error('Formato Word nao reconhecido.');
    const tbl = cfb.stream((dv.getUint16(0x0A, true) & 0x0200) ? '1Table' : '0Table');
    if (!tbl) throw new Error('Fluxo Table nao encontrado.');
    const fcClx = dv.getUint32(0x01A2, true), lcbClx = dv.getUint32(0x01A6, true);
    const ccpText = dv.getUint32(64 + 3 * 4, true);
    const tdv = new DataView(tbl.buffer, tbl.byteOffset, tbl.byteLength);
    let p = fcClx; const end = fcClx + lcbClx;
    while (p < end && tbl[p] === 1) p += 3 + tdv.getUint16(p + 1, true);
    if (tbl[p] !== 2) throw new Error('Tabela de pecas (piece table) nao encontrada.');
    const lcb = tdv.getUint32(p + 1, true); p += 5;
    const n = (lcb - 4) / 12;
    const cps = []; for (let i = 0; i <= n; i++) cps.push(tdv.getUint32(p + i * 4, true));
    const pcd = p + (n + 1) * 4;
    const dec1252 = new TextDecoder('windows-1252');
    let text = '';
    for (let i = 0; i < n; i++) {
      let fc = tdv.getUint32(pcd + i * 8 + 2, true);
      const len = cps[i + 1] - cps[i];
      if (fc & 0x40000000) { fc = (fc & 0x3FFFFFFF) >>> 1; text += dec1252.decode(wd.subarray(fc, fc + len)); }
      else { text += new TextDecoder('utf-16le').decode(wd.subarray(fc, fc + len * 2)); }
    }
    return text.slice(0, ccpText);
  }

  function tokensFromText(text) {
    return text.split(/[\x07\r\x0B\x0C\n]+/).map(s => s.trim()).filter(Boolean);
  }

  /* ---------------- Texto de um .docx ---------------- */
  async function docxTokens(buf) {
    const zip = await JSZip.loadAsync(buf);
    const f = zip.file('word/document.xml');
    if (!f) throw new Error('word/document.xml nao encontrado.');
    const xml = new DOMParser().parseFromString(await f.async('string'), 'application/xml');
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const out = [];
    xml.querySelectorAll ? 0 : 0;
    const cells = xml.getElementsByTagNameNS(W, 'tc');
    for (const tc of cells) {
      let t = '';
      for (const n of tc.getElementsByTagNameNS(W, 't')) t += n.textContent;
      t = t.trim(); if (t) out.push(t);
    }
    return out;
  }

  /* ---------------- Interpretacao do relatorio ---------------- */
  const num = s => { const m = String(s).match(/-?\d+(?:[.,]\d+)?/); return m ? parseFloat(m[0].replace(',', '.')) : NaN; };

  function parseReport(tokens) {
    const after = label => {
      const i = tokens.findIndex(t => t.toUpperCase().startsWith(label));
      if (i < 0 || i + 1 >= tokens.length) return null;
      const v = tokens[i + 1];
      return /:\s*$/.test(v) ? null : v;
    };
    const ctNo = after('CT NO'), winding = after('WINDING NO');
    const tc = ctNo && ctNo.match(/TC\s*(\d+)/i);
    const sv = winding && winding.toUpperCase().match(/S\d/g);
    if (!tc) throw new Error('Campo "CT NO." (TC) nao encontrado no relatorio.');
    if (!sv || sv.length < 2) throw new Error('Campo "Winding No" (enrolamento) nao encontrado no relatorio.');
    const k = tokens.findIndex(t => t.toLowerCase() === 'knee');
    if (k < 0) throw new Error('Tabela de excitacao (Knee) nao encontrada.');
    let knee = null; const points = {};
    for (let i = k; i + 2 < tokens.length; i += 3) {
      const id = tokens[i], u = num(tokens[i + 1]), c = num(tokens[i + 2]);
      if (/^knee$/i.test(id)) knee = [u, c];
      else if (/^\d+$/.test(id) && !isNaN(u) && !isNaN(c)) points[parseInt(id, 10)] = [u, c];
      else break;
    }
    if (!knee) throw new Error('Valores do joelho (Knee) nao encontrados.');
    return { tc: tc[1], ctNo, winding: sv[0] + '-' + sv[1], knee, points };
  }

  async function readReport(file) {
    const buf = new Uint8Array(await file.arrayBuffer());
    const isZip = buf[0] === 0x50 && buf[1] === 0x4B;
    const tokens = isZip ? await docxTokens(buf) : tokensFromText(docText(buf));
    return parseReport(tokens);
  }

  /* ---------------- Planilha ---------------- */
  const S_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const colLetter = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const colNum = L => L.split('').reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0);
  const BLOCKS = [2, 8, 16, 22];                       // colunas B, H, P, V
  const OFFSET = { 'S1-S2': 0, 'S1-S3': 2, 'S1-S4': 4 };
  const ROW_HEAD = 11, ROW_WIND = 12, ROW_KNEE = 15, ROW_P1 = 16;

  async function openWorkbook(file) {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const parse = async p => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
    const wbx = await parse('xl/workbook.xml'); if (!wbx) throw new Error('Planilha invalida (workbook.xml).');
    const rels = await parse('xl/_rels/workbook.xml.rels');
    const relMap = {}; for (const r of rels.getElementsByTagName('Relationship')) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    const sst = await parse('xl/sharedStrings.xml'); const strings = [];
    if (sst) for (const si of sst.getElementsByTagNameNS(S_NS, 'si')) { let t = ''; for (const x of si.getElementsByTagNameNS(S_NS, 't')) t += x.textContent; strings.push(t); }
    const sheets = [];
    for (const s of wbx.getElementsByTagNameNS(S_NS, 'sheet')) {
      const rid = s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      let t = relMap[rid]; t = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
      sheets.push({ name: s.getAttribute('name'), path: t });
    }
    return { zip, strings, sheets, docs: {}, parse };
  }

  const cellText = (wb, c) => {
    if (!c) return '';
    const t = c.getAttribute('t');
    if (t === 'inlineStr') return c.textContent;
    const v = c.getElementsByTagNameNS(S_NS, 'v')[0]; if (!v) return '';
    return t === 's' ? (wb.strings[+v.textContent] || '') : v.textContent;
  };
  function findCell(sd, ref) { for (const c of sd.getElementsByTagNameNS(S_NS, 'c')) if (c.getAttribute('r') === ref) return c; return null; }

  function setNumber(sd, col, row, value) {
    const ref = colLetter(col) + row, data = sd.getElementsByTagNameNS(S_NS, 'sheetData')[0];
    let rowEl = null;
    for (const r of data.getElementsByTagNameNS(S_NS, 'row')) {
      const n = +r.getAttribute('r');
      if (n === row) { rowEl = r; break; }
      if (n > row) { rowEl = sd.createElementNS(S_NS, 'row'); rowEl.setAttribute('r', row); data.insertBefore(rowEl, r); break; }
    }
    if (!rowEl) { rowEl = sd.createElementNS(S_NS, 'row'); rowEl.setAttribute('r', row); data.appendChild(rowEl); }
    let cell = null, before = null;
    for (const c of rowEl.getElementsByTagNameNS(S_NS, 'c')) {
      const m = c.getAttribute('r').match(/^([A-Z]+)/), cn = colNum(m[1]);
      if (cn === col) { cell = c; break; }
      if (cn > col) { before = c; break; }
    }
    if (!cell) { cell = sd.createElementNS(S_NS, 'c'); cell.setAttribute('r', ref); rowEl.insertBefore(cell, before); }
    cell.removeAttribute('t');
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    const v = sd.createElementNS(S_NS, 'v'); v.textContent = String(value); cell.appendChild(v);
  }

  async function getSheetDoc(wb, sheet) {
    if (!wb.docs[sheet.path]) wb.docs[sheet.path] = await wb.parse(sheet.path);
    return wb.docs[sheet.path];
  }

  /* Grava um relatorio na planilha; devolve texto de resultado. */
  async function applyReport(wb, rep) {
    if (!(rep.winding in OFFSET)) throw new Error('Enrolamento nao suportado: ' + rep.winding);
    for (const sh of wb.sheets) {
      if (!/SATURA/i.test(sh.name)) continue;
      const sd = await getSheetDoc(wb, sh);
      const head = cellText(wb, findCell(sd, 'B' + ROW_HEAD));
      const names = [...head.matchAll(/TC\s*(\d+)/gi)].map(m => m[1]);
      const idx = names.indexOf(rep.tc);
      if (idx < 0 || idx >= BLOCKS.length) continue;
      const col = BLOCKS[idx] + OFFSET[rep.winding];
      const label = cellText(wb, findCell(sd, colLetter(col) + ROW_WIND)).trim();
      setNumber(sd, col, ROW_KNEE, rep.knee[0]); setNumber(sd, col + 1, ROW_KNEE, rep.knee[1]);
      const ks = Object.keys(rep.points).map(Number).sort((a, b) => a - b);
      for (const k of ks) { setNumber(sd, col, ROW_P1 + k - 1, rep.points[k][0]); setNumber(sd, col + 1, ROW_P1 + k - 1, rep.points[k][1]); }
      const warn = label && label !== rep.winding ? ` (atencao: o cabecalho da coluna diz "${label}")` : '';
      return `TC${rep.tc} ${rep.winding} -> aba "${sh.name}", colunas ${colLetter(col)}/${colLetter(col + 1)}, ${ks.length} pontos + joelho${warn}`;
    }
    throw new Error(`TC${rep.tc} nao encontrado nos cabecalhos das abas de saturacao da planilha.`);
  }

  /* Regra: a planilha baixada sai sempre desprotegida (sem protecao de planilha,
     de estrutura da pasta de trabalho nem "somente leitura recomendado"). */
  const PROT = [
    /<sheetProtection\b[^>]*?(?:\/>|>[\s\S]*?<\/sheetProtection>)/g,
    /<workbookProtection\b[^>]*?(?:\/>|>[\s\S]*?<\/workbookProtection>)/g,
    /<fileSharing\b[^>]*?(?:\/>|>[\s\S]*?<\/fileSharing>)/g,
    /<protectedRanges\b[^>]*?(?:\/>|>[\s\S]*?<\/protectedRanges>)/g
  ];
  function stripProtection(xml) { return PROT.reduce((s, re) => s.replace(re, ''), xml); }
  async function unprotect(zip) {
    const paths = Object.keys(zip.files).filter(p => p === 'xl/workbook.xml' || /^xl\/(worksheets|chartsheets)\/[^/]+\.xml$/.test(p));
    for (const p of paths) {
      const s = await zip.file(p).async('string'), t = stripProtection(s);
      if (t !== s) zip.file(p, t);
    }
  }

  async function saveWorkbook(wb, mime) {
    const ser = new XMLSerializer();
    for (const [p, doc] of Object.entries(wb.docs)) {
      // alguns navegadores ja incluem a declaracao <?xml ...?>; remove todas e escreve uma so
      const body = ser.serializeToString(doc).replace(/^(\s*<\?xml[^>]*\?>\s*)+/, '');
      wb.zip.file(p, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body);
    }
    await unprotect(wb.zip);
    return wb.zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: mime });
  }

  global.ImportCore = { readReport, openWorkbook, applyReport, saveWorkbook, _docText: docText, _tokensFromText: tokensFromText, _parseReport: parseReport, _stripProtection: stripProtection };
})(window);
