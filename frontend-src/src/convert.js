import * as XLSX from 'xlsx';

/**
 * Univer IWorkbookData <-> SheetJS(XLSX/CSV/TSV) 양방향 변환기.
 * 외부 백엔드 의존성 없이 브라우저 내에서 .xlsx/.csv/.tsv를 읽고 쓴다.
 */

function sanitizeSheetName(raw, fallback = 'Sheet1') {
  const cleaned = String(raw || '')
    .replace(/[\\/?*[\]:]/g, '_')
    .trim()
    .slice(0, 31)
    .trim();
  return cleaned || fallback;
}

function decodeDelimitedText(bytes) {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch (_) {
    try {
      return new TextDecoder('euc-kr').decode(bytes);
    } catch (_) {
      return new TextDecoder('utf-8').decode(bytes);
    }
  }
}

export function createEmptyWorkbookData(name = '새 시트') {
  return {
    id: `wb_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    name,
    appVersion: '1.6.3',
    locale: 'koKR',
    styles: {},
    sheetOrder: ['sheet_1'],
    sheets: {
      sheet_1: {
        id: 'sheet_1',
        name: 'Sheet1',
        rowCount: 200,
        columnCount: 26,
        cellData: {},
      },
    },
  };
}

export function buildPaperTableWorkbookData(papers, sheetTitle = '서재 논문') {
  const safeTitle = sanitizeSheetName(sheetTitle, '서재 논문');
  const wb = createEmptyWorkbookData(safeTitle);
  const sheet = wb.sheets.sheet_1;
  sheet.name = safeTitle;
  wb.styles = {
    hdr: {
      bl: 1,
      bg: { rgb: '#eef2ff' },
      cl: { rgb: '#1e293b' },
      ht: 1,
      vt: 2,
    },
  };

  const headers = ['ID', '제목', '저자', '연도', '학술지/출처', 'DOI', '비고'];
  sheet.cellData[0] = {};
  headers.forEach((h, c) => {
    sheet.cellData[0][c] = { v: h, t: 1, s: 'hdr' };
  });

  const widths = [70, 340, 200, 72, 200, 210, 240];
  sheet.columnData = {};
  widths.forEach((w, c) => {
    sheet.columnData[c] = { w };
  });

  (papers || []).forEach((p, idx) => {
    const r = idx + 1;
    const hasId = p.id !== undefined && p.id !== null && String(p.id).trim() !== '';
    const numId = hasId ? Number(p.id) : NaN;
    const idCell = Number.isFinite(numId)
      ? { v: numId, t: 2 }
      : { v: hasId ? String(p.id) : '', t: 1 };
    sheet.cellData[r] = {
      0: idCell,
      1: { v: String(p.title || ''), t: 1 },
      2: { v: String(p.authors || ''), t: 1 },
      3: { v: String(p.year || ''), t: 1 },
      4: { v: String(p.venue || ''), t: 1 },
      5: { v: String(p.doi || ''), t: 1 },
      6: { v: String(p.note || ''), t: 1 },
    };
  });

  sheet.rowCount = Math.max(200, (papers ? papers.length : 0) + 50);
  sheet.columnCount = 26;
  return wb;
}

export function binaryToWorkbookData(bytes, ext = 'xlsx', name = '시트') {
  const lower = String(ext || 'xlsx').toLowerCase();
  let workbook;
  if (lower === 'csv' || lower === 'tsv') {
    const text = decodeDelimitedText(bytes);
    workbook = XLSX.read(text, {
      type: 'string',
      FS: lower === 'tsv' ? '\t' : ',',
      raw: false,
    });
  } else {
    workbook = XLSX.read(bytes, { type: 'array', cellFormula: true, cellDates: false });
  }

  const sheetOrder = [];
  const sheets = {};

  (workbook.SheetNames || []).forEach((sheetName, idx) => {
    const ws = workbook.Sheets[sheetName];
    if (!ws) return;
    const sheetId = `sheet_${idx + 1}`;
    sheetOrder.push(sheetId);

    const ref = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    const cellData = {};
    let maxR = ref.e.r;
    let maxC = ref.e.c;

    Object.keys(ws).forEach((addr) => {
      if (addr.startsWith('!')) return;
      const cell = ws[addr];
      if (!cell) return;
      const pos = XLSX.utils.decode_cell(addr);
      if (pos.r > maxR) maxR = pos.r;
      if (pos.c > maxC) maxC = pos.c;
      if (!cellData[pos.r]) cellData[pos.r] = {};

      const uCell = {};
      if (cell.f) {
        uCell.f = cell.f.startsWith('=') ? cell.f : `=${cell.f}`;
      }
      if (cell.t === 'n' && typeof cell.v === 'number' && Number.isFinite(cell.v)) {
        uCell.v = cell.v;
        uCell.t = 2; // NUMBER
      } else if (cell.t === 'b') {
        uCell.v = cell.v ? 1 : 0;
        uCell.t = 3; // BOOLEAN
      } else if (cell.t === 'e') {
        uCell.v = String(cell.w || cell.v || '');
        uCell.t = 1; // ERROR display string
      } else if (cell.v !== undefined && cell.v !== null) {
        uCell.v = String(cell.v);
        uCell.t = 1; // STRING
      }
      if (Object.keys(uCell).length > 0) {
        cellData[pos.r][pos.c] = uCell;
      }
    });

    const mergeData = [];
    if (Array.isArray(ws['!merges'])) {
      ws['!merges'].forEach((m) => {
        mergeData.push({
          startRow: m.s.r,
          endRow: m.e.r,
          startColumn: m.s.c,
          endColumn: m.e.c,
        });
      });
    }

    const columnData = {};
    if (Array.isArray(ws['!cols'])) {
      ws['!cols'].forEach((col, cIdx) => {
        if (!col) return;
        const px = col.wpx || (col.wch ? Math.round(col.wch * 8.2) : null);
        if (px && px > 20) columnData[cIdx] = { w: Math.min(800, px) };
      });
    }

    sheets[sheetId] = {
      id: sheetId,
      name: sanitizeSheetName(sheetName, `Sheet${idx + 1}`),
      rowCount: Math.max(200, maxR + 50),
      columnCount: Math.max(26, maxC + 10),
      cellData,
      mergeData,
      columnData,
    };
  });

  if (sheetOrder.length === 0) {
    return createEmptyWorkbookData(name);
  }

  return {
    id: `wb_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    name,
    appVersion: '1.6.3',
    locale: 'koKR',
    styles: {},
    sheetOrder,
    sheets,
  };
}

function sheetDataToXlsxSheet(sheet) {
  const cellData = (sheet && sheet.cellData) || {};
  const ws = {};
  let maxR = -1;
  let maxC = -1;

  Object.keys(cellData).forEach((rKey) => {
    const r = Number(rKey);
    const rowObj = cellData[rKey];
    if (!Number.isInteger(r) || r < 0 || !rowObj || typeof rowObj !== 'object') return;
    Object.keys(rowObj).forEach((cKey) => {
      const c = Number(cKey);
      const cell = rowObj[cKey];
      if (!Number.isInteger(c) || c < 0 || !cell || typeof cell !== 'object') return;

      const hasFormula = typeof cell.f === 'string' && cell.f.trim() !== '';
      const hasVal = cell.v !== undefined && cell.v !== null && cell.v !== '';
      const richText = cell.p && cell.p.body && typeof cell.p.body.dataStream === 'string'
        ? cell.p.body.dataStream.replace(/\r\n$/, '').replace(/\r$/, '')
        : '';

      if (!hasFormula && !hasVal && !richText) return;

      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;

      const addr = XLSX.utils.encode_cell({ r, c });
      const xCell = {};
      if (hasFormula) {
        xCell.f = cell.f.startsWith('=') ? cell.f.slice(1) : cell.f;
      }
      if (cell.t === 2 && typeof cell.v === 'number' && Number.isFinite(cell.v)) {
        xCell.t = 'n';
        xCell.v = cell.v;
      } else if (cell.t === 3) {
        xCell.t = 'b';
        xCell.v = Boolean(cell.v);
      } else if (hasVal) {
        if (typeof cell.v === 'number' && Number.isFinite(cell.v)) {
          xCell.t = 'n';
          xCell.v = cell.v;
        } else {
          xCell.t = 's';
          xCell.v = String(cell.v);
        }
      } else if (richText) {
        xCell.t = 's';
        xCell.v = richText;
      } else if (hasFormula) {
        xCell.t = 's';
        xCell.v = '';
      } else {
        xCell.t = 's';
        xCell.v = '';
      }
      ws[addr] = xCell;
    });
  });

  if (maxR >= 0 && maxC >= 0) {
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
  } else {
    ws['!ref'] = 'A1:A1';
  }

  if (Array.isArray(sheet.mergeData) && sheet.mergeData.length > 0) {
    ws['!merges'] = sheet.mergeData.map((m) => ({
      s: { r: m.startRow, c: m.startColumn },
      e: { r: m.endRow, c: m.endColumn },
    }));
  }

  if (sheet.columnData && typeof sheet.columnData === 'object') {
    const cols = [];
    Object.keys(sheet.columnData).forEach((cKey) => {
      const idx = Number(cKey);
      const col = sheet.columnData[cKey];
      if (Number.isInteger(idx) && idx >= 0 && col && typeof col.w === 'number') {
        cols[idx] = { wpx: Math.round(col.w) };
      }
    });
    if (cols.length > 0) ws['!cols'] = cols;
  }

  return ws;
}

export function workbookDataToBinary(snapshot, format = 'xlsx', activeSheetId = null) {
  const lower = String(format || 'xlsx').toLowerCase();
  const wb = XLSX.utils.book_new();
  const order = Array.isArray(snapshot.sheetOrder) && snapshot.sheetOrder.length
    ? snapshot.sheetOrder
    : Object.keys(snapshot.sheets || {});

  const usedNames = new Set();
  const sidToName = new Map();
  order.forEach((sid, idx) => {
    const sheet = snapshot.sheets && snapshot.sheets[sid];
    if (!sheet) return;
    const baseName = sanitizeSheetName(sheet.name, `Sheet${idx + 1}`);
    let finalName = baseName;
    let suffix = 2;
    while (usedNames.has(finalName)) {
      finalName = `${baseName.slice(0, 27)}_${suffix++}`;
    }
    usedNames.add(finalName);
    sidToName.set(sid, finalName);
    XLSX.utils.book_append_sheet(wb, sheetDataToXlsxSheet(sheet), finalName);
  });

  if (wb.SheetNames.length === 0) {
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['']]), 'Sheet1');
  }

  if (lower === 'csv' || lower === 'tsv') {
    const targetName = (activeSheetId && sidToName.get(activeSheetId)) || wb.SheetNames[0];
    const targetSheet = wb.Sheets[targetName] || wb.Sheets[wb.SheetNames[0]];
    const text = XLSX.utils.sheet_to_csv(targetSheet, { FS: lower === 'tsv' ? '\t' : ',' });
    return new TextEncoder().encode(text || '\n');
  }

  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Uint8Array(out);
}
