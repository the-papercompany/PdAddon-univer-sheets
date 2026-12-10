import { CommandType, LocaleType, createUniver, defaultTheme, mergeLocales } from '@univerjs/presets';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import UniverPresetSheetsCoreKoKR from '@univerjs/preset-sheets-core/locales/ko-KR';
import '@univerjs/preset-sheets-core/lib/index.css';
import './style.css';
import {
  binaryToWorkbookData,
  buildPaperTableWorkbookData,
  createEmptyWorkbookData,
  workbookDataToBinary,
} from './convert.js';

const ORIGIN = window.location.origin;

function postToHost(payload) {
  try {
    if (window.parent && window.parent !== window) {
      window.parent.postMessage(Object.assign({ source: 'pd-univer-frame' }, payload), ORIGIN);
    }
  } catch (_) {}
}

function getInitialDarkMode() {
  try {
    const u = new URL(window.location.href);
    return u.searchParams.get('theme') === 'dark';
  } catch (_) {
    return false;
  }
}

function bytesToBase64(bytes) {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  }
  return btoa(bin);
}

function base64ToBytes(b64) {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

const { univerAPI } = createUniver({
  locale: LocaleType.KO_KR,
  locales: {
    [LocaleType.KO_KR]: mergeLocales(UniverPresetSheetsCoreKoKR),
  },
  theme: defaultTheme,
  darkMode: getInitialDarkMode(),
  presets: [
    UniverSheetsCorePreset({
      container: 'app',
      ribbonType: 'collapsed',
    }),
  ],
});

let currentUnitId = null;
let commandSub = null;
let revision = 0;
let savedRevision = 0;
let dirty = false;
let suppressMutationUntil = 0;

function emitDirty(nextDirty) {
  if (dirty !== nextDirty) {
    dirty = nextDirty;
    postToHost({ type: 'dirtyChanged', dirty: nextDirty });
  }
}

function loadWorkbookData(data) {
  if (commandSub) {
    try { commandSub.dispose(); } catch (_) {}
    commandSub = null;
  }
  if (currentUnitId) {
    try { univerAPI.disposeUnit(currentUnitId); } catch (_) {}
    currentUnitId = null;
  }

  suppressMutationUntil = Date.now() + 300;
  const wb = univerAPI.createWorkbook(data);
  currentUnitId = wb.getId();
  revision = 0;
  savedRevision = 0;
  emitDirty(false);

  commandSub = wb.onCommandExecuted((cmd) => {
    if (!cmd) return;
    if (Date.now() < suppressMutationUntil) return;
    if (cmd.type === CommandType.MUTATION) {
      revision++;
      emitDirty(revision !== savedRevision);
    }
  });
}

// 초기 빈 워크북 생성
loadWorkbookData(createEmptyWorkbookData('새 시트'));

window.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && !e.altKey && String(e.key || '').toLowerCase() === 's') {
    e.preventDefault();
    e.stopImmediatePropagation();
    postToHost({ type: 'saveShortcut', shiftKey: !!e.shiftKey });
  }
}, true);

window.addEventListener('message', async (event) => {
  if (event.origin !== ORIGIN) return;
  const msg = event.data;
  if (!msg || msg.source !== 'pd-univer-host') return;
  const reqId = msg.reqId || null;

  const reply = (ok, data, error) => {
    if (!reqId) return;
    postToHost({ type: 'response', reqId, ok, data, error });
  };

  try {
    if (msg.type === 'setTheme') {
      univerAPI.toggleDarkMode(msg.theme === 'dark');
      reply(true, { ok: true });
      return;
    }

    if (msg.type === 'newWorkbook') {
      loadWorkbookData(createEmptyWorkbookData(msg.name || '새 시트'));
      reply(true, { ok: true });
      return;
    }

    if (msg.type === 'loadBinary') {
      const bytes = base64ToBytes(msg.base64 || '');
      const wbData = binaryToWorkbookData(bytes, msg.ext || 'xlsx', msg.name || '시트');
      loadWorkbookData(wbData);
      reply(true, { sheetCount: wbData.sheetOrder.length });
      return;
    }

    if (msg.type === 'importPaperRows') {
      const papers = Array.isArray(msg.papers) ? msg.papers : [];
      if (!papers.length) {
        reply(false, null, '불러올 논문 정보가 없습니다.');
        return;
      }
      const wbData = buildPaperTableWorkbookData(papers, msg.sheetTitle || '서재 논문');
      loadWorkbookData(wbData);
      revision = 1;
      savedRevision = 0;
      emitDirty(true);
      reply(true, { count: papers.length });
      return;
    }

    if (msg.type === 'exportBinary') {
      const wb = univerAPI.getActiveWorkbook();
      if (!wb) {
        reply(false, null, '열린 워크북이 없습니다.');
        return;
      }
      if (typeof wb.endEditingAsync === 'function') {
        try { await wb.endEditingAsync(true); } catch (_) {}
      }
      const snapshot = wb.save();
      const activeSheet = typeof wb.getActiveSheet === 'function' ? wb.getActiveSheet() : null;
      const activeSheetId = activeSheet && typeof activeSheet.getSheetId === 'function'
        ? activeSheet.getSheetId()
        : null;
      const format = String(msg.format || 'xlsx').toLowerCase();
      const bytes = workbookDataToBinary(snapshot, format, activeSheetId);
      reply(true, {
        base64: bytesToBase64(bytes),
        rev: revision,
        byteLength: bytes.length,
      });
      return;
    }

    if (msg.type === 'markSaved') {
      savedRevision = typeof msg.rev === 'number' ? msg.rev : revision;
      emitDirty(revision !== savedRevision);
      reply(true, { dirty: revision !== savedRevision });
      return;
    }

    reply(false, null, `알 수 없는 요청: ${msg.type}`);
  } catch (err) {
    reply(false, null, (err && err.message) ? err.message : '요청 처리 중 오류가 발생했습니다.');
  }
});

postToHost({ type: 'ready' });
