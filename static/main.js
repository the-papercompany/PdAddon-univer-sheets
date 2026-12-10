/**
 * 스프레드시트 (Univer) — 로컬 번들 Univer v1.6.3 + SheetJS
 *
 * - 상단 네이티브 툴바: 저장/다른 이름으로 | XLSX/CSV | 새 시트/소속 논문/목록
 * - 중앙 캔버스: same-origin iframe으로 Univer 임베드, postMessage 브리지, 드롭존
 * - 우측 인스펙터: [서재 시트] .xlsx/.csv/.tsv 목록·로컬 열기 / [논문 표] 서재 논문 메타데이터 시트 생성
 */
Paperdana.addons.define('univer_sheets', (api) => {
  'use strict';

  const ADDON_ID = 'univer_sheets';
  const ADDON_VERSION = '0.1.0';
  const DEFAULT_APP_TITLE = '스프레드시트';
  const PREFS_STORAGE_KEY = 'pd_addon_univer_sheets_prefs_v1';
  const SUPPORTED_EXTS = ['xlsx', 'csv', 'tsv'];
  const MAX_LOCAL_FILE_BYTES = 50 * 1024 * 1024;
  const IS_MAC = typeof navigator !== 'undefined' && /Mac|iPhone|iPad|iPod/i.test(navigator.platform || navigator.userAgent || '');
  const MOD_KEY = IS_MAC ? 'Cmd' : 'Ctrl';

  const esc = api.esc;

  function resolveVersionQuery() {
    try {
      const scripts = document.querySelectorAll(`script[src*="/static/addons/${ADDON_ID}/main.js"]`);
      const last = scripts.length ? scripts[scripts.length - 1] : null;
      if (last && last.src) {
        const u = new URL(last.src, window.location.origin);
        const v = u.searchParams.get('v');
        if (v) return `?v=${encodeURIComponent(v)}`;
      }
    } catch (_) {}
    return `?v=${encodeURIComponent(ADDON_VERSION)}`;
  }

  const VER_QUERY = resolveVersionQuery();
  const SHEET_BASE_URL = `${window.location.origin}/api/x/${ADDON_ID}/canvas/index.html${VER_QUERY}`;

  let frameEl = null;
  let frameReady = false;
  let frameReadyPromise = null;
  let resolveFrameReady = null;
  let msgListenerBound = false;
  let keyListenerBound = false;
  let themeObserver = null;
  let unregisterViewer = null;

  let inspHost = null;
  let inspPanel = null;
  let prefsLoaded = false;
  let reqSeq = 0;
  let targetSearchTimer = 0;
  let sheetLoadSeq = 0;
  let sheetEpoch = 0;
  let saveTargetReqSeq = 0;
  let stageDragDepth = 0;
  const pendingRpc = new Map();

  const prefs = {
    open_linked_sheets: true,
    auto_close_inspector: false,
  };

  const st = {
    pageCtx: null,
    pageActive: false,
    stageEl: null,
    frameHostEl: null,
    sheets: [],
    loadingSheets: false,
    filterQuery: '',
    filterExt: 'all',
    sortBy: 'updated',
    selectedPaperIds: new Set(),
    // 현재 열린 시트
    sourceKind: 'new',          // 'new' | 'local' | 'paper' | 'collection'
    attId: null,
    paperId: null,
    collectionId: null,
    activeSheetKey: '',
    sheetName: '새 시트.xlsx',
    sheetExt: 'xlsx',
    sheetUpdatedAt: '',
    sheetOwnerTitle: '',
    dirty: false,
    saving: false,
    loadingSheet: false,
    frameError: '',
    // 사본 저장 모달
    saveModalOpen: false,
    saveTargetsLoading: false,
    saveTargets: { papers: [], collections: [] },
    saveTargetQuery: '',
    saveTargetKind: 'collection',
    saveTargetId: null,
    saveFileName: '',
    unsubSel: null,
  };

  function resetSheetState() {
    sheetEpoch++;
    sheetLoadSeq++;
    st.sourceKind = 'new';
    st.attId = null;
    st.paperId = null;
    st.collectionId = null;
    st.activeSheetKey = '';
    st.sheetName = '새 시트.xlsx';
    st.sheetExt = 'xlsx';
    st.sheetUpdatedAt = '';
    st.sheetOwnerTitle = '';
    st.dirty = false;
    st.saving = false;
    st.loadingSheet = false;
    st.frameError = '';
  }

  function pageAlive() {
    return !!(
      st.stageEl &&
      st.stageEl.isConnected &&
      st.frameHostEl &&
      st.frameHostEl.isConnected &&
      st.pageCtx &&
      typeof st.pageCtx.isAlive === 'function' &&
      st.pageCtx.isAlive()
    );
  }

  function inspectorAlive() {
    return !!(inspHost && inspHost.isConnected && api.inspector && api.inspector.isOpen && api.inspector.isOpen());
  }

  function canWriteLibrary() {
    try {
      if (api.canWrite && typeof api.canWrite === 'function') return !!api.canWrite();
    } catch (_) {}
    return true;
  }

  function loadPrefs() {
    if (prefsLoaded) return;
    prefsLoaded = true;
    try {
      const raw = localStorage.getItem(PREFS_STORAGE_KEY);
      if (!raw) return;
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') {
        if (typeof parsed.open_linked_sheets === 'boolean') prefs.open_linked_sheets = parsed.open_linked_sheets;
        if (typeof parsed.auto_close_inspector === 'boolean') prefs.auto_close_inspector = parsed.auto_close_inspector;
      }
    } catch (_) {}
  }

  function writeLocalPrefs() {
    try {
      localStorage.setItem(PREFS_STORAGE_KEY, JSON.stringify(prefs));
      return true;
    } catch (_) {
      return false;
    }
  }

  function extractExt(filename, fallback = 'xlsx') {
    const raw = String(filename || '').trim();
    const dot = raw.lastIndexOf('.');
    if (dot > 0) {
      const ext = raw.slice(dot + 1).toLowerCase();
      if (SUPPORTED_EXTS.includes(ext)) return ext;
    }
    return SUPPORTED_EXTS.includes(fallback) ? fallback : 'xlsx';
  }

  function ensureSheetExt(name, fallbackExt = 'xlsx') {
    const raw = String(name || '새 시트').trim() || '새 시트';
    const dot = raw.lastIndexOf('.');
    if (dot > 0) {
      const tail = raw.slice(dot + 1).toLowerCase();
      if (SUPPORTED_EXTS.includes(tail)) return raw;
      const stem = raw.slice(0, dot) || '새 시트';
      return `${stem}.${fallbackExt}`;
    }
    return `${raw}.${fallbackExt}`;
  }

  function sanitizeSheetLabel(raw, fallback = '서재 논문') {
    const cleaned = String(raw || '')
      .replace(/[\\/:*?\x22<>|\x00-\x1f]+/g, '_')
      .replace(/\.(xlsx|csv|tsv)$/i, '')
      .trim()
      .slice(0, 60)
      .trim();
    return cleaned || fallback;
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

  function formatBytes(bytes) {
    const n = Number(bytes || 0);
    if (!Number.isFinite(n) || n <= 0) return '';
    if (n < 1024) return `${n} B`;
    if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
    return `${(n / (1024 * 1024)).toFixed(1)} MB`;
  }

  function formatShortDate(raw) {
    const s = String(raw || '').trim();
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
    if (!m) return '';
    const thisYear = String(new Date().getFullYear());
    return m[1] === thisYear ? `${m[2]}-${m[3]}` : `${m[1]}-${m[2]}-${m[3]}`;
  }

  function syncAttachmentOpener() {
    if (typeof unregisterViewer === 'function') {
      try { unregisterViewer(); } catch (_) {}
      unregisterViewer = null;
    }
    if (!prefs.open_linked_sheets) return;
    if (!api.attachments || typeof api.attachments.registerViewer !== 'function') return;

    unregisterViewer = api.attachments.registerViewer(
      SUPPORTED_EXTS,
      (info) => {
        if (!info || !info.id) return;
        const name = info.name || info.filename || 'sheet.xlsx';
        openSheetItem({
          kind: info.kind === 'collection' ? 'collection' : 'paper',
          id: Number(info.id),
          paper_id: info.paperId ? Number(info.paperId) : null,
          collection_id: info.collectionId ? Number(info.collectionId) : null,
          name,
          ext: extractExt(name, 'xlsx'),
          owner_title: info.ownerTitle || '',
          updated_at: '',
        });
      },
      { label: DEFAULT_APP_TITLE },
    );
  }

  function detectPaperdanaTheme() {
    const root = document.documentElement;
    const attr = (root.getAttribute('data-theme') || '').toLowerCase();
    if (attr === 'dark' || root.classList.contains('dark')) return 'dark';
    if (attr === 'light') return 'light';
    return window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
  }

  function bindMessageListener() {
    if (msgListenerBound) return;
    msgListenerBound = true;
    window.addEventListener('message', onFrameMessage);
  }

  function removeMessageListener() {
    if (!msgListenerBound) return;
    msgListenerBound = false;
    window.removeEventListener('message', onFrameMessage);
  }

  function onFrameMessage(event) {
    if (event.origin !== window.location.origin) return;
    if (!frameEl || event.source !== frameEl.contentWindow) return;
    const msg = event.data;
    if (!msg || msg.source !== 'pd-univer-frame') return;

    if (msg.type === 'ready') {
      frameReady = true;
      st.frameError = '';
      if (resolveFrameReady) {
        const fn = resolveFrameReady;
        resolveFrameReady = null;
        fn(true);
      }
      syncPageState();
      renderOverlayState();
      renderToolbar();
      return;
    }

    if (msg.type === 'dirtyChanged') {
      st.dirty = !!msg.dirty;
      syncPageState();
      renderToolbar();
      return;
    }

    if (msg.type === 'saveShortcut') {
      if (!st.pageActive) return;
      if (st.saveModalOpen) {
        if (!st.saving && st.saveTargetId) saveAsNewSheet();
        return;
      }
      if (msg.shiftKey) openSaveAsModal();
      else saveOverwriteSheet();
      return;
    }

    if (msg.type === 'response' && msg.reqId && pendingRpc.has(msg.reqId)) {
      const entry = pendingRpc.get(msg.reqId);
      pendingRpc.delete(msg.reqId);
      clearTimeout(entry.timer);
      if (msg.ok) entry.resolve(msg.data);
      else entry.reject(new Error(msg.error || '요청 처리에 실패했습니다.'));
    }
  }

  function sendFrameRpc(type, payload = {}, timeoutMs = 20000) {
    if (!frameEl || !frameEl.contentWindow) {
      return Promise.reject(new Error('스프레드시트가 준비되지 않았습니다.'));
    }
    const reqId = `u_${++reqSeq}`;
    return new Promise((resolve, reject) => {
      const timer = window.setTimeout(() => {
        pendingRpc.delete(reqId);
        reject(new Error('스프레드시트 응답 시간이 초과되었습니다.'));
      }, timeoutMs);
      pendingRpc.set(reqId, { resolve, reject, timer });
      frameEl.contentWindow.postMessage(
        Object.assign({ source: 'pd-univer-host', reqId, type }, payload),
        window.location.origin,
      );
    });
  }

  function syncThemeToFrame() {
    if (!frameReady || !frameEl || !frameEl.contentWindow) return;
    sendFrameRpc('setTheme', { theme: detectPaperdanaTheme() }, 5000).catch(() => {});
  }

  function bindThemeObserver() {
    if (themeObserver) return;
    themeObserver = new MutationObserver(() => syncThemeToFrame());
    themeObserver.observe(document.documentElement, {
      attributes: true,
      attributeFilter: ['data-theme', 'class'],
    });
  }

  function disconnectThemeObserver() {
    if (themeObserver) {
      themeObserver.disconnect();
      themeObserver = null;
    }
  }

  async function ensurePageOpen() {
    if (!api.page || typeof api.page.open !== 'function') return pageAlive();
    if (!st.pageActive || !pageAlive()) {
      await api.page.open({});
    }
    if (pageAlive()) return true;
    for (let i = 0; i < 30; i++) {
      if (pageAlive()) return true;
      await new Promise((r) => setTimeout(r, 20));
    }
    return pageAlive();
  }

  function mountFrame() {
    if (frameReady && frameEl && frameEl.isConnected) return Promise.resolve(true);
    if (frameReadyPromise) return frameReadyPromise;
    if (!st.frameHostEl || !st.frameHostEl.isConnected) {
      return Promise.reject(new Error('스프레드시트 영역이 준비되지 않았습니다.'));
    }

    frameReady = false;
    st.frameError = '';
    bindMessageListener();
    st.frameHostEl.innerHTML = '';

    const iframe = document.createElement('iframe');
    const sep = SHEET_BASE_URL.includes('?') ? '&' : '?';
    iframe.src = `${SHEET_BASE_URL}${sep}theme=${encodeURIComponent(detectPaperdanaTheme())}`;
    iframe.setAttribute('aria-label', DEFAULT_APP_TITLE);
    st.frameHostEl.appendChild(iframe);
    frameEl = iframe;

    frameReadyPromise = new Promise((resolve, reject) => {
      const timer = window.setTimeout(() => {
        if (!frameReady) {
          st.frameError = '스프레드시트 초기화 시간이 초과되었습니다.';
          renderOverlayState();
          reject(new Error(st.frameError));
        }
      }, 25000);
      resolveFrameReady = (val) => {
        clearTimeout(timer);
        resolve(val);
      };
    }).finally(() => {
      frameReadyPromise = null;
    });

    renderOverlayState();
    return frameReadyPromise;
  }

  function destroyFrame() {
    frameReady = false;
    frameReadyPromise = null;
    resolveFrameReady = null;
    pendingRpc.forEach((entry) => {
      clearTimeout(entry.timer);
      entry.reject(new Error('스프레드시트가 닫혔습니다.'));
    });
    pendingRpc.clear();
    if (frameEl) {
      try { frameEl.remove(); } catch (_) {}
      frameEl = null;
    }
  }

  function syncPageState() {
    if (!st.pageCtx) return;
    const isLibrary = (st.sourceKind === 'paper' || st.sourceKind === 'collection') && !!st.attId;
    const meta = isLibrary
      ? (st.sheetOwnerTitle || (st.sourceKind === 'collection' ? '컬렉션' : '논문'))
      : (st.sourceKind === 'local' ? '로컬 파일' : '새 시트');
    try {
      if (typeof st.pageCtx.setTitle === 'function') {
        st.pageCtx.setTitle(st.sheetName || DEFAULT_APP_TITLE, meta);
      }
      if (typeof st.pageCtx.setDirty === 'function') {
        st.pageCtx.setDirty(st.dirty, st.dirty ? `"${st.sheetName}"에 저장하지 않은 변경 내용이 있습니다.` : '');
      }
      if (typeof st.pageCtx.setBusy === 'function') {
        st.pageCtx.setBusy(st.saving || st.loadingSheet || !frameReady);
      }
    } catch (_) {}
  }

  async function confirmDiscardIfDirty() {
    if (!st.dirty) return true;
    const body = `"${st.sheetName}"에 저장하지 않은 변경 내용이 있습니다. 계속할까요?`;
    if (typeof api.confirm === 'function') {
      return !!(await api.confirm({
        title: '변경 내용 버리기',
        body,
        confirmText: '계속',
        danger: true,
      }));
    }
    return window.confirm(body);
  }

  async function saveOverwriteSheet() {
    if (st.saving) return;
    if (!canWriteLibrary()) {
      api.toast('읽기 전용 서재입니다. 내려받기를 이용해 주세요.', 'error');
      return;
    }
    if ((st.sourceKind !== 'paper' && st.sourceKind !== 'collection') || !st.attId) {
      openSaveAsModal();
      return;
    }
    const epoch = sheetEpoch;
    const targetKind = st.sourceKind;
    const targetAttId = st.attId;
    const targetName = st.sheetName;
    const targetExt = extractExt(st.sheetName, st.sheetExt);
    const expectedUpdatedAt = st.sheetUpdatedAt;

    st.saving = true;
    syncPageState();
    renderToolbar();
    try {
      await mountFrame();
      if (epoch !== sheetEpoch) return;
      const exported = await sendFrameRpc('exportBinary', { format: targetExt });
      if (epoch !== sheetEpoch) return;
      const bytes = base64ToBytes(exported.base64);
      const params = new URLSearchParams({ name: targetName });
      if (expectedUpdatedAt) params.set('expected_updated_at', expectedUpdatedAt);
      const url = `/api/x/${ADDON_ID}/sheets/${encodeURIComponent(targetKind)}/${encodeURIComponent(targetAttId)}?${params.toString()}`;
      const res = await api.fetch(url, {
        method: 'PUT',
        headers: { 'Content-Type': 'application/octet-stream' },
        body: bytes,
      });
      if (epoch !== sheetEpoch) return;
      if (res.status === 409) {
        const err = await res.json().catch(() => ({}));
        api.toast(err.detail || '외부에서 파일이 변경되었습니다. 사본으로 저장해 주세요.', 'error');
        openSaveAsModal();
        return;
      }
      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(err.detail || `저장 실패 (HTTP ${res.status})`);
      }
      const saved = await res.json();
      if (epoch !== sheetEpoch) return;
      st.sheetName = saved.name || st.sheetName;
      st.sheetExt = saved.ext || targetExt;
      st.sheetUpdatedAt = saved.updated_at || st.sheetUpdatedAt;
      const markRes = await sendFrameRpc('markSaved', { rev: exported.rev }).catch(() => ({ dirty: false }));
      if (epoch !== sheetEpoch) return;
      st.dirty = !!(markRes && markRes.dirty);
      api.toast(`저장됨: ${st.sheetName}`, 'success');
      fetchSheets();
    } catch (err) {
      if (epoch === sheetEpoch) {
        api.toast((err && err.message) || '저장 중 오류가 발생했습니다.', 'error');
      }
    } finally {
      st.saving = false;
      if (epoch === sheetEpoch) {
        syncPageState();
        renderToolbar();
      }
    }
  }

  async function saveAsNewSheet() {
    if (st.saving) return;
    if (!canWriteLibrary()) {
      api.toast('읽기 전용 서재입니다. 내려받기를 이용해 주세요.', 'error');
      return;
    }
    const kind = st.saveTargetKind === 'paper' ? 'paper' : 'collection';
    const ownerId = Number(st.saveTargetId);
    if (!Number.isFinite(ownerId) || ownerId <= 0) {
      api.toast('저장할 논문 또는 컬렉션을 선택해 주세요.', 'error');
      return;
    }
    const finalName = ensureSheetExt(st.saveFileName || '새 시트.xlsx', 'xlsx');
    const finalExt = extractExt(finalName, 'xlsx');
    const epoch = sheetEpoch;

    st.saving = true;
    syncPageState();
    updateSaveModalConfirmState();
    renderToolbar();
    try {
      await mountFrame();
      if (epoch !== sheetEpoch) return;
      const exported = await sendFrameRpc('exportBinary', { format: finalExt });
      if (epoch !== sheetEpoch) return;
      const bytes = base64ToBytes(exported.base64);
      const url = `/api/x/${ADDON_ID}/sheets/${encodeURIComponent(kind)}/${encodeURIComponent(ownerId)}?name=${encodeURIComponent(finalName)}`;
      const res = await api.fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/octet-stream' },
        body: bytes,
      });
      if (epoch !== sheetEpoch) return;
      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(err.detail || `사본 저장 실패 (HTTP ${res.status})`);
      }
      const saved = await res.json();
      if (epoch !== sheetEpoch) return;
      st.sourceKind = kind;
      st.attId = Number(saved.id);
      st.paperId = saved.paper_id || null;
      st.collectionId = saved.collection_id || null;
      st.activeSheetKey = `${kind}:${saved.id}`;
      st.sheetName = saved.name || finalName;
      st.sheetExt = saved.ext || finalExt;
      st.sheetUpdatedAt = saved.updated_at || '';
      st.sheetOwnerTitle = saved.owner_title || '';
      closeSaveAsModal();
      const markRes = await sendFrameRpc('markSaved', { rev: exported.rev }).catch(() => ({ dirty: false }));
      if (epoch !== sheetEpoch) return;
      st.dirty = !!(markRes && markRes.dirty);
      api.toast(`사본 저장됨: ${st.sheetName}`, 'success');
      fetchSheets();
    } catch (err) {
      if (epoch === sheetEpoch) {
        api.toast((err && err.message) || '사본 저장 중 오류가 발생했습니다.', 'error');
      }
    } finally {
      st.saving = false;
      if (epoch === sheetEpoch) {
        syncPageState();
        updateSaveModalConfirmState();
        renderToolbar();
        renderInspectorList();
      }
    }
  }

  function triggerDownloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  async function downloadSheetAs(format) {
    if (st.saving) return;
    const epoch = sheetEpoch;
    st.saving = true;
    renderToolbar();
    try {
      await mountFrame();
      if (epoch !== sheetEpoch) return;
      const exported = await sendFrameRpc('exportBinary', { format });
      if (epoch !== sheetEpoch) return;
      const bytes = base64ToBytes(exported.base64);
      const stem = (st.sheetName || '새 시트').replace(/\.(xlsx|csv|tsv)$/i, '');
      const mime = format === 'csv'
        ? 'text/csv; charset=utf-8'
        : (format === 'tsv'
          ? 'text/tab-separated-values; charset=utf-8'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      const outName = `${stem}.${format}`;
      triggerDownloadBlob(new Blob([bytes], { type: mime }), outName);
      api.toast(`내려받기 완료: ${outName}`, 'success');
    } catch (err) {
      if (epoch === sheetEpoch) {
        api.toast((err && err.message) || '내려받기 중 오류가 발생했습니다.', 'error');
      }
    } finally {
      st.saving = false;
      if (epoch === sheetEpoch) {
        renderToolbar();
      }
    }
  }

  async function createNewSheet() {
    if (st.saving) {
      api.toast('저장 중에는 시트를 전환할 수 없습니다.', 'info');
      return;
    }
    if (!(await confirmDiscardIfDirty())) return;
    if (!(await ensurePageOpen())) {
      api.toast('스프레드시트 화면을 열지 못했습니다.', 'error');
      return;
    }
    const seq = ++sheetLoadSeq;
    const epoch = ++sheetEpoch;
    st.loadingSheet = true;
    syncPageState();
    renderOverlayState();
    try {
      await mountFrame();
      if (seq !== sheetLoadSeq || epoch !== sheetEpoch) return;
      await sendFrameRpc('newWorkbook', { name: '새 시트' });
      if (seq !== sheetLoadSeq || epoch !== sheetEpoch) return;
      st.sourceKind = 'new';
      st.attId = null;
      st.paperId = null;
      st.collectionId = null;
      st.activeSheetKey = '';
      st.sheetName = '새 시트.xlsx';
      st.sheetExt = 'xlsx';
      st.sheetUpdatedAt = '';
      st.sheetOwnerTitle = '';
      st.dirty = false;
      if (prefs.auto_close_inspector && inspectorAlive()) api.inspector.close();
    } catch (err) {
      if (seq === sheetLoadSeq && epoch === sheetEpoch) {
        api.toast((err && err.message) || '새 시트를 만들지 못했습니다.', 'error');
      }
    } finally {
      if (seq === sheetLoadSeq && epoch === sheetEpoch) {
        st.loadingSheet = false;
        syncPageState();
        renderOverlayState();
        renderToolbar();
        renderInspectorList();
      }
    }
  }

  async function openLocalSheetFile(file) {
    if (!file) return;
    if (st.saving) {
      api.toast('저장 중에는 시트를 전환할 수 없습니다.', 'info');
      return;
    }
    const lower = String(file.name || '').toLowerCase();
    const ext = lower.endsWith('.xlsx') ? 'xlsx' : (lower.endsWith('.csv') ? 'csv' : (lower.endsWith('.tsv') ? 'tsv' : ''));
    if (!ext) {
      api.toast('.xlsx, .csv, .tsv 파일만 열 수 있습니다.', 'error');
      return;
    }
    if (Number(file.size || 0) > MAX_LOCAL_FILE_BYTES) {
      api.toast('파일 크기가 50MB를 초과해 열 수 없습니다.', 'error');
      return;
    }
    if (!(await confirmDiscardIfDirty())) return;
    if (!(await ensurePageOpen())) {
      api.toast('스프레드시트 화면을 열지 못했습니다.', 'error');
      return;
    }
    const seq = ++sheetLoadSeq;
    const epoch = ++sheetEpoch;
    st.loadingSheet = true;
    syncPageState();
    renderOverlayState();
    try {
      const buf = await file.arrayBuffer();
      const base64 = bytesToBase64(new Uint8Array(buf));
      await mountFrame();
      if (seq !== sheetLoadSeq || epoch !== sheetEpoch) return;
      await sendFrameRpc('loadBinary', { base64, ext, name: file.name });
      if (seq !== sheetLoadSeq || epoch !== sheetEpoch) return;
      st.sourceKind = 'local';
      st.attId = null;
      st.paperId = null;
      st.collectionId = null;
      st.activeSheetKey = '';
      st.sheetName = file.name;
      st.sheetExt = ext;
      st.sheetUpdatedAt = '';
      st.sheetOwnerTitle = '로컬 파일';
      st.dirty = false;
      if (prefs.auto_close_inspector && inspectorAlive()) api.inspector.close();
    } catch (err) {
      if (seq === sheetLoadSeq && epoch === sheetEpoch) {
        api.toast((err && err.message) || '파일을 열지 못했습니다.', 'error');
      }
    } finally {
      if (seq === sheetLoadSeq && epoch === sheetEpoch) {
        st.loadingSheet = false;
        syncPageState();
        renderOverlayState();
        renderToolbar();
        renderInspectorList();
      }
    }
  }

  async function openSheetItem(item) {
    if (!item || !item.id) return;
    if (st.saving) {
      api.toast('저장 중에는 시트를 전환할 수 없습니다.', 'info');
      return;
    }
    if (!(await confirmDiscardIfDirty())) return;
    if (!(await ensurePageOpen())) {
      api.toast('스프레드시트 화면을 열지 못했습니다.', 'error');
      return;
    }
    const seq = ++sheetLoadSeq;
    const epoch = ++sheetEpoch;
    st.loadingSheet = true;
    syncPageState();
    renderOverlayState();
    try {
      const [_, res] = await Promise.all([
        mountFrame(),
        api.fetch(`/api/x/${ADDON_ID}/sheets/${encodeURIComponent(item.kind)}/${encodeURIComponent(item.id)}/raw`),
      ]);
      if (seq !== sheetLoadSeq || epoch !== sheetEpoch) return;
      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(err.detail || `시트를 불러오지 못했습니다 (HTTP ${res.status}).`);
      }
      const headerUpdatedAt = (res.headers && res.headers.get && res.headers.get('X-Attachment-Updated-At')) || '';
      const buf = await res.arrayBuffer();
      if (seq !== sheetLoadSeq || epoch !== sheetEpoch) return;
      const ext = extractExt(item.name, item.ext || 'xlsx');
      const base64 = bytesToBase64(new Uint8Array(buf));
      await sendFrameRpc('loadBinary', { base64, ext, name: item.name || `sheet.${ext}` });
      if (seq !== sheetLoadSeq || epoch !== sheetEpoch) return;
      st.sourceKind = item.kind === 'collection' ? 'collection' : 'paper';
      st.attId = Number(item.id);
      st.paperId = item.paper_id || null;
      st.collectionId = item.collection_id || null;
      st.activeSheetKey = `${st.sourceKind}:${st.attId}`;
      st.sheetName = item.name || `sheet.${ext}`;
      st.sheetExt = ext;
      st.sheetUpdatedAt = headerUpdatedAt || item.updated_at || '';
      st.sheetOwnerTitle = item.owner_title || '';
      st.dirty = false;
      if (prefs.auto_close_inspector && inspectorAlive()) api.inspector.close();
    } catch (err) {
      if (seq === sheetLoadSeq && epoch === sheetEpoch) {
        api.toast((err && err.message) || '시트를 열지 못했습니다.', 'error');
      }
    } finally {
      if (seq === sheetLoadSeq && epoch === sheetEpoch) {
        st.loadingSheet = false;
        syncPageState();
        renderOverlayState();
        renderToolbar();
        renderInspectorList();
      }
    }
  }

  async function fetchSheets() {
    st.loadingSheets = true;
    renderInspectorList();
    try {
      const res = await api.fetch(`/api/x/${ADDON_ID}/sheets`);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      st.sheets = Array.isArray(data.items) ? data.items : [];
    } catch (_) {
      st.sheets = [];
    } finally {
      st.loadingSheets = false;
      renderInspectorList();
    }
  }

  async function fetchSaveTargets(query = '') {
    const reqId = ++saveTargetReqSeq;
    st.saveTargetsLoading = true;
    renderSaveModalTargets();
    try {
      const q = encodeURIComponent(String(query || '').trim());
      const res = await api.fetch(`/api/x/${ADDON_ID}/targets?q=${q}&limit=60`);
      if (reqId !== saveTargetReqSeq) return;
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      if (reqId !== saveTargetReqSeq) return;
      const papers = Array.isArray(data.papers) ? data.papers : [];
      const collections = Array.isArray(data.collections) ? data.collections : [];
      papers.sort((a, b) => {
        const aCur = st.paperId && Number(a.id) === Number(st.paperId) ? 2 : (st.selectedPaperIds.has(Number(a.id)) ? 1 : 0);
        const bCur = st.paperId && Number(b.id) === Number(st.paperId) ? 2 : (st.selectedPaperIds.has(Number(b.id)) ? 1 : 0);
        return bCur - aCur;
      });
      collections.sort((a, b) => {
        const aCur = st.collectionId && Number(a.id) === Number(st.collectionId) ? 1 : 0;
        const bCur = st.collectionId && Number(b.id) === Number(st.collectionId) ? 1 : 0;
        return bCur - aCur;
      });
      st.saveTargets = {
        papers,
        collections,
        totalPapers: Number.isFinite(Number(data.total_papers)) ? Number(data.total_papers) : papers.length,
        totalCollections: Number.isFinite(Number(data.total_collections)) ? Number(data.total_collections) : collections.length,
      };
      const curList = st.saveTargetKind === 'paper' ? st.saveTargets.papers : st.saveTargets.collections;
      if (!curList.some((x) => Number(x.id) === Number(st.saveTargetId))) {
        if (st.collectionId && st.saveTargets.collections.some((x) => Number(x.id) === Number(st.collectionId))) {
          st.saveTargetKind = 'collection';
          st.saveTargetId = st.collectionId;
        } else if (st.paperId && st.saveTargets.papers.some((x) => Number(x.id) === Number(st.paperId))) {
          st.saveTargetKind = 'paper';
          st.saveTargetId = st.paperId;
        } else {
          const nextList = st.saveTargetKind === 'paper' ? st.saveTargets.papers : st.saveTargets.collections;
          st.saveTargetId = nextList.length ? nextList[0].id : null;
        }
      }
    } catch (_) {
      if (reqId === saveTargetReqSeq) st.saveTargets = { papers: [], collections: [] };
    } finally {
      if (reqId === saveTargetReqSeq) {
        st.saveTargetsLoading = false;
        renderSaveModalTargets();
      }
    }
  }

  function openSaveAsModal() {
    if (!canWriteLibrary()) {
      api.toast('읽기 전용 서재입니다. 내려받기를 이용해 주세요.', 'error');
      return;
    }
    st.saveFileName = ensureSheetExt(st.sheetName || '새 시트', st.sheetExt || 'xlsx');
    st.saveTargetKind = st.sourceKind === 'paper' ? 'paper' : 'collection';
    st.saveTargetId = st.sourceKind === 'paper' ? st.paperId : st.collectionId;
    st.saveTargetQuery = '';
    st.saveModalOpen = true;
    renderSaveModalShell(true);
    fetchSaveTargets('');
  }

  function closeSaveAsModal() {
    if (targetSearchTimer) {
      clearTimeout(targetSearchTimer);
      targetSearchTimer = 0;
    }
    saveTargetReqSeq++;
    st.saveModalOpen = false;
    if (st.stageEl) {
      const host = st.stageEl.querySelector('[data-univ-modal]');
      if (host) {
        host.hidden = true;
        host.innerHTML = '';
      }
    }
  }

  function bindKeyListener() {
    if (keyListenerBound) return;
    keyListenerBound = true;
    window.addEventListener('keydown', onHostKeyDown);
  }

  function removeKeyListener() {
    if (!keyListenerBound) return;
    keyListenerBound = false;
    window.removeEventListener('keydown', onHostKeyDown);
  }

  function onHostKeyDown(e) {
    if (!st.pageActive) return;
    if ((e.ctrlKey || e.metaKey) && !e.altKey && String(e.key || '').toLowerCase() === 's') {
      e.preventDefault();
      if (st.saveModalOpen) {
        if (!st.saving && st.saveTargetId) saveAsNewSheet();
        return;
      }
      if (e.shiftKey) openSaveAsModal();
      else saveOverwriteSheet();
    } else if (e.key === 'Escape' && st.saveModalOpen) {
      e.preventDefault();
      closeSaveAsModal();
    }
  }

  let moreMenuEl = null;
  let moreMenuCleanup = null;

  function closeMoreMenu() {
    if (moreMenuCleanup) {
      try { moreMenuCleanup(); } catch (_) {}
      moreMenuCleanup = null;
    }
    if (moreMenuEl) {
      moreMenuEl.remove();
      moreMenuEl = null;
    }
    const bar = (st.pageCtx && st.pageCtx.toolbarEl) || (st.stageEl && st.stageEl.querySelector('[data-univ-dock]'));
    const btn = bar && bar.querySelector('[data-univ-more]');
    if (btn) {
      btn.classList.remove('is-active');
      btn.setAttribute('aria-expanded', 'false');
    }
  }

  function openMoreMenu(anchorBtn) {
    if (!anchorBtn) return;
    if (moreMenuEl) {
      closeMoreMenu();
      return;
    }
    const rect = anchorBtn.getBoundingClientRect();
    const menu = document.createElement('div');
    menu.className = `addon-${ADDON_ID} ax-univ-more-menu`;
    menu.setAttribute('role', 'menu');
    menu.setAttribute('aria-label', '시트 작업 더보기');
    const expDisabled = (st.saving || !frameReady) ? 'disabled' : '';
    const newDisabled = (st.saving || st.loadingSheet) ? 'disabled' : '';
    menu.innerHTML = `
      <button type="button" class="ax-univ-more-item" role="menuitem" data-univ-xlsx ${expDisabled}>
        ${api.icon('sheet', 14)}
        <span>XLSX 통합 문서 내려받기</span>
      </button>
      <button type="button" class="ax-univ-more-item" role="menuitem" data-univ-csv ${expDisabled}>
        ${api.icon('file-down', 14)}
        <span>CSV 파일 내려받기</span>
      </button>
      <div class="ax-univ-more-sep" role="separator"></div>
      <button type="button" class="ax-univ-more-item" role="menuitem" data-univ-new ${newDisabled}>
        ${api.icon('plus', 14)}
        <span>새 시트</span>
      </button>
    `;
    menu.style.top = `${Math.round(rect.bottom + 6)}px`;
    menu.style.right = `${Math.max(8, Math.round(window.innerWidth - rect.right))}px`;
    document.body.appendChild(menu);
    moreMenuEl = menu;
    anchorBtn.classList.add('is-active');
    anchorBtn.setAttribute('aria-expanded', 'true');

    menu.querySelector('[data-univ-xlsx]')?.addEventListener('click', () => {
      closeMoreMenu();
      downloadSheetAs('xlsx');
    });
    menu.querySelector('[data-univ-csv]')?.addEventListener('click', () => {
      closeMoreMenu();
      downloadSheetAs('csv');
    });
    menu.querySelector('[data-univ-new]')?.addEventListener('click', () => {
      closeMoreMenu();
      createNewSheet();
    });

    const onDown = (ev) => {
      if (menu.contains(ev.target) || anchorBtn.contains(ev.target)) return;
      closeMoreMenu();
    };
    const onKey = (ev) => {
      if (ev.key === 'Escape') {
        ev.stopPropagation();
        closeMoreMenu();
        anchorBtn.focus();
      }
    };
    const onDismiss = () => closeMoreMenu();
    document.addEventListener('pointerdown', onDown, true);
    document.addEventListener('keydown', onKey, true);
    window.addEventListener('blur', onDismiss);
    window.addEventListener('resize', onDismiss);
    moreMenuCleanup = () => {
      document.removeEventListener('pointerdown', onDown, true);
      document.removeEventListener('keydown', onKey, true);
      window.removeEventListener('blur', onDismiss);
      window.removeEventListener('resize', onDismiss);
    };
  }

  function renderToolbar() {
    closeMoreMenu();
    const bar = (st.pageCtx && st.pageCtx.toolbarEl) || (st.stageEl && st.stageEl.querySelector('[data-univ-dock]'));
    if (!bar) return;

    const isLibrary = (st.sourceKind === 'paper' || st.sourceKind === 'collection') && !!st.attId;
    const writable = canWriteLibrary();
    const saveTip = !writable
      ? '쓰기 권한이 없어 서재에 저장할 수 없습니다'
      : (isLibrary ? `저장 (${MOD_KEY}+S)` : `서재에 저장 (${MOD_KEY}+S)`);
    const saveAsTip = !writable
      ? '쓰기 권한이 없어 서재에 저장할 수 없습니다'
      : `다른 이름으로 저장 (${MOD_KEY}+Shift+S)`;

    bar.innerHTML = `
      <div class="addon-${ADDON_ID} ax-univ-toolbar">
        <button type="button" class="ax-univ-dock-btn ax-univ-dock-save ${st.dirty ? 'is-dirty' : ''}" data-univ-save ${st.saving || !frameReady || !writable ? 'disabled' : ''} aria-label="${esc(saveTip)}" data-tooltip="${esc(saveTip)}">
          ${st.dirty ? '<span class="ax-univ-dirty-dot" aria-hidden="true"></span>' : ''}
          ${api.icon('save-pen', 14)}
          <span class="ax-univ-btn-label">${st.saving ? '저장 중…' : (isLibrary ? '저장' : '서재에 저장')}</span>
        </button>
        <button type="button" class="ax-univ-dock-btn" data-univ-save-as ${st.saving || !frameReady || !writable ? 'disabled' : ''} aria-label="${esc(saveAsTip)}" data-tooltip="${esc(saveAsTip)}">
          ${api.icon('file-plus-corner', 14)}
          <span class="ax-univ-btn-label">다른 이름으로</span>
        </button>
        <button type="button" class="ax-univ-dock-btn ax-univ-dock-icon" data-univ-more aria-haspopup="menu" aria-expanded="false" aria-label="내보내기 및 새 시트" data-tooltip="더보기">
          ${api.icon('ellipsis', 15)}
        </button>
        ${st.paperId ? `<button type="button" class="ax-univ-dock-btn" data-univ-open-paper aria-label="소속 논문 열기">${api.icon('external-link', 14)}<span class="ax-univ-btn-label">소속 논문</span></button>` : ''}
      </div>
    `;

    bar.querySelector('[data-univ-save]')?.addEventListener('click', () => saveOverwriteSheet());
    bar.querySelector('[data-univ-save-as]')?.addEventListener('click', () => openSaveAsModal());
    bar.querySelector('[data-univ-more]')?.addEventListener('click', (e) => openMoreMenu(e.currentTarget));
    bar.querySelector('[data-univ-open-paper]')?.addEventListener('click', () => {
      if (st.paperId && api.paper && typeof api.paper.openDetail === 'function') {
        api.paper.openDetail(st.paperId, { newTab: true });
      }
    });
  }

  function renderOverlayState() {
    if (!st.stageEl) return;
    const ov = st.stageEl.querySelector('[data-univ-overlay]');
    if (!ov) return;

    if (st.frameError) {
      ov.hidden = false;
      ov.innerHTML = `
        <div class="ax-univ-status-card">
          <div class="ax-univ-status-title">시트를 열지 못했습니다</div>
          <div class="ax-univ-status-desc">${esc(st.frameError)}</div>
          <button type="button" class="ax-univ-btn ax-univ-btn-primary" data-univ-retry>다시 시도</button>
        </div>
      `;
      ov.querySelector('[data-univ-retry]')?.addEventListener('click', () => {
        destroyFrame();
        mountFrame().catch(() => {});
      });
      return;
    }

    if (!frameReady || st.loadingSheet) {
      ov.hidden = false;
      ov.innerHTML = `
        <div class="ax-univ-status-card">
          <div class="ax-univ-spinner" aria-hidden="true"></div>
          <div class="ax-univ-status-title">${st.loadingSheet ? '여는 중…' : '불러오는 중…'}</div>
        </div>
      `;
      return;
    }

    ov.hidden = true;
    ov.innerHTML = '';
  }

  function updateSaveModalConfirmState() {
    if (!st.stageEl || !st.saveModalOpen) return;
    const confirmBtn = st.stageEl.querySelector('[data-univ-save-confirm]');
    if (!confirmBtn) return;
    confirmBtn.disabled = !!(st.saving || !st.saveTargetId);
    const label = confirmBtn.querySelector('span');
    if (label) label.textContent = st.saving ? '저장 중…' : '저장';
  }

  function renderSaveModalTargets() {
    if (!st.stageEl || !st.saveModalOpen) return;
    const host = st.stageEl.querySelector('[data-univ-modal]');
    if (!host) return;

    const colBtn = host.querySelector('[data-univ-kind="collection"]');
    const paperBtn = host.querySelector('[data-univ-kind="paper"]');
    if (colBtn) {
      const active = st.saveTargetKind === 'collection';
      colBtn.classList.toggle('is-active', active);
      colBtn.setAttribute('aria-selected', String(active));
      colBtn.textContent = `컬렉션 (${st.saveTargets.totalCollections ?? st.saveTargets.collections.length})`;
    }
    if (paperBtn) {
      const active = st.saveTargetKind === 'paper';
      paperBtn.classList.toggle('is-active', active);
      paperBtn.setAttribute('aria-selected', String(active));
      paperBtn.textContent = `논문 (${st.saveTargets.totalPapers ?? st.saveTargets.papers.length})`;
    }

    const listEl = host.querySelector('[data-univ-target-list]');
    if (!listEl) return;
    const list = st.saveTargetKind === 'paper' ? st.saveTargets.papers : st.saveTargets.collections;
    const total = st.saveTargetKind === 'paper'
      ? (st.saveTargets.totalPapers ?? list.length)
      : (st.saveTargets.totalCollections ?? list.length);

    listEl.innerHTML = st.saveTargetsLoading
      ? '<div class="ax-univ-empty">불러오는 중…</div>'
      : (list.length === 0
        ? '<div class="ax-univ-empty">항목이 없습니다.</div>'
        : list.map((t) => `
          <button type="button" class="ax-univ-target-item ${Number(st.saveTargetId) === Number(t.id) ? 'is-selected' : ''}" data-univ-target-id="${esc(String(t.id))}">
            <div class="ax-univ-target-title">${esc(t.title)}</div>
            ${t.meta ? `<div class="ax-univ-target-meta">${esc(t.meta)}</div>` : ''}
          </button>
        `).join('') + (total > list.length
          ? `<div class="ax-univ-target-hint">최근 ${list.length}건 표시 중 · 검색으로 전체 ${total}건에서 찾을 수 있습니다.</div>`
          : ''));

    listEl.querySelectorAll('[data-univ-target-id]').forEach((btn) => {
      btn.addEventListener('click', () => {
        st.saveTargetId = Number(btn.dataset.univTargetId);
        listEl.querySelectorAll('[data-univ-target-id]').forEach((b) => {
          b.classList.toggle('is-selected', Number(b.dataset.univTargetId) === st.saveTargetId);
        });
        updateSaveModalConfirmState();
      });
      btn.addEventListener('dblclick', () => {
        st.saveTargetId = Number(btn.dataset.univTargetId);
        if (!st.saving && st.saveTargetId) saveAsNewSheet();
      });
    });

    updateSaveModalConfirmState();
  }

  function renderSaveModalShell(focusName = false) {
    if (!st.stageEl) return;
    const host = st.stageEl.querySelector('[data-univ-modal]');
    if (!host) return;
    if (!st.saveModalOpen) {
      host.hidden = true;
      host.innerHTML = '';
      return;
    }
    host.hidden = false;

    host.innerHTML = `
      <div class="ax-univ-modal-backdrop" data-univ-modal-close></div>
      <div class="ax-univ-modal-dialog" role="dialog" aria-modal="true" aria-label="다른 이름으로 저장">
        <div class="ax-univ-modal-head">
          <h3>다른 이름으로 저장</h3>
        </div>
        <div class="ax-univ-modal-body">
          <div class="ax-univ-field">
            <div class="ax-univ-field-head">
              <label for="ax-univ-save-name-input">파일 이름</label>
              <div class="ax-univ-ext-switch" role="group" aria-label="파일 형식">
                ${SUPPORTED_EXTS.map((ext) => {
                  const active = extractExt(st.saveFileName, 'xlsx') === ext;
                  return `<button type="button" class="ax-univ-ext-opt ${active ? 'is-active' : ''}" data-univ-save-ext="${ext}" aria-pressed="${active}">.${ext}</button>`;
                }).join('')}
              </div>
            </div>
            <input id="ax-univ-save-name-input" type="text" class="ax-univ-input" data-univ-save-name value="${esc(st.saveFileName)}" placeholder="시트 이름.xlsx" />
          </div>
          <div class="ax-univ-field">
            <span>저장 위치</span>
            <div class="ax-univ-seg" role="tablist">
              <button type="button" role="tab" aria-selected="${st.saveTargetKind === 'collection'}" class="ax-univ-seg-btn ${st.saveTargetKind === 'collection' ? 'is-active' : ''}" data-univ-kind="collection">컬렉션 (${st.saveTargets.collections.length})</button>
              <button type="button" role="tab" aria-selected="${st.saveTargetKind === 'paper'}" class="ax-univ-seg-btn ${st.saveTargetKind === 'paper' ? 'is-active' : ''}" data-univ-kind="paper">논문 (${st.saveTargets.papers.length})</button>
            </div>
          </div>
          <div class="ax-univ-search-wrap">
            ${api.icon('search', 13)}
            <input type="search" class="ax-univ-search-input" data-univ-target-search value="${esc(st.saveTargetQuery)}" placeholder="컬렉션, 논문, 저자, 학술지 검색" aria-label="저장 위치 검색" />
          </div>
          <div class="ax-univ-target-list" data-univ-target-list></div>
        </div>
        <div class="ax-univ-modal-foot">
          <button type="button" class="ax-univ-btn" data-univ-modal-close>취소</button>
          <button type="button" class="ax-univ-btn ax-univ-btn-primary" data-univ-save-confirm ${st.saving || !st.saveTargetId ? 'disabled' : ''}>
            ${api.icon('save-pen', 13)}<span>${st.saving ? '저장 중…' : '저장'}</span>
          </button>
        </div>
      </div>
    `;

    host.querySelectorAll('[data-univ-modal-close]').forEach((el) => el.addEventListener('click', () => closeSaveAsModal()));
    const nameInput = host.querySelector('[data-univ-save-name]');
    const syncExtButtons = () => {
      const curExt = extractExt(st.saveFileName, 'xlsx');
      host.querySelectorAll('[data-univ-save-ext]').forEach((b) => {
        const on = b.dataset.univSaveExt === curExt;
        b.classList.toggle('is-active', on);
        b.setAttribute('aria-pressed', String(on));
      });
    };
    nameInput?.addEventListener('input', (e) => {
      st.saveFileName = e.target.value;
      syncExtButtons();
    });
    host.querySelectorAll('[data-univ-save-ext]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const nextExt = btn.dataset.univSaveExt;
        const base = String(st.saveFileName || '새 시트').trim().replace(/\.(xlsx|csv|tsv)$/i, '') || '새 시트';
        st.saveFileName = `${base}.${nextExt}`;
        if (nameInput) nameInput.value = st.saveFileName;
        syncExtButtons();
      });
    });
    nameInput?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && !st.saving && st.saveTargetId) {
        e.preventDefault();
        saveAsNewSheet();
      }
    });
    host.querySelectorAll('[data-univ-kind]').forEach((btn) => {
      btn.addEventListener('click', () => {
        st.saveTargetKind = btn.dataset.univKind;
        const nextList = st.saveTargetKind === 'paper' ? st.saveTargets.papers : st.saveTargets.collections;
        st.saveTargetId = nextList.length ? nextList[0].id : null;
        renderSaveModalTargets();
      });
    });
    host.querySelector('[data-univ-target-search]')?.addEventListener('input', (e) => {
      st.saveTargetQuery = e.target.value;
      if (targetSearchTimer) clearTimeout(targetSearchTimer);
      targetSearchTimer = window.setTimeout(() => fetchSaveTargets(st.saveTargetQuery), 220);
    });
    host.querySelector('[data-univ-save-confirm]')?.addEventListener('click', () => saveAsNewSheet());

    renderSaveModalTargets();

    if (focusName && nameInput) {
      nameInput.focus();
      const dotIdx = nameInput.value.lastIndexOf('.');
      if (dotIdx > 0) nameInput.setSelectionRange(0, dotIdx);
      else nameInput.select();
    }
  }

  function mountStage(bodyEl, ctx) {
    loadPrefs();
    st.pageCtx = ctx;
    st.pageActive = true;
    if (ctx && typeof ctx.setInspector === 'function') {
      ctx.setInspector(() => openInspector());
    }
    stageDragDepth = 0;
    const hasNativeToolbar = !!(ctx && ctx.toolbarEl);
    bodyEl.innerHTML = `
      <section class="addon-${ADDON_ID} ax-univ-stage" data-addon-dropzone="1">
        ${hasNativeToolbar ? '' : '<div class="ax-univ-dock" data-univ-dock></div>'}
        <div class="ax-univ-canvas-wrap">
          <div class="ax-univ-frame-host" data-univ-frame-host></div>
          <div class="ax-univ-overlay" data-univ-overlay hidden></div>
          <div class="ax-univ-drop-overlay" data-univ-drop-overlay hidden>
            <div class="ax-univ-status-card">
              ${api.icon('upload', 22)}
              <div class="ax-univ-status-title">파일을 놓아 열기</div>
              <div class="ax-univ-status-desc">.xlsx · .csv · .tsv</div>
            </div>
          </div>
        </div>
        <div class="ax-univ-modal" data-univ-modal hidden></div>
      </section>
    `;
    st.stageEl = bodyEl.querySelector('.ax-univ-stage');
    st.frameHostEl = bodyEl.querySelector('[data-univ-frame-host]');

    st.stageEl.addEventListener('dragenter', (e) => {
      e.preventDefault();
      stageDragDepth++;
      st.stageEl.classList.add('is-dragover');
      const ov = st.stageEl.querySelector('[data-univ-drop-overlay]');
      if (ov) ov.hidden = false;
    });
    st.stageEl.addEventListener('dragover', (e) => { e.preventDefault(); });
    st.stageEl.addEventListener('dragleave', (e) => {
      e.preventDefault();
      stageDragDepth = Math.max(0, stageDragDepth - 1);
      if (stageDragDepth === 0) {
        st.stageEl.classList.remove('is-dragover');
        const ov = st.stageEl.querySelector('[data-univ-drop-overlay]');
        if (ov) ov.hidden = true;
      }
    });
    st.stageEl.addEventListener('drop', (e) => {
      e.preventDefault();
      stageDragDepth = 0;
      st.stageEl.classList.remove('is-dragover');
      const ov = st.stageEl.querySelector('[data-univ-drop-overlay]');
      if (ov) ov.hidden = true;
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) openLocalSheetFile(file);
    });

    bindKeyListener();
    bindThemeObserver();
    syncPageState();
    renderToolbar();
    mountFrame().catch(() => {});
  }

  function syncSelectedPapers(explicitIds) {
    st.selectedPaperIds.clear();
    const ids = Array.isArray(explicitIds)
      ? explicitIds
      : (api.selection && typeof api.selection.paperIds === 'function' ? api.selection.paperIds() : []);
    (ids || []).forEach((id) => {
      const n = Number(id);
      if (Number.isFinite(n) && n > 0) st.selectedPaperIds.add(n);
    });
  }

  function bindSelectionListener() {
    if (st.unsubSel || !api.selection || typeof api.selection.onChange !== 'function') return;
    st.unsubSel = api.selection.onChange((ids) => {
      syncSelectedPapers(ids);
      renderInspectorList();
    });
  }

  function unbindSelectionListener() {
    if (st.unsubSel) {
      try { st.unsubSel(); } catch (_) {}
      st.unsubSel = null;
    }
  }

  function syncInspectorFooter() {
    if (!inspHost || !inspHost.isConnected || !inspPanel || typeof inspPanel.setFooter !== 'function') return;
    const btns = [];
    if (!st.pageActive) {
      btns.push({ label: '넓게 보기', align: 'left', kind: 'primary', onClick: () => ensurePageOpen() });
    }
    btns.push({ label: '닫기', onClick: () => api.inspector.close() });
    inspPanel.setFooter(btns);
  }

  function openInspector() {
    if (!api.inspector || typeof api.inspector.open !== 'function') return;
    loadPrefs();
    bindSelectionListener();
    api.inspector.open({
      render(el, panel) {
        inspHost = el;
        inspPanel = panel || null;
        el.innerHTML = `
          <div class="addon-${ADDON_ID} ax-univ-panel" data-addon-dropzone="1">
            <div class="ax-univ-section">
              <button type="button" class="ax-univ-btn ax-univ-btn-primary ax-univ-insp-new-btn" data-univ-insp-new>
                ${api.icon('file-plus-corner', 14)}<span>새 시트</span>
              </button>
              <div class="ax-univ-dropzone" data-univ-dropzone tabindex="0" role="button" aria-label="파일 열기">
                <div class="ax-univ-dropzone-title">${api.icon('upload', 14)}<span>파일 열기</span></div>
                <div class="ax-univ-dropzone-sub">XLSX · CSV · TSV 끌어놓기 또는 선택</div>
                <input type="file" accept=".xlsx,.csv,.tsv" data-univ-file-input hidden />
              </div>
            </div>
            <div class="ax-univ-section ax-univ-section-grow" data-univ-insp-body>
              <div class="ax-univ-section-head">
                <span class="ax-univ-section-title">서재 연결 문서</span>
                <div class="ax-univ-section-actions">
                  <span class="ax-univ-count-badge" data-univ-sheet-count>0</span>
                  <button type="button" class="ax-univ-btn ax-univ-btn-icon" data-univ-refresh data-tooltip="목록 새로고침" aria-label="목록 새로고침">${api.icon('refresh-cw', 13)}</button>
                </div>
              </div>
              <div class="ax-univ-search-wrap">
                ${api.icon('search', 13)}
                <input type="search" class="ax-univ-search-input" data-univ-sheet-filter value="${esc(st.filterQuery)}" placeholder="파일명, 논문, 컬렉션 검색…" aria-label="연결 문서 검색" />
                <button type="button" class="ax-univ-search-clear" data-univ-filter-clear aria-label="검색어 지우기" ${st.filterQuery ? '' : 'hidden'}>${api.icon('x', 12)}</button>
              </div>
              <div class="ax-univ-filter-row">
                <div class="ax-univ-chip-group" role="group" aria-label="형식 필터">
                  <button type="button" class="ax-univ-chip ${st.filterExt === 'all' ? 'is-active' : ''}" data-univ-ext-filter="all">전체</button>
                  <button type="button" class="ax-univ-chip ${st.filterExt === 'xlsx' ? 'is-active' : ''}" data-univ-ext-filter="xlsx">XLSX</button>
                  <button type="button" class="ax-univ-chip ${st.filterExt === 'csv' ? 'is-active' : ''}" data-univ-ext-filter="csv">CSV</button>
                  <button type="button" class="ax-univ-chip ${st.filterExt === 'tsv' ? 'is-active' : ''}" data-univ-ext-filter="tsv">TSV</button>
                </div>
                <select class="ax-univ-sort-select" data-univ-sort aria-label="정렬 기준">
                  <option value="updated" ${st.sortBy === 'updated' ? 'selected' : ''}>최근 수정순</option>
                  <option value="name" ${st.sortBy === 'name' ? 'selected' : ''}>이름순</option>
                  <option value="size" ${st.sortBy === 'size' ? 'selected' : ''}>크기순</option>
                </select>
              </div>
              <div class="ax-univ-panel-list" data-univ-sheet-list></div>
            </div>
          </div>
        `;

        const fileInput = el.querySelector('[data-univ-file-input]');
        const dz = el.querySelector('[data-univ-dropzone]');
        const filterInput = el.querySelector('[data-univ-sheet-filter]');
        const clearBtn = el.querySelector('[data-univ-filter-clear]');
        el.querySelector('[data-univ-insp-new]')?.addEventListener('click', () => createNewSheet());
        el.querySelector('[data-univ-refresh]')?.addEventListener('click', () => fetchSheets());
        dz?.addEventListener('click', () => fileInput && fileInput.click());
        dz?.addEventListener('keydown', (e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            fileInput && fileInput.click();
          }
        });
        dz?.addEventListener('dragenter', (e) => { e.preventDefault(); e.stopPropagation(); dz.classList.add('is-dragover'); });
        dz?.addEventListener('dragover', (e) => { e.preventDefault(); e.stopPropagation(); dz.classList.add('is-dragover'); });
        dz?.addEventListener('dragleave', (e) => { e.preventDefault(); e.stopPropagation(); if (!dz.contains(e.relatedTarget)) dz.classList.remove('is-dragover'); });
        dz?.addEventListener('drop', (e) => {
          e.preventDefault();
          e.stopPropagation();
          dz.classList.remove('is-dragover');
          const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
          if (f) openLocalSheetFile(f);
        });
        fileInput?.addEventListener('change', (e) => {
          const f = e.target.files && e.target.files[0];
          e.target.value = '';
          if (f) openLocalSheetFile(f);
        });
        filterInput?.addEventListener('input', (e) => {
          st.filterQuery = e.target.value || '';
          if (clearBtn) clearBtn.hidden = !st.filterQuery;
          renderInspectorList();
        });
        clearBtn?.addEventListener('click', () => {
          st.filterQuery = '';
          if (filterInput) {
            filterInput.value = '';
            filterInput.focus();
          }
          clearBtn.hidden = true;
          renderInspectorList();
        });
        el.querySelectorAll('[data-univ-ext-filter]').forEach((btn) => {
          btn.addEventListener('click', () => {
            st.filterExt = btn.dataset.univExtFilter || 'all';
            el.querySelectorAll('[data-univ-ext-filter]').forEach((b) => {
              b.classList.toggle('is-active', b.dataset.univExtFilter === st.filterExt);
            });
            renderInspectorList();
          });
        });
        el.querySelector('[data-univ-sort]')?.addEventListener('change', (e) => {
          st.sortBy = e.target.value || 'updated';
          renderInspectorList();
        });

        syncInspectorFooter();
        renderInspectorList();
        renderToolbar();
        fetchSheets();
      },
      onClose() {
        inspHost = null;
        inspPanel = null;
        unbindSelectionListener();
        renderToolbar();
      },
    });
  }

  function renderInspectorList() {
    if (!inspHost || !inspHost.isConnected) return;
    const body = inspHost.querySelector('[data-univ-insp-body]');
    if (!body) return;

    const q = st.filterQuery.trim().toLowerCase();
    const extFilter = st.filterExt;
    const filtered = st.sheets.filter((item) => {
      if (extFilter !== 'all' && String(item.ext || '').toLowerCase() !== extFilter) return false;
      if (!q) return true;
      return `${item.name} ${item.owner_title} ${item.owner_meta} ${item.ext}`.toLowerCase().includes(q);
    });
    filtered.sort((a, b) => {
      const aSel = a.paper_id && st.selectedPaperIds.has(Number(a.paper_id)) ? 1 : 0;
      const bSel = b.paper_id && st.selectedPaperIds.has(Number(b.paper_id)) ? 1 : 0;
      if (bSel !== aSel) return bSel - aSel;
      if (st.sortBy === 'name') {
        return String(a.name || '').localeCompare(String(b.name || ''), 'ko');
      }
      if (st.sortBy === 'size') {
        return Number(b.file_size || 0) - Number(a.file_size || 0);
      }
      const timeCmp = String(b.updated_at || '').localeCompare(String(a.updated_at || ''));
      if (timeCmp !== 0) return timeCmp;
      return Number(b.id || 0) - Number(a.id || 0);
    });

    const isFiltered = !!q || extFilter !== 'all';
    const countEl = body.querySelector('[data-univ-sheet-count]');
    if (countEl) countEl.textContent = isFiltered ? `${filtered.length}/${st.sheets.length}` : String(st.sheets.length);

    const refreshBtn = body.querySelector('[data-univ-refresh]');
    if (refreshBtn) refreshBtn.disabled = !!st.loadingSheets;

    const listEl = body.querySelector('[data-univ-sheet-list]');
    if (!listEl) return;
    listEl.innerHTML = st.loadingSheets && st.sheets.length === 0
      ? '<div class="ax-univ-empty">불러오는 중…</div>'
      : (st.sheets.length === 0
        ? '<div class="ax-univ-empty">서재에 연결 문서가 없습니다.</div>'
        : (filtered.length === 0
          ? '<div class="ax-univ-empty">일치하는 문서가 없습니다.</div>'
          : filtered.map((item, idx) => {
            const key = `${item.kind}:${item.id}`;
            const active = key === st.activeSheetKey;
            const selectedPaper = item.paper_id && st.selectedPaperIds.has(Number(item.paper_id));
            const pill = active
              ? '<span class="ax-univ-pill">열림</span>'
              : (selectedPaper ? '<span class="ax-univ-pill">선택됨</span>' : '');
            const metaRight = [formatShortDate(item.updated_at), formatBytes(item.file_size)].filter(Boolean).join(' · ');
            return `
              <button type="button" class="ax-univ-item ${active ? 'is-active' : ''} ${selectedPaper ? 'is-selected-paper' : ''}" data-univ-open-sheet="${idx}">
                <div class="ax-univ-item-top">
                  <span class="ax-univ-ext-tag">${esc(item.ext || 'xlsx')}</span>
                  <span class="ax-univ-item-name">${esc(item.name)}</span>
                  ${pill}
                </div>
                <div class="ax-univ-item-meta">
                  <span>${esc(item.owner_title)}</span>
                  ${metaRight ? `<span class="ax-univ-item-meta-right">${esc(metaRight)}</span>` : ''}
                </div>
              </button>
            `;
          }).join('')));

    listEl.querySelectorAll('[data-univ-open-sheet]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const item = filtered[Number(btn.dataset.univOpenSheet)];
        if (item) openSheetItem(item);
      });
    });
  }

  function renderSettings(el, panel) {
    loadPrefs();
    el.innerHTML = `
      <div class="settings-side-panel ssp-detail addon-panel addon-${ADDON_ID} ax-univ-settings">
        <div class="settings-rows-group">
          <div class="settings-row">
            <div class="settings-row-label">
              <span class="settings-row-title">.xlsx·.csv 연결 문서 바로 열기</span>
            </div>
            <div class="settings-row-control ax-univ-switch-cell">
              <button type="button" class="pd-switch ${prefs.open_linked_sheets ? 'is-on' : ''}" role="switch" aria-checked="${prefs.open_linked_sheets}" aria-label=".xlsx·.csv 연결 문서 바로 열기" data-univ-switch="open_linked_sheets">
                <span class="pd-switch-knob"></span>
              </button>
            </div>
          </div>
          <div class="settings-row">
            <div class="settings-row-label">
              <span class="settings-row-title">시트 열 때 목록 닫기</span>
            </div>
            <div class="settings-row-control ax-univ-switch-cell">
              <button type="button" class="pd-switch ${prefs.auto_close_inspector ? 'is-on' : ''}" role="switch" aria-checked="${prefs.auto_close_inspector}" aria-label="시트 열 때 목록 닫기" data-univ-switch="auto_close_inspector">
                <span class="pd-switch-knob"></span>
              </button>
            </div>
          </div>
        </div>
      </div>
    `;
    el.querySelectorAll('[data-univ-switch]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.dataset.univSwitch;
        const on = !btn.classList.contains('is-on');
        prefs[key] = on;
        if (!writeLocalPrefs()) {
          prefs[key] = !on;
          api.toast('이 브라우저에 설정을 저장할 수 없습니다.', 'error');
          return;
        }
        btn.classList.toggle('is-on', on);
        btn.setAttribute('aria-checked', String(on));
        if (key === 'open_linked_sheets') syncAttachmentOpener();
      });
    });
    if (panel && typeof panel.setFooter === 'function') {
      panel.setFooter([{ label: '닫기', onClick: () => panel.close() }]);
    }
  }

  loadPrefs();
  syncAttachmentOpener();

  return {
    onLaunch(ctx) {
      const pid = (ctx && ctx.paperId) || (ctx && ctx.paperIds && ctx.paperIds[0]) || null;
      if (pid) syncSelectedPapers([pid]);
      else syncSelectedPapers();
      loadPrefs();
      syncAttachmentOpener();
      openInspector();
    },

    settingsPanel: { render: renderSettings },

    pageView: {
      layout: 'canvas',
      toolbar_mode: 'docked',
      render(bodyEl, ctx) { mountStage(bodyEl, ctx); },
      onActivate(ctx) {
        st.pageCtx = ctx;
        st.pageActive = true;
        if (ctx && typeof ctx.setInspector === 'function') {
          ctx.setInspector(() => openInspector());
        }
        syncThemeToFrame();
        syncPageState();
        renderToolbar();
        syncInspectorFooter();
      },
      openInspector() {
        openInspector();
      },
      onDeactivate() { st.pageActive = false; closeMoreMenu(); syncInspectorFooter(); },
      onRefresh() { fetchSheets(); },
      onClose() {
        st.pageActive = false;
        syncInspectorFooter();
        closeMoreMenu();
        stageDragDepth = 0;
        removeKeyListener();
        removeMessageListener();
        disconnectThemeObserver();
        closeSaveAsModal();
        destroyFrame();
        resetSheetState();
        st.stageEl = null;
        st.frameHostEl = null;
        st.pageCtx = null;
        renderInspectorList();
      },
    },
  };
});
