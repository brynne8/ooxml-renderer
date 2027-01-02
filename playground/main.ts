import { DocxViewer } from '@ooxml-renderer/docx';
import { PptxViewer } from '@ooxml-renderer/pptx';
import type { BaseDocumentViewer, SurfaceHandle, TextSearchResult } from '@ooxml-renderer/viewer-kit';

interface SampleItem {
  id: string;
  label: string;
  description: string;
  format: 'docx' | 'pptx';
  sizeBytes: number;
  featured: boolean;
}

type DocFormat = 'docx' | 'pptx';
type AppState = 'empty' | 'loading' | 'ready' | 'error';

const ZOOM_STEPS = [25, 33, 50, 67, 75, 85, 90, 100, 110, 125, 150, 175, 200, 250, 300];
const DEFAULT_SIDEBAR_DESKTOP = 1024;

function byId<T extends HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) throw new Error(`Missing element #${id}`);
  return el as T;
}

const elApp = byId<HTMLDivElement>('app');
const elSidebarToggle = byId<HTMLButtonElement>('sidebar-toggle');
const elHomeBtn = byId<HTMLButtonElement>('home-btn');
const elOpenBtn = byId<HTMLButtonElement>('open-btn');
const elEmptyOpenBtn = byId<HTMLButtonElement>('empty-open-btn');
const elErrorOpenBtn = byId<HTMLButtonElement>('error-open-btn');
const elErrorBackBtn = byId<HTMLButtonElement>('error-back-btn');
const elSamplesBtn = byId<HTMLButtonElement>('samples-btn');
const elSamplesPopover = byId<HTMLDivElement>('samples-popover');
const elSampleListDocx = byId<HTMLDivElement>('sample-list-docx');
const elSampleListPptx = byId<HTMLDivElement>('sample-list-pptx');
const elFeaturedSamples = byId<HTMLDivElement>('featured-samples');
const elFeaturedGrid = byId<HTMLDivElement>('featured-grid');
const elFileInput = byId<HTMLInputElement>('file-input');

const elDocMeta = byId<HTMLDivElement>('doc-meta');
const elDocFormat = byId<HTMLSpanElement>('doc-format');
const elDocName = byId<HTMLSpanElement>('doc-name');
const elDocStats = byId<HTMLSpanElement>('doc-stats');
const elDocControls = byId<HTMLDivElement>('doc-controls');

const elSearchInput = byId<HTMLInputElement>('search-input');
const elSearchCount = byId<HTMLSpanElement>('search-count');
const elSearchNav = byId<HTMLDivElement>('search-nav');
const elSearchPrev = byId<HTMLButtonElement>('search-prev');
const elSearchNext = byId<HTMLButtonElement>('search-next');

const elPagePrev = byId<HTMLButtonElement>('page-prev');
const elPageNext = byId<HTMLButtonElement>('page-next');
const elPageInput = byId<HTMLInputElement>('page-input');
const elPageTotal = byId<HTMLSpanElement>('page-total');

const elZoomOut = byId<HTMLButtonElement>('zoom-out');
const elZoomIn = byId<HTMLButtonElement>('zoom-in');
const elZoomReset = byId<HTMLButtonElement>('zoom-reset');
const elFitBtn = byId<HTMLButtonElement>('fit-btn');

const elSidebar = byId<HTMLElement>('sidebar');
const elSidebarTitle = byId<HTMLSpanElement>('sidebar-title');
const elSidebarCount = byId<HTMLSpanElement>('sidebar-count');
const elOutlineList = byId<HTMLElement>('outline-list');

const elStage = byId<HTMLElement>('stage');
const elEmptyView = byId<HTMLElement>('empty-view');
const elDropSurface = byId<HTMLDivElement>('drop-surface');
const elLoadingView = byId<HTMLElement>('loading-view');
const elLoadingText = byId<HTMLDivElement>('loading-text');
const elLoadingSub = byId<HTMLDivElement>('loading-sub');
const elErrorView = byId<HTMLElement>('error-view');
const elErrorTitle = byId<HTMLHeadingElement>('error-title');
const elErrorMessage = byId<HTMLParagraphElement>('error-message');
const elViewport = byId<HTMLDivElement>('viewport');
const elRenderRoot = byId<HTMLDivElement>('render-root');
const elDragOverlay = byId<HTMLDivElement>('drag-overlay');
const elToast = byId<HTMLDivElement>('toast');

interface SurfaceSlot {
  surface: SurfaceHandle;
  slot: HTMLDivElement;
  baseWidth: number;
  baseHeight: number;
}

let activeViewer: BaseDocumentViewer | null = null;
let activeFormat: DocFormat | null = null;
let activeSampleId: string | null = null;
let activeFileName = '';
let slots: SurfaceSlot[] = [];
let currentZoom = 100;
let fitToWidth = true;
let sidebarOpen = false;
let currentPageIndex = 0;
let searchMatches: TextSearchResult[] = [];
let activeMatchIndex = -1;
let searchTimer: number | null = null;
let toastTimer: number | null = null;
let suppressScrollSyncUntil = 0;
let loadSeq = 0;
let dragDepth = 0;
let samples: SampleItem[] = [];

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(bytes < 10 * 1024 ? 1 : 0)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function detectFormat(fileName: string, mime?: string): DocFormat | null {
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.docx')) return 'docx';
  if (lower.endsWith('.pptx')) return 'pptx';
  if (mime === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document') return 'docx';
  if (mime === 'application/vnd.openxmlformats-officedocument.presentationml.presentation') return 'pptx';
  return null;
}

function showToast(message: string): void {
  elToast.textContent = message;
  elToast.hidden = false;
  if (toastTimer !== null) window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => {
    elToast.hidden = true;
    toastTimer = null;
  }, 2400);
}

function setState(state: AppState): void {
  elApp.dataset.state = state;
  elEmptyView.hidden = state !== 'empty';
  elLoadingView.hidden = state !== 'loading';
  elErrorView.hidden = state !== 'error';
  elViewport.hidden = state !== 'ready';
  if (state !== 'loading') {
    elViewport.classList.remove('is-measuring');
  }

  const hasDoc = state === 'ready';
  elDocMeta.hidden = !hasDoc;
  elDocControls.hidden = !hasDoc;
  elSidebarToggle.hidden = !hasDoc || slots.length <= 1;
  if (!hasDoc || slots.length <= 1) {
    setSidebarOpen(false);
  }
}

function setSidebarOpen(open: boolean): void {
  sidebarOpen = open && slots.length > 1 && elApp.dataset.state === 'ready';
  elSidebar.hidden = !sidebarOpen;
  elSidebarToggle.setAttribute('aria-expanded', String(sidebarOpen));
  if (fitToWidth && elApp.dataset.state === 'ready') {
    requestAnimationFrame(() => applyZoom());
  }
}

function disposeCurrentViewer(): void {
  clearSearchState();
  slots = [];
  if (activeViewer) {
    activeViewer.destroy();
    activeViewer = null;
  }
  elRenderRoot.innerHTML = '';
  elOutlineList.innerHTML = '';
}

function resetToEmpty(): void {
  loadSeq += 1;
  disposeCurrentViewer();
  activeFormat = null;
  activeSampleId = null;
  activeFileName = '';
  currentPageIndex = 0;
  updateActiveSampleButtons();
  setState('empty');
}

function wrapSurfaces(surfaces: SurfaceHandle[]): SurfaceSlot[] {
  const created: SurfaceSlot[] = [];
  for (const surface of surfaces) {
    const el = surface.element;
    const parent = el.parentElement;
    if (!parent) continue;

    const slot = document.createElement('div');
    slot.className = 'surface-slot';
    slot.dataset.surfaceIndex = String(surface.index);

    parent.insertBefore(slot, el);
    slot.appendChild(el);

    const baseWidth = Math.max(1, el.offsetWidth || surface.widthPx);
    const baseHeight = Math.max(1, el.offsetHeight || surface.heightPx);
    slot.style.width = `${baseWidth}px`;
    slot.style.height = `${baseHeight}px`;

    created.push({ surface, slot, baseWidth, baseHeight });
  }
  return created;
}

function computeFitZoom(): number {
  if (slots.length === 0) return 100;
  const maxWidth = Math.max(...slots.map((s) => s.baseWidth));
  const stageWidth = elStage.clientWidth;
  if (stageWidth <= 0) return 100;
  const horizontalPadding = window.innerWidth <= 720 ? 24 : 56;
  const available = Math.max(160, stageWidth - horizontalPadding);
  const pct = Math.floor((available / maxWidth) * 100);
  return Math.max(25, Math.min(100, pct));
}

function applyZoom(): void {
  if (slots.length === 0) return;
  if (fitToWidth) {
    currentZoom = computeFitZoom();
  }
  const scale = currentZoom / 100;

  // Re-measure unscaled layout box once in case async images or fonts settled.
  for (const item of slots) {
    const measuredW = Math.max(1, item.surface.element.offsetWidth || item.baseWidth);
    const measuredH = Math.max(1, item.surface.element.offsetHeight || item.baseHeight);
    item.baseWidth = measuredW;
    item.baseHeight = measuredH;
    item.slot.style.width = `${Math.round(item.baseWidth * scale)}px`;
    item.slot.style.height = `${Math.round(item.baseHeight * scale)}px`;
    item.surface.element.style.transform = scale === 1 ? '' : `scale(${scale})`;
    item.surface.element.style.transformOrigin = 'top left';
  }

  elZoomReset.textContent = `${currentZoom}%`;
  elFitBtn.setAttribute('aria-pressed', String(fitToWidth));
  elZoomOut.disabled = currentZoom <= ZOOM_STEPS[0]!;
  elZoomIn.disabled = currentZoom >= ZOOM_STEPS[ZOOM_STEPS.length - 1]!;
}

function setZoom(percent: number): void {
  fitToWidth = false;
  currentZoom = Math.max(25, Math.min(300, Math.round(percent)));
  applyZoom();
}

function stepZoom(direction: 1 | -1): void {
  const cur = currentZoom;
  if (direction === 1) {
    const next = ZOOM_STEPS.find((z) => z > cur + 1) ?? ZOOM_STEPS[ZOOM_STEPS.length - 1]!;
    setZoom(next);
  } else {
    const prev = [...ZOOM_STEPS].reverse().find((z) => z < cur - 1) ?? ZOOM_STEPS[0]!;
    setZoom(prev);
  }
}

function updatePagerUI(options: { focusOutline?: boolean } = {}): void {
  const total = slots.length;
  elPageTotal.textContent = String(Math.max(1, total));
  elPageInput.max = String(Math.max(1, total));
  elPageInput.value = String(currentPageIndex + 1);
  elPagePrev.disabled = currentPageIndex <= 0;
  elPageNext.disabled = currentPageIndex >= total - 1;

  elOutlineList.querySelectorAll<HTMLButtonElement>('.outline-item').forEach((btn, idx) => {
    const active = idx === currentPageIndex;
    btn.classList.toggle('is-active', active);
    if (active) {
      btn.setAttribute('aria-current', 'page');
      btn.scrollIntoView?.({ block: 'nearest' });
      if (options.focusOutline) {
        btn.focus({ preventScroll: true });
      }
    } else {
      btn.removeAttribute('aria-current');
    }
  });
}

function goToPage(
  index: number,
  behavior: ScrollBehavior = 'smooth',
  options: { focusOutline?: boolean } = {},
): void {
  if (slots.length === 0) return;
  const clamped = Math.max(0, Math.min(slots.length - 1, index));
  currentPageIndex = clamped;
  suppressScrollSyncUntil = performance.now() + (behavior === 'smooth' ? 450 : 180);
  updatePagerUI(options);

  const target = slots[clamped]!.slot;
  const stageRect = elStage.getBoundingClientRect();
  const targetRect = target.getBoundingClientRect();
  const top = elStage.scrollTop + (targetRect.top - stageRect.top) - 20;
  elStage.scrollTo({ top: Math.max(0, top), behavior });
}

function syncCurrentPageFromScroll(): void {
  if (slots.length <= 1 || elApp.dataset.state !== 'ready') return;
  if (performance.now() < suppressScrollSyncUntil) return;
  const stageRect = elStage.getBoundingClientRect();
  const anchorY = stageRect.top + Math.min(180, stageRect.height * 0.35);

  let bestIdx = 0;
  let bestDist = Infinity;
  for (let i = 0; i < slots.length; i++) {
    const rect = slots[i]!.slot.getBoundingClientRect();
    if (rect.top <= anchorY && rect.bottom >= anchorY) {
      bestIdx = i;
      break;
    }
    const dist = Math.abs(rect.top - anchorY);
    if (dist < bestDist) {
      bestDist = dist;
      bestIdx = i;
    }
  }

  if (bestIdx !== currentPageIndex) {
    currentPageIndex = bestIdx;
    updatePagerUI();
  }
}

function renderOutline(): void {
  elOutlineList.innerHTML = '';
  const unitLabel = activeFormat === 'pptx' ? '幻灯片' : '页面';
  elSidebarTitle.textContent = unitLabel;
  elSidebarCount.textContent = String(slots.length);

  for (const item of slots) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'outline-item';
    btn.dataset.surfaceIndex = String(item.surface.index);

    const frame = document.createElement('div');
    frame.className = 'outline-frame';
    const ratio = item.baseWidth / Math.max(1, item.baseHeight);
    const height = Math.max(48, Math.min(130, Math.round(112 / ratio)));
    frame.style.height = `${height}px`;
    frame.textContent = String(item.surface.index + 1);

    const meta = document.createElement('div');
    meta.className = 'outline-meta';
    const label = document.createElement('span');
    label.textContent = activeFormat === 'pptx' ? `第 ${item.surface.index + 1} 张` : `第 ${item.surface.index + 1} 页`;
    meta.appendChild(label);

    const hitBadge = document.createElement('span');
    hitBadge.className = 'outline-hits';
    hitBadge.hidden = true;
    meta.appendChild(hitBadge);

    btn.append(frame, meta);
    btn.addEventListener('click', () => {
      btn.focus({ preventScroll: true });
      goToPage(item.surface.index, 'smooth', { focusOutline: true });
      if (window.innerWidth <= 960) {
        setSidebarOpen(false);
      }
    });
    elOutlineList.appendChild(btn);
  }
}

function clearSearchState(): void {
  if (searchTimer !== null) {
    window.clearTimeout(searchTimer);
    searchTimer = null;
  }
  activeViewer?.clearSearchHighlights();
  searchMatches = [];
  activeMatchIndex = -1;
  elSearchCount.textContent = '';
  elSearchCount.classList.remove('is-empty');
  elSearchNav.hidden = true;
  elOutlineList.querySelectorAll<HTMLSpanElement>('.outline-hits').forEach((badge) => {
    badge.hidden = true;
    badge.textContent = '';
  });
}

function paintSearchHighlights(): void {
  if (!activeViewer) return;
  activeViewer.clearSearchHighlights();

  searchMatches.forEach((match, idx) => {
    const isActive = idx === activeMatchIndex;
    activeViewer?.highlightSearchResult(match, {
      className: isActive ? 'ooxml-search-highlight is-active' : 'ooxml-search-highlight',
      borderColor: isActive ? '#d97706' : '#2563eb',
      backgroundColor: isActive ? 'rgba(245, 158, 11, 0.28)' : 'rgba(37, 99, 235, 0.14)',
      borderWidth: isActive ? 2 : 1,
      borderRadius: 3,
      padding: 2,
    });
  });

  const hitsByPage = new Map<number, number>();
  for (const m of searchMatches) {
    hitsByPage.set(m.surfaceIndex, (hitsByPage.get(m.surfaceIndex) ?? 0) + 1);
  }
  elOutlineList.querySelectorAll<HTMLButtonElement>('.outline-item').forEach((btn, idx) => {
    const badge = btn.querySelector<HTMLSpanElement>('.outline-hits');
    if (!badge) return;
    const count = hitsByPage.get(idx) ?? 0;
    badge.hidden = count === 0;
    badge.textContent = count > 0 ? String(count) : '';
  });
}

function runSearch(): void {
  const query = elSearchInput.value.trim();
  if (!activeViewer || !query) {
    clearSearchState();
    return;
  }

  searchMatches = activeViewer.searchText(query);
  if (searchMatches.length === 0) {
    activeViewer.clearSearchHighlights();
    activeMatchIndex = -1;
    elSearchCount.textContent = '0';
    elSearchCount.classList.add('is-empty');
    elSearchNav.hidden = true;
    elOutlineList.querySelectorAll<HTMLSpanElement>('.outline-hits').forEach((b) => {
      b.hidden = true;
      b.textContent = '';
    });
    return;
  }

  elSearchCount.classList.remove('is-empty');
  elSearchNav.hidden = searchMatches.length <= 1;
  activeMatchIndex = 0;
  elSearchCount.textContent = `1 / ${searchMatches.length}`;
  paintSearchHighlights();
  focusActiveMatch();
}

function stepSearch(delta: 1 | -1): void {
  if (searchMatches.length === 0) return;
  activeMatchIndex = (activeMatchIndex + delta + searchMatches.length) % searchMatches.length;
  elSearchCount.textContent = `${activeMatchIndex + 1} / ${searchMatches.length}`;
  paintSearchHighlights();
  focusActiveMatch();
}

function focusActiveMatch(): void {
  const match = searchMatches[activeMatchIndex];
  if (!match || !activeViewer) return;

  const anchor = activeViewer.activeResult?.sourceMap.elementsFor(match.path)[0];
  if (anchor) {
    currentPageIndex = match.surfaceIndex;
    updatePagerUI();
    const stageRect = elStage.getBoundingClientRect();
    const anchorRect = anchor.getBoundingClientRect();
    const top = elStage.scrollTop + (anchorRect.top - stageRect.top) - stageRect.height * 0.35;
    elStage.scrollTo({ top: Math.max(0, top), behavior: 'smooth' });
  } else {
    goToPage(match.surfaceIndex);
  }
}

async function openDocumentBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  format: DocFormat,
  sampleId: string | null = null,
  existingSeq?: number,
): Promise<void> {
  const seq = existingSeq ?? ++loadSeq;
  disposeCurrentViewer();

  activeFileName = fileName;
  activeFormat = format;
  activeSampleId = sampleId;
  updateActiveSampleButtons();

  elLoadingText.textContent = format === 'docx' ? '正在渲染 Word 文档…' : '正在渲染演示文稿…';
  elLoadingSub.textContent = `${fileName} · ${formatBytes(buffer.byteLength)}`;
  setState('loading');
  // Keep the render container laid out (not display:none) so DOCX DOM pagination measures real heights.
  elViewport.classList.add('is-measuring');
  elViewport.hidden = false;

  const start = performance.now();
  try {
    const viewer =
      format === 'docx'
        ? await DocxViewer.open(buffer, elRenderRoot, { externalMedia: 'block' })
        : await PptxViewer.open(buffer, elRenderRoot, { externalMedia: 'block' });

    if (seq !== loadSeq) {
      viewer.destroy();
      return;
    }

    const elapsedMs = Math.round(performance.now() - start);
    activeViewer = viewer;
    const surfaces = viewer.activeResult?.surfaces ?? [];

    elViewport.classList.remove('is-measuring');
    elViewport.hidden = false;
    elLoadingView.hidden = true;

    slots = wrapSurfaces(surfaces);
    currentPageIndex = 0;
    fitToWidth = true;

    elDocFormat.textContent = format.toUpperCase();
    elDocFormat.className = `format-badge is-${format}`;
    elDocName.textContent = fileName;
    elDocName.title = fileName;
    const unit = format === 'pptx' ? '张幻灯片' : '页';
    elDocStats.textContent = `${surfaces.length} ${unit} · ${elapsedMs} ms`;

    renderOutline();
    setState('ready');
    setSidebarOpen(surfaces.length > 1 && window.innerWidth >= DEFAULT_SIDEBAR_DESKTOP);
    elStage.scrollTop = 0;
    elStage.scrollLeft = 0;
    applyZoom();
    updatePagerUI();

    if (elSearchInput.value.trim()) {
      elSearchInput.value = '';
    }
  } catch (err) {
    if (seq !== loadSeq) return;
    disposeCurrentViewer();
    elViewport.classList.remove('is-measuring');
    const detail = err instanceof Error ? err.message : String(err);
    elErrorTitle.textContent = '无法预览此文件';
    elErrorMessage.textContent = `${fileName}：${detail}`;
    setState('error');
  }
}

async function openLocalFile(file: File): Promise<void> {
  const format = detectFormat(file.name, file.type);
  if (!format) {
    showToast(`暂不支持 ${file.name}，请选择 .docx 或 .pptx 文件`);
    return;
  }
  const buffer = await file.arrayBuffer();
  await openDocumentBuffer(buffer, file.name, format, null);
}

async function openSample(sample: SampleItem): Promise<void> {
  closeSamplesPopover();
  const seq = ++loadSeq;
  disposeCurrentViewer();
  activeSampleId = sample.id;
  updateActiveSampleButtons();
  elLoadingText.textContent = '正在加载示例…';
  elLoadingSub.textContent = sample.label;
  setState('loading');

  try {
    const resp = await fetch(`/api/samples/${encodeURIComponent(sample.id)}`);
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status}`);
    }
    const buffer = await resp.arrayBuffer();
    if (seq !== loadSeq) return;
    await openDocumentBuffer(buffer, sample.label, sample.format, sample.id, seq);
  } catch (err) {
    if (seq !== loadSeq) return;
    const detail = err instanceof Error ? err.message : String(err);
    elErrorTitle.textContent = '示例加载失败';
    elErrorMessage.textContent = `${sample.label}：${detail}`;
    setState('error');
  }
}

function closeSamplesPopover(): void {
  if (typeof elSamplesPopover.hidePopover === 'function') {
    try {
      elSamplesPopover.hidePopover();
    } catch {
      // Ignore if already closed.
    }
  }
}

function positionSamplesPopover(): void {
  const btnRect = elSamplesBtn.getBoundingClientRect();
  elSamplesPopover.style.top = `${Math.round(btnRect.bottom + 6)}px`;
  if (window.innerWidth <= 720) {
    elSamplesPopover.style.left = '12px';
    elSamplesPopover.style.right = '12px';
  } else {
    elSamplesPopover.style.left = `${Math.max(12, Math.round(btnRect.left))}px`;
    elSamplesPopover.style.right = 'auto';
  }
}

function updateActiveSampleButtons(): void {
  document.querySelectorAll<HTMLButtonElement>('[data-sample-id]').forEach((btn) => {
    btn.classList.toggle('is-active', btn.dataset.sampleId === activeSampleId);
  });
}

function createSampleRow(sample: SampleItem): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'sample-item';
  btn.setAttribute('role', 'menuitem');
  btn.dataset.sampleId = sample.id;

  const top = document.createElement('div');
  top.className = 'sample-item-top';
  const name = document.createElement('span');
  name.className = 'sample-item-name';
  name.textContent = sample.label;
  const size = document.createElement('span');
  size.className = 'sample-item-size';
  size.textContent = formatBytes(sample.sizeBytes);
  top.append(name, size);

  const desc = document.createElement('div');
  desc.className = 'sample-item-desc';
  desc.textContent = sample.description;

  btn.append(top, desc);
  btn.addEventListener('click', () => {
    void openSample(sample);
  });
  return btn;
}

function createFeaturedCard(sample: SampleItem): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = 'featured-item';
  btn.dataset.sampleId = sample.id;

  const top = document.createElement('div');
  top.className = 'featured-item-top';
  const name = document.createElement('span');
  name.className = 'featured-item-name';
  name.textContent = sample.label;
  const badge = document.createElement('span');
  badge.className = `format-badge is-${sample.format}`;
  badge.textContent = sample.format.toUpperCase();
  top.append(name, badge);

  const desc = document.createElement('div');
  desc.className = 'featured-item-desc';
  desc.textContent = sample.description;

  btn.append(top, desc);
  btn.addEventListener('click', () => {
    void openSample(sample);
  });
  return btn;
}

async function loadSamples(): Promise<void> {
  try {
    const resp = await fetch('/api/samples');
    if (!resp.ok) return;
    const data = (await resp.json()) as { samples: SampleItem[] };
    samples = data.samples ?? [];

    elSampleListDocx.innerHTML = '';
    elSampleListPptx.innerHTML = '';
    elFeaturedGrid.innerHTML = '';

    for (const s of samples) {
      if (s.format === 'docx') {
        elSampleListDocx.appendChild(createSampleRow(s));
      } else {
        elSampleListPptx.appendChild(createSampleRow(s));
      }
      if (s.featured) {
        elFeaturedGrid.appendChild(createFeaturedCard(s));
      }
    }

    elFeaturedSamples.hidden = elFeaturedGrid.childElementCount === 0;
    updateActiveSampleButtons();

    // Support direct ?sample=<id> links for quick sharing / testing.
    const requestedId = new URLSearchParams(window.location.search).get('sample');
    if (requestedId) {
      const target = samples.find((s) => s.id === requestedId);
      if (target) {
        void openSample(target);
      }
    }
  } catch {
    elSamplesBtn.hidden = true;
  }
}

function triggerFilePicker(): void {
  elFileInput.value = '';
  elFileInput.click();
}

// Event bindings
elHomeBtn.addEventListener('click', () => resetToEmpty());
elErrorBackBtn.addEventListener('click', () => resetToEmpty());
elOpenBtn.addEventListener('click', triggerFilePicker);
elEmptyOpenBtn.addEventListener('click', triggerFilePicker);
elErrorOpenBtn.addEventListener('click', triggerFilePicker);

elFileInput.addEventListener('change', () => {
  const file = elFileInput.files?.[0];
  if (file) {
    void openLocalFile(file);
  }
});

elSidebarToggle.addEventListener('click', () => {
  setSidebarOpen(!sidebarOpen);
});

elSamplesPopover.addEventListener('toggle', (ev) => {
  const isOpen = (ev as ToggleEvent).newState === 'open';
  elSamplesBtn.setAttribute('aria-expanded', String(isOpen));
  if (isOpen) {
    positionSamplesPopover();
  }
});

elPagePrev.addEventListener('click', () => goToPage(currentPageIndex - 1));
elPageNext.addEventListener('click', () => goToPage(currentPageIndex + 1));

elPageInput.addEventListener('change', () => {
  const num = Number.parseInt(elPageInput.value, 10);
  if (Number.isFinite(num)) {
    goToPage(num - 1);
  } else {
    updatePagerUI();
  }
});

elPageInput.addEventListener('keydown', (ev) => {
  if (ev.key === 'Enter') {
    elPageInput.blur();
  }
});

elZoomOut.addEventListener('click', () => stepZoom(-1));
elZoomIn.addEventListener('click', () => stepZoom(1));
elFitBtn.addEventListener('click', () => {
  fitToWidth = true;
  applyZoom();
});
elZoomReset.addEventListener('click', () => {
  if (currentZoom === 100 && !fitToWidth) {
    fitToWidth = true;
    applyZoom();
  } else {
    setZoom(100);
  }
});

elSearchInput.addEventListener('input', () => {
  if (searchTimer !== null) window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(runSearch, 120);
});

elSearchInput.addEventListener('keydown', (ev) => {
  if (ev.key === 'Enter') {
    ev.preventDefault();
    if (searchMatches.length === 0) {
      runSearch();
    } else {
      stepSearch(ev.shiftKey ? -1 : 1);
    }
  } else if (ev.key === 'Escape') {
    if (elSearchInput.value) {
      elSearchInput.value = '';
      clearSearchState();
    } else {
      elSearchInput.blur();
    }
  }
});

elSearchPrev.addEventListener('click', () => stepSearch(-1));
elSearchNext.addEventListener('click', () => stepSearch(1));

let scrollRaf: number | null = null;
elStage.addEventListener(
  'scroll',
  () => {
    if (scrollRaf !== null) return;
    scrollRaf = requestAnimationFrame(() => {
      scrollRaf = null;
      syncCurrentPageFromScroll();
    });
  },
  { passive: true },
);

const resizeObserver = new ResizeObserver(() => {
  if (fitToWidth && elApp.dataset.state === 'ready') {
    applyZoom();
  }
});
resizeObserver.observe(elStage);

// Drag & drop across the entire window
function hasFiles(ev: DragEvent): boolean {
  return Boolean(ev.dataTransfer?.types && Array.from(ev.dataTransfer.types).includes('Files'));
}

window.addEventListener('dragenter', (ev) => {
  if (!hasFiles(ev)) return;
  ev.preventDefault();
  dragDepth += 1;
  elDropSurface.classList.add('is-dragover');
  if (elApp.dataset.state !== 'empty') {
    elDragOverlay.hidden = false;
  }
});

window.addEventListener('dragover', (ev) => {
  if (!hasFiles(ev)) return;
  ev.preventDefault();
  if (ev.dataTransfer) {
    ev.dataTransfer.dropEffect = 'copy';
  }
});

window.addEventListener('dragleave', (ev) => {
  if (!hasFiles(ev)) return;
  dragDepth = Math.max(0, dragDepth - 1);
  if (dragDepth === 0) {
    elDropSurface.classList.remove('is-dragover');
    elDragOverlay.hidden = true;
  }
});

window.addEventListener('drop', (ev) => {
  if (!hasFiles(ev)) return;
  ev.preventDefault();
  dragDepth = 0;
  elDropSurface.classList.remove('is-dragover');
  elDragOverlay.hidden = true;

  const file = ev.dataTransfer?.files?.[0];
  if (file) {
    void openLocalFile(file);
  }
});

// Keyboard shortcuts
window.addEventListener('keydown', (ev) => {
  const mod = ev.metaKey || ev.ctrlKey;
  const target = ev.target as HTMLElement | null;
  const inInput = target?.tagName === 'INPUT' || target?.tagName === 'TEXTAREA' || target?.isContentEditable;

  if (mod && ev.key.toLowerCase() === 'o') {
    ev.preventDefault();
    triggerFilePicker();
    return;
  }

  if (elApp.dataset.state !== 'ready') return;

  if (mod && ev.key.toLowerCase() === 'f') {
    ev.preventDefault();
    elSearchInput.focus();
    elSearchInput.select();
    return;
  }

  if (mod && (ev.key === '=' || ev.key === '+')) {
    ev.preventDefault();
    stepZoom(1);
    return;
  }

  if (mod && ev.key === '-') {
    ev.preventDefault();
    stepZoom(-1);
    return;
  }

  if (mod && ev.key === '0') {
    ev.preventDefault();
    fitToWidth = true;
    applyZoom();
    return;
  }

  if (!inInput) {
    const inSidebar = Boolean(target && elSidebar.contains(target));
    const stepByArrow = inSidebar || activeFormat === 'pptx';

    if (ev.key === 'ArrowLeft' || ev.key === 'PageUp') {
      ev.preventDefault();
      goToPage(currentPageIndex - 1, 'auto', { focusOutline: inSidebar });
    } else if (ev.key === 'ArrowRight' || ev.key === 'PageDown') {
      ev.preventDefault();
      goToPage(currentPageIndex + 1, 'auto', { focusOutline: inSidebar });
    } else if (stepByArrow && ev.key === 'ArrowUp') {
      ev.preventDefault();
      goToPage(currentPageIndex - 1, 'auto', { focusOutline: inSidebar });
    } else if (stepByArrow && ev.key === 'ArrowDown') {
      ev.preventDefault();
      goToPage(currentPageIndex + 1, 'auto', { focusOutline: inSidebar });
    } else if (stepByArrow && ev.key === 'Home') {
      ev.preventDefault();
      goToPage(0, 'auto', { focusOutline: inSidebar });
    } else if (stepByArrow && ev.key === 'End') {
      ev.preventDefault();
      goToPage(slots.length - 1, 'auto', { focusOutline: inSidebar });
    }
  }
});

setState('empty');
void loadSamples();
