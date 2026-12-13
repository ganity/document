import { createDeckwiseImageTools, editorImageStyles } from './deckwise-editor-image-tools';
import { assertNativeTeachingAnimations, nativeAnimationSignatures } from './deckwise-native-teaching';
import {
  hasNativeTeaching,
  nativeTeachingAudio,
  nativeTeachingObjects,
  readNativeTeaching,
  replaceNativeTeachingPage,
} from './deckwise-native-teaching';
import { routeNativeTeaching, nativeTeachingHistory } from './deckwise-native-teaching-router';
import type { ManualAssessment } from './deckwise-manual-assessment';
import { teachingObjectChoices, appendTeachingObjectChoice } from './deckwise-teaching-object-choice';
import { createTeachingAnimationForm } from './deckwise-teaching-animation-form';
import {
  listTeachingNativeAnimations,
  relocateAnimationTrigger,
  type AnimationCue,
} from './deckwise-teaching-animation-bindings';
import { prepareSpeechNativeSchedule } from './deckwise-teaching-native-schedule';
import { getLanguage, t } from '@ranuts/shared/i18n';
import {
  speechPauseMode,
  speechPauseLabel,
  teachingStepTitle,
  teachingStepSummary,
  teachingFlowStyles,
  decorateTeachingButton,
  createTeachingPanelLayout,
} from './deckwise-teaching-flow';
import { hasUnsavedChanges } from './unsaved-guard';
import { getReadonlyMode } from './onlyoffice/readonly';
import { createSidebarEntry } from './agent-plugin/ui/sidebar-entry';
import { mountPanelContext } from './agent-plugin/ui/panel-context';
import { deckwiseEditorBridge } from './deckwise-editor-bridge';
import { findEditorWindow, getEditorApi } from './agent-plugin/editor-bridge';
import { deckwisePageLineage } from './deckwise-page-lineage';
import { integrateGeneratedNativeMotions, nativeSpeechMotionSteps } from './deckwise-teaching-native-motion';
import { createTeachingSlideshow, inspectTeachingAnimations } from './deckwise-teaching-slideshow';
import {
  createTeachingAttentionPreview,
  attentionTarget,
  selectedAttentionTargets,
  loadTeachingPreviewRuntime,
  type TimelinePreview,
  type AttentionCue,
} from './deckwise-teaching-preview';

type Action = { id: string; type: string; [key: string]: any };
type NarrationDraft = { pageId: string; afterId: string | null; text: string; edited: boolean };
type View = {
  teaching?: { pageType: string; phase: string; objective: string; durationSeconds: number };
  saveWarnings?: string[];
  teachingObjects?: Array<{
    objectId: string;
    name: string;
    role?: string;
    aliases?: string[];
    status: string;
    effectTargetEligible?: boolean;
    sourceShapeId?: string;
    sourceObjectName?: string;
  }>;
  viewId: string;
  readOnly?: boolean;
  pageId: string;
  pageNumber: number;
  project: {
    taskType?: string;
    teachingRevision: string;
    source?: { sha256: string };
    pages: Array<{
      pageId: string;
      locked: boolean;
      reviewState?: string;
      manualAssessment?: ManualAssessment;
      actions: Action[];
    }>;
  };
};
type Context = ReturnType<typeof deckwiseEditorBridge.getContext>;
type Pending = { resolve(value: any): void; reject(error: Error): void; timer: ReturnType<typeof setTimeout> };
type Media = { kind: 'music' | 'video'; intentId: string; title: string; model: string; inPage: boolean };
type Model = { model: string; voices: string[]; providerDefaultVoice: boolean };
type LessonRun = {
  cover: HTMLElement;
  page: number;
  total: number;
  navigating: boolean;
  continuous: boolean;
  retained?: ReturnType<typeof createTeachingSlideshow>;
  restorePage?: () => void;
  frame?: HTMLCanvasElement;
  media?: { page: number; revision: string; assets: Map<string, Promise<Blob | undefined>> };
  targetPage?: number;
  finishPage?: (error?: Error) => void;
};

/** UI only: authoritative teaching, drafts and paid media operations stay with Host. */
export function mountDeckwiseTeachingSidebar(
  binding: any,
  send: (type: string, payload: any, id?: string) => void,
  editorImages = false,
  route = routeNativeTeaching,
) {
  let imageTools: ReturnType<typeof createDeckwiseImageTools> | undefined;
  let lifecycle: ReturnType<typeof mountPanelContext> | undefined;
  let disposed = false,
    open = true,
    imagesOpen = false,
    busy = false,
    running = false;
  let nativeSlideshow = false;
  let writingManualPage = false;
  let projectingMotions = false;
  const projectedSources = new Set<string>();
  let context: Context | null = null,
    view: View | null = null;
  let actions: Action[] = [],
    baseline = '',
    draftRevision: string | null = null;
  let narrationDraft: NarrationDraft | undefined;
  let draftQueue = Promise.resolve(),
    draftError = '',
    draftInstruction = '',
    epoch = 0;
  const undoActions: string[] = [],
    redoActions: string[] = [];
  let readQueue = Promise.resolve();
  let renderedEditable = false;
  let selectedActionId: string | null = null;
  let draggedActionId: string | null = null;
  let statusText = '',
    statusError = false;
  let mediaWarnings: string[] = [];
  let models: Model[] = [],
    tasks: any[] = [];
  let panel: HTMLElement | null = null,
    nativeDocument: Document | null = null;
  let panelLayout: ReturnType<typeof createTeachingPanelLayout> | undefined;
  let previewAudio: HTMLMediaElement | null = null,
    previewUrl: string | null = null;
  let mediaLibrary: Media[] = [];
  let mediaAdoption: { key: string; actionId: string } | null = null;
  let saveTimer: ReturnType<typeof setTimeout> | undefined;
  let statusTimer: ReturnType<typeof setTimeout> | undefined;
  let attention: Awaited<ReturnType<typeof createTeachingAttentionPreview>> | null = null;
  let scheduler: InstanceType<
    Awaited<ReturnType<typeof createTeachingAttentionPreview>>['shared']['SpeechCueScheduler']
  > | null = null;
  let timeline: TimelinePreview | null = null,
    previewMode = 'idle';
  let currentSpeechDuration: number | null = null;
  let previewVideo: HTMLVideoElement | null = null;
  const timelineUrls: string[] = [];
  let timelineRun = 0;
  let previewRequest = 0;
  let restoreFocus: (() => void) | undefined;
  let refreshAfterAction = false;
  let lesson: LessonRun | null = null;
  let teachingSlideshow: ReturnType<typeof createTeachingSlideshow> | null = null;
  let startingSlideshow = false;
  let deferredCatalogs = false;
  const holdLessonFrame = (run: LessonRun, show: NonNullable<typeof teachingSlideshow>) => {
    const source = show.canvas.querySelector('canvas');
    if (!source?.width || !source.height) return;
    const frame = nativeDocument!.createElement('canvas');
    frame.width = source.width;
    frame.height = source.height;
    const drawing = frame.getContext('2d');
    if (!drawing) return;
    drawing.drawImage(source, 0, 0);
    frame.ariaHidden = 'true';
    frame.dataset.teachingLessonFrame = '';
    frame.style.cssText =
      'position:absolute;inset:0;width:100%;height:100%;object-fit:contain;object-position:top;pointer-events:none;';
    run.frame?.remove();
    run.frame = frame;
    run.cover.prepend(frame);
    run.cover.style.zIndex = '10001';
    run.cover.style.alignItems = 'end';
    run.cover.style.justifyContent = 'start';
    run.cover.querySelector('button')?.focus();
  };
  const preloadNextLessonPage = (run: LessonRun) => {
    if (!view || !hasNativeTeaching() || run.page >= run.total) return;
    const native = readNativeTeaching();
    if (!native || native.revision !== view.project.teachingRevision) return;
    const next = native.pages[run.page];
    const assets = new Map<string, Promise<Blob | undefined>>();
    run.media = { page: run.page + 1, revision: native.revision, assets };
    let remaining = 16 * 1024 * 1024;
    for (const action of next?.actions ?? []) {
      const id = action.audioAssetId ?? action.videoAssetId;
      if (typeof id !== 'string' || assets.has(id)) continue;
      const item = native.media.find((asset) => asset.id === id);
      if (!item || item.byteLength > remaining) continue;
      remaining -= item.byteLength;
      assets.set(
        id,
        nativeTeachingAudio(id).catch(() => undefined),
      );
    }
  };
  const stopAudio = (preserveLesson?: LessonRun) => {
    const retained = lesson !== preserveLesson ? lesson?.retained : undefined;
    if (lesson && lesson !== preserveLesson) {
      const cancelled = lesson;
      lesson = null;
      cancelled.restorePage?.();
      cancelled.cover.remove();
      cancelled.finishPage?.(
        new Error(getLanguage() === 'en' ? 'Full lesson playback stopped.' : '整课教学放映已停止'),
      );
    }
    const show = teachingSlideshow;
    if (preserveLesson && show) {
      if (preserveLesson.continuous) preserveLesson.cover.querySelector('button')?.focus();
      else holdLessonFrame(preserveLesson, show);
    }
    timelineRun++;
    timeline?.dispose();
    timeline = null;
    currentSpeechDuration = null;
    teachingSlideshow = null;
    const wasStarting = startingSlideshow;
    startingSlideshow = true;
    try {
      if (show && preserveLesson?.continuous) {
        show.dispose(true);
        preserveLesson.retained = show;
      } else show?.dispose();
      retained?.close();
    } finally {
      startingSlideshow = wasStarting;
    }
    previewVideo?.remove();
    previewVideo = null;
    previewMode = 'idle';
    timelineUrls.splice(0).forEach((url) => URL.revokeObjectURL(url));
    panel?.querySelector('[data-teaching-question]')?.remove();
    panel?.querySelectorAll('[data-playing]').forEach((node) => node.removeAttribute('data-playing'));
    renderControls();
    scheduler?.stop();
    scheduler = null;
    attention?.dispose();
    attention = null;
    if (previewAudio) {
      previewAudio.pause();
      previewAudio.removeAttribute('src');
      previewAudio.load();
      previewAudio.remove();
    }
    previewAudio = null;
    if (previewUrl) URL.revokeObjectURL(previewUrl);
    previewUrl = null;
  };
  const pending = new Map<string, Pending>();
  const localDrafts = new Map<string, { actions: Action[]; baseline: string }>();
  const onlineNative = route !== routeNativeTeaching;
  let stopNativeClicks: (() => void) | undefined;
  const page = () => view?.project.pages.find((entry) => entry.pageId === view?.pageId);
  const samePageOrder = (pages: View['project']['pages']) => {
    const shown = view?.project.pages;
    return shown?.length === pages.length && pages.every((entry, index) => entry.pageId === shown[index].pageId);
  };
  const needsQuestion = (entry: NonNullable<ReturnType<typeof page>>) =>
    !!entry.manualAssessment && !entry.actions.some((action) => action.id === entry.manualAssessment?.id);
  const changed = () => JSON.stringify(actions) !== baseline;
  const editable = () =>
    !!view && !view.readOnly && !context?.readOnly && !page()?.locked && !busy && !draftError && !lesson;
  const request = async (operation: string, args: any = {}, target = context): Promise<any> => {
    if (!target || disposed) throw new Error('Teaching context is unavailable');
    if (hasNativeTeaching() && !operation.startsWith('editor-image:')) {
      const native = await route(operation, args, target.page ?? 1);
      if (native && !(native.value as { nativeService?: boolean })?.nativeService) return native.value;
    }
    return new Promise<any>((resolve, reject) => {
      if (!target || disposed) return reject(new Error('Teaching context is unavailable'));
      const id = crypto.randomUUID();
      const timer = setTimeout(() => {
        pending.delete(id);
        reject(new Error('Teaching request timed out; check its status before retrying generation'));
      }, 60_000);
      pending.set(id, { resolve, reject, timer });
      send('document:teaching-request', { operation, args, context: target }, id);
    });
  };
  const scope = () => ({ viewId: view!.viewId, expectedTeachingRevision: view!.project.teachingRevision });
  const element = <K extends keyof HTMLElementTagNameMap>(tag: K, text?: string) => {
    const node = nativeDocument!.createElement(tag);
    if (text) node.textContent = text;
    return node;
  };
  const notice = (text: string, error = false) => {
    statusText = text;
    statusError = error;
    const showStatus = teachingSlideshow?.controls.querySelector('[data-show-status]');
    if (showStatus) {
      showStatus.setAttribute('role', error ? 'alert' : 'status');
      showStatus.textContent = text;
    }
    if (!panel) return;
    const node = panel.querySelector<HTMLElement>('[data-status]');
    if (node) {
      node.textContent = text;
      node.title = text;
      node.setAttribute('role', error ? 'alert' : 'status');
    }
  };
  const button = (text: string, action: () => void, disabled = false) => {
    const node = element('button', text);
    node.type = 'button';
    node.disabled = disabled;
    node.addEventListener('click', action);
    return node;
  };
  function renderMediaWarnings() {
    const status = panel?.querySelector('.teaching-statusbar [data-status]');
    status?.parentElement?.querySelector('.teaching-media-warning')?.remove();
    if (!status || !mediaWarnings.length) return;

    const warning = element('div');
    warning.className = 'teaching-media-warning';
    const details = element('div', mediaWarnings.join('\n\n'));
    details.id = 'deckwise-teaching-media-warning';
    details.className = 'teaching-media-warning-popup';
    details.tabIndex = 0;
    let pinned = false;
    const toggle = button(getLanguage() === 'en' ? 'Teaching media warning' : '教学媒体读取警告', () => {
      pinned = !pinned;
      show(pinned);
    });
    decorateTeachingButton(toggle, 'warning', true);
    toggle.removeAttribute('title');
    toggle.setAttribute('aria-controls', details.id);
    const show = (visible: boolean) => {
      details.hidden = !visible;
      toggle.setAttribute('aria-expanded', String(visible));
    };
    show(false);
    toggle.addEventListener('pointerenter', (event) => {
      if (event.pointerType !== 'touch') show(true);
    });
    warning.addEventListener('pointerleave', () => {
      if (!pinned) show(false);
    });
    warning.addEventListener('focusout', (event) => {
      if (warning.contains(event.relatedTarget as Node | null)) return;
      pinned = false;
      show(false);
    });
    warning.addEventListener('keydown', (event) => {
      if (event.key !== 'Escape' || details.hidden) return;
      event.preventDefault();
      pinned = false;
      toggle.focus();
      show(false);
    });
    warning.append(toggle, details);
    status.after(warning);
  }
  const run = async (operation: () => Promise<void>, lockPanel = true) => {
    if (busy || running) return;
    const token = epoch;
    running = true;
    if (panel && lockPanel) panel.inert = true;
    try {
      await operation();
    } catch (error) {
      if (token === epoch) notice(String(error), true);
    } finally {
      running = false;
      if (panel && lockPanel) panel.inert = false;
      restoreFocus?.();
      restoreFocus = undefined;
      if (token === epoch) renderControls();
      if (refreshAfterAction) {
        refreshAfterAction = false;
        queueMicrotask(() => lifecycle?.update());
      }
    }
  };
  function renderPreviewControls() {
    const controls = [
      ...(panel?.querySelectorAll<HTMLButtonElement>('[data-preview-command]') ?? []),
      ...(teachingSlideshow?.controls.querySelectorAll<HTMLButtonElement>('[data-preview-command]') ?? []),
    ];
    controls.forEach((node) => {
      node.hidden = ['pause', 'resume'].includes(node.dataset.previewCommand ?? '')
        ? !timeline
        : node.dataset.previewCommand === 'teacher' && previewMode !== 'waiting_interaction';
      switch (node.dataset.previewCommand) {
        case 'lesson':
        case 'show':
        case 'play': {
          const available =
            node.dataset.previewCommand === 'lesson'
              ? view?.project.pages.some((entry) => entry.actions.length || entry.manualAssessment)
              : actions.length || page()?.manualAssessment;
          node.disabled = !available || busy || running || !!draftError || !!timeline || nativeSlideshow || !!lesson;
          break;
        }
        case 'toggle': {
          const label =
            previewMode === 'paused'
              ? getLanguage() === 'en'
                ? 'Resume playback'
                : '继续播放'
              : getLanguage() === 'en'
                ? 'Pause playback'
                : '暂停播放';
          if (node.textContent !== label) {
            node.textContent = label;
            decorateTeachingButton(node, previewMode === 'paused' ? 'play' : 'pause', true);
          }
          node.disabled = !['playing', 'paused'].includes(previewMode);
          break;
        }
        case 'skip':
          node.disabled = previewMode !== 'playing' || currentSpeechDuration === null;
          break;
        case 'pause':
          node.disabled = previewMode !== 'playing';
          break;
        case 'resume':
          node.disabled = previewMode !== 'paused';
          break;
        case 'teacher':
          node.disabled = previewMode !== 'waiting_interaction';
          break;
      }
    });
  }
  function renderControls() {
    panelLayout?.sync(open);
    renderPreviewControls();
    panel?.querySelectorAll<HTMLButtonElement>('[data-teaching-history]').forEach((node) => {
      const entries = node.dataset.teachingHistory === 'undo' ? undoActions : redoActions;
      node.disabled = !editable() || running || ((!hasNativeTeaching() || onlineNative) && !entries.length);
    });
    panel?.querySelectorAll<HTMLButtonElement>('[data-adopt-media]').forEach((node) => {
      const select = panel?.querySelector<HTMLSelectElement>('[data-media-library]');
      node.disabled = !editable() || changed() || running || !!timeline || !select?.value;
    });
    panel
      ?.querySelectorAll<HTMLButtonElement>('[data-save]')
      .forEach((node) => (node.disabled = !editable() || !changed()));
  }
  const persistDraft = (nextActions = actions) => {
    if (!view || !context) return false;
    if (onlineNative) {
      actions = nextActions;
      localDrafts.set(view.pageId, { actions: structuredClone(actions), baseline });
      scheduleSave();
      renderControls();
      return true;
    }
    if (hasNativeTeaching()) {
      const current = readNativeTeaching()!;
      const target = deckwiseEditorBridge.getContext(binding);
      if (
        current.pages[(target.page ?? 1) - 1]?.pageId !== view.pageId ||
        current.revision !== view.project.teachingRevision
      ) {
        refresh();
        return false;
      }
      const updated = replaceNativeTeachingPage({
        documentId: current.documentId,
        expectedRevision: current.revision,
        pageId: view.pageId,
        actions: nextActions,
      });
      view.project.pages = updated.pages;
      view.project.teachingRevision = updated.revision;
      actions = structuredClone(updated.pages.find((p) => p.pageId === view!.pageId)!.actions);
      baseline = JSON.stringify(actions);
      notice(getLanguage() === 'en' ? 'Teaching changes are being saved to the PPT.' : '教学修改已进入原生保存流程');
      renderControls();
      return true;
    }
    actions = nextActions;
    localDrafts.set(view.pageId, { actions: structuredClone(actions), baseline: JSON.stringify(view.project) });
    const args = { viewId: view.viewId },
      target = context,
      content = structuredClone(actions);
    draftQueue = draftQueue
      .then(async () => {
        const result = await request(
          'draft:set',
          { ...args, expectedRevision: draftRevision, draft: { actions: content, instruction: draftInstruction } },
          target,
        );
        draftRevision = result.draft?.revision ?? null;
      })
      .catch((error) => {
        draftError = String(error);
        notice(
          getLanguage() === 'en'
            ? `Draft not saved: ${draftError}. Keep this editor open.`
            : `草稿未保存：${draftError}。请保留当前编辑器。`,
          true,
        );
      });
    notice(getLanguage() === 'en' ? 'Teaching changed. Autosaving…' : '教学已修改，正在自动保存…');
    scheduleSave();
    renderControls();
    return true;
  };
  const remember = (entries: string[], content: string) => {
    entries.push(content);
    // shortcut: draft undo is bounded to 20 edits and 4 Mi UTF-16 units; durable history belongs to Host.
    while (entries.length > 20 || entries.reduce((size, entry) => size + entry.length, 0) > 4 * 1024 * 1024)
      entries.shift();
  };
  const edit = (next: Action[], redraw = true) => {
    if (!editable() || JSON.stringify(next) === JSON.stringify(actions)) return false;
    const native = next.filter((action) => action.type === 'native_animation');
    if (native.some((action, index) => action.stepIndex !== index)) {
      notice(
        getLanguage() === 'en'
          ? 'Keep PPT animations in their original order. You can place narration, music, or pauses between them. To unlink an animation, use Remove animation links.'
          : '请保持 PPT 动画的原始顺序；可将讲解、音乐、停顿移到动画之间。删除绑定请使用「移除动画绑定」。',
        true,
      );
      return false;
    }
    stopAudio();
    if (!hasNativeTeaching() || onlineNative) remember(undoActions, JSON.stringify(actions));
    redoActions.length = 0;
    if (!persistDraft(next)) return false;
    if (redraw) render();
    return true;
  };
  const changeHistory = (undo: boolean) => {
    if (!editable() || running) return;
    if (hasNativeTeaching() && !onlineNative) {
      stopAudio();
      nativeTeachingHistory(undo);
      void load(deckwiseEditorBridge.getContext(binding));
      return;
    }
    const from = undo ? undoActions : redoActions,
      to = undo ? redoActions : undoActions;
    if (!from.length) return;
    stopAudio();
    remember(to, JSON.stringify(actions));
    actions = JSON.parse(from.pop()!);
    persistDraft();
    render();
    notice(
      undo
        ? getLanguage() === 'en'
          ? 'Undid unsaved teaching changes.'
          : '已撤销未保存的教学修改'
        : getLanguage() === 'en'
          ? 'Redid unsaved teaching changes.'
          : '已重做未保存的教学修改',
    );
  };
  const applyView = async (next: View, preserveLesson?: LessonRun, preserveHistory = false) => {
    if (!preserveHistory) undoActions.length = redoActions.length = 0;
    if (view?.pageId !== next.pageId) selectedActionId = null;
    if (narrationDraft?.pageId !== next.pageId) narrationDraft = undefined;
    view = next;
    actions = structuredClone(page()!.actions);
    baseline = JSON.stringify(actions);
    const recovered = await request('draft:get', { viewId: view.viewId });
    if (view !== next) throw new Error('Teaching page changed while loading its draft');
    draftRevision = recovered.draft?.revision ?? null;
    draftInstruction = recovered.draft?.instruction ?? '';
    draftError = '';
    if (recovered.draft) {
      if (JSON.stringify(recovered.draft.baseline) !== JSON.stringify(next.project)) {
        draftError =
          getLanguage() === 'en'
            ? 'Unsaved changes conflict with the current version. Discard the draft to continue with the saved version.'
            : '未保存修改与当前版本冲突。可删除草稿，继续使用已保存内容。';
      } else {
        actions = recovered.draft.actions;
        draftError = '';
        localDrafts.delete(next.pageId);
      }
    }
    const local = localDrafts.get(next.pageId);
    if (local) {
      if (local.baseline === (onlineNative ? baseline : JSON.stringify(next.project))) actions = local.actions;
      else {
        if (onlineNative) actions = local.actions;
        draftError =
          getLanguage() === 'en'
            ? 'Unsaved changes conflict with the current version. Discard the draft to continue with the saved version.'
            : '未保存修改与当前版本冲突。可删除草稿，继续使用已保存内容。';
      }
    }
    render(preserveLesson);
  };
  // Selection and save callbacks can renew the binding while the Host parses saved bytes.
  const openTeaching = async (target: Context, isCurrent = () => true) => {
    for (let attempt = 0; ; attempt++) {
      let data: View | undefined, failure: unknown;
      try {
        data = await request('open', {}, target);
      } catch (error) {
        failure = error;
      }
      if (disposed) throw new Error('Teaching editor closed');
      // A queued read already owns the newer context; do not retry it from the obsolete read too.
      if (!isCurrent()) throw new Error('Teaching page superseded');
      const current = deckwiseEditorBridge.getContext(binding);
      if (
        attempt < 2 &&
        current.page === target.page &&
        !current.readOnly &&
        current.editGeneration !== target.editGeneration
      ) {
        target = current;
        continue;
      }
      if (failure) throw failure;
      return { data: data!, target };
    }
  };
  let readingRevision: string | undefined;
  const load = async (next: Context, preserveLesson?: LessonRun, retryMediaRead = true) => {
    clearTimeout(saveTimer);
    const token = ++epoch;
    try {
      const native = readNativeTeaching();
      const samePage =
        !!view && (native ? native.pages[(next.page ?? 1) - 1]?.pageId === view.pageId : view.pageNumber === next.page);
      const selectionRefresh = samePage && context?.editGeneration !== next.editGeneration;
      stopAudio(preserveLesson);
      context = next;
      busy = true;
      if (!samePage) {
        undoActions.length = redoActions.length = 0;
        tasks = [];
        models = [];
        mediaLibrary = [];
        mediaAdoption = null;
        mediaWarnings = [];
        renderMediaWarnings();
        notice(getLanguage() === 'en' ? 'Loading this slide’s narration…' : '正在读取本页讲解…');
        if (native && view) {
          view = null;
          actions = [];
          baseline = '[]';
          narrationDraft = undefined;
          draftError = '';
          render(preserveLesson);
        }
      }
      if (!view)
        notice(
          getLanguage() === 'en'
            ? 'Syncing the PPT and loading teaching for this slide…'
            : '正在同步 PPT 并读取本页教学…',
        );
      await draftQueue;
      const opening = readQueue.then(() => {
        if (disposed || token !== epoch) throw new Error('Teaching page superseded');
        return openTeaching(next, () => token === epoch);
      });
      readQueue = opening.then(
        () => {},
        () => {},
      );
      const { data, target } = await opening;
      if (disposed || token !== epoch) return;
      // Do not redirect an in-flight read to a newly selected slide.
      const current = deckwiseEditorBridge.getContext(binding);
      if (current.page !== target.page || current.editGeneration !== target.editGeneration) {
        busy = false;
        queueMicrotask(() => lifecycle?.update());
        return;
      }
      context = target;
      // Selection changes renew the Host binding, not the authored timeline or its form.
      if (
        selectionRefresh &&
        renderedEditable &&
        !lesson &&
        view?.project.source?.sha256 &&
        data.pageId === view.pageId &&
        JSON.stringify({ ...data, viewId: undefined }) === JSON.stringify({ ...view, viewId: undefined })
      ) {
        view = data;
        busy = false;
        renderControls();
        return;
      }
      if (
        native &&
        view?.pageId === data.pageId &&
        view?.project.teachingRevision === data.project.teachingRevision &&
        samePageOrder(data.project.pages) &&
        (!deferredCatalogs || preserveLesson)
      ) {
        view = data;
        busy = false;
        renderControls();
        return;
      }
      await applyView(data, preserveLesson);
      busy = false;
      statusText = [
        changed() ? (getLanguage() === 'en' ? 'Restored this slide’s unsaved draft.' : '已恢复本页未保存草稿') : '',
        ...(data.saveWarnings ?? []),
      ]
        .filter(Boolean)
        .join('；');
      statusError = false;
      mediaWarnings = [];
      render(preserveLesson);
      if (changed() && !draftError) scheduleSave();
      if (preserveLesson && lesson === preserveLesson) {
        deferredCatalogs = true;
        return;
      }
      if (
        !onlineNative &&
        !data.readOnly &&
        !target.readOnly &&
        !preserveLesson &&
        !changed() &&
        data.project.taskType === 'scene' &&
        actions.some(
          (a) =>
            a.type === 'speech' &&
            a.visualCues?.some(
              (c: AttentionCue) => c.effect?.type === 'element_animation' && !c.trigger && !c.nativeAnimation,
            ),
        )
      ) {
        const key = `${data.project.source?.sha256}/${data.pageId}/${data.project.teachingRevision}`;
        if (!projectedSources.has(key)) {
          projectingMotions = true;
          try {
            const shared = await loadTeachingPreviewRuntime();
            if (disposed || token !== epoch || changed() || view?.viewId !== data.viewId) return;
            projectedSources.add(key);
            if (integrateGeneratedNativeMotions(data.pageNumber, actions, data.teachingObjects ?? [], shared)) {
              const currentContext = deckwiseEditorBridge.getContext(binding);
              const { data: saved, target } = await openTeaching(currentContext);
              if (disposed || token !== epoch) return;
              if (deckwiseEditorBridge.getContext(binding).page !== data.pageNumber)
                throw new Error('Teaching page changed during native animation save');
              context = target;
              await applyView(saved);
              notice(
                getLanguage() === 'en'
                  ? 'Teaching animations were saved to the PPT. Edit them on the Animations tab.'
                  : '教学动画已写入 PPT，可在「动画」菜单编辑。',
              );
            }
          } catch (error) {
            notice(
              getLanguage() === 'en'
                ? `Could not sync PPT animations: ${String(error)}`
                : `PPT 动画同步未完成：${String(error)}`,
              true,
            );
          } finally {
            projectingMotions = false;
            if (!disposed) lifecycle?.update();
          }
        }
      }
      deferredCatalogs = false;
      const owner = view!.viewId;
      const results = await Promise.allSettled([
        request('tts:models', scope()),
        request('tts:list', scope()),
        request('media:list', scope()),
      ]);
      if (disposed || token !== epoch || view?.viewId !== owner) return;
      const catalogs = ['teachingVoiceModels', 'teachingVoiceTasks', 'teachingMediaLibrary'] as const;
      const failedCatalogs = new Map<string, string[]>();
      results.forEach((result, index) => {
        if (result.status !== 'rejected') return;
        const operation = ['tts:models', 'tts:list', 'media:list'][index];
        const reason = String(result.reason instanceof Error ? result.reason.message : result.reason).slice(0, 500);
        console.warn('[teaching-media-read]', operation, reason);
        const names = failedCatalogs.get(reason) ?? [];
        names.push(t(catalogs[index]));
        failedCatalogs.set(reason, names);
      });
      // Retry reads once from a fresh binding; never replay paid submissions or discard edits.
      if (
        failedCatalogs.size &&
        retryMediaRead &&
        !changed() &&
        !lesson &&
        !running &&
        !timeline &&
        !previewAudio &&
        !teachingSlideshow &&
        !panel?.contains(nativeDocument?.activeElement ?? null)
      ) {
        notice(`${t('teachingMediaReload')}…`);
        await load(deckwiseEditorBridge.getContext(binding), preserveLesson, false);
        return;
      }
      if (results[0].status === 'fulfilled') models = results[0].value;
      if (results[1].status === 'fulfilled') tasks = results[1].value;
      if (results[2].status === 'fulfilled' && Array.isArray(results[2].value)) mediaLibrary = results[2].value;
      if (preserveLesson && lesson === preserveLesson) render(preserveLesson);
      else if (
        !lesson &&
        !running &&
        !timeline &&
        !previewAudio &&
        !teachingSlideshow &&
        !changed() &&
        !panel?.contains(nativeDocument?.activeElement ?? null)
      )
        render();
      mediaWarnings = Array.from(failedCatalogs, ([reason, names]) =>
        t('teachingMediaReadFailed', { catalog: names.join(getLanguage() === 'en' ? ', ' : '、'), reason }),
      );
      renderMediaWarnings();
    } catch (error) {
      if (token === epoch) {
        busy = false;
        view = null;
        mediaWarnings = [];
        render(preserveLesson);
        notice(String(error), true);
      }
    }
  };
  const saveCurrent = async () => {
    clearTimeout(saveTimer);
    if (!view || !context)
      throw new Error(getLanguage() === 'en' ? 'Teaching for this slide is still loading.' : '教学页面尚未就绪');
    if (draftError) throw new Error(draftError);
    if (!changed()) return;
    if (view.readOnly || context.readOnly) throw new Error('当前课件为只读，无法保存教学修改');
    if (page()?.locked)
      throw new Error(
        getLanguage() === 'en'
          ? 'This slide is locked. Teaching changes cannot be saved.'
          : '本页已锁定，无法保存教学修改',
      );
    const target = context,
      currentView = view,
      content = structuredClone(actions),
      token = epoch;
    const active = nativeDocument?.activeElement;
    const narration = active?.tagName === 'TEXTAREA' ? (active as HTMLTextAreaElement) : null;
    const actionId = narration?.closest<HTMLElement>('[data-action-id]')?.dataset.actionId;
    const selection = narration
      ? ([narration.selectionStart, narration.selectionEnd, narration.selectionDirection] as const)
      : null;
    const scrollTop = panel?.scrollTop ?? 0;
    // Preview preparation normally leaves Stop available; committing must also block edits.
    const savingPanel = panel;
    if (savingPanel) savingPanel.inert = true;
    try {
      notice(getLanguage() === 'en' ? 'Saving teaching for this slide…' : '正在保存本页教学…');
      await draftQueue;
      if (draftError) throw new Error(draftError);
      if (token !== epoch)
        throw new Error(
          getLanguage() === 'en'
            ? 'The slide changed. Try again on the current slide.'
            : '教学页面已切换，请在当前页重试',
        );
      const next = await request('write', { ...scope(), actions: content }, target);
      if (token !== epoch)
        throw new Error(
          getLanguage() === 'en'
            ? 'The slide changed. Try again on the current slide.'
            : '教学页面已切换，请在当前页重试',
        );
      // A pending field blur may arrive while the previous snapshot is being saved.
      const retainNewerEdits = () => {
        if (JSON.stringify(actions) === JSON.stringify(content)) return false;
        view = next;
        baseline = JSON.stringify(page()!.actions);
        persistDraft();
        return true;
      };
      await draftQueue;
      if (token !== epoch)
        throw new Error(
          getLanguage() === 'en'
            ? 'The slide changed. Try again on the current slide.'
            : '教学页面已切换，请在当前页重试',
        );
      if (retainNewerEdits()) return;
      const clearing = draftQueue.then(async () => {
        const result = await request(
          'draft:set',
          { viewId: currentView.viewId, expectedRevision: draftRevision, draft: null },
          target,
        );
        draftRevision = result.draft?.revision ?? null;
      });
      // Draft edits arriving during clear must use the revision returned by that clear.
      draftQueue = clearing.then(
        () => {},
        () => {},
      );
      await clearing;
      await draftQueue;
      if (token !== epoch)
        throw new Error(
          getLanguage() === 'en'
            ? 'The slide changed. Try again on the current slide.'
            : '教学页面已切换，请在当前页重试',
        );
      if (retainNewerEdits()) return;
      localDrafts.delete(currentView.pageId);
      await applyView(next, undefined, true);
      if (panel) panel.scrollTop = scrollTop;
      if (actionId && selection)
        restoreFocus = () => {
          if (
            token !== epoch ||
            disposed ||
            (nativeDocument?.activeElement && panel?.contains(nativeDocument.activeElement))
          )
            return;
          const input = [...(panel?.querySelectorAll<HTMLElement>('[data-teaching-inspector]') ?? [])]
            .find((card) => card.dataset.actionId === actionId)
            ?.querySelector('textarea');
          input?.focus({ preventScroll: true });
          input?.setSelectionRange(...selection);
        };
      notice(getLanguage() === 'en' ? 'Teaching saved for this slide.' : '本页教学已保存');
    } finally {
      if (savingPanel) savingPanel.inert = false;
    }
  };
  const save = () => void run(saveCurrent, false);
  const discardChanges = async () => {
    if (!view || !context) return;
    clearTimeout(saveTimer);
    const current = view,
      target = context,
      token = epoch;
    await draftQueue;
    if (disposed || token !== epoch) return;
    const result = await request(
      'draft:set',
      { viewId: current.viewId, expectedRevision: draftRevision, draft: null },
      target,
    );
    if (disposed || token !== epoch) return;
    stopAudio();
    localDrafts.delete(current.pageId);
    draftRevision = result.draft?.revision ?? null;
    draftError = draftInstruction = '';
    undoActions.length = redoActions.length = 0;
    actions = structuredClone(page()!.actions);
    baseline = JSON.stringify(actions);
    notice(getLanguage() === 'en' ? 'Draft discarded. Showing saved teaching.' : '已删除草稿，当前显示已保存内容');
    render();
  };
  function scheduleSave() {
    clearTimeout(saveTimer);
    if (view?.readOnly || context?.readOnly) return;
    saveTimer = setTimeout(() => {
      if (disposed || !changed() || draftError || view?.readOnly || context?.readOnly || page()?.locked) return;
      if (
        busy ||
        running ||
        timeline ||
        previewAudio ||
        attention ||
        teachingSlideshow ||
        panel?.querySelector('[data-cue-form]:not([hidden])')
      ) {
        scheduleSave();
        return;
      }
      save();
    }, 1200);
  }
  const pollTasks = () => {
    clearTimeout(statusTimer);
    statusTimer = setTimeout(async () => {
      if (disposed || !open) return;
      if (!view || busy || running || changed() || previewAudio || timeline || teachingSlideshow || startingSlideshow) {
        pollTasks();
        return;
      }
      const token = epoch;
      const waiting = tasks.filter(
        (task) =>
          task.phase === 'submission-unknown' ||
          (task.phase === 'submitted' && !['ready', 'failed', 'cancelled'].includes(task.task?.state)),
      );
      try {
        for (const task of waiting) {
          const next = await request('tts:status', { ...scope(), intentId: task.intentId });
          if (token !== epoch || disposed) return;
          tasks = tasks.map((entry) => (entry.intentId === next.intentId ? next : entry));
        }
        if (
          !busy &&
          !running &&
          !changed() &&
          !lesson &&
          !previewAudio &&
          !timeline &&
          !teachingSlideshow &&
          !startingSlideshow &&
          waiting.length &&
          !panel?.contains(nativeDocument?.activeElement ?? null)
        )
          render();
      } catch (error) {
        if (token === epoch)
          notice(
            getLanguage() === 'en'
              ? `Could not check voice status: ${String(error)}`
              : `语音状态检查失败：${String(error)}`,
            true,
          );
      } finally {
        if (!disposed) pollTasks();
      }
    }, 10_000);
  };
  const refresh = () => {
    try {
      if (mediaWarnings.length) deferredCatalogs = true;
      void load(deckwiseEditorBridge.getContext(binding));
    } catch (error) {
      notice(String(error), true);
    }
  };

  const previewAttention = async (isCurrent = () => true, slideshow?: HTMLElement) => {
    if (nativeSlideshow && !slideshow)
      throw new Error(
        getLanguage() === 'en'
          ? 'Exit the native slideshow before previewing teaching cues.'
          : '请先退出原生幻灯片放映，再预览教学提示',
      );
    const runId = timelineRun;
    if (!view || (!onlineNative && !view.project.source?.sha256) || !nativeDocument)
      throw new Error(
        getLanguage() === 'en'
          ? 'Reload this slide’s teaching to get the current source.'
          : '请重新读取本页教学以获取当前来源',
      );
    const token = epoch;
    const next = await createTeachingAttentionPreview({
      doc: nativeDocument,
      page: view.pageNumber,
      sourceSha256: view.project.source?.sha256,
      objects: view.teachingObjects ?? [],
      slideshow,
      onError: (error) => {
        stopAudio();
        notice(error.message, true);
      },
    });
    if (disposed || token !== epoch || runId !== timelineRun || (nativeSlideshow && !slideshow) || !isCurrent()) {
      next.dispose();
      throw new Error(getLanguage() === 'en' ? 'The teaching preview slide changed.' : '教学预览页面已变化');
    }
    attention = next;
    return next;
  };

  const playTimeline = (inSlideshow = false, preserveLesson?: LessonRun) =>
    run(async () => {
      if (nativeSlideshow && !preserveLesson?.retained)
        throw new Error(
          getLanguage() === 'en'
            ? 'Exit the native slideshow before previewing the teaching timeline.'
            : '请先退出原生幻灯片放映，再预览教学时间轴',
        );
      const requestId = previewRequest;
      if (changed()) await saveCurrent();
      if (requestId !== previewRequest || (nativeSlideshow && !preserveLesson?.retained) || disposed) return;
      if (!view || draftError)
        throw new Error(getLanguage() === 'en' ? 'Teaching for this slide is still loading.' : '教学页面尚未就绪');
      const current = page();
      if (current && needsQuestion(current))
        throw new Error(
          getLanguage() === 'en' ? 'Save the question to preview this slide.' : '请先保存题目，再预览本页',
        );
      const content = structuredClone(actions),
        token = epoch;
      const speechIds = content.filter((action) => action.type === 'speech').map((action) => action.id);
      let speechSegment: HTMLSpanElement | undefined;
      if (
        content.some(
          (node) =>
            !['speech', 'audio_clip', 'video_clip', 'delay', 'native_animation'].includes(node.type) &&
            !(
              node.type === 'interaction_checkpoint' &&
              ['teacher_continue', 'chapter_summary'].includes(node.checkpointKind)
            ),
        )
      )
        throw new Error(
          getLanguage() === 'en'
            ? 'This slide contains an unsupported interaction or a video that has not been generated. Finish preparing it or use the lesson player in Advanced Teaching Tools.'
            : '本页包含尚未接入的互动或未生成的视频，请先完成准备或使用高级教学工具中的教学播放器',
        );
      for (const entry of content)
        for (const cue of entry.visualCues ?? []) {
          if (
            cue.trigger?.kind === 'text' &&
            (cue.trigger.stale ||
              cue.trigger.audioAssetId !== entry.audioAssetId ||
              entry.text.slice(cue.trigger.start, cue.trigger.end) !== cue.trigger.text)
          )
            throw new Error(t('teachingTimingMarkRequired'));
        }
      const nativeNodes = content.filter((node) => node.type === 'native_animation');
      if (
        !inSlideshow &&
        hasNativeTeaching() &&
        (nativeNodes.length ||
          content.some((node) =>
            node.visualCues?.some((cue: AttentionCue) => cue.effect?.type === 'element_animation'),
          ))
      )
        inSlideshow = true;
      if (nativeNodes.length && !inSlideshow)
        throw new Error(
          getLanguage() === 'en'
            ? 'This slide has linked PPT animations. Use Slide Show to preview the full timeline.'
            : '本页已绑定 PPT 动画，请使用「幻灯片放映」预览完整时间轴',
        );
      if (
        nativeNodes.some(
          (node, index) =>
            node.version !== 1 ||
            node.stepIndex !== index ||
            (!onlineNative && node.sourceSha256 !== view!.project.source?.sha256),
        )
      )
        throw new Error(
          getLanguage() === 'en'
            ? 'PPT animation links are out of date. Link the current saved slide again.'
            : 'PPT 动画绑定已过期，请重新绑定已保存的当前页',
        );
      if (nativeNodes.length) {
        assertNativeTeachingAnimations(view!.pageNumber);
        if (!onlineNative && deckwisePageLineage.context()?.sourceSha256 !== view!.project.source?.sha256)
          throw new Error(
            getLanguage() === 'en'
              ? 'Save and reopen this PPT before starting the slideshow.'
              : '请保存并重新打开当前 PPT 后放映',
          );
        const { effects, slide } = inspectTeachingAnimations(
          view!.pageNumber,
          false,
          'bound',
          preserveLesson?.retained?.canvas,
        );
        if (effects.length !== nativeNodes.length)
          throw new Error(
            getLanguage() === 'en'
              ? 'PPT animation steps changed. Link them again.'
              : 'PPT 动画步骤数量已变化，请重新绑定',
          );
        const nativeTargets = new Set(effects.map((effect) => effect.getObjectId()));
        const revealed = new Set<string>();
        for (const action of content) {
          if (action.type === 'native_animation') revealed.add(effects[action.stepIndex].getObjectId());
          for (const cue of action.visualCues ?? []) {
            const effect = cue.effect;
            if (!effect || !['highlight', 'spotlight', 'element_animation'].includes(effect.type)) continue;
            const ids =
              effect.type === 'highlight' ? effect.elementIds : [effect.elementId, ...(effect.elementIds ?? [])];
            for (const id of ids) {
              const target = attentionTarget(slide.cSld.spTree, view!.teachingObjects ?? [], id);
              if (!target.Id)
                throw new Error(
                  getLanguage() === 'en'
                    ? 'The teaching cue target is missing its native object ID.'
                    : '教学提示目标缺少原生对象标识',
                );
              for (
                let shape: typeof target | undefined = target;
                shape;
                shape = shape.group as typeof target | undefined
              ) {
                if (
                  shape.Id &&
                  nativeTargets.has(shape.Id) &&
                  (effect.type === 'element_animation' || !revealed.has(shape.Id))
                )
                  throw new Error(
                    getLanguage() === 'en'
                      ? 'Place highlights and spotlights after the object’s PPT entrance animation. Add only one teaching animation per object.'
                      : '请将高亮或聚光讲解放到对象的 PPT 入场动画之后；同一对象不能重复添加教学动画',
                  );
              }
            }
          }
        }
      }
      stopAudio(preserveLesson);
      const runId = timelineRun;
      const isCurrent = () => token === epoch && runId === timelineRun && !disposed;
      notice(getLanguage() === 'en' ? 'Loading this slide’s narration and media…' : '正在读取本页已有讲解与媒体…');
      let schedule: ReturnType<typeof prepareSpeechNativeSchedule>;
      try {
        const shared = await loadTeachingPreviewRuntime();
        if (!isCurrent()) return;
        const legacyMotions =
          inSlideshow &&
          content.every((action) =>
            (action.visualCues ?? []).every(
              (cue: AttentionCue) =>
                cue.effect?.type !== 'element_animation' || (!cue.trigger && !cue.nativeAnimation && cue.atMs === 0),
            ),
          )
            ? nativeSpeechMotionSteps(
                view!.pageNumber,
                content,
                view!.teachingObjects ?? [],
                shared,
                preserveLesson?.retained?.canvas,
              )
            : undefined;
        const needsNativeSchedule =
          inSlideshow ||
          content.some((action) =>
            (action.visualCues ?? []).some((cue: AttentionCue) => cue.trigger || cue.nativeAnimation),
          );
        schedule =
          !legacyMotions && needsNativeSchedule
            ? prepareSpeechNativeSchedule(view!.pageNumber, content, view!.teachingObjects ?? [], shared)
            : undefined;
        if (schedule && !inSlideshow) throw new Error(t('teachingAnimationSlideshowRequired'));
        const motionSteps = schedule?.motions ?? legacyMotions ?? [];
        const stepCount = nativeNodes.length || motionSteps.length;
        const nodes: Array<Record<string, unknown>> = [];
        let bytesTotal = 0;
        for (const action of content) {
          if (action.type === 'native_animation') {
            nodes.push(action);
            continue;
          }
          if (action.type === 'delay') {
            nodes.push({ id: action.id, type: 'delay', durationMs: action.durationMs });
            continue;
          }
          if (action.type === 'interaction_checkpoint') {
            nodes.push(structuredClone(action));
            continue;
          }
          if (action.type === 'speech' && !action.audioAssetId)
            throw new Error(
              getLanguage() === 'en'
                ? 'Generate the missing narration audio for this slide first.'
                : '本页部分讲解尚未生成语音，请先完成语音生成',
            );
          const media = preserveLesson?.media;
          const cached =
            media?.page === view!.pageNumber && media.revision === view!.project.teachingRevision
              ? await media.assets.get(action.audioAssetId ?? action.videoAssetId)
              : undefined;
          if (!isCurrent()) return;
          const audio = cached
            ? { bytes: await cached.arrayBuffer(), mimeType: cached.type }
            : await request(
                action.type === 'speech' ? 'tts:preview' : 'media:preview',
                { ...scope(), actionId: action.id },
                preserveLesson?.continuous && context ? { ...context, page: view!.pageNumber } : context,
              );
          if (!isCurrent()) return;
          bytesTotal += audio.bytes.byteLength;
          if (bytesTotal > 256 * 1024 * 1024)
            throw new Error(
              getLanguage() === 'en'
                ? 'This slide’s media exceeds the local preview limit.'
                : '本页媒体超过本地预览大小限制',
            );
          const url = URL.createObjectURL(new Blob([audio.bytes], { type: audio.mimeType }));
          timelineUrls.push(url);
          nodes.push(
            action.type === 'video_clip'
              ? { id: action.id, type: 'video_clip', videoUrl: url }
              : {
                  id: action.id,
                  type: action.type,
                  text: action.text,
                  audioAssetId: action.audioAssetId,
                  audioUrl: url,
                  pauseAfterMs: action.pauseAfterMs,
                },
          );
        }
        if (inSlideshow) {
          startingSlideshow = true;
          try {
            const retained = preserveLesson?.retained;
            teachingSlideshow = createTeachingSlideshow({
              doc: nativeDocument!,
              page: view!.pageNumber,
              retained,
              timelineStepCount: stepCount || undefined,
              generatedMotions: true,
              online: onlineNative,
              schedule,
              onReady: () => {
                if (isCurrent()) {
                  if (preserveLesson) {
                    preserveLesson.frame?.remove();
                    preserveLesson.frame = undefined;
                    preserveLesson.cover.style.zIndex = '9999';
                    setTimeout(() => {
                      if (!isCurrent()) return;
                      try {
                        preloadNextLessonPage(preserveLesson);
                      } catch {
                        // Normal media reads still validate the asset during playback.
                      }
                    }, 0);
                  }
                  void startTeaching().catch((error) => {
                    if (isCurrent()) {
                      stopAudio();
                      notice(String(error), true);
                    }
                  });
                }
              },
              onExit: () => {
                if (isCurrent()) {
                  stopAudio();
                  notice(getLanguage() === 'en' ? 'Teaching slideshow stopped.' : '教学放映已停止');
                }
              },
              onError: (error) => {
                if (isCurrent()) {
                  stopAudio();
                  notice(error.message, true);
                }
              },
            });
            if (retained && preserveLesson) {
              preserveLesson.retained = undefined;
              preserveLesson.frame?.remove();
              preserveLesson.frame = undefined;
              preserveLesson.cover.style.zIndex = '9999';
            }
          } finally {
            startingSlideshow = false;
          }
          const controls = teachingSlideshow.controls;
          const transport = element('div');
          transport.dataset.playbackTransport = '';
          const pages = element('div');
          pages.dataset.playbackPages = '';
          pages.setAttribute('role', 'group');
          pages.setAttribute('aria-label', getLanguage() === 'en' ? 'Slideshow navigation' : '幻灯片翻页');
          const pageCount = element('span', `${view!.pageNumber} / ${view!.project.pages.length}`);
          pageCount.setAttribute(
            'aria-label',
            getLanguage() === 'en'
              ? `Slide ${view!.pageNumber} of ${view!.project.pages.length}`
              : `第 ${view!.pageNumber} 页，共 ${view!.project.pages.length} 页`,
          );
          const navigate = (number: number) => {
            if (number < 1 || number > view!.project.pages.length) return;
            if (lesson) {
              const current = lesson;
              if (current.navigating || current.targetPage !== undefined) return;
              current.targetPage = number;
              const finish = current.finishPage;
              stopAudio(current);
              finish?.();
            } else {
              stopAudio();
              void playLesson(number);
            }
          };
          for (const [label, command, action, icon] of [
            [
              getLanguage() === 'en' ? 'Previous slide' : '上一页',
              'previous',
              () => navigate(view!.pageNumber - 1),
              'previous',
            ],
            [
              getLanguage() === 'en' ? 'Pause playback' : '暂停播放',
              'toggle',
              () => {
                if (previewMode === 'paused') {
                  if (!stepCount) teachingSlideshow?.resume();
                  timeline?.resume();
                } else {
                  if (!stepCount) teachingSlideshow?.pause();
                  timeline?.pause();
                }
              },
              'pause',
            ],
            [
              getLanguage() === 'en' ? 'Skip to next sentence' : '跳到下一句',
              'skip',
              () => {
                if (previewMode === 'playing' && currentSpeechDuration !== null) timeline?.seek(currentSpeechDuration);
              },
              'continue',
            ],
            [
              getLanguage() === 'en' ? 'Replay slide' : '重播本页',
              'replay',
              () => navigate(view!.pageNumber),
              'replay',
            ],
            [getLanguage() === 'en' ? 'Next slide' : '下一页', 'next', () => navigate(view!.pageNumber + 1), 'next'],
            [
              getLanguage() === 'en' ? 'Teacher continues' : '教师继续',
              'teacher',
              () => timeline?.continueTeacher(),
              'continue',
            ],
          ] as const) {
            const control = button(label, action);
            control.dataset.previewCommand = command;
            decorateTeachingButton(control, icon, command !== 'teacher');
            control.disabled =
              command === 'previous'
                ? view!.pageNumber === 1
                : command === 'next'
                  ? view!.pageNumber === view!.project.pages.length
                  : false;
            if (command === 'previous' || command === 'next') pages.append(control);
            else transport.append(control);
          }
          pages.firstElementChild!.after(pageCount);
          const seekBar = element('div');
          seekBar.dataset.playbackSeek = '';
          speechSegment = element('span');
          speechSegment.dataset.playbackSpeech = '';
          speechSegment.setAttribute('aria-live', 'polite');
          speechSegment.hidden = true;
          const range = element('input');
          range.type = 'range';
          range.min = '0';
          range.max = '0';
          range.value = '0';
          range.step = '10';
          range.disabled = true;
          range.setAttribute(
            'aria-label',
            getLanguage() === 'en' ? 'Current narration or media progress' : '当前讲解或媒体进度',
          );
          const time = element('output', '0:00 / 0:00');
          time.setAttribute('role', 'timer');
          time.setAttribute('aria-label', getLanguage() === 'en' ? 'Current media time' : '当前媒体时间');
          const seek = (ms: number) => timeline?.seek(Math.max(Number(range.min), Math.min(Number(range.max), ms)));
          range.addEventListener('input', () => seek(Number(range.value)));
          const forward = button(
            getLanguage() === 'en' ? 'Skip forward 5 seconds' : '快进 5 秒',
            () => seek(Number(range.value) + 5000),
            true,
          );
          decorateTeachingButton(forward, 'forward', true);
          forward.dataset.previewCommand = 'forward';
          seekBar.append(speechSegment, range, forward, time);
          const exit = decorateTeachingButton(
            button(getLanguage() === 'en' ? 'Exit teaching slideshow' : '退出教学放映', () => {
              stopAudio();
              notice(getLanguage() === 'en' ? 'Teaching slideshow stopped.' : '教学放映已停止');
            }),
            'close',
            true,
          );
          exit.dataset.previewCommand = 'exit';
          const status = element('span');
          status.dataset.showStatus = '';
          status.setAttribute('role', 'status');
          controls.append(transport, seekBar, pages, exit, status);
          notice(
            nativeNodes.length
              ? getLanguage() === 'en'
                ? 'Playing PPT animations and narration automatically along the teaching timeline.'
                : '正在按教学时间轴自动放映 PPT 动画与讲解'
              : getLanguage() === 'en'
                ? 'Playing narration and native animations. Linked animations follow the narration.'
                : '正在播放讲解与原生动画；已关联的动画跟随讲解播放',
          );
          renderPreviewControls();
        } else await startTeaching();
        async function startTeaching() {
          if (
            content.some((action) =>
              action.visualCues?.some((cue: AttentionCue) => ['highlight', 'spotlight'].includes(cue.effect?.type)),
            )
          )
            await previewAttention(isCurrent, teachingSlideshow?.canvas);
          if (!isCurrent()) return;
          if (content.some((a) => a.type === 'video_clip')) {
            previewVideo = panel!.ownerDocument.createElement('video');
            previewVideo.controls = true;
            previewVideo.preload = 'metadata';
            previewVideo.hidden = true;
            previewVideo.style.cssText = 'width:100%;max-height:260px;background:#000;';
            previewVideo.setAttribute(
              'aria-label',
              getLanguage() === 'en' ? 'Teaching video for this slide' : '本页教学视频',
            );
            if (teachingSlideshow) {
              previewVideo.controls = false;
              previewVideo.style.cssText =
                'position:absolute;inset:0 0 var(--teaching-controls-height,57px);width:100%;height:calc(100% - var(--teaching-controls-height,57px));object-fit:contain;background:#000;z-index:40;';
              teachingSlideshow.surface.append(previewVideo);
            } else panel!.querySelector('[data-preview-command]')!.parentElement!.after(previewVideo);
          }
          const updateMediaProgress = (progress: { timeMs: number; durationMs: number } | null) => {
            const bar = teachingSlideshow?.controls.querySelector('[data-playback-seek]');
            if (!bar) return;
            const range = bar.querySelector('input')!;
            const forward = bar.querySelector<HTMLButtonElement>('[data-preview-command=forward]')!;
            range.disabled = forward.disabled = !progress || progress.durationMs <= 0;
            range.min = String(motionSteps.length && progress ? Math.min(progress.timeMs, progress.durationMs) : 0);
            range.max = String(progress?.durationMs ?? 0);
            range.value = String(progress?.timeMs ?? 0);
            const clock = (ms: number) =>
              `${Math.floor(ms / 60000)}:${String(Math.floor(ms / 1000) % 60).padStart(2, '0')}`;
            bar.querySelector('output')!.textContent =
              `${clock(progress?.timeMs ?? 0)} / ${clock(progress?.durationMs ?? 0)}`;
            range.title = motionSteps.length
              ? getLanguage() === 'en'
                ? 'You can skip forward in synced animation playback. Replay the slide to go back.'
                : '动画同步播放支持向前快进；回看请重播本页'
              : getLanguage() === 'en'
                ? 'Drag to adjust the current narration or media position.'
                : '拖动调整当前讲解或媒体进度';
          };
          timeline = shared.createTeachingTimelinePreview({
            video: previewVideo ?? undefined,
            pageId: view!.pageId,
            nodes,
            speechMotions: motionSteps.length ? motionSteps : undefined,
            native: inSlideshow
              ? {
                  sourceSha256:
                    onlineNative && nativeNodes.length ? nativeNodes[0].sourceSha256 : view!.project.source!.sha256,
                  stepCount,
                  next: (index: number) => teachingSlideshow!.next(index),
                  pause: () => teachingSlideshow?.pause(),
                  resume: () => teachingSlideshow?.resume(),
                }
              : undefined,
            onMode(mode) {
              if (!isCurrent()) return;
              previewMode = mode;
              teachingSlideshow?.setPlaying(mode === 'playing');
              renderPreviewControls();
              if (mode === 'waiting_interaction')
                notice(
                  getLanguage() === 'en'
                    ? 'Waiting for the teacher. Select Teacher continues to play the next segment.'
                    : '等待教师继续，点击「教师继续」后播放下一段',
                );
              else if (mode === 'paused')
                notice(getLanguage() === 'en' ? 'Teaching for this slide is paused.' : '本页教学已暂停');
              else if (mode === 'playing')
                notice(
                  teachingSlideshow
                    ? getLanguage() === 'en'
                      ? 'Slideshow playing'
                      : '正在幻灯片放映'
                    : getLanguage() === 'en'
                      ? 'Previewing on the canvas. Use the native animation preview for PPT animations.'
                      : '正在画布预览；PPT 动画请使用原生动画预览',
                );
            },
            onMediaProgress: updateMediaProgress,
            onProgress(progress) {
              if (!isCurrent()) return;
              const action = progress ? content.find((a) => a.id === progress.actionId) : undefined;
              const duration =
                action?.type === 'speech' &&
                progress &&
                Number.isFinite(progress.durationMs) &&
                progress.timeMs < progress.durationMs
                  ? progress.durationMs
                  : null;
              if (currentSpeechDuration !== duration) {
                currentSpeechDuration = duration;
                renderPreviewControls();
              }
              updateMediaProgress(progress);
              attention?.show(
                progress
                  ? (action?.visualCues ?? []).filter(
                      (cue: AttentionCue) =>
                        ['highlight', 'spotlight'].includes(cue.effect?.type) &&
                        cue.atMs <= progress.timeMs &&
                        progress.timeMs < cue.endMs,
                    )
                  : [],
              );
            },
            onInteraction(question) {
              const parent = teachingSlideshow?.controls ?? panel!;
              parent.querySelector('[data-teaching-question]')?.remove();
              if (!question || !isCurrent()) return;
              const card = element('section');
              card.dataset.teachingQuestion = question.checkpointId;
              card.setAttribute('aria-label', getLanguage() === 'en' ? 'Classroom question' : '课堂提问');
              card.style.cssText =
                'max-width:600px;max-height:60vh;overflow:auto;background:white;color:#222;padding:16px;';
              if (teachingSlideshow)
                card.style.cssText +=
                  'position:absolute;bottom:calc(100% + 8px);right:12px;left:auto;width:calc(100% - 24px);';
              card.append(element('strong', question.question));
              if (question.response) {
                const response = question.response;
                const choices = element('fieldset'),
                  result = element('p');
                result.setAttribute('role', 'status');
                choices.append(
                  element(
                    'legend',
                    response.options.length
                      ? getLanguage() === 'en'
                        ? 'Choose an answer'
                        : '选择答案'
                      : getLanguage() === 'en'
                        ? 'Class response'
                        : '课堂回应',
                  ),
                );
                if (response.options.length) {
                  const selected = new Set<number>();
                  for (const [index, option] of response.options.entries()) {
                    const label = element('label'),
                      field = element('input');
                    label.style.display = 'block';
                    field.type = response.kind === 'multiple' ? 'checkbox' : 'radio';
                    field.name = `answer-${question.checkpointId}`;
                    field.addEventListener('change', () => {
                      if (response.kind !== 'multiple') selected.clear();
                      if (field.checked) selected.add(index);
                      else selected.delete(index);
                      result.textContent = '';
                    });
                    label.append(field, element('span', option));
                    choices.append(label);
                  }
                  choices.append(
                    button(getLanguage() === 'en' ? 'Check answer' : '检查答案', () => {
                      result.textContent = !selected.size
                        ? getLanguage() === 'en'
                          ? 'Choose an answer first.'
                          : '请先选择答案'
                        : shared.evaluateQuestionAnswer(response, [...selected])
                          ? getLanguage() === 'en'
                            ? 'Correct'
                            : '回答正确'
                          : getLanguage() === 'en'
                            ? 'Try again. You can change your answer.'
                            : '再想一想，可以重新选择';
                    }),
                    result,
                  );
                } else {
                  const field = element('textarea');
                  field.maxLength = 4000;
                  field.setAttribute('aria-label', getLanguage() === 'en' ? 'Class response' : '课堂回应');
                  choices.append(
                    field,
                    element(
                      'p',
                      getLanguage() === 'en'
                        ? 'After the discussion or activity, the teacher can assess responses using the reference answer.'
                        : '讨论或完成活动后，由教师结合参考答案评价。',
                    ),
                  );
                }
                card.append(choices);
              }
              const answer = element('details');
              answer.append(
                element('summary', getLanguage() === 'en' ? 'Reference answer' : '参考答案'),
                element('p', question.referenceAnswer.summary),
              );
              const points = element('ul');
              for (const point of question.referenceAnswer.keyPoints) points.append(element('li', point));
              answer.append(points);
              card.append(
                answer,
                button(getLanguage() === 'en' ? 'Continue teaching' : '继续教学', () => timeline?.continueTeacher()),
              );
              parent.append(card);
            },
            onNode(id) {
              if (!isCurrent()) return;
              if (speechSegment) {
                const index = speechIds.indexOf(id);
                speechSegment.hidden = index < 0;
                speechSegment.textContent =
                  index < 0
                    ? ''
                    : getLanguage() === 'en'
                      ? `Narration ${index + 1}/${speechIds.length}`
                      : `讲解 ${index + 1}/${speechIds.length}`;
              }
              panel?.querySelectorAll<HTMLElement>('[data-action-id]').forEach((node) => {
                if (node.dataset.actionId === id) node.dataset.playing = '';
                else node.removeAttribute('data-playing');
              });
            },
            onError(error) {
              if (isCurrent()) {
                if (nativeNodes.length) {
                  assertNativeTeachingAnimations(view!.pageNumber);
                  stopAudio();
                  notice(
                    getLanguage() === 'en'
                      ? `Playback failed: ${error.message}. Restart the teaching slideshow.`
                      : `播放失败：${error.message}。请重新开始教学放映。`,
                    true,
                  );
                } else
                  notice(
                    getLanguage() === 'en'
                      ? `Playback failed: ${error.message}. Retry or stop the preview.`
                      : `播放失败：${error.message}。可继续重试或停止预览。`,
                    true,
                  );
              }
            },
            onComplete() {
              if (isCurrent()) {
                const finish = preserveLesson?.finishPage;
                stopAudio(preserveLesson);
                notice(getLanguage() === 'en' ? 'Teaching playback finished for this slide.' : '本页教学播放完成');
                finish?.();
              }
            },
          });
          timeline.start();
        }
      } catch (error) {
        if (!isCurrent()) return;
        stopAudio();
        throw error;
      } finally {
        if (!isCurrent() || !teachingSlideshow) schedule?.restore();
      }
    }, false);

  const playLesson = async (startPage = 1) => {
    if (!view || !context || busy || running || lesson || nativeSlideshow || draftError) return;
    if (changed()) {
      await run(saveCurrent);
      if (changed() || busy || running || draftError || !view || !context) return;
    }
    const incomplete = view.project.pages.findIndex((entry, index) => index + 1 >= startPage && needsQuestion(entry));
    if (incomplete >= 0) {
      notice(
        getLanguage() === 'en'
          ? `Save the question on slide ${incomplete + 1} to play the lesson.`
          : `请先保存第 ${incomplete + 1} 页的题目，再放映整课教学`,
        true,
      );
      return;
    }
    const api = getEditorApi() as any;
    const slides = api?.WordControl?.m_oLogicDocument?.Slides;
    const source = view.project.source?.sha256;
    const revision = view.project.teachingRevision;
    const pageIds = view.project.pages.map((page) => page.pageId);
    if (
      !source ||
      !Array.isArray(slides) ||
      slides.length !== pageIds.length ||
      new Set(pageIds).size !== pageIds.length ||
      typeof api.goToPage !== 'function'
    ) {
      notice(
        getLanguage() === 'en'
          ? 'Save and reopen the complete PPT before playing the full lesson.'
          : '请先保存并重新打开完整课件，再放映整课教学',
        true,
      );
      return;
    }
    const savedSlides = [...slides],
      initialPage = context.page;
    const cover = element('section');
    cover.dataset.teachingLesson = '';
    cover.setAttribute('aria-label', getLanguage() === 'en' ? 'Full lesson slideshow' : '整课教学放映');
    cover.style.cssText =
      'position:fixed;inset:0;z-index:9999;background:#111;color:#fff;display:flex;align-items:center;justify-content:center;gap:8px;padding:12px;';
    const status = element('span');
    status.setAttribute('role', 'status');
    const stop = () => {
      stopAudio();
      notice(getLanguage() === 'en' ? 'Full lesson playback stopped.' : '整课教学放映已停止');
    };
    const stopButton = button(getLanguage() === 'en' ? 'Stop full lesson playback' : '停止整课放映', stop);
    status.style.cssText = stopButton.style.cssText =
      'position:relative;background:#1c2027;color:#fff;border:1px solid #424750;border-radius:6px;padding:6px 9px;';
    cover.append(status, stopButton);
    cover.addEventListener('keydown', (event) => {
      if (event.key === 'Escape') stop();
      if (event.key === 'Tab') {
        event.preventDefault();
        stopButton.focus();
      }
      event.stopPropagation();
    });
    nativeDocument!.body.append(cover);
    stopButton.focus();
    const current: LessonRun = {
      cover,
      page: 0,
      total: slides.length,
      navigating: false,
      continuous: hasNativeTeaching() && typeof api.DemonstrationGoToSlide === 'function' && !localDrafts.size,
    };
    if (current.continuous) {
      const initialView = view;
      const initialActions = actions;
      const initialBaseline = baseline;
      current.restorePage = () => {
        view = initialView;
        actions = initialActions;
        baseline = initialBaseline;
      };
    }
    lesson = current;
    let completed = false;
    const assertCurrent = () => {
      const actualSlides = api.WordControl?.m_oLogicDocument?.Slides;
      if (
        lesson !== current ||
        disposed ||
        getEditorApi() !== api ||
        actualSlides?.length !== savedSlides.length ||
        savedSlides.some((slide, index) => actualSlides[index] !== slide)
      )
        throw new Error(
          getLanguage() === 'en' ? 'The source changed during full lesson playback.' : '整课放映来源已变化',
        );
    };
    try {
      stopAudio(current);
      for (let number = startPage; number <= current.total; number = current.targetPage ?? number + 1) {
        current.targetPage = undefined;
        assertCurrent();
        current.page = number;
        status.textContent =
          getLanguage() === 'en'
            ? `Preparing teaching for slide ${number}/${current.total}…`
            : `正在准备第 ${number}/${current.total} 页教学…`;
        current.navigating = true;
        try {
          if (current.continuous) {
            const native = await routeNativeTeaching('open', {}, number);
            assertCurrent();
            const next = native?.value as View | undefined;
            if (
              next?.pageId !== pageIds[number - 1] ||
              next.project.teachingRevision !== revision ||
              next.project.source?.sha256 !== source ||
              localDrafts.has(next.pageId)
            )
              throw new Error(
                getLanguage() === 'en' ? 'The presentation changed during playback.' : '整课放映来源已变化',
              );
            view = next;
            actions = structuredClone(page()!.actions);
            baseline = JSON.stringify(actions);
          } else {
            api.goToPage(number - 1);
            const target = deckwiseEditorBridge.getContext(binding);
            if (target.page !== number)
              throw new Error(
                getLanguage() === 'en' ? 'Could not move to the target slide.' : '无法切换到整课放映的目标页',
              );
            await load(target, current);
            const actual = deckwiseEditorBridge.getContext(binding);
            if (actual.page !== number || actual.editGeneration !== target.editGeneration)
              throw new Error(
                getLanguage() === 'en' ? 'The presentation changed during playback.' : '整课放映来源已变化',
              );
          }
          assertCurrent();
          if (!view)
            throw new Error(
              statusText ||
                (getLanguage() === 'en' ? 'Could not load teaching for the target slide.' : '无法读取目标页教学'),
            );
          if (
            view.pageNumber !== number ||
            view.project.source?.sha256 !== source ||
            view.project.teachingRevision !== revision ||
            !pageIds.includes(view.pageId) ||
            changed() ||
            draftError
          )
            throw new Error(
              getLanguage() === 'en'
                ? 'The PPT or teaching version changed, or there is an unsaved draft. Full lesson playback stopped.'
                : '课件或教学版本已变化，或存在未保存的教学草稿；整课放映已停止',
            );
        } finally {
          current.navigating = false;
        }
        // Pages without teaching steps have nothing to run; the shared timeline requires at least one node.
        if (!actions.length) continue;
        let finished = false;
        const done = new Promise<Error | undefined>((resolve) => {
          current.finishPage = (error) => {
            finished = true;
            resolve(error);
          };
        });
        await playTimeline(true, current);
        assertCurrent();
        if (!teachingSlideshow && !finished)
          throw new Error(
            statusText ||
              (getLanguage() === 'en'
                ? `Could not start teaching playback for slide ${number}.`
                : `第 ${number} 页教学未能启动`),
          );
        const failure = await done;
        if (failure) throw failure;
        current.finishPage = undefined;
      }
      assertCurrent();
      completed = true;
      stopAudio();
      // Restore only after a successful owned run, never after manual navigation or cancellation.
      api.goToPage(initialPage! - 1);
      await load(deckwiseEditorBridge.getContext(binding));
      if (!view)
        throw new Error(
          statusText || (getLanguage() === 'en' ? 'Could not reload the original slide.' : '原编辑页读取失败'),
        );
      notice(getLanguage() === 'en' ? 'Full lesson playback finished.' : '整课教学放映完成');
    } catch (error) {
      if (lesson === current) {
        stopAudio();
        notice(
          getLanguage() === 'en'
            ? `Playback stopped on slide ${current.page}/${current.total}: ${String(error)}`
            : `第 ${current.page}/${current.total} 页放映停止：${String(error)}`,
          true,
        );
      } else if (completed && !disposed)
        notice(
          getLanguage() === 'en'
            ? `Full lesson playback finished, but the editor could not return to the original slide: ${String(error)}`
            : `整课已放映完成，但返回编辑页失败：${String(error)}`,
          true,
        );
    } finally {
      if (!lesson && deferredCatalogs && !disposed && !busy && view && !changed() && !draftError && !statusError)
        await load(deckwiseEditorBridge.getContext(binding));
      renderControls();
    }
  };

  function attentionControls(action: Action, index: number) {
    const section = element('section');
    section.className = 'teaching-attention';
    section.setAttribute('aria-label', t('teachingSpotlight'));
    section.append(element('strong', t('teachingFocusTitle')));
    const cues: AttentionCue[] = Array.isArray(action.visualCues) ? action.visualCues : [];
    const allowed = editable() && !!action.audioAssetId;
    const objects = (view?.teachingObjects ?? []).filter(
      (object) => object.status === 'mapped' && object.effectTargetEligible,
    );
    const objectViews = teachingObjectChoices(view!.pageNumber, objects);
    const loadThumbnails: Array<() => void> = [];
    const form = element('div');
    form.dataset.cueForm = '';
    form.hidden = true;
    let editingId: string | null = null;
    const kind = element('select');
    kind.setAttribute('aria-label', getLanguage() === 'en' ? 'Teaching cue type' : '教学提示类型');
    kind.append(new Option(t('teachingSpotlight'), 'spotlight'), new Option(t('teachingHighlight'), 'highlight'));
    const targets = element('fieldset');
    targets.append(
      element('legend', getLanguage() === 'en' ? 'Target objects (select multiple)' : '目标对象（可多选）'),
    );
    targets.append(element('p', t('teachingObjectPickerHint')));
    const choices = objectViews.map((object) => {
      const check = element('input');
      check.type = 'checkbox';
      check.value = object.objectId;
      loadThumbnails.push(
        appendTeachingObjectChoice(section.ownerDocument, targets, check, object, (message) => notice(message, true)),
      );
      return check;
    });
    const field = (label: string, input: HTMLElement) => {
      const row = element('label', label);
      row.append(input);
      return row;
    };
    const start = element('input'),
      end = element('input');
    for (const [input, name, min] of [
      [start, t('teachingStartSeconds'), '0'],
      [end, t('teachingEndSeconds'), '0.001'],
    ] as const) {
      input.type = 'number';
      input.min = min;
      input.max = String((action.durationMs || 3_600_000) / 1000);
      input.step = '0.1';
      input.setAttribute('aria-label', name);
    }
    const style = element('select');
    style.setAttribute('aria-label', getLanguage() === 'en' ? 'Highlight style' : '高亮样式');
    style.append(
      new Option(getLanguage() === 'en' ? 'Outline' : '描边', 'outline'),
      new Option(getLanguage() === 'en' ? 'Fill' : '填充', 'fill'),
      new Option(getLanguage() === 'en' ? 'Glow' : '发光', 'glow'),
    );
    const color = element('input');
    color.type = 'color';
    color.setAttribute('aria-label', getLanguage() === 'en' ? 'Highlight color' : '高亮颜色');
    const opacity = element('input');
    opacity.type = 'number';
    opacity.min = '0';
    opacity.max = '100';
    opacity.step = '1';
    opacity.setAttribute('aria-label', getLanguage() === 'en' ? 'Effect opacity (%)' : '效果不透明度百分比');
    const highlight = element('div');
    highlight.append(
      field(getLanguage() === 'en' ? 'Highlight style' : '高亮样式', style),
      field(getLanguage() === 'en' ? 'Highlight color' : '高亮颜色', color),
    );
    kind.addEventListener('change', () => {
      highlight.hidden = kind.value !== 'highlight';
    });
    const submit = button(
      t('teachingCueAdd'),
      () => {
        const ids = choices.filter((choice) => choice.checked).map((choice) => choice.value);
        const atMs = Math.round(start.valueAsNumber * 1000),
          endMs = Math.round(end.valueAsNumber * 1000),
          alpha = opacity.valueAsNumber;
        if (
          !allowed ||
          actions[index]?.audioAssetId !== action.audioAssetId ||
          !ids.length ||
          !Number.isInteger(atMs) ||
          !Number.isInteger(endMs) ||
          atMs < 0 ||
          endMs <= atMs ||
          endMs > (action.durationMs || 3_600_000) ||
          !Number.isInteger(alpha) ||
          alpha < 0 ||
          alpha > 100 ||
          (!editingId && cues.length >= 200)
        ) {
          notice(
            getLanguage() === 'en'
              ? 'Select target objects and enter valid timing and opacity.'
              : '请选择目标对象，并填写有效的时间和不透明度',
            true,
          );
          return;
        }
        const cue: AttentionCue = {
          id: editingId ?? crypto.randomUUID(),
          atMs,
          endMs,
          effect:
            kind.value === 'highlight'
              ? { type: 'highlight', elementIds: ids, style: style.value, color: color.value, opacity: alpha / 100 }
              : {
                  type: 'spotlight',
                  elementId: ids[0],
                  ...(ids.length > 1 ? { elementIds: ids.slice(1) } : {}),
                  dimOpacity: alpha / 100,
                },
        };
        edit(
          actions.map((entry, i) =>
            i === index
              ? {
                  ...entry,
                  visualCues: editingId
                    ? cues.map((existing) => (existing.id === editingId ? cue : existing))
                    : [...cues, cue],
                }
              : entry,
          ),
        );
        notice(
          getLanguage() === 'en'
            ? 'The effect was added to this slide’s teaching draft. You can preview it now and save it with the teaching changes.'
            : '效果已加入本页教学草稿；可直接预览，保存教学后保留',
        );
      },
      !allowed,
    );
    const openForm = (cue?: AttentionCue, type = 'spotlight') => {
      editingId = cue?.id ?? null;
      kind.value = cue?.effect.type ?? type;
      const ids = cue
        ? cue.effect.type === 'highlight'
          ? (cue.effect.elementIds ?? [])
          : [cue.effect.elementId, ...(cue.effect.elementIds ?? [])]
        : [];
      choices.forEach((choice) => {
        choice.checked = ids.includes(choice.value);
      });
      start.value = String((cue?.atMs ?? 0) / 1000);
      end.value = String((cue?.endMs ?? Math.min(action.durationMs || 1000, 1000)) / 1000);
      style.value = cue?.effect.style ?? 'outline';
      color.value = cue?.effect.color ?? '#f59e0b';
      opacity.value = String(
        Math.round(
          (cue
            ? cue.effect.type === 'highlight'
              ? (cue.effect.opacity ?? 0.8)
              : (cue.effect.dimOpacity ?? 0.6)
            : 0.8) * 100,
        ),
      );
      highlight.hidden = kind.value !== 'highlight';
      submit.textContent = t(cue ? 'teachingCueSave' : 'teachingCueAdd');
      form.hidden = false;
      if (!cue) {
        const logic = (getEditorApi() as any)?.WordControl?.m_oLogicDocument;
        const selection = logic?.GetCurrentController?.()?.selectedObjects ?? [];
        if (selection.length) {
          try {
            const selected = selectedAttentionTargets(
              logic?.Slides?.[(view?.pageNumber ?? 1) - 1]?.cSld?.spTree ?? [],
              selection,
              objects,
            );
            choices.forEach((choice) => (choice.checked = selected.includes(choice.value)));
          } catch (error) {
            notice(String(error), true);
          }
        }
      }
      loadThumbnails.forEach((load) => load());
      kind.focus();
    };
    for (const cue of cues) {
      if (!['highlight', 'spotlight'].includes(cue.effect?.type)) continue;
      const ids =
        cue.effect.type === 'highlight'
          ? (cue.effect.elementIds ?? [])
          : [cue.effect.elementId, ...(cue.effect.elementIds ?? [])];
      const row = element('div');
      row.dataset.cueId = cue.id;
      row.append(
        element(
          'p',
          `${cue.effect.type === 'highlight' ? t('teachingHighlightEffect') : t('teachingSpotlightEffect')} · ${cue.atMs / 1000}–${cue.endMs / 1000} s`,
        ),
        element(
          'p',
          ids
            .map(
              (id) =>
                objectViews.find((object) => object.objectId === id)?.name ||
                (getLanguage() === 'en' ? 'Object mapping needs confirmation' : '对象映射待确认'),
            )
            .join('、'),
        ),
        button(
          getLanguage() === 'en' ? 'Preview this cue' : '预览此提示',
          () =>
            void run(async () => {
              if (nativeSlideshow)
                throw new Error(
                  getLanguage() === 'en'
                    ? 'Exit the slideshow before previewing a teaching effect.'
                    : '请先退出幻灯片放映，再预览教学效果',
                );
              stopAudio();
              const preview = await previewAttention();
              preview.show([cue]);
              notice(
                getLanguage() === 'en'
                  ? 'Previewing this effect on the canvas. Select Stop preview to end it.'
                  : '画布正在预览此效果；点击停止预览可关闭',
              );
            }),
          busy,
        ),
        button(getLanguage() === 'en' ? 'Edit this cue' : '编辑此提示', () => openForm(cue), !allowed),
        button(
          getLanguage() === 'en' ? 'Delete this cue' : '删除此提示',
          () =>
            edit(
              actions.map((entry, i) =>
                i === index ? { ...entry, visualCues: cues.filter((existing) => existing.id !== cue.id) } : entry,
              ),
            ),
          !allowed,
        ),
      );
      row.title = ids.map((id) => objects.find((object) => object.objectId === id)?.name ?? id).join(', ');
      for (const [i, control] of [...row.querySelectorAll('button')].entries())
        decorateTeachingButton(
          control,
          (['play', 'edit', 'delete'] as const)[i],
          i !== 1,
          i === 1 ? t('agentQueueEdit') : undefined,
        );
      section.append(row);
    }
    const unavailable = page()?.locked
      ? t('teachingEffectsLocked')
      : !action.audioAssetId
        ? t('teachingEffectsNeedVoice')
        : !objects.length
          ? t('teachingEffectsNeedObjects')
          : '';
    if (unavailable) section.append(element('p', unavailable));
    const formActions = element('div');
    formActions.className = 'teaching-cue-actions';
    submit.className = 'teaching-primary';
    const cancel = button(t('teachingCueCancel'), () => {
      form.hidden = true;
    });
    cancel.className = 'teaching-secondary';
    formActions.append(submit, cancel);
    form.append(
      kind,
      button(getLanguage() === 'en' ? 'Use selected canvas objects' : '使用画布选中对象', () => {
        try {
          const current = deckwiseEditorBridge.getContext(binding);
          if (typeof current.page !== 'number' || current.page !== view?.pageNumber)
            throw new Error(
              getLanguage() === 'en'
                ? 'The slide changed. Wait for teaching data to refresh.'
                : '页面已切换，请等待教学数据更新',
            );
          const api = getEditorApi() as any,
            logic = api?.WordControl?.m_oLogicDocument;
          const ids = selectedAttentionTargets(
            logic?.Slides?.[current.page - 1]?.cSld?.spTree ?? [],
            logic?.GetCurrentController?.()?.selectedObjects ?? [],
            objects,
          );
          choices.forEach((choice) => {
            choice.checked = ids.includes(choice.value);
          });
          notice(getLanguage() === 'en' ? `Selected ${ids.length} canvas objects` : `已选择 ${ids.length} 个画布对象`);
        } catch (error) {
          notice(String(error), true);
        }
      }),
      targets,
      field(t('teachingStartSeconds'), start),
      field(t('teachingEndSeconds'), end),
      highlight,
      field(
        getLanguage() === 'en'
          ? 'Opacity (%, for spotlight use the backdrop opacity)'
          : '不透明度（%，聚光为背景遮罩）',
        opacity,
      ),
      formActions,
    );
    const effectActions = element('div');
    effectActions.className = 'teaching-effect-actions';
    const addSpotlight = button(t('teachingSpotlight'), () => openForm(), !allowed || !objects.length);
    addSpotlight.className = 'teaching-primary';
    effectActions.append(
      addSpotlight,
      button(t('teachingHighlight'), () => openForm(undefined, 'highlight'), !allowed || !objects.length),
      button(t('teachingEditAnimation'), () => editNativeAnimation(action), !editable() || nativeSlideshow),
    );
    for (const [i, control] of [...effectActions.querySelectorAll('button')].entries())
      decorateTeachingButton(
        control,
        i === 2 ? 'edit' : 'plus',
        false,
        t((['teachingSpotlightEffect', 'teachingHighlightEffect', 'teachingNativeAnimationShort'] as const)[i]),
      );
    effectActions.lastElementChild!.setAttribute('title', t('teachingNativeMotionHint'));
    section.insertBefore(effectActions, section.children[1] ?? null);
    section.append(
      createTeachingAnimationForm({
        doc: section.ownerDocument,
        action: { ...action, text: action.text, visualCues: cues as AnimationCue[] },
        editable: editable(),
        objects: objectViews,
        selection: () => speechSelections.get(action.id),
        native: () =>
          listTeachingNativeAnimations(view!.pageNumber, view?.teachingObjects ?? []).map((choice) => {
            const owner = actions.find(
              (entry) =>
                entry.id !== action.id &&
                entry.visualCues?.some((cue: AttentionCue) => cue.nativeAnimation === choice.objectId),
            );
            return {
              ...choice,
              owner: owner ? `${actions.indexOf(owner) + 1} · ${owner.text?.slice(0, 30) ?? ''}` : undefined,
            };
          }),
        selectedObjects: () => {
          const api = getEditorApi();
          const logic = Reflect.get(Reflect.get(api ?? {}, 'WordControl') ?? {}, 'm_oLogicDocument');
          return selectedAttentionTargets(
            logic?.Slides?.[view!.pageNumber - 1]?.cSld?.spTree ?? [],
            logic?.GetCurrentController?.()?.selectedObjects ?? [],
            objects,
          );
        },
        preview: () => previewMedia(action, true),
        audioDuration: () =>
          previewAudio && Number.isFinite(previewAudio.duration) ? Math.round(previewAudio.duration * 1000) : undefined,
        position: () =>
          previewAudio && Number.isFinite(previewAudio.currentTime)
            ? Math.round(previewAudio.currentTime * 1000)
            : undefined,
        error: (message) => notice(message, true),
        save: (next, moveNative) => {
          stopAudio();
          edit(
            actions.map((entry, i) =>
              i === index
                ? { ...entry, visualCues: next }
                : moveNative.length && Array.isArray(entry.visualCues)
                  ? {
                      ...entry,
                      visualCues: entry.visualCues.filter(
                        (cue: AttentionCue) => !moveNative.includes(cue.nativeAnimation ?? ''),
                      ),
                    }
                  : entry,
            ),
          );
        },
      }),
    );
    if (allowed && objects.length) section.append(form);
    section.append(
      element(
        'p',
        getLanguage() === 'en'
          ? 'Select objects on the canvas or from the list, then set timing and add the effect. Effects play with the narration audio. Edit PPT animations on the Animations tab.'
          : '选择画布对象或勾选目标，设置时间后添加；试听讲解时效果随音频播放。PPT 动画使用原生动画选项卡。',
      ),
    );
    section.lastElementChild?.classList.add('teaching-attention-hint');
    return section;
  }
  async function previewMedia(action: Action, autoplay: boolean) {
    if (nativeSlideshow)
      throw new Error(
        getLanguage() === 'en'
          ? 'Exit the native slideshow before previewing the audio.'
          : '请先退出原生幻灯片放映，再试听语音',
      );
    const requestId = previewRequest;
    if (changed()) await saveCurrent();
    if (requestId !== previewRequest || nativeSlideshow || disposed) return;
    stopAudio();
    const token = epoch,
      runId = timelineRun;
    const currentCard = panel?.querySelector<HTMLElement>('[data-teaching-inspector]');
    if (currentCard?.dataset.actionId !== action.id) return;
    previewAudio = element(action.type === 'video_clip' ? 'video' : 'audio');
    previewAudio.controls = true;
    previewAudio.preload = 'metadata';
    previewAudio.setAttribute('aria-label', teachingStepTitle(action));
    previewAudio.addEventListener('loadedmetadata', () => {
      const duration = currentCard.querySelector('[data-media-preview] > p');
      if (duration && Number.isFinite(player.duration))
        duration.textContent = t('teachingMediaDuration', { seconds: Number(player.duration.toFixed(1)) });
    });
    if (typeof action.gain === 'number') previewAudio.volume = Math.max(0, Math.min(1, action.gain));
    (currentCard.querySelector('[data-media-preview]') ?? currentCard).append(previewAudio);
    const player = previewAudio;
    const audio = await request(action.type === 'speech' ? 'tts:preview' : 'media:preview', {
      ...scope(),
      actionId: action.id,
    });
    if (token !== epoch || runId !== timelineRun || disposed || nativeSlideshow || previewAudio !== player) return;
    previewUrl = URL.createObjectURL(new Blob([audio.bytes], { type: audio.mimeType }));
    const cues = (action.visualCues ?? []).filter((cue: AttentionCue) =>
      ['highlight', 'spotlight'].includes(cue.effect?.type),
    );
    if (cues.length) {
      try {
        const preview = await previewAttention();
        scheduler = new preview.shared.SpeechCueScheduler(
          [],
          () => (previewAudio?.currentTime ?? 0) * 1000,
          () => {},
          undefined,
          (ms) => preview.show(cues.filter((cue: AttentionCue) => cue.atMs <= ms && ms < cue.endMs)),
        );
        const clock = scheduler;
        previewAudio.addEventListener('playing', () => clock.start());
        previewAudio.addEventListener('pause', () => clock.pause());
        previewAudio.addEventListener('waiting', () => clock.pause());
        previewAudio.addEventListener('seeking', () => clock.pause());
        previewAudio.addEventListener('seeked', () => {
          clock.seek();
          if (!previewAudio?.paused) clock.start();
        });
        previewAudio.addEventListener('ended', () => {
          clock.stop();
          preview.show([]);
        });
        clock.seek();
      } catch (error) {
        stopAudio();
        throw error;
      }
    }
    if (token !== epoch || runId !== timelineRun || disposed || nativeSlideshow || !previewAudio) {
      stopAudio();
      return;
    }
    previewAudio.src = previewUrl;
    previewAudio.addEventListener('error', () => {
      if (previewAudio !== player) return;
      stopAudio();
      notice(t('teachingMediaFailed'), true);
    });
    if (autoplay) await previewAudio.play();
  }
  const speechSelections = new Map<string, { start: number; end: number }>();
  function speechCard(action: Action, index: number) {
    const card = element('article');
    card.dataset.actionId = action.id;
    card.append(
      element('strong', getLanguage() === 'en' ? `${index + 1} · Narration and audio` : `${index + 1} · 讲解与语音`),
    );
    const text = element('textarea');
    text.rows = 1;
    text.className = 'teaching-speech-text';
    text.value = action.text;
    text.readOnly = onlineNative && !editable();
    text.disabled = !onlineNative && !editable();
    text.setAttribute(
      'aria-label',
      getLanguage() === 'en' ? `Narration segment ${index + 1}` : `第 ${index + 1} 段讲解`,
    );
    text.addEventListener('select', () => {
      if (text.selectionEnd > text.selectionStart)
        speechSelections.set(action.id, { start: text.selectionStart, end: text.selectionEnd });
    });
    text.addEventListener('input', () => {
      if (actions[index]?.id !== action.id) return;
      const next: Action = { ...actions[index], text: text.value };
      for (const key of [
        'audioId',
        'audioUrl',
        'audioAssetId',
        'duration',
        'durationMs',
        'visualCues',
        'speechCuePlans',
        'pptxCue',
        'attention',
      ])
        delete next[key];
      if (Array.isArray(action.visualCues)) {
        const retained = action.visualCues
          .filter((cue: AttentionCue) => cue.effect)
          .map((cue: AttentionCue) =>
            cue.trigger ? { ...cue, trigger: relocateAnimationTrigger(cue.trigger, text.value) } : cue,
          );
        if (retained.length) next.visualCues = retained;
      }
      speechSelections.delete(action.id);
      stopAudio();
      const saved = edit(
        actions.map((entry, i) => (i === index ? next : entry)),
        false,
      );
      if (!saved) return;
      const summary = [...(panel?.querySelectorAll<HTMLElement>('.teaching-flow article') ?? [])]
        .find((node) => node.dataset.actionId === action.id)
        ?.querySelector('.teaching-step-summary');
      if (summary) summary.textContent = text.value || t('teachingEmptySpeech');
      panel!.querySelector('[data-teaching-inspector] [data-audio-status]')!.textContent =
        getLanguage() === 'en'
          ? 'The narration changed. Save before regenerating audio. The old audio is out of date, and linked animations must be repositioned.'
          : '讲解已修改，保存后可重新生成语音；原语音已失效，选词动画需重新定位';
    });
    card.append(text);
    const status = element(
      'p',
      action.audioAssetId
        ? getLanguage() === 'en'
          ? `Audio ready${action.durationMs ? (getLanguage() === 'en' ? ` · ${(action.durationMs / 1000).toFixed(1)} s` : ` · ${(action.durationMs / 1000).toFixed(1)} 秒`) : ''}`
          : `语音已就绪${action.durationMs ? (getLanguage() === 'en' ? ` · ${(action.durationMs / 1000).toFixed(1)} s` : ` · ${(action.durationMs / 1000).toFixed(1)} 秒`) : ''}`
        : getLanguage() === 'en'
          ? 'Audio not generated'
          : '尚未生成语音',
    );
    status.dataset.audioStatus = '';
    const voiceStatus = element('div');
    voiceStatus.className = 'teaching-voice-status';
    voiceStatus.append(status);
    if (action.audioAssetId)
      voiceStatus.append(
        button(
          getLanguage() === 'en' ? 'Preview audio' : '试听语音',
          () =>
            void run(async () => {
              await previewMedia(action, true);
            }),
          busy || !!draftError,
        ),
      );

    const pauseLabel = element('label', t('teachingAfter'));
    pauseLabel.className = 'teaching-after';
    const pauseMode = element('select');
    pauseMode.setAttribute('aria-label', t('teachingAfter'));
    pauseMode.append(
      new Option(t('teachingNone'), 'none'),
      new Option(t('teachingPause'), 'pause'),
      new Option(t('teachingTimed'), 'timed'),
    );
    pauseMode.value = speechPauseMode(action.pauseAfterMs);
    pauseMode.disabled = !editable();
    pauseMode.addEventListener('change', () => {
      const value =
        pauseMode.value === 'none'
          ? 0
          : pauseMode.value === 'pause'
            ? speechPauseMode(action.pauseAfterMs) === 'pause'
              ? action.pauseAfterMs
              : 400
            : Math.max(3000, action.pauseAfterMs || 0);
      edit(actions.map((entry, i) => (i === index ? { ...entry, pauseAfterMs: value } : entry)));
    });
    pauseLabel.append(pauseMode);
    if (pauseMode.value === 'timed') {
      const pause = element('input');
      pause.type = 'number';
      pause.min = '3';
      pause.max = '30';
      pause.step = '0.5';
      pause.value = String(action.pauseAfterMs / 1000);
      pause.disabled = !editable();
      pause.setAttribute('aria-label', t('teachingTimedSeconds'));
      pause.addEventListener('change', () => {
        const ms = Math.round(pause.valueAsNumber * 1000);
        if (!Number.isInteger(ms) || ms < 3000 || ms > 30000) {
          pause.value = String(action.pauseAfterMs / 1000);
          notice(t('teachingPauseRange'), true);
          return;
        }
        edit(actions.map((entry, i) => (i === index ? { ...entry, pauseAfterMs: ms } : entry)));
      });
      pauseLabel.append(pause, element('span', t('teachingSeconds')));
    }
    const pauseHint = element('p', t('teachingAfterHint'));
    pauseHint.className = 'teaching-after-hint';
    pauseHint.hidden = pauseMode.value === 'none';
    pauseLabel.title = t('teachingAfterHint');
    card.append(voiceStatus, pauseLabel, pauseHint);
    const voice = element('details');
    voice.append(element('summary', getLanguage() === 'en' ? 'Voice settings and generation' : '语音设置与生成'));
    const modelSelect = element('select');
    modelSelect.setAttribute('aria-label', getLanguage() === 'en' ? 'Voice model' : '语音模型');
    modelSelect.append(new Option(getLanguage() === 'en' ? 'Select a voice model' : '选择语音模型', ''));
    models.forEach((model) => modelSelect.append(new Option(model.model, model.model)));
    const voiceSelect = element('select');
    voiceSelect.setAttribute('aria-label', getLanguage() === 'en' ? 'Voice' : '音色');
    const populateVoices = () => {
      voiceSelect.replaceChildren(new Option(getLanguage() === 'en' ? 'Provider default voice' : '服务默认音色', ''));
      models
        .find((model) => model.model === modelSelect.value)
        ?.voices.forEach((value) => voiceSelect.append(new Option(value, value)));
    };
    modelSelect.addEventListener('change', populateVoices);
    populateVoices();
    voice.append(
      modelSelect,
      voiceSelect,
      button(
        getLanguage() === 'en' ? 'Get an audio quote' : '获取生成报价',
        () =>
          void run(async () => {
            if (changed())
              throw new Error(
                getLanguage() === 'en' ? 'Save the narration before generating audio.' : '请先保存讲解，再生成语音',
              );
            const selected = models.find((model) => model.model === modelSelect.value);
            if (!selected || (!voiceSelect.value && !selected.providerDefaultVoice))
              throw new Error(getLanguage() === 'en' ? 'Choose an available model and voice.' : '请选择可用模型和音色');
            const prepared = await request('tts:prepare', {
              ...scope(),
              actionId: action.id,
              model: selected.model,
              voice: voiceSelect.value || null,
            });
            const quote = await request('tts:quote', { ...scope(), intentId: prepared.intentId });
            const target = scope();
            // This explicit paid action never runs during automatic reads or retries.
            const confirm = button(
              getLanguage() === 'en'
                ? `Confirm audio generation (up to ${quote.maxPoints} points)`
                : `确认生成（最多 ${quote.maxPoints} 点）`,
              () => {
                confirm.disabled = true;
                void run(async () => {
                  if (
                    changed() ||
                    draftError ||
                    !view ||
                    target.viewId !== view.viewId ||
                    target.expectedTeachingRevision !== view.project.teachingRevision
                  )
                    throw new Error(
                      getLanguage() === 'en'
                        ? 'The slide or narration changed. Save and request a new quote.'
                        : '讲解或页面已变化，请保存后重新获取报价',
                    );
                  const task = await request('tts:submit', {
                    ...target,
                    intentId: prepared.intentId,
                    quoteId: quote.quoteId,
                  });
                  tasks = [...tasks.filter((entry) => entry.intentId !== task.intentId), task];
                  render();
                });
              },
            );
            const currentInspector = panel?.querySelector<HTMLElement>('[data-teaching-inspector]');
            if (!currentInspector || currentInspector.dataset.actionId !== action.id)
              throw new Error('Teaching selection changed');
            currentInspector.append(confirm);
            notice(
              getLanguage() === 'en'
                ? 'The quote is ready. Confirm to generate the audio and charge points.'
                : '报价已就绪，点击确认后才会生成收费语音',
            );
          }),
        !editable() || changed(),
      ),
    );
    card.append(attentionControls(action, index), voice);
    for (const task of tasks.filter((entry) => entry.actionId === action.id)) {
      const row = element('div');
      row.append(
        element(
          'p',
          task.task?.state === 'ready'
            ? t('teachingVoiceGenerated')
            : task.task?.state === 'failed'
              ? t('teachingVoiceFailed')
              : onlineNative && task.phase === 'submission-unknown'
                ? '配音生成结果待确认，请勿重复提交'
                : task.phase === 'submitted'
                  ? t('teachingVoiceGenerating')
                  : t('teachingVoicePrepared'),
        ),
      );
      const technical = element(
        'small',
        `${task.model} · ${task.voice ?? (getLanguage() === 'en' ? 'Default voice' : '默认音色')}`,
      );
      row.append(technical);
      row.append(
        button(
          getLanguage() === 'en' ? 'Check generation result' : '检查生成结果',
          () =>
            void run(async () => {
              const next = await request('tts:status', { ...scope(), intentId: task.intentId });
              tasks = tasks.map((entry) => (entry.intentId === next.intentId ? next : entry));
              render();
            }),
          busy,
        ),
      );
      if (task.task?.state === 'ready' && task.current)
        row.append(
          button(
            getLanguage() === 'en' ? 'Use generated audio' : '使用生成的语音',
            () =>
              void run(async () => {
                await request('tts:archive', { ...scope(), intentId: task.intentId });
                await applyView(await request('tts:adopt', { ...scope(), intentId: task.intentId }));
              }),
            busy || !!draftError,
          ),
        );
      voice.append(row);
    }
    return card;
  }
  const adoptMedia = (media: Media) =>
    void run(async () => {
      if (!view || changed() || draftError || media.inPage)
        throw new Error(
          getLanguage() === 'en'
            ? 'Save teaching for this slide before adding existing media.'
            : '请先保存本页教学，再加入已有素材',
        );
      const token = epoch,
        key = `${view.viewId}:${view.project.teachingRevision}:${media.kind}:${media.intentId}`;
      if (mediaAdoption?.key !== key) mediaAdoption = { key, actionId: crypto.randomUUID() };
      stopAudio();
      const result = await request('media:adopt', {
        ...scope(),
        kind: media.kind,
        intentId: media.intentId,
        actionId: mediaAdoption.actionId,
      });
      if (disposed || token !== epoch) return;
      mediaAdoption = null;
      if (media.kind === 'music') media.inPage = true;
      await applyView(result);
      notice(
        getLanguage() === 'en'
          ? 'Existing media added to this slide. You can adjust the playback order.'
          : '已有素材已加入本页，可调整播放顺序',
      );
    });

  function renderMediaLibrary() {
    const details = element('details');
    details.append(element('summary', getLanguage() === 'en' ? 'Add existing music or video' : '添加已有音乐或视频'));
    if (!mediaLibrary.length) {
      details.append(
        element(
          'p',
          getLanguage() === 'en'
            ? 'No archived music or video in this session. Generate it in the main chat, then refresh.'
            : '当前会话暂无可用的已归档音乐或视频。可在主 Chat 中生成后刷新。',
        ),
      );
      return details;
    }
    const select = element('select');
    select.dataset.mediaLibrary = '';
    select.setAttribute('aria-label', getLanguage() === 'en' ? 'Existing music and video' : '已有音乐和视频');
    const placeholder = element('option', getLanguage() === 'en' ? 'Select existing media' : '选择已有素材');
    placeholder.value = '';
    select.append(placeholder);
    mediaLibrary.forEach((media, index) => {
      const option = element(
        'option',
        `${media.kind === 'music' ? (getLanguage() === 'en' ? 'Music' : '音乐') : getLanguage() === 'en' ? 'Video' : '视频'} · ${media.title.slice(0, 120)}${media.inPage ? (getLanguage() === 'en' ? ' (already on this slide)' : '（已在本页）') : ''}`,
      );
      option.value = String(index);
      option.disabled = media.inPage;
      select.append(option);
    });
    select.addEventListener('change', () => {
      mediaAdoption = null;
      renderControls();
    });
    const add = button(
      getLanguage() === 'en' ? 'Add to current slide' : '加入当前页',
      () => {
        if (select.value) {
          const media = mediaLibrary[Number(select.value)];
          if (media) adoptMedia(media);
        }
      },
      true,
    );
    add.dataset.adoptMedia = '';
    details.append(
      select,
      add,
      element(
        'p',
        getLanguage() === 'en'
          ? 'Uses an existing file. Move or remove it from the timeline after adding it.'
          : '复用已有文件，不会重新生成。加入后可在时间轴中移动或删除。',
      ),
    );
    return details;
  }

  function editNativeAnimation(action: Action) {
    try {
      stopAudio();
      const api = getEditorApi() as any;
      const slide = api?.WordControl?.m_oLogicDocument?.Slides?.[view!.pageNumber - 1];
      const tab = nativeDocument?.querySelector<HTMLElement>(
        '[role="tab"][aria-controls="animation-panel"], #toolbar [data-tab="animate"], #animate',
      );
      if (!slide || !tab) throw new Error(t('teachingNativeEditorUnavailable'));
      const effect =
        action.type === 'native_animation' ? slide.timing?.getAllAnimEffects?.()[action.stepIndex] : undefined;
      const cue = action.visualCues?.find((cue: AttentionCue) => cue.effect?.type === 'element_animation');
      const shape = effect
        ? slide.cSld.spTree.find((shape: any) => shape.Id === effect.getObjectId())
        : cue?.effect.elementId
          ? attentionTarget(slide.cSld.spTree, view?.teachingObjects ?? [], cue.effect.elementId)
          : undefined;
      if (shape) {
        const controller = api.WordControl.m_oLogicDocument.GetCurrentController();
        controller.resetSelection();
        controller.selectObject(shape, view!.pageNumber - 1);
        api.WordControl.m_oLogicDocument.Document_UpdateSelectionState?.();
      }
      tab.click();
      setOpen(false);
    } catch (error) {
      notice(String(error), true);
    }
  }
  function moveAction(id: string, to: number) {
    if (!editable() || running || timeline) return;
    const from = actions.findIndex((action) => action.id === id);
    if (from < 0 || to < 0 || to >= actions.length || from === to) return;
    const next = [...actions],
      [action] = next.splice(from, 1);
    next.splice(to, 0, action);
    selectedActionId = id;
    edit(next);
  }
  async function updateManualPage(
    operation: 'page-insert' | 'manual-assessment-write',
    args: Record<string, unknown>,
    target: Context,
  ) {
    const api = getEditorApi();
    if (operation === 'page-insert' && typeof api?.goToPage !== 'function')
      throw new Error('Slide navigation is unavailable');
    writingManualPage = true;
    try {
      const next: View = await request(operation, { ...scope(), ...args }, target);
      if (next.pageNumber !== target.page && typeof api?.goToPage === 'function') api.goToPage(next.pageNumber - 1);
      context = deckwiseEditorBridge.getContext(binding);
      await applyView(next, undefined, operation === 'manual-assessment-write');
    } finally {
      writingManualPage = false;
    }
  }

  function renderPageCreation() {
    const english = getLanguage() === 'en';
    const menu = element('details');
    menu.className = 'teaching-new-slide';
    // Keep the SDK from redirecting focus to the canvas while using this menu.
    menu.setAttribute('oo_editor_input', 'true');
    const trigger = element('summary', english ? 'New' : '新建');
    trigger.setAttribute('aria-label', english ? 'New slide' : '新建页面');
    const options = element('div');
    options.className = 'teaching-new-slide-options';
    menu.append(trigger, options);
    menu.addEventListener('focusout', (event) => {
      if (!menu.contains(event.relatedTarget as Node | null)) menu.open = false;
    });
    menu.addEventListener('keydown', (event) => {
      if (event.key !== 'Escape' || !menu.open) return;
      event.preventDefault();
      trigger.focus();
      menu.open = false;
    });
    for (const [kind, title] of [
      ['slide', english ? 'Blank slide' : '普通页'],
      ['quiz', english ? 'Quiz' : '测验页（Quiz）'],
      ['checkpoint', english ? 'Discussion' : '课堂互动页'],
    ] as const) {
      options.append(
        button(
          title,
          () => {
            trigger.focus();
            menu.open = false;
            void run(async () => {
              await saveCurrent();
              const target = deckwiseEditorBridge.getContext(binding);
              if (!view || target.page !== view.pageNumber || target.readOnly || nativeSlideshow)
                throw new Error(english ? 'The current slide changed.' : '当前页面已切换');
              await updateManualPage('page-insert', { kind }, target);
              if (kind !== 'slide')
                restoreFocus = () => panel?.querySelector<HTMLElement>('[data-manual-assessment] textarea')?.focus();
            });
          },
          !editable() || getReadonlyMode() || nativeSlideshow,
        ),
      );
    }
    return menu;
  }

  function renderManualAssessment(template: ManualAssessment) {
    const english = getLanguage() === 'en';
    const quiz = template.kind === 'quiz';
    const checkpoint = actions.find((action) => action.id === template.id);
    const form = element('form');
    form.dataset.manualAssessment = '';
    const fields = element('fieldset');
    fields.setAttribute('oo_editor_input', 'true');
    fields.disabled = !editable() || getReadonlyMode() || nativeSlideshow;
    fields.append(
      element(
        'legend',
        quiz ? (english ? 'Quiz question' : 'Quiz 题目') : english ? 'Discussion question' : '互动题目',
      ),
    );
    if (!checkpoint) fields.append(element('p', english ? 'Question incomplete' : '题目待完善'));
    form.append(fields);
    const textarea = (title: string, value: string, maxLength: number, required = false, rows = 2) => {
      const label = element('label', title);
      const input = element('textarea');
      Object.assign(input, { value, maxLength, required, rows });
      label.append(input);
      fields.append(label);
      return input;
    };
    const question = textarea(english ? 'Question' : '题干', checkpoint?.question ?? '', 500, true);
    const options = quiz
      ? textarea(
          english ? 'Options (2–4, one per line)' : '选项（2–4 项，每行一项）',
          checkpoint?.response?.options.join('\n') ?? '',
          603,
          true,
          4,
        )
      : undefined;
    const answer = element('select');
    if (options) {
      const label = element('label', english ? 'Correct answer' : '正确答案');
      answer.required = true;
      for (const [index, choice] of ['', 'A', 'B', 'C', 'D'].entries()) {
        const option = element('option', choice || (english ? 'Select an answer' : '选择答案'));
        option.value = index ? String(index - 1) : '';
        answer.append(option);
      }
      answer.value = String(checkpoint?.response?.answerIndices[0] ?? '');
      label.append(answer);
      fields.append(label);
    }
    const reference = textarea(
      quiz ? (english ? 'Explanation' : '解析') : english ? 'Reference answer' : '参考答案',
      checkpoint?.referenceAnswer?.summary ?? '',
      4000,
      !quiz,
    );
    const points = quiz
      ? undefined
      : textarea(
          english ? 'Key points (one per line)' : '答题要点（每行一项）',
          checkpoint?.referenceAnswer?.keyPoints.join('\n') ?? '',
          8007,
        );
    const submit = element('button', english ? 'Save question' : '保存题目');
    submit.type = 'submit';
    fields.append(submit);
    const lines = (field?: HTMLTextAreaElement) =>
      field?.value
        .split('\n')
        .map((line) => line.trim())
        .filter(Boolean) ?? [];
    form.addEventListener('submit', (event) => {
      event.preventDefault();
      if (fields.disabled || !editable()) return;
      const args = {
        question: question.value,
        options: lines(options),
        answer: answer.value === '' ? -1 : Number(answer.value),
        reference: reference.value,
        keyPoints: lines(points),
      };
      void run(async () => {
        await saveCurrent();
        const target = deckwiseEditorBridge.getContext(binding);
        if (page()?.manualAssessment?.id !== template.id || target.page !== view?.pageNumber || nativeSlideshow)
          throw new Error(english ? 'The current slide changed.' : '当前页面已切换');
        await updateManualPage('manual-assessment-write', args, target);
        notice(english ? 'Question saved.' : '题目已保存');
      });
    });
    return form;
  }

  function renderNarrationDraft(draft: NarrationDraft) {
    const english = getLanguage() === 'en';
    const form = element('form');
    form.dataset.teachingNarrationDraft = '';
    const label = element('label', t('teachingEmptySpeech'));
    const text = element('textarea');
    text.value = draft.text;
    text.required = true;
    text.disabled = !editable() || getReadonlyMode() || nativeSlideshow;
    label.append(text);
    const submit = element('button', english ? 'Save narration' : '保存讲解');
    submit.type = 'submit';
    submit.disabled = text.disabled || !draft.text.trim();
    const cancel = () => {
      narrationDraft = undefined;
      render();
      panel?.querySelector<HTMLButtonElement>('[data-teaching-add-narration]')?.focus();
    };
    text.addEventListener('input', () => {
      draft.text = text.value;
      draft.edited = true;
      submit.disabled = !draft.text.trim();
    });
    form.addEventListener('keydown', (event) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        cancel();
      } else if (
        !draft.edited &&
        (event.ctrlKey || event.metaKey) &&
        !event.altKey &&
        !event.shiftKey &&
        event.key.toLowerCase() === 'z'
      ) {
        event.preventDefault();
        if (!event.repeat) changeHistory(true);
      }
    });
    form.addEventListener('submit', (event) => {
      event.preventDefault();
      if (
        narrationDraft !== draft ||
        view?.pageId !== draft.pageId ||
        !editable() ||
        getReadonlyMode() ||
        nativeSlideshow ||
        actions.length >= 1000 ||
        !draft.text.trim()
      )
        return;
      const id = crypto.randomUUID();
      const index = actions.findIndex((action) => action.id === draft.afterId);
      const next = [...actions];
      next.splice(index + 1, 0, { id, type: 'speech', text: draft.text });
      if (!edit(next, false)) return;
      narrationDraft = undefined;
      selectedActionId = id;
      render();
      panel?.querySelector<HTMLTextAreaElement>('[data-teaching-inspector] textarea')?.focus();
    });
    form.append(label, submit, button(english ? 'Cancel' : '取消', cancel));
    return form;
  }

  function render(preserveLesson?: LessonRun) {
    if (!panel) return;
    stopAudio(preserveLesson);
    const scrollTop = panel.querySelector('.teaching-content')?.scrollTop ?? 0;
    panel.replaceChildren();
    renderedEditable = editable();
    if (!actions.some((action) => action.id === selectedActionId)) selectedActionId = actions[0]?.id ?? null;
    const header = element('header');
    header.append(
      element('strong', t('teachingFlow')),
      button(
        getLanguage() === 'en' ? 'Refresh' : '刷新',
        () =>
          void run(async () => {
            await saveCurrent();
            refresh();
          }),
        busy || !!draftError,
      ),
      button(getLanguage() === 'en' ? 'Stop preview' : '停止预览', () => {
        previewRequest++;
        stopAudio();
        notice(getLanguage() === 'en' ? 'Preview stopped.' : '预览已停止');
      }),
    );
    decorateTeachingButton(header.querySelectorAll('button')[0], 'refresh', true);
    decorateTeachingButton(header.querySelectorAll('button')[1], 'stop', true);
    panel.append(header);
    const status = element(
      'p',
      draftError ||
        statusText ||
        (busy
          ? getLanguage() === 'en'
            ? 'Loading…'
            : '正在读取…'
          : t('teachingStepCount', { count: actions.length })),
    );
    status.dataset.status = '';
    status.title = status.textContent ?? '';
    status.setAttribute('role', draftError || statusError ? 'alert' : 'status');
    const statusBar = element('div');
    statusBar.className = 'teaching-statusbar';
    statusBar.append(status);
    panel.append(statusBar);
    renderMediaWarnings();
    if (!view) {
      panel.append(button(getLanguage() === 'en' ? 'Reload' : '重新读取', refresh, busy));
      return;
    }
    const native = hasNativeTeaching();
    if (native && !getReadonlyMode()) statusBar.prepend(renderPageCreation());
    const template = page()?.manualAssessment;
    if (draftError || draftRevision || changed() || localDrafts.has(view.pageId)) {
      const recovery = element('div');
      recovery.className = 'teaching-cue-actions';
      const discard = button(t('teachingDiscardDraft'), () => void run(discardChanges), busy || !!lesson);
      discard.className = 'teaching-secondary';
      discard.title =
        getLanguage() === 'en'
          ? 'Discard unsaved changes for this slide and restore saved teaching'
          : '删除本页未保存修改，恢复已保存内容';
      recovery.append(discard);
      panel.append(recovery);
    }
    const previewControls = element('nav');
    previewControls.setAttribute(
      'aria-label',
      getLanguage() === 'en' ? 'Teaching playback for this slide' : '本页教学播放',
    );
    previewControls.className = 'teaching-toolbar';
    for (const [label, command, action] of [
      [getLanguage() === 'en' ? 'Canvas preview' : '画布预览', 'play', () => playTimeline()],
      [getLanguage() === 'en' ? 'Slide show' : '幻灯片放映', 'show', () => playTimeline(true)],
      [
        getLanguage() === 'en' ? 'Play full lesson' : '放映整课教学',
        'lesson',
        () => {
          void playLesson();
        },
      ],
      [getLanguage() === 'en' ? 'Pause playback' : '暂停播放', 'pause', () => timeline?.pause()],
      [getLanguage() === 'en' ? 'Resume playback' : '继续播放', 'resume', () => timeline?.resume()],
      [getLanguage() === 'en' ? 'Teacher continues' : '教师继续', 'teacher', () => timeline?.continueTeacher()],
    ] as const) {
      const control = button(label, action);
      control.dataset.previewCommand = command;
      if (command === 'lesson') control.className = 'teaching-primary';
      decorateTeachingButton(
        control,
        command === 'play'
          ? 'canvas'
          : command === 'show'
            ? 'slide'
            : command === 'lesson'
              ? 'lesson'
              : command === 'pause'
                ? 'pause'
                : command === 'teacher'
                  ? 'continue'
                  : 'play',
        true,
      );
      previewControls.append(control);
    }
    const history = element('nav');
    history.setAttribute('aria-label', t('teachingHistoryHint'));
    history.className = 'teaching-history';
    history.title = t('teachingHistoryHint');
    for (const [label, command, undo] of [
      [t('teachingUndo'), 'undo', true],
      [t('teachingRedo'), 'redo', false],
    ] as const) {
      const control = button(label, () => changeHistory(undo));
      control.dataset.teachingHistory = command;
      decorateTeachingButton(control, undo ? 'undo' : 'redo', true);
      history.append(control);
    }
    header.append(history);
    statusBar.append(previewControls);
    renderControls();
    if (page()?.locked)
      panel.append(
        element(
          'p',
          getLanguage() === 'en' ? 'This slide is locked. Teaching is read-only.' : '本页已锁定，教学内容只读。',
        ),
      );
    const content = element('div');
    content.className = 'teaching-content';
    if (template) content.append(renderManualAssessment(template));
    const flow = element('div');
    flow.className = 'teaching-flow';
    flow.setAttribute('role', 'list');
    flow.setAttribute('aria-label', t('teachingStepCount', { count: actions.length }));
    const inspector = element('section');
    inspector.className = 'teaching-inspector';
    inspector.dataset.teachingInspector = '';
    if (view?.teaching) {
      const kinds: Record<string, string> = {
        slide: getLanguage() === 'en' ? 'Teaching narration' : '教学讲解',
        quiz: getLanguage() === 'en' ? 'Question practice' : '提问练习',
        interactive: getLanguage() === 'en' ? 'Classroom interaction' : '课堂互动',
        pbl: getLanguage() === 'en' ? 'Project activity' : '项目活动',
      };
      const info = element('details');
      info.className = 'teaching-page-info';
      const toggle = element('summary');
      const icon = button(t('teachingPageInfo'), () => {});
      decorateTeachingButton(icon, 'info', true);
      toggle.setAttribute('aria-label', t('teachingPageInfo'));
      toggle.title = t('teachingPageInfo');
      toggle.append(...icon.childNodes);
      info.append(
        toggle,
        element('p', `${kinds[view.teaching.pageType] ?? view.teaching.pageType} · ${view.teaching.objective}`),
      );
      statusBar.append(info);
    }
    content.append(flow);
    panel.append(content);
    if (!actions.length && !template)
      panel.append(
        element(
          'p',
          getLanguage() === 'en'
            ? 'This slide has no narration yet. Add narration here or generate it in the main chat.'
            : '本页还没有讲解，可添加讲解或在主 Chat 中生成。',
        ),
      );
    actions.forEach((action, index) => {
      const card = action.type === 'speech' ? speechCard(action, index) : element('article');
      if (action.type !== 'speech')
        card.append(
          element(
            'strong',
            `${index + 1} · ${action.type === 'interaction_checkpoint' ? (action.checkpointKind === 'chapter_summary' ? (getLanguage() === 'en' ? 'Classroom question' : '课堂提问') : getLanguage() === 'en' ? 'Pause and wait for the teacher' : '暂停，等待教师继续') : action.type === 'audio_clip' ? (getLanguage() === 'en' ? 'Music / audio' : '音乐 / 音频') : action.type === 'video_clip' ? (getLanguage() === 'en' ? 'Video' : '视频') : action.type === 'music_slot' ? (getLanguage() === 'en' ? 'Music · Pending generation' : '音乐 · 尚待生成') : action.type === 'delay' ? (getLanguage() === 'en' ? 'Pause' : '停顿') : action.type === 'native_animation' ? (getLanguage() === 'en' ? `PPT animation · Step ${action.stepIndex + 1}` : `PPT 动画 · 第 ${action.stepIndex + 1} 步`) : action.type}`,
          ),
        );
      if (
        action.id !== template?.id &&
        action.type === 'interaction_checkpoint' &&
        action.checkpointKind === 'chapter_summary'
      ) {
        for (const [labelText, value, apply] of [
          [
            getLanguage() === 'en' ? 'Question' : '问题',
            action.question,
            (value: string, next: Action) => {
              next.question = value;
            },
          ],
          [
            getLanguage() === 'en' ? 'Reference answer' : '参考答案',
            action.referenceAnswer.summary,
            (value: string, next: Action) => {
              next.referenceAnswer.summary = value;
              next.context.chapterSummary = value;
            },
          ],
          [
            getLanguage() === 'en' ? 'Answer points (one per line)' : '答案要点（每行一项）',
            action.referenceAnswer.keyPoints.join('\n'),
            (value: string, next: Action) => {
              next.referenceAnswer.keyPoints = value
                .split('\n')
                .map((s) => s.trim())
                .filter(Boolean);
            },
          ],
        ] as const) {
          const label = element('label', labelText),
            field = element('textarea');
          field.value = value;
          field.disabled = !editable();
          field.setAttribute('aria-label', labelText);
          field.addEventListener('change', () => {
            if (!field.value.trim()) {
              notice(
                getLanguage() === 'en' ? 'Enter a question and a reference answer.' : '提问和参考答案不能为空',
                true,
              );
              return;
            }
            const next = structuredClone(actions);
            apply(field.value, next[index]);
            edit(next);
          });
          label.append(field);
          card.append(label);
        }
      }
      if (
        action.id !== template?.id &&
        action.type === 'interaction_checkpoint' &&
        action.checkpointKind === 'chapter_summary'
      ) {
        const response = action.response ?? { kind: 'short_answer', options: [], answerIndices: [] };
        const pageId = view?.pageId;
        const saveResponse = async (nextResponse: typeof response) => {
          try {
            const runtime = await loadTeachingPreviewRuntime();
            runtime.evaluateQuestionAnswer(nextResponse, nextResponse.answerIndices);
            if (view?.pageId !== pageId || actions[index]?.id !== action.id || !editable()) return;
            const next = structuredClone(actions);
            next[index].response = nextResponse;
            edit(next);
          } catch {
            notice(
              getLanguage() === 'en'
                ? 'Enter 2–8 distinct options and valid answer numbers. True/false questions must have exactly two options.'
                : '题型设置无效：请填写 2–8 个不同选项和有效答案序号；判断题须有两个选项。',
              true,
            );
          }
        };
        const label = element('label', getLanguage() === 'en' ? 'Question type' : '题型');
        const kind = element('select');
        kind.setAttribute('aria-label', getLanguage() === 'en' ? 'Question type' : '题型');
        for (const [value, text] of [
          ['single', getLanguage() === 'en' ? 'Single choice' : '单选'],
          ['multiple', getLanguage() === 'en' ? 'Multiple choice' : '多选'],
          ['judge', getLanguage() === 'en' ? 'True/false' : '判断'],
          ['short_answer', getLanguage() === 'en' ? 'Short answer' : '简答'],
          ['discussion', getLanguage() === 'en' ? 'Discussion' : '讨论'],
          ['practice', getLanguage() === 'en' ? 'Practice activity' : '活动练习'],
          ['pbl', getLanguage() === 'en' ? 'Project activity' : '项目活动'],
        ])
          kind.append(new Option(text, value));
        kind.value = response.kind;
        kind.disabled = !editable();
        kind.addEventListener('change', () => {
          const closed = ['single', 'multiple', 'judge'].includes(kind.value);
          const options = !closed
            ? []
            : kind.value === 'judge'
              ? [getLanguage() === 'en' ? 'True' : '正确', getLanguage() === 'en' ? 'False' : '错误']
              : response.options.length >= 2
                ? response.options
                : [getLanguage() === 'en' ? 'Option one' : '选项一', getLanguage() === 'en' ? 'Option two' : '选项二'];
          void saveResponse({ kind: kind.value, options, answerIndices: closed ? [0] : [] });
        });
        label.append(kind);
        card.append(label);
        if (response.options.length) {
          const optionsLabel = element('label', getLanguage() === 'en' ? 'Options (one per line)' : '选项（每行一项）'),
            options = element('textarea');
          options.setAttribute('aria-label', getLanguage() === 'en' ? 'Options (one per line)' : '选项（每行一项）');
          options.value = response.options.join('\n');
          options.disabled = !editable();
          options.addEventListener(
            'change',
            () =>
              void saveResponse({
                ...response,
                options: options.value
                  .split('\n')
                  .map((s) => s.trim())
                  .filter(Boolean),
              }),
          );
          optionsLabel.append(options);
          card.append(optionsLabel);
          const answerLabel = element(
              'label',
              getLanguage() === 'en'
                ? 'Correct answer numbers (starting at 1, separated by commas)'
                : '正确答案序号（从 1 开始，多选用逗号分隔）',
            ),
            answer = element('input');
          answer.setAttribute('aria-label', getLanguage() === 'en' ? 'Correct answer numbers' : '正确答案序号');
          answer.value = response.answerIndices.map((i: number) => i + 1).join(',');
          answer.disabled = !editable();
          answer.addEventListener(
            'change',
            () =>
              void saveResponse({
                ...response,
                answerIndices: answer.value.split(',').map((s) => Number(s.trim()) - 1),
              }),
          );
          answerLabel.append(answer);
          card.append(answerLabel);
        }
      }
      if (action.type === 'audio_clip' || action.type === 'video_clip') {
        const media = element('section');
        media.dataset.mediaPreview = '';
        media.className = 'teaching-media-preview';
        media.append(
          element(
            'p',
            action.durationMs
              ? t('teachingMediaDuration', { seconds: action.durationMs / 1000 })
              : t('teachingMediaDurationLoading'),
          ),
          button(t('teachingMediaReload'), () => void run(() => previewMedia(action, false)), busy || nativeSlideshow),
        );
        card.append(media);
      }
      if (action.type === 'interaction_checkpoint' && action.checkpointKind !== 'chapter_summary')
        card.append(element('p', t('teachingTeacherPauseHint')));
      if (action.type === 'music_slot') {
        card.append(
          element('p', action.title),
          element(
            'p',
            getLanguage() === 'en'
              ? 'Music has not been generated for this slot. Continue the music task in the main chat.'
              : '此位置的音乐尚未生成，请在主 Chat 中继续完成音乐任务。',
          ),
        );
      }
      if (action.type === 'delay') {
        const label = element('label', getLanguage() === 'en' ? 'Pause duration (ms)' : '停顿时长（毫秒）');
        const duration = element('input');
        duration.type = 'number';
        duration.min = '0';
        duration.max = '30000';
        duration.step = '100';
        duration.value = String(action.durationMs);
        duration.disabled = !editable();
        duration.addEventListener('change', () => {
          const ms = duration.valueAsNumber;
          if (!Number.isInteger(ms) || ms < 0 || ms > 30000) {
            duration.value = String(action.durationMs);
            notice(
              getLanguage() === 'en'
                ? 'Enter a whole number between 0 and 30,000 milliseconds.'
                : '停顿时长须为 0–30000 毫秒的整数',
              true,
            );
            return;
          }
          edit(actions.map((entry, i) => (i === index ? { ...entry, durationMs: ms } : entry)));
        });
        label.append(duration);
        card.append(label);
      }
      card.dataset.actionId = action.id;
      if (action.type === 'native_animation')
        card.append(
          button(t('teachingEditAnimation'), () => editNativeAnimation(action), !editable() || nativeSlideshow),
        );
      const controls = element('div');
      controls.className = 'teaching-node-controls';
      controls.append(
        button(
          getLanguage() === 'en' ? 'Move up' : '上移',
          () => {
            moveAction(action.id, index - 1);
          },
          !editable() || index === 0,
        ),
        button(
          getLanguage() === 'en' ? 'Move down' : '下移',
          () => {
            moveAction(action.id, index + 1);
          },
          !editable() || index === actions.length - 1,
        ),
        button(
          getLanguage() === 'en' ? 'Delete' : '删除',
          () => edit(actions.filter((_, i) => i !== index)),
          !editable() || action.type === 'native_animation' || action.id === template?.id,
        ),
      );
      for (const [i, control] of [...controls.querySelectorAll('button')].entries())
        decorateTeachingButton(control, (['up', 'down', 'delete'] as const)[i], true);
      const row = element('article');
      row.dataset.actionId = action.id;
      row.setAttribute('role', 'listitem');
      if (action.id === selectedActionId) row.dataset.selected = '';
      const choose = button('', () => {
        if (timeline || running) return;
        selectedActionId = action.id;
        render();
      });
      choose.className = 'teaching-step';
      choose.setAttribute('aria-pressed', String(action.id === selectedActionId));
      const number = element('span', String(index + 1));
      number.className = 'teaching-step-number';
      const copy = element('span'),
        summary = element('span', teachingStepSummary(action));
      copy.className = 'teaching-step-copy';
      summary.className = 'teaching-step-summary';
      copy.append(element('strong', teachingStepTitle(action)), summary);
      if (action.type === 'speech' && action.pauseAfterMs) {
        const badge = element('span', speechPauseLabel(action.pauseAfterMs));
        badge.className = 'teaching-step-badge';
        copy.append(badge);
      }
      for (const type of ['spotlight', 'highlight']) {
        if (action.visualCues?.some((cue: AttentionCue) => cue.effect?.type === type)) {
          const badge = element(
            'span',
            t(type === 'spotlight' ? 'teachingSpotlightEffect' : 'teachingHighlightEffect'),
          );
          badge.className = 'teaching-step-badge';
          copy.append(badge);
        }
      }
      choose.append(number, copy);
      row.append(choose, controls);
      choose.draggable = editable() && !timeline && !running;
      row.addEventListener('dragstart', (event) => {
        if (!choose.draggable) {
          event.preventDefault();
          return;
        }
        draggedActionId = action.id;
        event.dataTransfer?.setData('text/plain', action.id);
      });
      row.addEventListener('dragover', (event) => {
        if (draggedActionId && editable() && !timeline && !running) {
          event.preventDefault();
          row.dataset.dropTarget = '';
        }
      });
      row.addEventListener('dragleave', () => delete row.dataset.dropTarget);
      row.addEventListener('drop', (event) => {
        if (!draggedActionId) return;
        event.preventDefault();
        delete row.dataset.dropTarget;
        if (draggedActionId) moveAction(draggedActionId, index);
        draggedActionId = null;
      });
      row.addEventListener('dragend', () => {
        draggedActionId = null;
        panel?.querySelectorAll<HTMLElement>('[data-drop-target]').forEach((node) => delete node.dataset.dropTarget);
      });
      flow.append(row);
      if (action.id === selectedActionId) {
        inspector.dataset.actionId = action.id;
        inspector.setAttribute(
          'aria-label',
          t('teachingStepDetail', { step: index + 1, title: teachingStepTitle(action) }),
        );
        card.firstElementChild?.remove();
        inspector.append(...card.childNodes);
        row.append(inspector);
        if (action.type === 'audio_clip' || action.type === 'video_clip')
          queueMicrotask(() => {
            if (
              disposed ||
              lesson ||
              nativeSlideshow ||
              busy ||
              previewAudio?.isConnected ||
              selectedActionId !== action.id ||
              changed()
            )
              return;
            const token = epoch;
            void previewMedia(action, false).catch((error) => {
              if (!disposed && token === epoch && selectedActionId === action.id)
                notice(`${t('teachingMediaFailed')} ${String(error)}`, true);
            });
          });
      }
    });
    const footer = element('footer');
    const addSpeech = button(
      t('teachingAddAfter'),
      () => {
        if (!editable()) return;
        if (native) {
          if (getReadonlyMode() || nativeSlideshow) return;
          narrationDraft ??= { pageId: view!.pageId, afterId: selectedActionId, text: '', edited: false };
          render();
          panel?.querySelector<HTMLTextAreaElement>('[data-teaching-narration-draft] textarea')?.focus();
          return;
        }
        const index = actions.findIndex((action) => action.id === selectedActionId);
        const next = [...actions];
        const id = crypto.randomUUID();
        next.splice(index + 1, 0, { id, type: 'speech', text: '' });
        selectedActionId = id;
        edit(next);
        panel?.querySelector<HTMLTextAreaElement>('[data-teaching-inspector] textarea')?.focus();
      },
      !editable() || actions.length >= 1000 || (native && (getReadonlyMode() || nativeSlideshow)),
    );
    addSpeech.dataset.teachingAddNarration = '';
    decorateTeachingButton(addSpeech, 'plus');
    addSpeech.querySelector('span')!.textContent = t('teachingAddSpeech');
    footer.append(addSpeech);
    if (native && narrationDraft?.pageId === view.pageId) footer.append(renderNarrationDraft(narrationDraft));
    footer.append(renderMediaLibrary());
    const advanced = element('details');
    advanced.append(element('summary', t('teachingEditAnimation')));
    advanced.append(
      button(
        getLanguage() === 'en' ? 'Link PPT animations on this slide' : '绑定本页 PPT 动画',
        () => {
          try {
            const source = view?.project.source?.sha256;
            if (!onlineNative && (!source || deckwisePageLineage.context()?.sourceSha256 !== source))
              throw new Error(
                getLanguage() === 'en'
                  ? 'Save and reopen the PPT before linking animations for this slide.'
                  : '请先保存并重新打开 PPT，再绑定当前页动画',
              );
            const { effects } = inspectTeachingAnimations(view!.pageNumber);
            if (!effects.length)
              throw new Error(
                getLanguage() === 'en'
                  ? 'This slide has no animations to link. Add them on the Animations tab and save first.'
                  : '本页没有可绑定的 PPT 动画，请先用原生动画功能添加并保存',
              );
            if (actions.length + effects.length > 1000)
              throw new Error(
                getLanguage() === 'en' ? 'This slide has reached the teaching step limit.' : '本页教学节点超过数量限制',
              );
            const signatures = onlineNative ? nativeAnimationSignatures(view!.pageNumber, true) : undefined;
            edit([
              ...actions,
              ...effects.map((_, stepIndex) => ({
                id: crypto.randomUUID(),
                type: 'native_animation',
                version: 1,
                ...(signatures ? { expectedAnimation: signatures[stepIndex] } : { sourceSha256: source }),
                stepIndex,
              })),
            ]);
            notice(
              getLanguage() === 'en'
                ? 'All PPT animation steps for this slide were added. Move steps up or down to place narration or media between animations.'
                : '已添加本页全部 PPT 动画步骤，可上下移动节点，将讲解或媒体排列到动画之间。',
            );
          } catch (error) {
            notice(String(error), true);
          }
        },
        !editable() || nativeSlideshow || actions.some((action) => action.type === 'native_animation'),
      ),
    );
    if (actions.some((action) => action.type === 'native_animation'))
      advanced.append(
        button(
          getLanguage() === 'en' ? 'Remove animation links' : '移除动画绑定',
          () => edit(actions.filter((action) => action.type !== 'native_animation')),
          !editable(),
        ),
      );
    footer.append(advanced);
    const saveButton = button(
      getLanguage() === 'en' ? 'Save teaching for this slide' : '保存本页教学',
      save,
      !editable() || !changed(),
    );
    saveButton.dataset.save = '';
    decorateTeachingButton(saveButton, 'save', true);
    history.append(saveButton);
    panel.append(footer);
    content.scrollTop = scrollTop;
    if (!template || selectedActionId !== template.id)
      flow.querySelector<HTMLElement>('[data-selected]')?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
  }

  function showPanel(next: 'teaching' | 'images' | null) {
    if (disposed || (next === 'images' && getReadonlyMode())) return;
    const wasOpen = open;
    const wereImagesOpen = imagesOpen;
    if (next && panel && (nativeDocument?.getElementById('right-menu')?.getBoundingClientRect().width ?? 0) <= 50)
      nativeDocument?.getElementById('id-right-menu-slide')?.click();
    open = next === 'teaching';
    imagesOpen = next === 'images';
    if (!open && wasOpen) {
      clearTimeout(statusTimer);
      stopAudio();
    }
    if (panel) panel.hidden = !open;
    if (imageTools) imageTools.element.hidden = !imagesOpen;
    sidebar.update(true, open);
    imageSidebar?.update(true, imagesOpen);
    panelLayout?.sync(open || imagesOpen);
    send('document:ui-changed', { teachingOpen: open });
    if (open !== wasOpen || imagesOpen) {
      lifecycle?.update();
      if (open) pollTasks();
    }
    if (imagesOpen && !wereImagesOpen) imageTools?.updateSelection('opened');
  }
  function setOpen(expanded: boolean) {
    if (expanded || open) showPanel(expanded ? 'teaching' : null);
  }
  const localEditorDocument = () => (findEditorWindow() === window ? document : undefined);
  const sidebar = createSidebarEntry(
    () => setOpen(!open),
    () => (getLanguage() === 'en' ? 'Teaching timeline' : '教学时间轴'),
    undefined,
    undefined,
    localEditorDocument,
  );
  const imageSidebar = editorImages
    ? createSidebarEntry(
        () => showPanel(imagesOpen ? null : 'images'),
        () => (getLanguage() === 'en' ? 'AI image tools' : 'AI 图片工具'),
        () => !getReadonlyMode(),
        '<path d="M16 3h5v5m-2 3v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h7m5 3 4-4M3 15l4-4 6 6 2-2 4 4"/><circle cx="9" cy="8" r="1"/>',
      )
    : undefined;
  const mount = () => {
    const doc = findEditorWindow()?.document;
    if (doc) {
      const container = doc.querySelector<HTMLElement>('#right-menu .right-panel');
      if (!container) return;
      if (panel?.ownerDocument === doc) return;
      panel?.remove();
      stopNativeClicks?.();
      panelLayout?.dispose();
      nativeDocument = doc;
      imageTools?.dispose();
      imageTools = editorImages
        ? createDeckwiseImageTools(doc, (operation, args) =>
            request(operation, args, deckwiseEditorBridge.getContext(binding)),
          )
        : undefined;
      panelLayout = createTeachingPanelLayout(doc);
      const style = element('style');
      style.textContent =
        `
        .right-panel:has(> .deckwise-teaching-sidebar) { position:relative; height:100%; }
        .deckwise-teaching-sidebar { position:absolute; inset:0 40px 0 0; z-index:20; background:var(--background-normal,#fff); color:var(--text-normal,#222); overflow:auto; padding:12px; font:13px/1.5 Arial,sans-serif; user-select:text; }
        .deckwise-teaching-sidebar[hidden] { display:none; }
        .deckwise-teaching-sidebar header { display:flex; flex-wrap:wrap; align-items:center; gap:6px; }
        .deckwise-teaching-sidebar header strong { flex:1 0 100%; }
        .deckwise-teaching-sidebar .teaching-attention { margin-top:12px; padding-top:10px; border-top:1px solid #ddd; }
        .deckwise-teaching-sidebar .teaching-attention fieldset { max-height:180px; overflow:auto; margin:8px 0; border:1px solid #bbb; }
        .deckwise-teaching-sidebar .teaching-target { display:flex; align-items:center; gap:6px; }
        .deckwise-teaching-sidebar .teaching-target input { display:inline-block; width:auto; flex:none; }
        .deckwise-teaching-sidebar article[data-playing] { box-shadow:inset 3px 0 #3977c5; padding-left:8px; }
        .deckwise-teaching-sidebar article { padding:12px 0; border-top:1px solid var(--border-regular-control,#ddd); }
        .deckwise-teaching-sidebar textarea,.deckwise-teaching-sidebar input,.deckwise-teaching-sidebar select { display:block; width:100%; box-sizing:border-box; margin:6px 0; padding:6px; color:inherit; background:var(--background-normal,#fff); border:1px solid #bbb; border-radius:4px; user-select:text; }
        .deckwise-teaching-sidebar textarea { resize:vertical; }
        .deckwise-teaching-sidebar button { border:1px solid #bbb; border-radius:4px; background:var(--background-normal,#fff); color:inherit; padding:5px 7px; margin:3px 3px 3px 0; cursor:pointer; }
        .deckwise-teaching-sidebar button:disabled { opacity:.5; cursor:default; }
        .deckwise-teaching-sidebar :focus-visible { outline:2px solid #3977c5; outline-offset:1px; }
        .deckwise-teaching-sidebar [role=alert] { color:#b22; }
        .deckwise-teaching-sidebar p { margin:6px 0; overflow-wrap:anywhere; }
        .deckwise-teaching-sidebar footer { padding-top:12px; border-top:1px solid #ddd; }
      ` +
        teachingFlowStyles +
        (editorImages ? editorImageStyles : '');
      doc.head.append(style);
      panel = element('aside');
      panel.className = 'deckwise-teaching-sidebar';
      panel.setAttribute('aria-label', getLanguage() === 'en' ? 'Teaching timeline' : '教学时间轴');
      panel.hidden = !open;
      // Keep native canvas shortcuts from consuming typing, selection and media controls.
      container.append(panel);
      if (imageTools) container.append(imageTools.element);
      for (const surface of [panel, imageTools?.element])
        for (const type of ['keydown', 'keyup', 'keypress', 'pointerdown', 'mousedown', 'wheel'])
          surface?.addEventListener(type, (event) => event.stopPropagation());
      const nativeClick = (event: Event) => {
        const target = event.target as Element;
        const menu = panel?.querySelector<HTMLDetailsElement>('.teaching-new-slide[open]');
        if (menu && !menu.contains(target)) menu.open = false;
        if (target.closest('#right-menu .tool-menu-btns button:not(.agent-sidebar-entry)')) {
          if (open || imagesOpen) showPanel(null);
        }
      };
      doc.addEventListener('click', nativeClick);
      const api = getEditorApi();
      const isSlideShow = () => typeof api?.isSlideShow === 'function' && api.isSlideShow() === true;
      const slideshowChanged = () => {
        nativeSlideshow = isSlideShow();
        if (startingSlideshow || teachingSlideshow) return;
        stopAudio();
        if (nativeSlideshow)
          notice(
            getLanguage() === 'en'
              ? 'Native slideshow started and stopped the teaching preview. The native slideshow does not play the teaching timeline automatically.'
              : '原生放映已开始，教学预览已停止；原生放映暂不自动播放教学时间轴。',
          );
        else
          notice(
            getLanguage() === 'en'
              ? 'Native slideshow exited. You can preview teaching for this slide again.'
              : '已退出原生放映，可重新预览本页教学',
          );
      };
      const slideshowEvents = ['asc_onStartDemonstration', 'asc_onDemonstrationSlideChanged', 'asc_onEndDemonstration'];
      if (api?.asc_registerCallback && api.asc_unregisterCallback)
        for (const event of slideshowEvents) api.asc_registerCallback(event, slideshowChanged);
      nativeSlideshow = isSlideShow();
      stopNativeClicks = () => {
        for (const event of slideshowEvents) api?.asc_unregisterCallback?.(event, slideshowChanged);
        doc.removeEventListener('click', nativeClick);
        style.remove();
      };
      showPanel(open ? 'teaching' : imagesOpen ? 'images' : null);
      render();
      return;
    }
  };
  lifecycle = mountPanelContext({
    isActive: () => !disposed && (open || imagesOpen),
    refresh: () => {
      if (disposed || (!open && !imagesOpen)) return;
      mount();
      imageSidebar?.update(true, imagesOpen);
      if (imagesOpen) {
        if (getReadonlyMode()) showPanel(null);
        else imageTools?.updateSelection();
        return;
      }
      try {
        if (lesson?.navigating || lesson?.continuous || projectingMotions || writingManualPage) return;
        if (onlineNative && running) {
          refreshAfterAction = true;
          return;
        }
        if (hasUnsavedChanges() && !hasNativeTeaching()) {
          notice(
            getLanguage() === 'en'
              ? 'Autosaving the PPT. The teaching timeline will sync after the save.'
              : 'PPT 正在自动保存，完成后将同步教学时间轴。',
          );
          return;
        }
        const next = deckwiseEditorBridge.getContext(binding);
        const native = hasNativeTeaching() ? readNativeTeaching() : undefined;
        if (
          busy &&
          native &&
          readingRevision === native.revision &&
          context &&
          next.page === context.page &&
          next.editGeneration === context.editGeneration
        )
          return;
        if (native) {
          if (
            !view ||
            native.pages[(next.page ?? 1) - 1]?.pageId !== view.pageId ||
            native.revision !== view.project.teachingRevision ||
            !samePageOrder(native.pages)
          ) {
            readingRevision = native.revision;
            void load(next);
            return;
          }
          context = next;
          view.teachingObjects = nativeTeachingObjects(next.page ?? 1).map(
            ({ nativeShape: _nativeShape, ...object }) => ({ ...object, aliases: [] }),
          );
          return;
        }
        if (!context || next.page !== context.page || next.editGeneration !== context.editGeneration) void load(next);
      } catch {
        /* The next SDK context event retries after initialization. */
      }
    },
  });
  const nativeChanged = () => queueMicrotask(() => lifecycle?.update());
  window.addEventListener('deckwise-native-teaching-changed', nativeChanged);
  sidebar.update(true, true);
  imageSidebar?.update(true, false);
  lifecycle?.update();
  pollTasks();
  return {
    refresh,
    setOpen,
    receive(id: string, payload: any) {
      const entry = pending.get(id);
      if (!entry) return;
      pending.delete(id);
      clearTimeout(entry.timer);
      if (payload.error) entry.reject(new Error(payload.error));
      else entry.resolve(payload.result);
    },
    dispose() {
      window.removeEventListener('deckwise-native-teaching-changed', nativeChanged);
      disposed = true;
      imageTools?.dispose();
      epoch++;
      clearTimeout(statusTimer);
      clearTimeout(saveTimer);
      stopAudio();
      sidebar.dispose();
      imageSidebar?.dispose();
      panelLayout?.dispose();
      lifecycle?.dispose();
      stopNativeClicks?.();
      panel?.remove();
      for (const entry of pending.values()) {
        clearTimeout(entry.timer);
        entry.reject(new Error('Teaching editor closed'));
      }
      pending.clear();
    },
  };
}
