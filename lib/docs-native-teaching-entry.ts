import { LanguageCode, loadLocale, setLanguage } from '@ranuts/shared/i18n';
import { getEditorApi } from './agent-plugin/editor-bridge';
import { deckwiseEditorBridge } from './deckwise-editor-bridge';
import { loadOnlineTeaching, type OnlineTeachingSeed } from './deckwise-native-teaching';
import { routeNativeTeaching } from './deckwise-native-teaching-router';
import { mountDeckwiseTeachingSidebar } from './deckwise-teaching-sidebar';
import { connectNativeTeachingSave } from './docs-native-teaching-save';
import { onlineTeachingTts } from './docs-native-teaching-tts';
import { installSlideSourceIdentity } from './onlyoffice/guards/slide-source-identity';
import { setReadonlyState } from './onlyoffice/readonly';

const writes = new Set([
  'write',
  'lock',
  'confirm',
  'assessment-write',
  'assessment-insert',
  'classroom:audio:import',
  'repair-background-region',
  'media:adopt',
  'adopt-audio',
]);

type TeachingRpc = {
  callPRC<T>(
    request: { type: string; assetId?: string },
    timeout: number,
    callback: (timedOut: boolean, reply?: { code: number; data?: T }) => void,
  ): void;
};

// This entry runs in the online presentation SDK before binary document import.
const api = getEditorApi();
if (api?.asc_registerCallback && api.asc_unregisterCallback && installSlideSourceIdentity(window)) {
  const readyEvent = 'asc_onDocumentContentReady';
  let sidebar: ReturnType<typeof mountDeckwiseTeachingSidebar> | undefined;
  let closed = false;
  async function mount() {
    api?.asc_unregisterCallback?.(readyEvent, ready);
    const rpc = (api as unknown as { CoAuthoringApi?: TeachingRpc }).CoAuthoringApi;
    function read<T>(assetId?: string): Promise<T | null> {
      return new Promise((resolve, reject) => {
        if (!rpc?.callPRC) return reject(new Error('在线教学服务不可用'));
        rpc.callPRC<T>({ type: 'deckwiseTeachingRead', ...(assetId ? { assetId } : {}) }, 31_000, (timeout, reply) => {
          if (timeout || reply?.code !== 200) reject(new Error('团队教学内容加载失败，请重新打开课件'));
          else resolve(reply.data ?? null);
        });
      });
    }
    const teaching = await loadOnlineTeaching(
      () => read<OnlineTeachingSeed>(),
      async (id) => {
        const audio = await read<{ mime: string; sha256: string; bytesBase64: string }>(id);
        if (
          !audio ||
          !['audio/mpeg', 'audio/wav'].includes(audio.mime) ||
          typeof audio.bytesBase64 !== 'string' ||
          audio.bytesBase64.length > 22_369_624
        )
          throw new Error('团队课件音频无效');
        const bytes = Uint8Array.from(atob(audio.bytesBase64), (c) => c.charCodeAt(0));
        const sha256 = Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)), (byte) =>
          byte.toString(16).padStart(2, '0'),
        ).join('');
        if (!bytes.length || bytes.length > 16 * 1024 * 1024 || sha256 !== audio.sha256)
          throw new Error('团队课件音频校验失败');
        return new Blob([bytes], { type: audio.mime });
      },
    );
    if (!teaching) return;
    const lang = document.documentElement.lang.toLowerCase() || navigator.language.toLowerCase();
    const language = lang.startsWith('zh') ? LanguageCode.ZH : LanguageCode.EN;
    const [save] = await Promise.all([
      connectNativeTeachingSave(api, Reflect.get(window, 'AscCommon')),
      loadLocale(language),
    ]);
    if (closed || api !== getEditorApi()) return;
    // Online authoring requires server acknowledgement of an exclusive teaching commit.
    setReadonlyState(!save);
    setLanguage(language);
    const binding = {
      documentId: teaching.documentId,
      projectId: teaching.documentId,
      sessionId: crypto.randomUUID(),
    };
    const tts = save && onlineTeachingTts(api, save);
    deckwiseEditorBridge.reset(binding);
    sidebar = mountDeckwiseTeachingSidebar(
      binding,
      (type, payload, id) => {
        if (type !== 'document:teaching-request' || !id) return;
        const { operation, args, context } = payload;
        void (async () => {
          if (tts && (operation.startsWith('tts:') || operation.startsWith('classroom:tts:')))
            return tts(operation, args, context.page ?? 1);
          if (operation.startsWith('editor-image:')) {
            const match = /^\/online-editor\/([a-f0-9-]{36})\/office-sdk\//u.exec(location.pathname);
            if (!match) throw new Error('团队生图服务不可用，请重新打开课件。');
            const response = await fetch(`/online-editor/${match[1]}/editor-image`, {
              method: 'POST',
              headers: { 'content-type': 'application/json' },
              body: JSON.stringify({
                operation,
                args,
                context: { page: context.page, editGeneration: context.editGeneration },
              }),
            });
            const result = await response.json();
            if (!response.ok) throw new Error(result.error || '团队图片生成失败');
            return result.result;
          }
          if (['tts:models', 'tts:list', 'media:list', 'classroom:tts:models'].includes(operation)) return [];
          throw new Error('在线课件尚未接通此教学操作');
        })().then(
          (result) => sidebar?.receive(id, { result }),
          (error) => sidebar?.receive(id, { error: error instanceof Error ? error.message : String(error) }),
        );
      },
      true,
      (operation, args, page) => {
        if (operation === 'undo' || operation === 'redo')
          return Promise.reject(new Error('在线编辑请直接修改教学内容。'));
        if (!writes.has(operation)) return routeNativeTeaching(operation, args, page, true);
        if (!save) return Promise.reject(new Error('教学协作服务不可用，当前为只读。'));
        return save(() => routeNativeTeaching(operation, args, page, true));
      },
    );
    sidebar.setOpen(false);
  }
  function ready() {
    void mount().catch((error: unknown) => {
      if (closed) return;
      console.error('WiseOffice could not open online teaching', error);
      const notice = document.createElement('p');
      notice.setAttribute('role', 'alert');
      notice.style.cssText =
        'position:fixed;bottom:16px;right:16px;z-index:10000;background:#fff;color:#98271c;padding:12px';
      notice.textContent = '团队讲解词加载失败，请关闭后重新打开课件。';
      document.body.append(notice);
    });
  }
  api.asc_registerCallback(readyEvent, ready);
  window.addEventListener(
    'pagehide',
    () => {
      closed = true;
      api.asc_unregisterCallback?.(readyEvent, ready);
      sidebar?.dispose();
    },
    { once: true },
  );
}
