/**
 * 25. Copy teaching data through native duplication and the slide clipboard.
 */
/** Capture native slide duplication before the new slide enters the presentation. */
type Slide = { createDuplicate?: (...args: unknown[]) => Slide };
const tracked = new WeakSet<object>();
export function trackTeachingSlideCopy(slide: Slide, copied: (duplicate: Slide) => void) {
  if (tracked.has(slide) || typeof slide.createDuplicate !== 'function') return;
  const duplicate = slide.createDuplicate;
  slide.createDuplicate = function (...args) {
    const result = duplicate.apply(this, args);
    copied(result);
    return result;
  };
  tracked.add(slide);
}

type Selection = { SlideObjects?: Slide[]; ThemeName?: string };
type ClipboardSdk = {
  CopyProcessor?: {
    prototype: {
      Start(): unknown;
      copyPresentation2(root: unknown, logic: object, selection?: Selection[]): unknown;
    };
  };
  PasteProcessor?: {
    prototype: {
      api: { WordControl?: { m_oLogicDocument?: object } };
      _readPresentationSelectedContent2(data: unknown, ...args: unknown[]): ArrayResult;
    };
  };
};
type ArrayResult = { content: Array<{ content?: Selection | null }> };
const clipboards = new WeakMap<object, (slides: Slide[]) => Array<(slide: Slide) => void> | undefined>();
const installed = new WeakSet<ClipboardSdk>();

export function trackTeachingSlideClipboard(
  sdk: ClipboardSdk | undefined,
  logic: object,
  capture: (slides: Slide[]) => Array<(slide: Slide) => void> | undefined,
) {
  const copy = sdk?.CopyProcessor?.prototype;
  const paste = sdk?.PasteProcessor?.prototype;
  if (!sdk || !copy?.Start || !copy.copyPresentation2 || !paste?._readPresentationSelectedContent2) return;
  clipboards.set(logic, capture);
  if (installed.has(sdk)) return;
  installed.add(sdk);
  const selections = new WeakMap<object, { logic: object; apply: Array<(slide: Slide) => void> }>();
  // shortcut: the teaching snapshot stays in this editor session until cross-document media transfer is supported.
  let last: { logic: object; apply: Array<(slide: Slide) => void>; data: string } | undefined;
  const start = copy.Start;
  copy.Start = function () {
    selections.delete(this);
    const data = start.call(this);
    const selection = selections.get(this);
    last =
      selection && typeof data === 'string' && data.startsWith('pptData;')
        ? { ...selection, data: data.slice('pptData;'.length) }
        : undefined;
    selections.delete(this);
    return data;
  };
  const write = copy.copyPresentation2;
  copy.copyPresentation2 = function (root, logic, selection) {
    // The source-format selection contains the original slides even when the default selection strips backgrounds.
    const slides = selection?.[1]?.SlideObjects;
    const apply = slides?.length ? clipboards.get(logic)?.(slides) : undefined;
    if (!apply || !selection?.[0]) return write.call(this, root, logic, selection);
    selections.set(this, { logic, apply });
    const theme = selection[0].ThemeName;
    // Selected slides use their layout records. The theme header distinguishes otherwise identical copies.
    selection[0].ThemeName = crypto.randomUUID();
    try {
      return write.call(this, root, logic, selection);
    } finally {
      selection[0].ThemeName = theme;
    }
  };
  const read = paste._readPresentationSelectedContent2;
  paste._readPresentationSelectedContent2 = function (data, ...args) {
    const result = read.call(this, data, ...args);
    if (last && data === last.data && this.api.WordControl?.m_oLogicDocument === last.logic) {
      const { apply } = last;
      for (const option of result.content) {
        const slides = option.content?.SlideObjects;
        if (slides?.length === apply.length)
          slides.forEach((slide, index) => trackTeachingSlideCopy(slide, apply[index]));
      }
    }
    return result;
  };
}
