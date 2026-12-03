import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { expect, test } from './lib/l0';
import { buildPptx, toBase64 } from './lib/ooxml';

test('whole-slide paste copies the teaching snapshot with independent IDs', async ({ page, l0, browserName }) => {
  test.setTimeout(120_000);
  const binding = { projectId: 'copy-test', documentId: 'copy-lesson', sessionId: 'isolated' };
  await page.goto('/embed-demo.html');
  await page.evaluate(() => {
    document.querySelector('#status')!.textContent = 'loading';
    (document.querySelector('#editorFrame') as HTMLIFrameElement).src = '/editor?embed=1&deckwise=1';
  });
  await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  await page.evaluate(
    async ({ bytes, binding }) => {
      await post('document:open-buffer', {
        fileName: 'copy.pptx',
        buffer: Uint8Array.from(atob(bytes), (c) => c.charCodeAt(0)).buffer,
        editorBinding: binding,
        trackPageLineage: true,
      });
    },
    { binding, bytes: toBase64(buildPptx('Copy teaching')) },
  );
  await page.waitForFunction(() => !!window.__ooFrames.readyEditor(), { timeout: 60_000 });
  const teaching = (operation: string, args = {}, number = 1) =>
    page.evaluate(
      async ({ binding, operation, args, number }) =>
        (
          await post('document:native-teaching', {
            binding,
            operation: 'route',
            routeOperation: operation,
            args,
            page: number,
          })
        ).routed.value,
      { binding, operation, args, number },
    );
  await page.evaluate((binding) => {
    (document.querySelector('#editorFrame') as HTMLIFrameElement).contentWindow!.postMessage(
      {
        type: 'document:teaching-enable',
        payload: { binding, nativeTeaching: true },
      },
      location.origin,
    );
  }, binding);
  await expect.poll(async () => (await teaching('open').catch(() => null))?.pageId, { timeout: 20_000 }).toBeTruthy();
  const original = await teaching('open');
  const target = original.teachingObjects[0].objectId;
  const speech = {
    id: 'speech',
    type: 'speech',
    text: 'Copied narration',
    attention: { type: 'spotlight', objectIds: [target] },
  };
  const withSpeech = await teaching('write', {
    viewId: original.viewId,
    expectedTeachingRevision: original.project.teachingRevision,
    actions: [speech],
  });
  const mp3 = await readFile('test/e2e/fixtures/native-teaching/music.mp3');
  const saved = await page.evaluate(
    async ({ binding, view, base64, sha256 }) =>
      (
        await post('document:native-teaching', {
          binding,
          operation: 'route',
          routeOperation: 'adopt-audio',
          page: 1,
          args: {
            viewId: view.viewId,
            expectedTeachingRevision: view.project.teachingRevision,
            command: {
              actionId: 'speech',
              assetId: 'copy-demo-mp3',
              sha256,
              mimeType: 'audio/mpeg',
              durationMs: 1000,
              bytes: Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)).buffer,
            },
          },
        })
      ).routed.value,
    {
      binding,
      view: withSpeech,
      base64: mp3.toString('base64'),
      sha256: createHash('sha256').update(mp3).digest('hex'),
    },
  );
  const native = page.frames().find((frame) => frame.name() === 'frameEditor')!;
  await native.evaluate(() => {
    const { editor, AscCommon } = window as any;
    const thumbnails = editor.WordControl.Thumbnails;
    thumbnails.SelectSlides([0]);
    thumbnails.FocusObjType = AscCommon.FOCUS_OBJECT_THUMBNAILS;
    editor.asc_CheckCopy(
      {
        pushData(type: number, value: string) {
          if (type === AscCommon.c_oAscClipboardDataFormat.Internal) (window as any).slideClipboard = value;
        },
      },
      AscCommon.c_oAscClipboardDataFormat.Internal,
    );
    if (typeof (window as any).slideClipboard !== 'string' || !(window as any).slideClipboard.startsWith('pptData;'))
      throw new Error('SDK did not copy a slide');
  });
  await teaching('write', {
    viewId: saved.viewId,
    expectedTeachingRevision: saved.project.teachingRevision,
    actions: [{ ...speech, text: 'Changed after copy' }],
  });
  const paste = () =>
    native.evaluate(async () => {
      const { editor, AscCommon, slideClipboard } = window as any;
      const pasted = await new Promise((resolve) =>
        editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, slideClipboard, null, null, false, resolve),
      );
      if (!pasted) throw new Error('SDK did not paste a slide');
    });
  await paste();
  const copy = await teaching('open', {}, 2);
  const copiedSpeech = copy.project.pages[1].actions[0];
  const copiedTarget = copy.teachingObjects[0].objectId;
  expect(copy.pageId).not.toBe(original.pageId);
  expect(copiedSpeech.id).not.toBe(speech.id);
  expect(copiedTarget).not.toBe(target);
  expect(copiedSpeech).toMatchObject({
    text: speech.text,
    audioAssetId: 'copy-demo-mp3',
    visualCues: [{ effect: { type: 'spotlight', elementId: copiedTarget } }],
  });
  expect(copiedSpeech.visualCues[0].id).not.toBe(saved.project.pages[0].actions[0].visualCues[0].id);
  expect(copy.project.pages[0].actions[0].text).toBe('Changed after copy');
  expect((await teaching('undo')).project.pages).toHaveLength(1);
  expect((await teaching('redo')).project.pages[1].pageId).toBe(copy.pageId);
  await paste();
  const three = (await teaching('open')).project.pages;
  expect(new Set(three.map((item: any) => item.pageId)).size).toBe(3);
  expect(new Set(three.map((item: any) => item.actions[0].id)).size).toBe(3);
  await native.evaluate(() => (window as any).editor.WordControl.m_oLogicDocument.shiftSlides(0, [1], false));
  const moved = await teaching('open');
  expect(moved.pageId).toBe(copy.pageId);
  expect(moved.project.pages[0].actions[0]).toEqual(copiedSpeech);
  await page.evaluate(async (binding) => {
    const file = (await post('document:save')).file as File;
    await post('document:open-buffer', {
      fileName: 'copy-reopened.pptx',
      buffer: await file.arrayBuffer(),
      editorBinding: binding,
      trackPageLineage: true,
    });
  }, binding);
  await page.waitForFunction(() => !!window.__ooFrames.readyEditor(), { timeout: 60_000 });
  const reopened = await teaching('open');
  expect(reopened.pageId).toBe(copy.pageId);
  expect(reopened.teachingObjects[0].objectId).toBe(copiedTarget);
  expect(reopened.project.pages[0].actions[0]).toEqual(copiedSpeech);
  const reopenedBytes = await page.evaluate(
    async ({ binding, viewId, revision, actionId }) => {
      const result = (
        await post('document:native-teaching', {
          binding,
          operation: 'route',
          routeOperation: 'tts:preview',
          args: { viewId, expectedTeachingRevision: revision, actionId },
          page: 1,
        })
      ).routed.value;
      return Array.from(new Uint8Array(result.bytes));
    },
    { binding, viewId: reopened.viewId, revision: reopened.project.teachingRevision, actionId: copiedSpeech.id },
  );
  expect(Buffer.from(reopenedBytes)).toEqual(mp3);

  // Exercise the browser clipboard as well as the SDK's internal clipboard format.
  if (browserName !== 'chromium') return;
  // ONLYOFFICE parses clipboard HTML in a separate iframe with scripts disabled.
  l0.allowConsole(
    /^Blocked script execution in '.*\/presentationeditor\/main\/index\.html\?.*' because the document's frame is sandboxed and the 'allow-scripts' permission is not set\.$/,
  );
  await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
  const reopenedEditor = page.frames().find((frame) => frame.name() === 'frameEditor')!;
  await reopenedEditor.locator('#id_thumbnails').click({ position: { x: 50, y: 40 } });
  await page.keyboard.press('ControlOrMeta+c');
  await page.keyboard.press('ControlOrMeta+v');
  await expect.poll(async () => (await teaching('open')).project.pages.length).toBe(4);
  const keyboardCopy = await teaching('open', {}, 2);
  expect(keyboardCopy.project.pages[1].actions[0]).toMatchObject({ text: speech.text, audioAssetId: 'copy-demo-mp3' });
  expect(keyboardCopy.project.pages[1].actions[0].id).not.toBe(copiedSpeech.id);
});
