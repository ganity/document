import { expect, test } from './lib/l0';
import { buildPptx, toBase64 } from './lib/ooxml';

test('PPT history and slide order keep the teaching sidebar on the selected slide', async ({ page }) => {
  test.setTimeout(120_000);
  const binding = { projectId: 'page-sync-test', documentId: 'page-sync', sessionId: 'isolated' };
  await page.goto('/embed-demo.html');
  await page.evaluate(() => {
    document.querySelector('#status')!.textContent = 'loading';
    (document.querySelector('#editorFrame') as HTMLIFrameElement).src = '/editor?embed=1&deckwise=1&locale=en';
    window.addEventListener('message', (event) => {
      const frame = document.querySelector<HTMLIFrameElement>('#editorFrame')?.contentWindow;
      const { type, id, payload } = event.data ?? {};
      if (
        event.source === frame &&
        event.origin === location.origin &&
        type === 'document:teaching-request' &&
        ['tts:models', 'tts:list', 'media:list'].includes(payload.operation)
      )
        frame?.postMessage({ type: 'document:teaching-response', id, payload: { result: [] } }, location.origin);
    });
  });
  await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  await page.evaluate(
    async ({ binding, bytes }) => {
      await post('document:open-buffer', {
        fileName: 'page-sync.pptx',
        buffer: Uint8Array.from(atob(bytes), (c) => c.charCodeAt(0)).buffer,
        editorBinding: binding,
        trackPageLineage: true,
      });
    },
    { binding, bytes: toBase64(buildPptx('Page synchronisation')) },
  );
  await page.waitForFunction(() => !!window.__ooFrames.readyEditor(), { timeout: 60_000 });
  await page.evaluate((binding) => {
    document
      .querySelector<HTMLIFrameElement>('#editorFrame')!
      .contentWindow!.postMessage(
        { type: 'document:teaching-enable', payload: { binding, nativeTeaching: true } },
        location.origin,
      );
  }, binding);
  const teaching = (number = 1) =>
    page.evaluate(
      async ({ binding, number }) =>
        (
          await post('document:native-teaching', {
            binding,
            operation: 'route',
            routeOperation: 'open',
            args: {},
            page: number,
          })
        ).routed.value,
      { binding, number },
    );
  const native = page.frames().find((frame) => frame.name() === 'frameEditor')!;
  const sidebar = native.locator('.deckwise-teaching-sidebar');
  const add = sidebar.getByRole('button', { name: 'Add narration after selection' });
  const draft = sidebar.locator('[data-teaching-narration-draft]');
  const field = draft.getByRole('textbox');
  const narration = sidebar.locator('[data-teaching-inspector] textarea').first();
  const empty = sidebar.getByText('This slide has no narration yet.', { exact: false });
  const insert = () => native.locator('#id-toolbar-btn-add-slide button').first().click();
  const select = (index: number) => native.evaluate((index) => (window as any).editor.goToPage(index), index);
  const submit = async (text: string) => {
    await field.fill(text);
    await draft.getByRole('button', { name: 'Save narration' }).click();
    await expect(narration).toHaveValue(text);
  };

  await expect(add).toBeEnabled();
  const original = (await teaching()).pageId;
  await insert();
  await expect(empty).toBeVisible();
  await add.click();
  expect((await teaching(2)).project.pages[1].actions).toEqual([]);
  await expect(field).toBeFocused();
  await field.press('ControlOrMeta+z');
  await expect.poll(async () => (await teaching()).project.pages.map((p: any) => p.pageId)).toEqual([original]);
  await expect(draft).toHaveCount(0);
  await native.evaluate(() => (window as any).editor.Redo());
  await select(1);
  await expect.poll(async () => (await teaching()).project.pages.length).toBe(2);
  await expect(empty).toBeVisible();

  await add.click();
  await page.keyboard.insertText('Uncommitted narration');
  await expect(field).toHaveValue('Uncommitted narration');
  await field.press('ControlOrMeta+z');
  await expect(field).toHaveValue('');
  expect((await teaching()).project.pages).toHaveLength(2);
  await field.fill('   ');
  await expect(draft.getByRole('button', { name: 'Save narration' })).toBeDisabled();
  await submit('Middle slide narration');
  const middle = (await teaching(2)).project.pages[1];
  await insert();
  await select(1);
  await expect(narration).toHaveValue('Middle slide narration');
  await add.click();
  await field.fill('Unsubmitted text');
  await native.evaluate(() => (window as any).editor.WordControl.m_oLogicDocument.shiftSlides(1, [2], false));
  await expect(empty).toBeVisible();
  await expect(draft).toHaveCount(0);
  expect((await teaching(2)).project.pages[2]).toEqual(middle);

  await native.evaluate(() => (window as any).editor.Undo());
  await select(1);
  await expect(narration).toHaveValue('Middle slide narration');
  await native.evaluate(() => {
    const logic = (window as any).editor.WordControl.m_oLogicDocument;
    const previousNarration = document.querySelector<HTMLTextAreaElement>('[data-teaching-inspector] textarea')!;
    logic.deleteSlides([logic.Slides[1]]);
    previousNarration.value = 'Input queued on the previous slide';
    previousNarration.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await expect(empty).toBeVisible();
  await expect(narration).toHaveCount(0);
  expect((await teaching(2)).project.pages[1].actions).toEqual([]);
  await sidebar.getByRole('button', { name: 'Refresh' }).click();
  await add.click();
  const replacement = 'Replacement slide 讲解';
  await submit(replacement);
  expect((await teaching(2)).project.pages[1].actions).toMatchObject([{ type: 'speech', text: replacement }]);

  const carrierIds = () =>
    native.evaluate(() => {
      const { AscBuilder, editor } = window as any;
      return new AscBuilder.ApiCustomXmlParts(editor.WordControl.m_oLogicDocument)
        .GetByNamespace('urn:deckwise:native-teaching:1')
        .map((part: any) => part.GetId());
    });
  const added = await carrierIds();
  expect(added).toHaveLength(1);
  await page.evaluate(async () => {
    const frame = document.querySelector<HTMLIFrameElement>('#editorFrame')!.contentWindow!;
    const saved = await post('document:save', { requireHostCommit: true });
    frame.postMessage(
      { type: 'document:commit-save', id: saved.pageLineage.saveRequestId, payload: { success: true } },
      location.origin,
    );
  });
  await expect.poll(() => page.evaluate(async () => (await post('document:get-state')).dirty)).toBe(false);
  expect(await carrierIds()).toEqual(added);
  await native.evaluate(() => (window as any).editor.Undo());
  expect(await carrierIds()).toHaveLength(1);
  expect((await teaching(2)).project.pages[1].actions).toEqual([]);
  await native.evaluate(() => (window as any).editor.Redo());
  expect(await carrierIds()).toEqual(added);
  expect((await teaching(2)).project.pages[1].actions).toMatchObject([{ type: 'speech', text: replacement }]);
});
