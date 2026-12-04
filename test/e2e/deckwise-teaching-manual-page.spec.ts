import { expect, test } from './lib/l0';
import { buildPptx, toBase64 } from './lib/ooxml';

test('new teaching pages keep PPT text and questions in one undoable edit', async ({ page }) => {
  test.setTimeout(120_000);
  page.setDefaultTimeout(10_000);
  const binding = { projectId: 'manual-test', documentId: 'manual-lesson', sessionId: 'isolated' };
  const runtime = process.env.DECKWISE_TEACHING_PREVIEW_FILE;
  if (runtime)
    await page
      .context()
      .route('**/deckwise-runtime/teaching-preview.mjs*', (route) =>
        route.fulfill({ path: runtime, contentType: 'text/javascript' }),
      );
  await page.goto('/embed-demo.html');
  await page.evaluate(() => {
    document.querySelector('#status')!.textContent = 'loading';
    (document.querySelector('#editorFrame') as HTMLIFrameElement).src = '/editor?embed=1&deckwise=1';
  });
  await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
  await page.evaluate(
    async ({ bytes, binding }) => {
      await post('document:open-buffer', {
        fileName: 'manual.pptx',
        buffer: Uint8Array.from(atob(bytes), (c) => c.charCodeAt(0)).buffer,
        editorBinding: binding,
        trackPageLineage: true,
      });
    },
    { binding, bytes: toBase64(buildPptx('Manual teaching')) },
  );
  await page.waitForFunction(() => !!window.__ooFrames.readyEditor(), { timeout: 60_000 });
  await page.evaluate((binding) => {
    (document.querySelector('#editorFrame') as HTMLIFrameElement).contentWindow!.postMessage(
      { type: 'document:teaching-enable', payload: { binding, nativeTeaching: true } },
      location.origin,
    );
  }, binding);
  const teaching = (operation = 'open', number = 1) =>
    page.evaluate(
      async ({ binding, operation, number }) =>
        (
          await post('document:native-teaching', {
            binding,
            operation: 'route',
            routeOperation: operation,
            args: {},
            page: number,
          })
        ).routed.value,
      { binding, operation, number },
    );
  const editor = page.frameLocator('iframe#editorFrame').frameLocator('iframe[name=frameEditor]');
  const sidebar = editor.locator('.deckwise-teaching-sidebar');
  const toolbar = sidebar.locator('.teaching-statusbar');
  const newSlide = toolbar.locator(':scope > :first-child > summary');
  const options = toolbar.locator('.teaching-new-slide-options');
  await sidebar.evaluate((node) => {
    const logic = (node.ownerDocument.defaultView as any).editor.WordControl.m_oLogicDocument;
    const recalculate = logic.Recalculate;
    logic.Recalculate = function (data: any) {
      if (data?.Drawings?.All) node.setAttribute('data-test-full-recalculate', 'true');
      return recalculate.call(this, data);
    };
  });
  const currentPage = () => sidebar.evaluate((node) => (node.ownerDocument.defaultView as any).editor.getCurrentPage());
  const create = async (title: string) => {
    await newSlide.click();
    const previousPage = await currentPage();
    await sidebar.evaluate((node) => node.removeAttribute('data-test-full-recalculate'));
    await options.getByRole('button', { name: title, exact: true }).click();
    await expect(options).toBeHidden();
    await expect.poll(currentPage).toBe(previousPage + 1);
    await expect(sidebar).not.toHaveAttribute('data-test-full-recalculate', 'true');
  };
  const view = sidebar.locator('[data-status]');
  const question = sidebar.locator('[data-manual-assessment]');
  const save = question.getByRole('button', { name: 'Save question' });
  const expectScrollableForm = async () => {
    await expect(question).toBeVisible();
    expect(
      await question.evaluate((form) => {
        const fields = [...form.querySelectorAll('label')].map((label) => label.getBoundingClientRect());
        return fields.every((field, i) => field.width === fields[0].width && (!i || field.top >= fields[i - 1].bottom));
      }),
    ).toBe(true);
    await expect(save).not.toBeInViewport();
    await save.scrollIntoViewIfNeeded();
    await expect(save).toBeInViewport({ ratio: 1 });
    await expect(newSlide).toBeInViewport({ ratio: 1 });
  };
  const slideText = async (number: number, suffix: string) =>
    page
      .frames()
      .find((frame) => frame.name() === 'frameEditor')!
      .evaluate(
        ({ number, suffix }) => {
          const shapes = (window as any).editor.WordControl.m_oLogicDocument.Slides[number - 1].cSld.spTree;
          const shape = shapes.find((item: any) => item.getUniNvProps()?.cNvPr?.name?.endsWith(suffix));
          return shape
            ?.getDocContent()
            .Content.map((paragraph: any) => paragraph.GetText({ ParaSeparator: '' }))
            .join('\n')
            .trim();
        },
        { number, suffix },
      );

  await expect(newSlide).toHaveAccessibleName('New slide');
  await sidebar.evaluate((node) => {
    node.style.width = '230px';
  });
  expect(await toolbar.evaluate((node) => node.scrollWidth)).toBe(await toolbar.evaluate((node) => node.clientWidth));
  const before = await toolbar.boundingBox();
  await newSlide.press('Enter');
  await expect(options).toBeVisible();
  expect((await toolbar.boundingBox())?.height).toBe(before?.height);
  await newSlide.press('Tab');
  await expect(options.getByRole('button', { name: 'Blank slide', exact: true })).toBeFocused();
  await options.getByRole('button', { name: 'Quiz', exact: true }).press('Escape');
  await expect(options).toBeHidden();
  await expect(newSlide).toBeFocused();
  await newSlide.click();
  await sidebar.getByText('Teaching flow', { exact: true }).click();
  await expect(options).toBeHidden();
  await sidebar.evaluate((node) => node.style.removeProperty('width'));

  await create('Blank slide');
  await expect.poll(async () => (await teaching()).project.pages.length).toBe(2);
  expect((await teaching('open', 2)).project.pages[1].actions).toEqual([]);
  await sidebar.evaluate((node) => {
    node.style.width = '230px';
    node.style.height = '370px';
  });
  await create('Quiz');
  await expect(question.getByRole('textbox', { name: 'Question', exact: true })).toBeFocused();
  await expect(question.getByText('Question incomplete')).toBeVisible();
  await expectScrollableForm();
  const draft = (await teaching('open', 3)).project.pages[2];
  expect(draft.actions).toEqual([]);
  await sidebar.getByRole('button', { name: 'Play full lesson' }).click();
  await expect(view).toContainText('Save the question on slide 3 to play the lesson.');
  await sidebar.getByRole('button', { name: 'Canvas preview' }).click();
  await expect(view).toContainText('Save the question to preview this slide.');
  await question.getByRole('textbox', { name: 'Question', exact: true }).fill('Which answer fits?');
  await question.getByRole('textbox', { name: /Options/ }).fill('First\nSecond\nThird');
  const correctAnswer = question.getByRole('combobox', { name: 'Correct answer' });
  await correctAnswer.focus();
  await expect(correctAnswer).toBeFocused();
  await correctAnswer.selectOption('1');
  await question.getByRole('textbox', { name: 'Explanation' }).fill('Second fits.');
  await save.click();
  await expect(view).toHaveText('Question saved.');
  expect(await slideText(3, '_q0_question')).toBe('Which answer fits?');
  expect(await slideText(3, '_options')).toBe('A. First\nB. Second\nC. Third');
  const saved = (await teaching('open', 3)).project.pages[2];
  expect(saved.actions).toMatchObject([
    {
      id: draft.manualAssessment.id,
      question: 'Which answer fits?',
      response: { kind: 'single', options: ['First', 'Second', 'Third'], answerIndices: [1] },
      referenceAnswer: { summary: 'Second fits.' },
    },
  ]);
  expect((await teaching('undo', 3)).project.pages[2].actions).toEqual([]);
  expect(await slideText(3, '_q0_question')).toBe('Enter a question');
  expect((await teaching('redo', 3)).project.pages[2].actions).toEqual(saved.actions);
  expect(await slideText(3, '_q0_question')).toBe('Which answer fits?');

  if (runtime) {
    await sidebar.getByRole('button', { name: 'Canvas preview' }).click();
    const player = sidebar.locator('[data-teaching-question]');
    await expect(player.getByText('Which answer fits?')).toBeVisible();
    await player.getByRole('radio', { name: 'Second' }).check();
    await player.getByRole('button', { name: 'Check answer' }).click();
    await expect(player.getByRole('status')).toHaveText('Correct');
    await sidebar.getByRole('button', { name: 'Stop preview' }).click();
  }

  await create('Discussion');
  await expectScrollableForm();
  await question.getByRole('textbox', { name: 'Question', exact: true }).fill('What would you do?');
  await question.getByRole('textbox', { name: 'Reference answer' }).fill('Ask the team.');
  await question.getByRole('textbox', { name: /Key points/ }).fill('Listen\nCheck assumptions');
  await save.click();
  await expect(view).toHaveText('Question saved.');
  expect(await slideText(4, '_question')).toBe('What would you do?');
  const discussion = (await teaching('open', 4)).project.pages[3];
  expect(discussion.actions).toMatchObject([
    {
      question: 'What would you do?',
      response: { kind: 'discussion' },
      referenceAnswer: { summary: 'Ask the team.', keyPoints: ['Listen', 'Check assumptions'] },
    },
  ]);
  await page.evaluate(async (binding) => {
    const file = (await post('document:save')).file as File;
    await post('document:open-buffer', {
      fileName: 'manual-reopened.pptx',
      buffer: await file.arrayBuffer(),
      editorBinding: binding,
      trackPageLineage: true,
    });
  }, binding);
  await page.waitForFunction(() => !!window.__ooFrames.readyEditor(), { timeout: 60_000 });
  const reopened = (await teaching()).project.pages;
  expect(reopened).toHaveLength(4);
  expect(reopened[1].manualAssessment).toBeUndefined();
  expect(reopened[2]).toEqual(saved);
  expect(reopened[3]).toEqual(discussion);
  const reopenedQuiz = await teaching('open', 3);
  expect(reopenedQuiz.teachingObjects).toContainEqual(
    expect.objectContaining({ objectId: saved.manualAssessment.questionObjectId }),
  );
  expect(await slideText(3, '_q0_question')).toBe('Which answer fits?');
  const frame = page.frames().find((candidate) => candidate.name() === 'frameEditor')!;
  await frame.evaluate(() => (window as any).editor.WordControl.m_oLogicDocument.shiftSlides(4, [2], true));
  const duplicate = (await teaching('open', 5)).project.pages[4];
  expect(duplicate.manualAssessment.questionObjectId).not.toBe(saved.manualAssessment.questionObjectId);
  expect(duplicate.manualAssessment.optionsObjectId).not.toBe(saved.manualAssessment.optionsObjectId);
  expect(duplicate.manualAssessment.id).not.toBe(saved.manualAssessment.id);
  expect(duplicate.actions[0]).toMatchObject({
    id: duplicate.manualAssessment.id,
    question: 'Which answer fits?',
    chapterId: duplicate.pageId,
  });
});
