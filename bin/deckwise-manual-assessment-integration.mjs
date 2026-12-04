import assert from 'node:assert/strict';

/** Wire PPTX-owned assessments to the standard DeckWise Next panel. */
export function integrateManualAssessmentEditor(source) {
  function replace(before, after) {
    assert.ok(source.includes(before), `Missing teaching integration point: ${before.slice(0, 80)}`);
    source = source.replace(before, after);
  }
  replace(
    "    if (hasNativeTeaching() && operation !== 'lesson:prepare'",
    `    const nativeAssessment = view?.assessment ?? view?.embeddedAssessment;
    if (operation.startsWith('classroom:') && page()?.manualAssessment && nativeAssessment) {
      if (target.page !== view?.pageNumber) throw new Error('Teaching page changed');
      return editManualAssessment(operation, args, target.page, parseMaicClassroom, quizPptxScene);
    }
    if (hasNativeTeaching() && operation !== 'lesson:prepare'`,
  );
  replace(
    'const native = await routeNativeTeaching(operation, args, target.page ?? 1);',
    `const native = await routeNativeTeaching(operation,
        ['open', 'page-insert'].includes(operation) ? { ...args, manualAssessmentDraft: true } : args, target.page ?? 1);`,
  );
  replace(
    `        if (data.project.pages.find(entry => entry.pageId === data.pageId)?.manualAssessment) {
          const { assessment, embeddedAssessment, ...manual } = data;
          data = manual;
        }
`,
    '',
  );
  replace(
    `      const { assessment, embeddedAssessment, ...manualView } = next;
      await applyView(manualView, undefined, operation === 'manual-assessment-write');`,
    `      await applyView(next, undefined, operation === 'manual-assessment-write');`,
  );
  replace(
    `    if (template) content.append(renderManualAssessment(template));`,
    `    if (template && !view.assessment && !view.embeddedAssessment) content.append(renderManualAssessment(template));`,
  );
  replace(
    '    actions.forEach((action, index) => {\n      const card',
    '    actions.forEach((action, index) => {\n      if (action.id === template?.id && view?.embeddedAssessment) return;\n      const card',
  );
  replace(
    'node.disabled = !toolbar?.canSave; });',
    `node.disabled = !toolbar?.canSave &&
          !(toolbar?.canRefresh && !getReadonlyMode() && !page()?.locked &&
            page()?.manualAssessment?.kind === 'quiz' &&
            view?.teachingObjects?.some(object => object.objectId === page()?.manualAssessment?.optionsObjectId)); });`,
  );
  return (
    `import { editManualAssessment } from './deckwise-manual-assessment-editor';
import { parseMaicClassroom } from 'deckwise-maic-classroom-schema';
import { quizPptxScene } from 'deckwise-maic-quiz-projection';
` + source
  );
}
