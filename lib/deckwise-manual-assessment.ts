import type { AssessmentProjection } from './agent-plugin/slide-assessment-insertion';

export type ManualAssessment = {
  id: string;
  kind: 'quiz' | 'checkpoint';
  locale: 'en' | 'zh';
  questionObjectId: string;
  optionsObjectId?: string;
};

export function manualAssessmentCheckpoint(pageId: string, template: ManualAssessment) {
  const quiz = template.kind === 'quiz';
  return {
    id: template.id,
    type: 'interaction_checkpoint',
    checkpointId: template.id,
    checkpointKind: 'chapter_summary',
    chapterId: pageId,
    chapterTitle: quiz
      ? template.locale === 'en'
        ? 'Practice'
        : '课堂测验'
      : template.locale === 'en'
        ? 'Classroom discussion'
        : '课堂互动问答',
    question: '',
    response: { kind: quiz ? 'single' : 'discussion', options: quiz ? ['', ''] : [], answerIndices: [] as number[] },
    referenceAnswer: { summary: '', keyPoints: [] as string[] },
    context: { chapterSummary: '', sourceSceneIds: [pageId] },
  };
}

export function manualQuizOptionLabel(label: string, value: string): string {
  const prefix = /^([A-D])[.．、)）]\s*(.+)$/iu.exec(label);
  return prefix?.[1].toUpperCase() === value ? prefix[2].trim() || label : label;
}

/** The bundled Noto Sans SC bold face can collapse glyph advances in the PPT canvas. */
export function assessmentTextStyle(text: string, fontFace: string, bold: boolean) {
  if (fontFace !== 'Noto Sans SC' || !bold) return { fontFace, bold };
  // eslint-disable-next-line no-control-regex -- Keep line breaks and tabs in Latin-only text.
  return /^[\x00-\u024f\u2000-\u206f]+$/u.test(text) ? { fontFace: 'Arial', bold } : { fontFace, bold: false };
}

export function manualAssessmentProjection(pageId: string, template: ManualAssessment): AssessmentProjection {
  const english = template.locale === 'en';
  const text = (id: string, content: string, bboxPx: number[], fontSizePt: number, color: string, bold = false) => ({
    id: `${pageId}_${id}`,
    type: 'native_text' as const,
    bboxPx,
    content,
    style: { fontSizePt, fontWeight: bold ? 700 : 400, color, fontFace: 'Noto Sans SC' },
  });
  const card = (bboxPx: number[]) => ({
    id: `${pageId}_panel`,
    type: 'native_shape' as const,
    bboxPx,
    fill: '#F6F8FC',
  });
  const question = english ? 'Enter a question' : '请填写问题';
  const elements =
    template.kind === 'quiz'
      ? [
          text('title', 'Quiz', [38, 20, 924, 42], 18, '#387CF6', true),
          text('q0_question', question, [38, 65, 924, 104], 25, '#111827', true),
          card([38, 175, 924, 312]),
          text(
            'options',
            english ? 'A. Enter an option\nB. Enter an option' : 'A. 请填写选项\nB. 请填写选项',
            [63, 204, 874, 258],
            21,
            '#1E3A5F',
          ),
          text('hint', english ? 'Choose the best answer.' : '请选择最合适的答案', [38, 505, 924, 35], 14, '#526781'),
        ]
      : [
          card([88, 72, 824, 384]),
          text('title', english ? 'Classroom discussion' : '课堂互动问答', [136, 114, 728, 65], 24, '#1F2A44', true),
          text('question', question, [136, 220, 728, 145], 22, '#111827'),
          text(
            'hint',
            english ? 'Think and share your answer.' : '请思考后说出你的答案。',
            [136, 382, 728, 50],
            15,
            '#526781',
          ),
        ];
  return { slideId: pageId, canvas: { width: 1000, height: 562.5 }, elements };
}
