import { assessmentImagePng } from './deckwise-editor-image-pixels';
import { routeNativeTeaching } from './deckwise-native-teaching-router';
import { manualAssessmentProjection } from './deckwise-manual-assessment';

const MAX_IMAGE_BYTES = 5 * 1024 * 1024;
function imageBlob(source: unknown) {
  const parts =
    typeof source === 'string' && source.length <= Math.ceil(MAX_IMAGE_BYTES / 3) * 4 + 64
      ? /^data:(image\/(?:png|jpeg|webp));base64,([A-Za-z0-9+/]+={0,2})$/u.exec(source)
      : null;
  if (!parts) throw new Error('请选择不超过 5 MiB 的 PNG、JPEG 或 WebP 图片');
  const bytes = atob(parts[2]);
  if (bytes.length > MAX_IMAGE_BYTES || btoa(bytes) !== parts[2]) throw new Error('题目图片编码无效');
  return new Blob([Uint8Array.from(bytes, (char) => char.charCodeAt(0))], { type: parts[1] });
}

/** The standard panel edits the assessment already owned by this PPTX. */
export async function editManualAssessment(
  operation: string,
  args: Record<string, unknown>,
  pageNumber: number,
  parse: (input: unknown) => any,
  projectQuiz: (scene: any, sourceHash: string, canvas: { width: number; height: number }, backgroundId: string) => any,
): Promise<any> {
  const opened = (await routeNativeTeaching('open', { manualAssessmentDraft: true }, pageNumber))?.value as any;
  const page = opened?.project.pages[pageNumber - 1];
  const template = page?.manualAssessment;
  const view = opened?.assessment ?? opened?.embeddedAssessment;
  if (!template || !view) throw new Error('当前教学页已变更，请重新读取');
  if (operation === 'classroom:open') return view;
  if (operation === 'classroom:audio:preview')
    return (await routeNativeTeaching('tts:preview', args, pageNumber))?.value;
  if (operation !== 'classroom:write' && operation !== 'classroom:image')
    throw new Error('此题保存在 PPT 中，当前操作不可用');
  if (
    view.readOnly ||
    page.locked ||
    args.projectId !== view.projectId ||
    args.expectedRevision !== view.revision ||
    args.expectedSourceRevision !== view.sourceRevision
  )
    throw new Error('当前教学页已变更或锁定，请重新读取');

  const classroom = parse(args.classroom);
  const previous = view.classroom.scenes[pageNumber - 1];
  const scene = classroom.scenes.find((item: { id: string }) => item.id === page.pageId);
  if (
    classroom.id !== view.classroom.id ||
    !scene ||
    scene.type !== previous.type ||
    scene.content.type !== previous.content.type
  )
    throw new Error('当前题目已变更，请重新读取');

  const projections = [];
  if (template.kind === 'quiz') {
    const [question] = scene.content.questions;
    if (scene.content.questions.length !== 1 || question.id !== template.id || !question.question.trim())
      throw new Error('请填写题干');
    if (operation === 'classroom:image') {
      if (args.sceneId !== scene.id || args.questionId !== question.id) throw new Error('图片所属题目已变更');
      const target =
        args.optionValue === undefined
          ? question
          : question.options?.find((item: { value: string }) => item.value === args.optionValue);
      if (!target) throw new Error('选项已变更');
      const blob = imageBlob(args.dataUrl);
      target.image = { src: args.dataUrl, mimeType: blob.type };
    }
    const project = (value: typeof scene) => {
      const layout = projectQuiz(value, view.sourceSha256 || 'native', view.canvas, 'deckwise-assessment-white');
      const title = layout.elements.find((element: { id: string }) => element.id === `${scene.id}_title`);
      if (title && value.title === 'Quiz') title.content = 'Quiz';
      return layout;
    };
    const oldLayout = opened.teachingObjects.some(
      (object: { objectId: string }) => object.objectId === template.optionsObjectId,
    );
    const next = project(scene);
    const assets: Record<string, Uint8Array> = Object.create(null);
    for (const element of next.elements) {
      if (element.type !== 'image_layer') continue;
      const source = imageBlob(element.assetId);
      element.assetId = element.id;
      assets[element.id] = await assessmentImagePng(source, element.bboxPx[2], element.bboxPx[3]);
    }
    projections.push({
      page: pageNumber,
      previous: oldLayout ? manualAssessmentProjection(page.pageId, template) : project(previous),
      next,
      assets,
    });
  } else if (
    operation === 'classroom:image' ||
    !scene.actions?.some(
      (action: any) => action.id === template.id && action.type === 'interaction_checkpoint' && action.question.trim(),
    )
  ) {
    throw new Error('请填写互动题目');
  }
  const scenes = [...view.classroom.scenes];
  scenes[pageNumber - 1] = scene;
  return (
    await routeNativeTeaching(
      'assessment-write',
      {
        manualAssessmentDraft: true,
        projectId: args.projectId,
        expectedRevision: args.expectedRevision,
        expectedSourceRevision: args.expectedSourceRevision,
        classroom: { ...view.classroom, scenes },
        changedPageIds: [page.pageId],
        projections,
      },
      pageNumber,
    )
  )?.value;
}
