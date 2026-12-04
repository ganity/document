import { requireEditorContext } from './editor-bridge';
import { assessmentTextStyle } from '../deckwise-manual-assessment';
import { readPresentationShapeText } from './slide-text-read';

/** Replace only the explicitly bound question; native history retains the original runs. */
export function prepareAssessmentText(page: number, drawing: any, before: string, after: string) {
  const { api, presentationBuilder: builder } = requireEditorContext() as any;
  const logic = api.WordControl.m_oLogicDocument;
  const shape = builder
    ?.GetPresentation()
    .GetSlideByIndex(page - 1)
    .GetAllShapes()
    .find((s: any) => s.Drawing === drawing);
  const body = drawing.txBody?.createDuplicate?.();
  if (!shape || !body || readPresentationShapeText(drawing).trim() !== before.trim())
    throw new Error('Question text binding changed');
  const paragraph = shape.GetDocContent().GetElement(0);
  const paragraphPr = paragraph.Paragraph.Pr.Copy();
  const textPr = paragraph.GetElement(0).GetTextPr();
  return {
    apply() {
      const content = shape.GetDocContent();
      content.RemoveAllElements();
      after.split(/\r?\n/).forEach((line, index) => {
        const paragraph = index ? builder.CreateParagraph() : content.GetElement(0);
        paragraph.Paragraph.Set_Pr(paragraphPr.Copy());
        const run = paragraph.AddText(line);
        run.SetTextPr(textPr);
        const family = textPr.RFonts?.Ascii?.Name;
        const bold = textPr.Bold === true;
        const style = assessmentTextStyle(line, family, bold);
        if (style.fontFace !== family) paragraph.SetFontFamily(style.fontFace);
        if (style.bold !== bold) paragraph.SetBold(style.bold);
        if (index) content.Push(paragraph);
      });
      if (readPresentationShapeText(drawing).trim() !== after.trim())
        throw new Error('Question text readback mismatch');
      logic.Recalculate({ Drawings: { All: true, Map: {} } });
    },
    restore() {
      drawing.setTxBody(body);
      logic.Recalculate({ Drawings: { All: true, Map: {} } });
    },
  };
}
