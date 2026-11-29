import { DeckImpl } from '../deck';
import { exportToPptx, importFromPptx } from './pptx';
import type { RichTextDoc } from '../text/model';

// K8: notes written by the editor (formatting on every run, a bulleted paragraph) come back from a saved file as they were written.
describe('speaker notes round trip', () => {
  it('keeps bold, italic, underline and bullets of edited notes through export and import', async () => {
    const deck = new DeckImpl();
    const slideId = deck.getData().slides[0].id;
    const notes: RichTextDoc = {
      type: 'doc',
      content: [
        { type: 'paragraph', attrs: { listType: 'bullet' }, content: [{ type: 'text', text: 'All bold', marks: [{ type: 'bold' }] }] },
        { type: 'paragraph', content: [{ type: 'text', text: 'mixed ', marks: [{ type: 'italic' }] }, { type: 'text', text: 'underlined', marks: [{ type: 'underline' }] }] },
      ],
    };
    deck.setSlideNotes(slideId, notes);
    const out = await exportToPptx(deck);
    const again = new DeckImpl();
    await importFromPptx(out.bytes, again);
    const back = again.getData().slides[0].notes;
    const json = JSON.stringify(back);
    expect(json).toContain('"text":"All bold","marks":[{"type":"bold"}]');
    expect(json).toContain('"text":"mixed ","marks":[{"type":"italic"}]');
    expect(json).toContain('"text":"underlined","marks":[{"type":"underline"}]');
    expect(back?.content[0].attrs?.bullet).toMatchObject({ kind: 'char' });
  });
});
