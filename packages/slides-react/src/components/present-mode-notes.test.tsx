// PresentMode's presenter panel, rendered on the server with React's hooks replaced by plain stand-ins and the notes toggled on.
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';

let showNotes = true;
let stateCalls = 0;
jest.mock('react', () => ({
  ...jest.requireActual('react'),
  useEffect: () => undefined,
  useLayoutEffect: () => undefined,
  useMemo: (fn: () => unknown) => fn(),
  useRef: (v: unknown) => ({ current: v }),
  // call order in PresentMode: index, scale, fading, showNotes, elapsed
  useState: (init: unknown) => {
    const n = stateCalls++ % 5;
    return [n === 3 ? showNotes : typeof init === 'function' ? (init as () => unknown)() : init, jest.fn()];
  },
}));
jest.mock('react-dom', () => ({ ...jest.requireActual('react-dom'), createPortal: (el: unknown) => el }));

const notes = { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Say hello' }] }] };
let active = 's1';
const deck = {
  getSlideSize: () => ({ w: 1000, h: 500 }),
  getSlide: (id: string) => ({ id, hidden: false, notes: id === 's1' ? notes : undefined }),
};
jest.mock('../hooks', () => ({ useDeck: () => deck, useSlideIds: () => ['s1', 's2'], useActiveSlideId: () => active }));
jest.mock('./SlideView', () => ({
  SlideView: ({ slideId }: { slideId: string }) => <i data-slide={slideId} />,
  ScaledSlide: ({ slideId }: { slideId: string }) => <i data-next={slideId} />,
}));

import { PresentMode } from './PresentMode';

const render = () => {
  stateCalls = 0;
  (global as unknown as { document: unknown }).document = { body: {} };
  return renderToStaticMarkup(<PresentMode onExit={() => undefined} />);
};

describe('PresentMode presenter notes', () => {
  afterEach(() => { showNotes = true; active = 's1'; });

  it('shows the slide notes and the next slide in the presenter panel', () => {
    const html = render();
    expect(html).toContain('Speaker notes · slide 1');
    expect(html).toContain('Say hello');
    expect(html).toContain('data-next="s2"');
  });

  it('shows an empty notes page and the end of the deck on the last slide', () => {
    active = 's2';
    const html = render();
    expect(html).toContain('Speaker notes · slide 2');
    expect(html).toContain('End of deck');
    expect(html).not.toContain('Say hello');
  });

  it('leaves the panel out until it is toggled on', () => {
    showNotes = false;
    expect(render()).not.toContain('Speaker notes');
  });
});
