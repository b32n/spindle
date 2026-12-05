import { NS_MAIN, preserveAttr, stringItem, XML_DECLARATION, XmlSink } from './xml';

// ---------------------------------------------------------------------------
// `sharedStrings.xml`: every distinct text of the cells once, in the order first met. Shared strings and not inline strings: a text that
// repeats (a column of the same country names) is in the file once, and a file of a million cells is a fraction of the size.
// ---------------------------------------------------------------------------

export class SharedStrings {
  private readonly ids = new Map<string, number>();
  /** How many cells name a string (the `count` of the part). */
  private references = 0;

  /** The index of a text (the same text always has the same index). */
  add(text: string): number {
    this.references++;
    let id = this.ids.get(text);
    if (id === undefined) {
      id = this.ids.size;
      this.ids.set(text, id);
    }
    return id;
  }

  get size(): number {
    return this.ids.size;
  }

  bytes(): Uint8Array {
    const sink = new XmlSink();
    sink.write(`${XML_DECLARATION}<sst xmlns="${NS_MAIN}" count="${this.references}" uniqueCount="${this.ids.size}">`);
    for (const text of this.ids.keys()) sink.write(`<si><t${preserveAttr(text)}>${stringItem(text)}</t></si>`);
    sink.write('</sst>');
    return sink.bytes();
  }
}
