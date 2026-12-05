import { readFileSync } from 'node:fs';
import { parseXml, type XmlElement } from '../../xml';

// Run by `xml-hostile.test.ts` in a child process with a small heap limit: the part at argv[2] parsed by `parseXml`, then walked, as one JSON
// line: how many elements there are, how many were taken for an x14 `Choice`, and the most keys any element holds (a retained namespace map would show as a key).
const root = parseXml(readFileSync(process.argv[2], 'utf8'));
let elements = 0;
let x14 = 0;
let maxKeys = 0;
const stack: XmlElement[] = root ? [root] : [];
while (stack.length > 0) {
  const e = stack.pop() as XmlElement;
  elements++;
  if (e.x14) x14++;
  maxKeys = Math.max(maxKeys, Object.keys(e).length);
  stack.push(...e.children);
}
console.log(JSON.stringify({ elements, x14, maxKeys }));
