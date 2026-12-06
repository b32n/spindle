// A number for an object's identity (S16): the same object has the same number, a new one a new number, `0` for none. What is computed from state that is replaced whole (the heirs of a sheet's
// deleted corners, its objects) is kept while the number is the same.

const stamps = new WeakMap<object, number>();
let count = 0;

export function stampOf(value: object | undefined): number {
  if (value === undefined) return 0;
  let n = stamps.get(value);
  if (n === undefined) stamps.set(value, (n = ++count));
  return n;
}
