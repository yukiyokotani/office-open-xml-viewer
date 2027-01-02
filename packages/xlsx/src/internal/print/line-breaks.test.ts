import { expect, it } from 'vitest';
import { breakOffsets } from './line-breaks.js';

const parts = (text: string) => [0, ...breakOffsets(text)].map((from, index, all) => text.slice(from, all[index + 1]));

it.each([
  ['', ['']],
  ['  one two  three ', ['  one ', 'two  ', 'three ']],
  ['C:\\a\\b(1/2)', ['C:\\a\\b(1/2)']],
  ['well-known -x a--b 2027-01-02', ['well-', 'known ', '-x ', 'a--', 'b ', '2027-01-02']],
  ['「東京、大阪」ab(京', ['「東', '京、', '大', '阪」', 'ab(京']],
  ['สวัสดีครับ', ['สวัสดี', 'ครับ']],
])('breaks %j', (text, wanted) => {
  expect(parts(text)).toEqual(wanted);
});
