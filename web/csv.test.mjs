// SPDX-License-Identifier: MIT OR Apache-2.0
// node web/csv.test.mjs
import assert from 'node:assert/strict';
import { decodeCsv, encodeCsv, CsvEncodeError } from './csv.js';

const sjis = (s) => encodeCsv([[s]], { encoding: 'shift_jis', bom: false, delimiter: ',', eol: '\r\n', finalEol: false, quoteAll: false });
const same = (bytes, name) => {
  const { rows, format } = decodeCsv(bytes, name);
  assert.deepEqual([...encodeCsv(rows, format)], [...bytes], `round trip of ${name}`);
  return { rows, format };
};

// Shift_JIS as Japanese Excel writes it: read, leading zeros kept, written back byte for byte.
{
  const text = '社員番号,氏名,郵便番号\r\n00123,山田 太郎,060-0001\r\n00450,髙橋 ①子,0012345\r\n';
  const bytes = new Uint8Array([...text].flatMap((ch) => (ch.charCodeAt(0) < 0x80 ? [ch.charCodeAt(0)] : [...sjis(ch)])));
  const { rows, format } = same(bytes, 'members.csv');
  assert.equal(format.encoding, 'shift_jis');
  assert.equal(format.eol, '\r\n');
  assert.deepEqual(rows[1], ['00123', '山田 太郎', '060-0001']);
  assert.deepEqual(rows[2], ['00450', '髙橋 ①子', '0012345']);
}

// UTF-8 with a BOM ("CSV UTF-8" in Excel), quoted fields with commas, quotes and line breaks.
{
  const text = '﻿品名,備考\n"りんご, 青森","彼は ""最高"" と言った"\n"二行\nの説明",\n';
  const { rows, format } = same(new TextEncoder().encode(text), 'items.csv');
  assert.equal(format.encoding, 'utf-8');
  assert.equal(format.bom, true);
  assert.equal(format.eol, '\n');
  assert.deepEqual(rows[1], ['りんご, 青森', '彼は "最高" と言った']);
  assert.deepEqual(rows[2], ['二行\nの説明', '']);
}

// Every field quoted stays every field quoted; no final line end stays without one.
{
  const { format } = same(new TextEncoder().encode('"a","1"\r\n"b","2"'), 'q.csv');
  assert.equal(format.quoteAll, true);
  assert.equal(format.finalEol, false);
}

// TSV and semicolons are found.
assert.equal(decodeCsv(new TextEncoder().encode('a\tb\n1\t2\n'), 'x.tsv').format.delimiter, '\t');
assert.equal(decodeCsv(new TextEncoder().encode('a;b;c\n1;2;3\n'), 'x.csv').format.delimiter, ';');

// An edit is written in the file's own encoding.
{
  const { rows, format } = decodeCsv(sjis('コード,名前\r\n'), 'e.csv');
  rows.push(['007', '鈴木']);
  const back = decodeCsv(encodeCsv(rows, format), 'e.csv');
  assert.equal(back.format.encoding, 'shift_jis');
  assert.deepEqual(back.rows[1], ['007', '鈴木']);
}

// A character Shift_JIS cannot hold is refused by name, not dropped.
assert.throws(() => sjis('𠮷野家 🍣'), (e) => e instanceof CsvEncodeError && e.chars.includes('𠮷') && e.chars.includes('🍣'));

console.log('csv tests passed');
