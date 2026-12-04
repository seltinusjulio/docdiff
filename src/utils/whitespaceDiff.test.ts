import { test } from 'vitest';
import assert from 'node:assert/strict';
import {
  describeWhitespaceDiffNote,
  hasWhitespaceOrTabDiff,
  tokenizeChangedSpanForDisplay,
  tokenizeEqualSpanForDisplay,
} from './whitespaceDiff';

test('tokenizeChangedSpanForDisplay marks tabs and significant spaces while keeping single inter-word spaces clean', () => {
  assert.deepEqual(tokenizeChangedSpanForDisplay('\t'), [{ kind: 'tab', text: '\t' }]);
  assert.deepEqual(tokenizeChangedSpanForDisplay('   '), [
    { kind: 'space', text: ' ' },
    { kind: 'space', text: ' ' },
    { kind: 'space', text: ' ' },
  ]);
  assert.deepEqual(tokenizeChangedSpanForDisplay('surat elektronik'), [
    { kind: 'text', text: 'surat elektronik' },
  ]);
  assert.deepEqual(tokenizeChangedSpanForDisplay('\tPasal  1 '), [
    { kind: 'tab', text: '\t' },
    { kind: 'text', text: 'Pasal' },
    { kind: 'space', text: ' ' },
    { kind: 'space', text: ' ' },
    { kind: 'text', text: '1' },
    { kind: 'space', text: ' ' },
  ]);
});

test('tokenizeEqualSpanForDisplay only extracts tabs when highlightTabs is enabled', () => {
  assert.deepEqual(tokenizeEqualSpanForDisplay('\tPasal 1', false), [
    { kind: 'text', text: '\tPasal 1' },
  ]);
  assert.deepEqual(tokenizeEqualSpanForDisplay('\tPasal 1', true), [
    { kind: 'tab', text: '\t' },
    { kind: 'text', text: 'Pasal 1' },
  ]);
});

test('describeWhitespaceDiffNote reports clear Indonesian notes for leading/inline tab vs space changes', () => {
  // Leading tab replaced by 4 spaces
  const tabToSpaces = describeWhitespaceDiffNote(
    [
      { type: 'delete', text: '\t' },
      { type: 'equal', text: 'Pasal 1' },
    ],
    [
      { type: 'insert', text: '    ' },
      { type: 'equal', text: 'Pasal 1' },
    ],
  );
  assert.equal(tabToSpaces, 'Tab di awal paragraf diganti spasi (1 tab → 4 spasi)');

  // Leading tab added
  const leadingTabAdded = describeWhitespaceDiffNote(
    [{ type: 'equal', text: 'Pasal 1' }],
    [
      { type: 'insert', text: '\t' },
      { type: 'equal', text: 'Pasal 1' },
    ],
  );
  assert.equal(leadingTabAdded, 'Tab di awal paragraf ditambahkan (+1 tab)');

  // Mid-paragraph space replaced by tab
  const spaceToTab = describeWhitespaceDiffNote(
    [
      { type: 'equal', text: 'Nama:' },
      { type: 'delete', text: ' ' },
      { type: 'equal', text: 'Budi' },
    ],
    [
      { type: 'equal', text: 'Nama:' },
      { type: 'insert', text: '\t' },
      { type: 'equal', text: 'Budi' },
    ],
  );
  assert.equal(spaceToTab, 'Spasi diganti tab (1 spasi → 1 tab)');

  // Ordinary word edit without tab changes produces null
  const normalWordEdit = describeWhitespaceDiffNote(
    [
      { type: 'equal', text: 'Nilai ' },
      { type: 'delete', text: 'lama' },
    ],
    [
      { type: 'equal', text: 'Nilai ' },
      { type: 'insert', text: 'baru' },
    ],
  );
  assert.equal(normalWordEdit, null);
  assert.equal(
    hasWhitespaceOrTabDiff(
      [
        { type: 'equal', text: 'Nilai ' },
        { type: 'delete', text: 'lama' },
      ],
      [
        { type: 'equal', text: 'Nilai ' },
        { type: 'insert', text: 'baru' },
      ],
    ),
    false,
  );
});
