/**
 * Typing where PowerPoint's own answers (C14) say nothing: other markup, odd characters, one key at
 * a time.
 */

import assert from 'node:assert/strict';
import { describe, it } from 'node:test';

import { applyEdits, parseXmlString, serializeXmlString, type XmlEdit } from '@pptx-studio/xml';

import { NS_A, child } from './locate.ts';
import { applyAll } from './plan.ts';
import { paragraphsOf, planRetext, type Paragraphs } from './text.ts';

const cell = (paragraphs: string): string =>
  `<a:tc xmlns:a="${NS_A}"><a:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</a:txBody></a:tc>`;
const run = (text: string, attributes = ''): string =>
  `<a:r><a:rPr${attributes}/><a:t>${text}</a:t></a:r>`;
const MATH = '<m:oMath xmlns:m="urn:math"><m:r/></m:oMath>';
const FIELD = '<a:fld id="{1}" type="slidenum"><a:rPr b="1"/><a:t>12</a:t></a:fld>';

interface Typed {
  readonly wanted: Paragraphs;
  readonly after?: Paragraphs;
}

/**
 * The paragraphs a row of inputs leaves, once undoing them all is known to leave the first ones.
 */
function typed(paragraphs: string, ...inputs: readonly Typed[]): string {
  const source = cell(paragraphs);
  const document = parseXmlString(source);
  const steps = inputs.map(({ wanted, after }): XmlEdit[] =>
    applyAll(planRetext(document.root, wanted, after)),
  );
  const written = serializeXmlString(document);
  for (const step of steps.toReversed()) applyEdits(step);
  assert.equal(serializeXmlString(document), source);
  return written.slice(written.indexOf('<a:lstStyle/>') + 13, written.indexOf('</a:txBody>'));
}

describe('markup that holds no text', () => {
  it('stays where it is while the text around it changes', () => {
    assert.equal(
      typed(`<a:p>${run('one')}${MATH}${run('two')}</a:p>`, { wanted: [['oneX two']] }),
      `<a:p>${run('oneX ')}${MATH}${run('two')}</a:p>`,
    );
    assert.equal(
      typed(`<a:p>${MATH}${run('one')}${run('two', ' b="1"')}</a:p>`, { wanted: [['onetwoX']] }),
      `<a:p>${MATH}${run('one')}${run('twoX', ' b="1"')}</a:p>`,
    );
  });

  it('stays in front of what is typed at the start of a paragraph, or over the text after it', () => {
    const paragraphs = `<a:p>${MATH}${run('two')}</a:p>`;
    assert.equal(
      typed(paragraphs, { wanted: [['Xtwo']], after: [['two']] }),
      `<a:p>${MATH}${run('Xtwo')}</a:p>`,
    );
    assert.equal(
      typed(paragraphs, { wanted: [['X']], after: [['']] }),
      `<a:p>${MATH}${run('X')}</a:p>`,
    );
    assert.equal(typed(paragraphs, { wanted: [['two']] }), paragraphs);
    assert.equal(
      typed(`<a:p>${run('one')}</a:p>${paragraphs}`, {
        wanted: [['one'], ['Xtwo']],
        after: [['two']],
      }),
      `<a:p>${run('one')}</a:p><a:p>${MATH}${run('Xtwo')}</a:p>`,
    );
  });

  it('goes with the text after it into a new paragraph, and is never typed over', () => {
    assert.equal(
      typed(`<a:p>${run('one')}${MATH}${run('two')}</a:p>`, {
        wanted: [['on'], ['etwo']],
        after: [['etwo']],
      }),
      `<a:p>${run('on')}</a:p><a:p>${run('e')}${MATH}${run('two')}</a:p>`,
    );
    assert.equal(
      typed(`<a:p>${run('one')}${MATH}${run('two')}</a:p>`, { wanted: [['X']], after: [['']] }),
      `<a:p>${run('X')}${MATH}</a:p>`,
    );
  });
});

describe('a run of no text', () => {
  it('goes once its paragraph is written again, and stays where nothing is', () => {
    const paragraphs = `<a:p>${run('one')}${run('')}</a:p>`;
    assert.equal(typed(paragraphs, { wanted: [['two']] }), `<a:p>${run('two')}</a:p>`);
    assert.equal(typed(paragraphs, { wanted: [['one']] }), paragraphs);
  });
});

describe('a field', () => {
  it('is kept while the text beside it changes', () => {
    assert.equal(
      typed(`<a:p>${run('Slide ')}${FIELD}</a:p>`, { wanted: [['Page 12']], after: [['12']] }),
      `<a:p>${run('Page ')}${FIELD}</a:p>`,
    );
  });

  it('is text once some of it is typed over', () => {
    assert.equal(
      typed(`<a:p>${FIELD}</a:p>`, { wanted: [['1X2']], after: [['2']] }),
      `<a:p>${run('1X2', ' b="1"')}</a:p>`,
    );
    const other = FIELD.replace(' b="1"', ' i="1"').replace('12', '34');
    assert.equal(
      typed(`<a:p>${FIELD}${other}</a:p>`, { wanted: [['1X4']], after: [['4']] }),
      `<a:p>${run('1X', ' b="1"')}${run('4', ' i="1"')}</a:p>`,
    );
  });

  it('is typed over with the text about it, though it shows none', () => {
    assert.equal(
      typed(`<a:p>${run('one')}${FIELD.replace('12', '')}${run('two')}</a:p>`, {
        wanted: [['X']],
        after: [['']],
      }),
      `<a:p>${run('X')}</a:p>`,
    );
  });
});

describe('typing one key at a time', () => {
  it('fills one run, whose text is all that is written', () => {
    const keys = [...'words'].map((_, i) => ({
      wanted: [[`some ${'words'.slice(0, i + 1)} here`]],
      after: [[' here']],
    }));
    assert.equal(
      typed(`<a:p>${run('some ', ' b="1"')}${run(' here', ' i="1"')}</a:p>`, ...keys),
      `<a:p>${run('some words', ' b="1"')}${run(' here', ' i="1"')}</a:p>`,
    );
  });

  it('writes the text of its run and nothing else', () => {
    const { root } = parseXmlString(cell(`<a:p>${run('one', ' b="1"')}${run('two')}${MATH}</a:p>`));
    const edits = [...planRetext(root, [['oneXtwo']], [['two']])].flat();
    assert.deepEqual(
      edits.map((edit) => (edit.kind === 'setValue' ? edit.value : edit.kind)),
      ['oneX'],
    );
  });

  it('leaves the rest of the run it is in as it is written', () => {
    const spaced = (text: string): string =>
      `<a:p><a:r> <a:rPr b="1"/> <a:t>${text}</a:t> </a:r></a:p>`;
    assert.equal(typed(spaced('ad'), { wanted: [['abcd']], after: [['d']] }), spaced('abcd'));
  });

  it('goes on in the paragraph Enter began', () => {
    assert.equal(
      typed(
        `<a:p><a:pPr algn="ctr"/>${run('one', ' b="1"')}</a:p>`,
        { wanted: [['one'], ['']], after: [['']] },
        { wanted: [['one'], ['t']], after: [['']] },
        { wanted: [['one'], ['tw']], after: [['']] },
      ),
      `<a:p><a:pPr algn="ctr"/>${run('one', ' b="1"')}</a:p>` +
        `<a:p><a:pPr algn="ctr"/>${run('tw', ' b="1"')}<a:endParaRPr b="1"/></a:p>`,
    );
  });

  it('takes the caret at its word where the text alone could be read two ways', () => {
    const two = `<a:p>${run('a', ' b="1"')}${run('ab', ' i="1"')}</a:p>`;
    assert.equal(
      typed(two, { wanted: [['aaab']], after: [['ab']] }),
      `<a:p>${run('aa', ' b="1"')}${run('ab', ' i="1"')}</a:p>`,
    );
    assert.equal(
      typed(two, { wanted: [['aaab']], after: [['b']] }),
      `<a:p>${run('a', ' b="1"')}${run('aab', ' i="1"')}</a:p>`,
    );
    // Markup without text after the caret is no part of what is typed.
    assert.equal(
      typed(two.replace('</a:p>', `${MATH}</a:p>`), { wanted: [['aaab']], after: [['ab']] }),
      `<a:p>${run('aa', ' b="1"')}${run('ab', ' i="1"')}${MATH}</a:p>`,
    );
  });

  it('compares the texts when what is after the caret is not how the old one ended', () => {
    assert.equal(
      typed(`<a:p>${run('one')}</a:p>`, { wanted: [['ones two']], after: [['wo']] }),
      `<a:p>${run('ones two')}</a:p>`,
    );
  });
});

describe('a text compared with no caret', () => {
  it('may go on after its last paragraph', () => {
    assert.equal(
      typed(`<a:p>${run('a')}</a:p>`, { wanted: [['a'], ['b']] }),
      `<a:p>${run('a')}</a:p><a:p>${run('b')}</a:p>`,
    );
  });

  it('may lose or gain one of two letters that are alike', () => {
    for (const [was, wanted] of [
      ['aab', 'ab'],
      ['ab', 'aab'],
      ['a', 'aa'],
    ] as const) {
      assert.equal(
        typed(`<a:p>${run(was)}</a:p>`, { wanted: [[wanted]] }),
        `<a:p>${run(wanted)}</a:p>`,
      );
    }
  });
});

describe('what a run says about itself', () => {
  it('is copied to the letter for the run that Enter cuts from it', () => {
    const rPr =
      '<a:rPr lang="en-US"><a:hlinkClick xmlns:r="urn:r" r:id="rId2"><a:extLst><a:ext uri="{A12FA001}">' +
      `<ahyp:hlinkClr  xmlns:ahyp="urn:ahyp" val='tx' ></ahyp:hlinkClr></a:ext></a:extLst></a:hlinkClick></a:rPr>`;
    const linked = (text: string): string => `<a:p><a:r>${rPr}<a:t>${text}</a:t></a:r></a:p>`;
    assert.equal(
      typed(linked('here'), { wanted: [['he'], ['re']], after: [['re']] }),
      linked('he') + linked('re'),
    );
  });

  it('keeps its look and drops what was noted of the proofing of its old text', () => {
    assert.equal(
      typed(`<a:p>${run('teh', ' lang="en-GB" b="1" dirty="0" err="1" smtClean="0"')}</a:p>`, {
        wanted: [['the']],
      }),
      `<a:p>${run('the', ' lang="en-GB" b="1"')}</a:p>`,
    );
  });

  it('drops as much where Enter cuts the text in two', () => {
    const noted = (words: string): string => run(words, ' lang="en-GB" b="1" dirty="0" err="1"');
    const kept = (words: string): string => `<a:p>${run(words, ' lang="en-GB" b="1"')}</a:p>`;
    assert.equal(
      typed(`<a:p>${noted('here')}</a:p>`, { wanted: [['he'], ['re']], after: [['re']] }),
      kept('he') + kept('re'),
    );
  });

  it('is said of a line break typed after it too, less that, and the run itself is left', () => {
    const noted = run('ab', ' b="1" dirty="0"');
    assert.equal(
      typed(`<a:p>${noted}</a:p>`, { wanted: [['ab', '']], after: [['']] }),
      `<a:p>${noted}<a:br><a:rPr b="1"/></a:br></a:p>`,
    );
  });

  it('is not looked at when the text is the same', () => {
    const paragraphs = `<a:p>${run('same', ' dirty="0"')}</a:p>`;
    assert.equal(typed(paragraphs, { wanted: [['same']] }), paragraphs);
  });
});

describe('characters', () => {
  it('are whole ones, not halves of a surrogate pair', () => {
    assert.equal(
      typed(`<a:p>${run('\u{1F600}', ' b="1"')}</a:p>`, { wanted: [['\u{1F601}']] }),
      `<a:p>${run('\u{1F601}', ' b="1"')}</a:p>`,
    );
  });

  it('that XML cannot hold are left out', () => {
    const [bell, noncharacter] = [String.fromCharCode(7), String.fromCharCode(0xffff)];
    assert.equal(
      typed(`<a:p>${run('one')}</a:p>`, { wanted: [[`one${bell} two${noncharacter}`]] }),
      `<a:p>${run('one two')}</a:p>`,
    );
  });

  it('that end a line are one line break, however a program ends its lines', () => {
    assert.equal(
      typed(`<a:p>${run('')}</a:p>`, { wanted: [['one\r\ntwo\rthree\nfour']] }),
      `<a:p>${['one', 'two', 'three', 'four'].map((text) => `<a:r><a:t>${text}</a:t></a:r>`).join('<a:br/>')}</a:p>`,
    );
  });

  it('are written in a new run where the one that is there has no text in it', () => {
    assert.equal(
      typed('<a:p><a:r><a:rPr b="1"/></a:r></a:p>', { wanted: [['x']] }),
      '<a:p><a:r><a:t>x</a:t></a:r></a:p>',
    );
  });

  it('that a run holds in several nodes, or as character data, are written in one of text', () => {
    for (const held of ['ab<![CDATA[cd]]>', '<![CDATA[abcd]]>']) {
      assert.equal(
        typed(`<a:p><a:r><a:rPr/><a:t>${held}</a:t></a:r></a:p>`, { wanted: [['abcdX']] }),
        `<a:p>${run('abcdX')}</a:p>`,
      );
    }
  });

  it('that are a newline in a run stay in it', () => {
    assert.equal(
      typed(`<a:p>${run('one\ntwo')}</a:p>`, { wanted: [['one', 'twos']] }),
      `<a:p>${run('one\ntwos')}</a:p>`,
    );
  });
});

describe('a blank paragraph that says nothing of its mark', () => {
  const BLANK = '<a:p><a:pPr algn="r"/></a:p>';

  it('is left as it is while the text before it changes and its look does not', () => {
    assert.equal(
      typed(`<a:p>${run('ab', ' b="1"')}</a:p>${BLANK}${BLANK}`, {
        wanted: [['abc'], [''], ['']],
        after: [[''], [''], ['']],
      }),
      `<a:p>${run('abc', ' b="1"')}</a:p>${BLANK}${BLANK}`,
    );
  });

  it('says how it looked once the text before it goes, and only the first of two must', () => {
    assert.equal(
      typed(`<a:p>${run('a', ' i="1"')}</a:p><a:p>${run('b', ' b="1"')}</a:p>${BLANK}${BLANK}`, {
        wanted: [['a'], [''], ['']],
        after: [[''], [''], ['']],
      }),
      `<a:p>${run('a', ' i="1"')}<a:endParaRPr b="1"/></a:p>${BLANK}${BLANK}`,
    );
    assert.equal(
      typed(`<a:p>${run('a', ' i="1"')}</a:p><a:p>${run('b', ' b="1"')}</a:p>${BLANK}${BLANK}`, {
        wanted: [['a'], [''], ['']],
        after: [[''], ['']],
      }),
      `<a:p>${run('a', ' i="1"')}</a:p>${BLANK.replace('</a:p>', '<a:endParaRPr b="1"/></a:p>')}${BLANK}`,
    );
  });

  it('gives its look to what is typed in it, and is written as PowerPoint writes one', () => {
    assert.equal(
      typed(
        `<a:p>${run('ab', ' b="1"')}</a:p>${BLANK}`,
        { wanted: [['ab'], [''], ['']], after: [['']] },
        { wanted: [['ab'], [''], ['X']], after: [['']] },
      ),
      `<a:p>${run('ab', ' b="1"')}</a:p><a:p><a:pPr algn="r"/><a:endParaRPr b="1"/></a:p>` +
        `<a:p><a:pPr algn="r"/>${run('X', ' b="1"')}<a:endParaRPr b="1"/></a:p>`,
    );
  });
});

describe("a paragraph's mark", () => {
  it('is written only where the last run does not say the same, in whatever order', () => {
    const [one, two] = [run('one', ' b="1" i="1"'), run('two', ' b="1" i="1"')];
    const marks = [
      [' i="1" b="1"', ''],
      [' b="1" i="1" dirty="0"', ''],
      [' b="1"', '<a:endParaRPr b="1"/>'],
    ] as const;
    for (const [said, written] of marks) {
      assert.equal(
        typed(`<a:p>${one}</a:p><a:p>${two}<a:endParaRPr${said}/></a:p>`, {
          wanted: [['onetwo']],
        }),
        `<a:p>${one}${two}${written}</a:p>`,
      );
    }
  });

  it('goes with its paragraph where the next one is joined to it', () => {
    const [one, two] = [run('one', ' b="1"'), run('two', ' i="1"')];
    assert.equal(
      typed(`<a:p>${one}<a:endParaRPr lang="de"/></a:p><a:p>${two}</a:p>`, {
        wanted: [['onetwo']],
        after: [['two']],
      }),
      `<a:p>${one}${two}</a:p>`,
    );
  });

  it('is not written for a run that says as little as one without properties', () => {
    const bare = '<a:r><a:t>one</a:t></a:r>';
    assert.equal(
      typed(`<a:p>${bare}${run('two')}</a:p>`, { wanted: [['one']], after: [['']] }),
      `<a:p>${bare}</a:p>`,
    );
  });
});

describe('text without properties, typed over from the paragraph before', () => {
  const [bold, bare] = [run('a', ' b="1"'), '<a:r><a:t>b</a:t></a:r>'];

  it('leaves a mark that says it has none, after another look', () => {
    assert.equal(
      typed(`<a:p>${bold}</a:p><a:p>${bare}</a:p>`, { wanted: [['a'], ['']], after: [['']] }),
      `<a:p>${bold}</a:p><a:p><a:endParaRPr/></a:p>`,
    );
    assert.equal(
      typed(`<a:p>${run('ab', ' b="1"')}</a:p><a:p>${bare}</a:p>`, {
        wanted: [['a'], ['']],
        after: [['']],
      }),
      `<a:p>${bold}</a:p><a:p><a:endParaRPr/></a:p>`,
    );
  });
});

describe('a paragraph', () => {
  it('has to be there for text to be written into', () => {
    assert.throws(() => typed('', { wanted: [['x']] }), /no paragraph to write into/);
  });

  it('is left with its mark alone when there is no text to write', () => {
    const paragraphs = `<a:p>${run('one', ' b="1"')}</a:p>`;
    for (const wanted of [[['']], []]) {
      assert.equal(typed(paragraphs, { wanted }), '<a:p><a:endParaRPr b="1"/></a:p>');
    }
    assert.deepEqual(paragraphsOf(undefined), [['']]);
  });

  it('that declares a prefix has it declared by the one begun in it', () => {
    const source = `<x:tc xmlns:x="${NS_A}"><x:txBody><x:bodyPr/><a:p xmlns:a="${NS_A}">${run('ab')}</a:p></x:txBody></x:tc>`;
    const document = parseXmlString(source);
    applyAll(planRetext(document.root, [['a'], ['b']]));
    const paragraph = (text: string): string => `<a:p xmlns:a="${NS_A}">${run(text)}</a:p>`;
    assert.equal(
      serializeXmlString(document),
      source.replace(paragraph('ab'), paragraph('a') + paragraph('b')),
    );
    assert.equal(parseXmlString(serializeXmlString(document)).root.local, 'tc');
  });

  it('is written for a cell that has no text body, once there is something to write', () => {
    const document = parseXmlString(`<a:tc xmlns:a="${NS_A}"><a:tcPr/></a:tc>`);
    for (const nothing of [[['']], []]) {
      applyAll(planRetext(document.root, nothing));
      assert.equal(child(document.root, NS_A, 'txBody'), undefined);
    }
    applyAll(planRetext(document.root, [['new']]));
    assert.equal(
      serializeXmlString(document),
      `<a:tc xmlns:a="${NS_A}"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>new</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`,
    );
  });
});
