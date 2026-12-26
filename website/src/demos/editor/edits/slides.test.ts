/**
 * The editor's gestures over every slide the site ships, its tables' cells among
 * them: what they write sits in schema order, parses back into a sheet, and their
 * inverses restore the part byte for byte.
 */

import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, it } from 'node:test';

import { parseSheet, tableGrid, type GridCell, type Shape } from '@pptx-studio/model';
import { PartStore } from '@pptx-studio/opc';
import {
  applyEdits,
  childElements,
  descendantElements,
  outOfOrderChildren,
  parseXml,
  parseXmlString,
  serializeXml,
  serializeXmlString,
  type XDocument,
  type XElement,
} from '@pptx-studio/xml';

import { planInCell } from './cell.ts';
import {
  NS_A,
  NS_P,
  attributeOf,
  child,
  contentElements,
  fillElement,
  is,
  paragraphElements,
  shapeProperties,
  textBody,
  textIn,
  transformElement,
} from './locate.ts';
import { planRecolour, planRecolourText } from './paint.ts';
import { NotEditable, applyAll, type Plan } from './plan.ts';
import { planDelete, planMove } from './shape.ts';
import { paragraphsOf, planRetext } from './text.ts';

const DECKS = join(import.meta.dirname, '../../../../public/decks');
const FRAME = {
  x: 914400,
  y: 685800,
  cx: 7315200,
  cy: 1143000,
  rot: 0,
  flipH: false,
  flipV: false,
};

interface Slide {
  readonly deck: string;
  readonly partName: string;
  readonly source: Uint8Array;
}

function* slides(): Generator<Slide, void, undefined> {
  for (const file of readdirSync(DECKS).filter((name) => /\.pptx$|\.pptm$/.test(name))) {
    const store = PartStore.open(new Uint8Array(readFileSync(join(DECKS, file))));
    for (const partName of store.partNames.filter((name) =>
      /^\/ppt\/slides\/slide\d+\.xml$/.test(name),
    )) {
      yield { deck: file, partName, source: store.read(partName) };
    }
  }
}

const shapesOf = (tree: XDocument): XElement[] =>
  [...descendantElements(tree.root)].filter(
    (one) =>
      namespaceIsP(one) && ['sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp'].includes(one.local),
  );
const namespaceIsP = (element: XElement): boolean => is(element, NS_P, element.local);

/** A paragraph's text as it is written, split at its line breaks. */
function segmentsOf(paragraph: XElement): string[] {
  const segments = [''];
  for (const one of contentElements(paragraph)) {
    if (is(one, NS_A, 'br')) segments.push('');
    else segments[segments.length - 1] += textIn(one);
  }
  return segments;
}

/**
 * The properties a text's characters and marks are to say a colour in: all there are, and those of a
 * mark that has no other before it to look like (C14, `silent`).
 */
const painted = (paragraph: XElement, at: number): (XElement | undefined)[] => {
  const content = contentElements(paragraph);
  const end = child(paragraph, NS_A, 'endParaRPr');
  const says = end !== undefined || (at === 0 && content.length === 0);
  return [...content.map((one) => child(one, NS_A, 'rPr')), ...(says ? [end] : [])];
};

/** Nothing this edit touched sits out of schema order. */
function inOrder(root: XElement, where: string): void {
  for (const element of [root, ...descendantElements(root)]) {
    assert.deepEqual(outOfOrderChildren(element), [], `${where}: ${element.qname}`);
  }
}

/** Apply, check, undo, and hold the part to its original bytes. */
function roundTrip(slide: Slide, tree: XDocument, plan: Plan, check: () => void): void {
  const inverses = applyAll(plan);
  check();
  parseSheet(tree.root, slide.partName);
  applyEdits(inverses);
  assert.deepEqual(serializeXml(tree), slide.source, `${slide.deck} ${slide.partName} restored`);
}

describe('retext', () => {
  it('writes every paragraph it is given, in order, and no others', () => {
    let seen = 0;
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        const body = textBody(shape);
        if (body === undefined) continue;
        seen += 1;
        const wanted = [['Hello'], ['one', 'soft break'], ['']];
        roundTrip(slide, tree, planRetext(shape, wanted), () => {
          assert.deepEqual(
            paragraphElements(body).map(segmentsOf),
            wanted,
            `${slide.deck} ${slide.partName}`,
          );
          inOrder(body, `${slide.deck} ${slide.partName}`);
        });
      }
    }
    assert.ok(seen > 50, `${String(seen)} text bodies`);
  });

  it('leaves the paragraphs around the ones that go untouched', () => {
    let seen = 0;
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        const body = textBody(shape);
        if (body === undefined) continue;
        const before = paragraphElements(body);
        const texts = before.map(segmentsOf);
        for (let gone = 0; gone < before.length - 1; gone++) {
          seen += 1;
          const after = texts.slice(gone + 1);
          const wanted = [...texts.slice(0, gone), ...after];
          roundTrip(slide, tree, planRetext(shape, wanted, after), () => {
            const left = paragraphElements(body);
            assert.deepEqual(left, before.toSpliced(gone, 1));
            assert.ok(left.every((one) => !one.dirty));
          });
        }
      }
    }
    assert.ok(seen > 50, `${String(seen)} paragraphs removed`);
  });

  it("types over several runs in the first one's look", () => {
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        const body = textBody(shape);
        if (body === undefined) continue;
        const [paragraph] = paragraphElements(body);
        if (paragraph === undefined) continue;
        if (childElements(paragraph).filter((run) => is(run, NS_A, 'r')).length < 2) continue;
        const firstRun = childElements(paragraph).find((run) => is(run, NS_A, 'r'));
        assert.ok(firstRun !== undefined);
        const rPr = child(firstRun, NS_A, 'rPr');
        roundTrip(slide, tree, planRetext(shape, [['☃☃']]), () => {
          const runs = childElements(paragraph).filter((run) => is(run, NS_A, 'r'));
          assert.equal(runs.length, 1);
          assert.equal(runs[0], firstRun);
          assert.equal(child(firstRun, NS_A, 'rPr'), rPr);
        });
        return;
      }
    }
    assert.fail('no slide with a two-run paragraph');
  });

  it('refuses a shape without text', () => {
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      const picture = shapesOf(tree).find((one) => is(one, NS_P, 'pic'));
      if (picture === undefined) continue;
      assert.throws(() => applyAll(planRetext(picture, [['x']])), NotEditable);
      return;
    }
    assert.fail('no slide with a picture');
  });
});

describe('move', () => {
  it('shifts a declared transform by the step, in the units it is written in', () => {
    let seen = 0;
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        const xfrm = transformElement(shape);
        const off = xfrm === undefined ? undefined : child(xfrm, NS_A, 'off');
        if (off === undefined) continue;
        seen += 1;
        const x = Number(attributeOf(off, 'x'));
        const y = Number(attributeOf(off, 'y'));
        roundTrip(slide, tree, planMove(shape, FRAME, 12700.4, -25400.4), () => {
          assert.equal(Number(attributeOf(off, 'x')), x + 12700);
          assert.equal(Number(attributeOf(off, 'y')), y - 25400);
        });
      }
    }
    assert.ok(seen > 50, `${String(seen)} declared transforms`);
  });

  it('gives a shape that inherits its position one, at the frame it resolved to', () => {
    let seen = 0;
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        if (transformElement(shape) !== undefined || shapeProperties(shape) === undefined) continue;
        seen += 1;
        roundTrip(slide, tree, planMove(shape, FRAME, 12700, 0), () => {
          const xfrm = transformElement(shape);
          assert.ok(xfrm !== undefined);
          const properties = shapeProperties(shape);
          assert.ok(properties !== undefined);
          assert.equal(childElements(properties)[0], xfrm, 'a:xfrm is the first child of p:spPr');
          assert.equal(attributeOf(child(xfrm, NS_A, 'off')!, 'x'), String(FRAME.x + 12700));
          assert.equal(attributeOf(child(xfrm, NS_A, 'ext')!, 'cx'), String(FRAME.cx));
          inOrder(properties, `${slide.deck} ${slide.partName}`);
        });
      }
    }
    assert.ok(seen > 0, `${String(seen)} inherited positions`);
  });
});

describe('recolour', () => {
  it('writes a solid fill over whatever fill the shape declared, or none', () => {
    const kinds = new Map<string, number>();
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        if (!is(shape, NS_P, 'sp')) continue;
        const properties = shapeProperties(shape);
        assert.ok(properties !== undefined);
        const had = fillElement(properties)?.local ?? 'inherited';
        kinds.set(had, (kinds.get(had) ?? 0) + 1);
        roundTrip(slide, tree, planRecolour(shape, '#e8453c'), () => {
          const fill = fillElement(properties);
          assert.ok(fill !== undefined && is(fill, NS_A, 'solidFill'));
          const color = childElements(fill)[0];
          assert.ok(color !== undefined && is(color, NS_A, 'srgbClr'));
          assert.equal(attributeOf(color, 'val'), 'E8453C');
          assert.equal(
            childElements(properties).filter((one) => fillElement(one) === one).length,
            0,
          );
          inOrder(properties, `${slide.deck} ${slide.partName}`);
        });
      }
    }
    for (const kind of ['inherited', 'noFill', 'solidFill']) {
      assert.ok((kinds.get(kind) ?? 0) > 0, `${kind} covered`);
    }
  });

  it('keeps the transparency of the colour it replaces', () => {
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        const properties = shapeProperties(shape);
        const fill = properties === undefined ? undefined : fillElement(properties);
        const color = fill === undefined ? undefined : childElements(fill)[0];
        const alpha = color === undefined ? undefined : child(color, NS_A, 'alpha');
        if (alpha === undefined || properties === undefined) continue;
        const value = attributeOf(alpha, 'val');
        roundTrip(slide, tree, planRecolour(shape, '#0b62b0'), () => {
          const now = fillElement(properties);
          const carried = child(childElements(now!)[0]!, NS_A, 'alpha');
          assert.equal(attributeOf(carried!, 'val'), value);
        });
        return;
      }
    }
    assert.fail('no slide with a transparent solid fill');
  });

  it('replaces a colour that something other than transparency is done to', () => {
    for (const slide of slides()) {
      const shaped = parseXml(slide.source);
      const index = shapesOf(shaped).findIndex((one) => {
        const properties = is(one, NS_P, 'sp') ? shapeProperties(one) : undefined;
        return properties !== undefined && fillElement(properties) === undefined;
      });
      if (index < 0) continue;
      applyAll(planRecolour(shapesOf(shaped)[index]!, '#e8453c'));
      const darkened = new TextDecoder()
        .decode(serializeXml(shaped))
        .replace('val="E8453C"/>', 'val="E8453C"><a:lumMod val="50000"/></a:srgbClr>');
      const source = new TextEncoder().encode(darkened);
      const tree = parseXml(source);
      const shape = shapesOf(tree)[index]!;
      roundTrip({ ...slide, source }, tree, planRecolour(shape, '#0b62b0'), () => {
        const color = childElements(fillElement(shapeProperties(shape)!)!)[0]!;
        assert.equal(attributeOf(color, 'val'), '0B62B0');
        assert.deepEqual(childElements(color), []);
      });
      return;
    }
    assert.fail('no slide with an inherited fill');
  });

  it("colours a connector's line and refuses a picture", () => {
    let connectors = 0;
    let pictures = 0;
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        if (is(shape, NS_P, 'pic')) {
          pictures += 1;
          assert.throws(() => applyAll(planRecolour(shape, '#000000')), NotEditable);
        }
        if (!is(shape, NS_P, 'cxnSp')) continue;
        connectors += 1;
        roundTrip(slide, tree, planRecolour(shape, '#2fa869'), () => {
          const line = child(shapeProperties(shape)!, NS_A, 'ln');
          assert.ok(line !== undefined);
          const fill = fillElement(line);
          assert.ok(fill !== undefined && is(fill, NS_A, 'solidFill'));
          inOrder(shapeProperties(shape)!, `${slide.deck} ${slide.partName}`);
        });
      }
    }
    assert.ok(
      connectors > 0 && pictures > 0,
      `${String(connectors)} connectors, ${String(pictures)} pictures`,
    );
  });

  it('refuses a colour that is not six hex digits, for a fill and for a text', () => {
    const [slide] = slides();
    assert.ok(slide !== undefined);
    const shape = shapesOf(parseXml(slide.source)).find((one) => is(one, NS_P, 'sp'));
    assert.ok(shape !== undefined);
    for (const hex of ['', '#fff', '#12345', '#1234567', '#12345678', '#ggg000', 'red']) {
      assert.throws(() => applyAll(planRecolour(shape, hex)), NotEditable, hex);
      assert.throws(() => applyAll(planRecolourText(shape, hex)), NotEditable, hex);
    }
  });
});

describe('recolour text', () => {
  const solid = (props: XElement | undefined, where: string): void => {
    assert.ok(props !== undefined, `${where}: run properties present`);
    const fill = fillElement(props);
    assert.ok(fill !== undefined && is(fill, NS_A, 'solidFill'), `${where}: a solid fill`);
    const color = childElements(fill)[0];
    assert.ok(color !== undefined && is(color, NS_A, 'srgbClr'));
    assert.equal(attributeOf(color, 'val'), '2FA869');
  };

  it('writes the colour into every run, break, field and paragraph end', () => {
    const had = new Map<string, number>();
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        const body = textBody(shape);
        if (body === undefined) continue;
        for (const paragraph of paragraphElements(body)) {
          for (const holder of childElements(paragraph)) {
            if (!['r', 'br', 'fld'].includes(holder.local)) continue;
            const rPr = child(holder, NS_A, 'rPr');
            const kind = rPr === undefined ? 'no rPr' : (fillElement(rPr)?.local ?? 'inherited');
            had.set(kind, (had.get(kind) ?? 0) + 1);
          }
        }
        const where = `${slide.deck} ${slide.partName}`;
        roundTrip(slide, tree, planRecolourText(shape, '#2fa869'), () => {
          for (const props of paragraphElements(body).flatMap(painted)) solid(props, where);
          inOrder(body, where);
        });
      }
    }
    for (const kind of ['inherited', 'solidFill']) {
      assert.ok((had.get(kind) ?? 0) > 0, `${kind} covered`);
    }
  });

  it('writes the properties a run or an empty text lacks, first among its children', () => {
    // Every run the site ships carries an a:rPr, so the case is made by stripping them.
    const holds = (kind: 'run' | 'empty') => (shape: XElement) => {
      const body = textBody(shape);
      const [first, ...more] = body === undefined ? [] : paragraphElements(body);
      if (first === undefined) return false;
      return kind === 'run'
        ? contentElements(first).length > 0
        : contentElements(first).length === 0 && more.length === 0;
    };
    const seen = new Set<string>();
    for (const slide of slides()) {
      for (const kind of ['run', 'empty'] as const) {
        if (seen.has(kind)) continue;
        const shaped = parseXml(slide.source);
        const index = shapesOf(shaped).findIndex(holds(kind));
        if (index < 0) continue;
        seen.add(kind);
        applyEdits(
          [...descendantElements(textBody(shapesOf(shaped)[index]!)!)]
            .filter((one) => is(one, NS_A, 'rPr') || is(one, NS_A, 'endParaRPr'))
            .map((node) => ({ kind: 'removeChild' as const, parent: node.parent!, node })),
        );
        const stripped = { ...slide, source: serializeXml(shaped) };
        const tree = parseXml(stripped.source);
        const target = shapesOf(tree)[index];
        assert.ok(target !== undefined);
        const body = textBody(target);
        assert.ok(body !== undefined);
        roundTrip(stripped, tree, planRecolourText(target, '#2fa869'), () => {
          for (const [at, paragraph] of paragraphElements(body).entries()) {
            const content = contentElements(paragraph);
            for (const holder of content)
              assert.equal(childElements(holder)[0]?.local, 'rPr', 'a:rPr first in its run');
            for (const props of painted(paragraph, at)) solid(props, slide.partName);
            const end = child(paragraph, NS_A, 'endParaRPr');
            if (at > 0 || content.length > 0)
              assert.equal(end, undefined, 'no end properties invented');
          }
          inOrder(body, slide.partName);
        });
      }
      if (seen.size === 2) return;
    }
    assert.fail(`covered: ${[...seen].join(', ')}`);
  });

  it("keeps a run's other properties and its place", () => {
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        const body = textBody(shape);
        if (body === undefined) continue;
        const rPr = [...descendantElements(body)].find(
          (one) =>
            is(one, NS_A, 'rPr') && fillElement(one) === undefined && one.attributes.length > 1,
        );
        if (rPr === undefined) continue;
        const attributes = rPr.attributes.map((attr) => [attr.qname, attr.value]);
        const run = rPr.parent;
        assert.ok(run !== undefined);
        roundTrip(slide, tree, planRecolourText(shape, '#2fa869'), () => {
          assert.equal(childElements(run)[0], rPr, 'a:rPr is still the first child of its run');
          assert.deepEqual(
            rPr.attributes.map((attr) => [attr.qname, attr.value]),
            attributes,
          );
          assert.equal(childElements(rPr).length, 1, 'the fill is all that was added');
        });
        return;
      }
    }
    assert.fail('no slide with an attributed, inherited-colour run');
  });

  it('refuses a shape without text', () => {
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      const picture = shapesOf(tree).find((one) => is(one, NS_P, 'pic'));
      if (picture === undefined) continue;
      assert.throws(() => applyAll(planRecolourText(picture, '#000000')), NotEditable);
      return;
    }
    assert.fail('no slide with a picture');
  });
});

describe('a cell of a table', () => {
  const WANTED = [['Hello'], ['one', 'soft break'], ['']];
  const flat = (shapes: readonly Shape[]): Shape[] =>
    shapes.flatMap((one) => [one, ...flat(one.children)]);

  /** Every cell of every table, merged ones once, with a way to read it again after an edit. */
  function* cells(): Generator<{
    readonly slide: Slide;
    readonly tree: XDocument;
    readonly shape: Shape;
    readonly place: GridCell;
    readonly now: () => GridCell;
  }> {
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      const tables = (): Shape[] =>
        flat(parseSheet(tree.root, slide.partName).shapes).filter((one) => one.table !== undefined);
      for (const [index, shape] of tables().entries()) {
        for (const place of tableGrid(shape.table!).anchors) {
          const now = (): GridCell =>
            tableGrid(tables()[index]!.table!).positions[place.row]![place.col]!;
          yield { slide, tree, shape, place, now };
        }
      }
    }
  }

  it('takes a text, a fill and a colour, each undone to the byte', () => {
    let seen = 0;
    for (const { slide, tree, shape, place, now } of cells()) {
      seen += 1;
      const where = `${slide.deck} ${slide.partName} ${String(place.row)},${String(place.col)}`;
      const edited = (plan: (cell: XElement) => Plan, check: (cell: GridCell) => void): void =>
        roundTrip(slide, tree, planInCell(shape, place, plan), () => {
          check(now());
          inOrder(shape.node, where);
        });
      edited(
        (cell) => planRetext(cell, WANTED),
        ({ cell }) => assert.deepEqual(paragraphsOf(cell?.text), WANTED, where),
      );
      edited(
        (cell) => planRecolour(cell, '#e8453c'),
        ({ cell }) => {
          const color = childElements(fillElement(cell!.props!.node)!)[0]!;
          assert.equal(attributeOf(color, 'val'), 'E8453C', where);
        },
      );
      edited(
        (cell) => planRecolourText(cell, '#2fa869'),
        ({ cell }) => {
          const looks = paragraphElements(cell!.text!.node).flatMap(painted);
          assert.ok(
            looks.every(
              (props) => props !== undefined && is(fillElement(props)!, NS_A, 'solidFill'),
            ),
            where,
          );
        },
      );
    }
    assert.ok(seen > 40, `${String(seen)} cells`);
  });

  describe('that has no a:tc', () => {
    const NEW = '<a:p><a:r><a:t>new</a:t></a:r></a:p>';
    const tc = (attributes = '', paragraph = '<a:p/>'): string =>
      `<a:tc${attributes}><a:txBody><a:bodyPr/><a:lstStyle/>${paragraph}</a:txBody><a:tcPr/></a:tc>`;
    const slideOf = (rows: readonly (readonly string[])[]): string =>
      `<p:sld xmlns:p="${NS_P}" xmlns:a="${NS_A}"><p:cSld><p:spTree><p:nvGrpSpPr>` +
      '<p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="t"/><p:cNvGraphicFramePr/>' +
      '<p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="3" cy="2"/></p:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
      `<a:tbl><a:tblGrid>${'<a:gridCol w="1"/>'.repeat(3)}</a:tblGrid>` +
      rows.map((cells) => `<a:tr h="1">${cells.join('')}</a:tr>`).join('') +
      '</a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>';

    /** The rows a text for one position leaves of a table's, which undoing it puts back. */
    const typedAt = (
      place: { readonly row: number; readonly col: number },
      was: readonly (readonly string[])[],
      wanted: readonly (readonly string[])[],
    ): void => {
      const document = parseXmlString(slideOf(was));
      const [shape] = parseSheet(document.root, '/ppt/slides/slide1.xml').shapes;
      const undo = applyAll(planInCell(shape!, place, (cell) => planRetext(cell, [['new']])));
      assert.equal(serializeXmlString(document), slideOf(wanted));
      applyEdits(undo);
      assert.equal(serializeXmlString(document), slideOf(was));
    };

    it('is written with the rest of its row, each as PowerPoint writes a blank one', () => {
      typedAt({ row: 0, col: 1 }, [[tc()]], [[tc(), tc('', NEW), tc()]]);
    });

    it('is written as covered where a merge above covers it, and so is the rest of its row', () => {
      const merged = [tc(), tc(' rowSpan="2" gridSpan="2"'), tc(' rowSpan="2" hMerge="1"')];
      typedAt(
        { row: 1, col: 0 },
        [merged, []],
        [merged, [tc('', NEW), tc(' gridSpan="2" vMerge="1"'), tc(' hMerge="1" vMerge="1"')]],
      );
    });

    it('is written beside a span that went on past the row, now cut to end where the row did', () => {
      const across = tc(' hMerge="1"');
      typedAt(
        { row: 0, col: 2 },
        [[tc(' gridSpan="3"'), across]],
        [[tc(' gridSpan="2"'), across, tc('', NEW)]],
      );
      typedAt({ row: 0, col: 1 }, [[tc(' gridSpan="3"')]], [[tc(), tc('', NEW), tc()]]);
    });
  });

  it('refuses a place its table does not have, and a frame with no table', () => {
    const [first] = cells();
    const { shape, slide, tree } = first!;
    const retext = (cell: XElement): Plan => planRetext(cell, WANTED);
    assert.throws(() => applyAll(planInCell(shape, { row: 99, col: 0 }, retext)), NotEditable);
    assert.throws(() => applyAll(planInCell(shape, { row: 0, col: 99 }, retext)), NotEditable);
    const text = flat(parseSheet(tree.root, slide.partName).shapes).find(
      ({ kind }) => kind === 'sp',
    );
    assert.throws(() => applyAll(planInCell(text!, { row: 0, col: 0 }, retext)), NotEditable);
  });
});

describe('delete', () => {
  it('takes any top-level shape out and puts it back where it was', () => {
    let seen = 0;
    for (const slide of slides()) {
      const tree = parseXml(slide.source);
      for (const shape of shapesOf(tree)) {
        const parent = shape.parent;
        assert.ok(parent !== undefined);
        const index = parent.children.indexOf(shape);
        seen += 1;
        roundTrip(slide, tree, planDelete(shape), () => {
          assert.equal(parent.children.includes(shape), false);
        });
        assert.equal(parent.children.indexOf(shape), index);
      }
    }
    assert.ok(seen > 100, `${String(seen)} shapes`);
  });
});

describe('applyAll', () => {
  it('rolls an earlier batch back when a later one is refused', () => {
    const slide = slides().next().value;
    assert.ok(slide !== undefined);
    const tree = parseXml(slide.source);
    const shape = shapesOf(tree).find((one) => textBody(one) !== undefined);
    assert.ok(shape !== undefined);
    function* plan(): Plan {
      yield* planRecolour(shape!, '#ffffff');
      throw new NotEditable('the second batch');
    }
    assert.throws(() => applyAll(plan()), NotEditable);
    assert.deepEqual(serializeXml(tree), slide.source);
  });
});
