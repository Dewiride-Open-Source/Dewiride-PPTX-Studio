/**
 * Table styles, against what PowerPoint drew in C8: every probe's file is built from the markup
 * PowerPoint was given and loaded, and each of its tables has to come out in the style whose
 * picture PowerPoint drew.
 */

import { PartStore, REL_TYPE } from '@pptx-studio/opc';
import { parseXmlString } from '@pptx-studio/xml';
import { describe, expect, it } from 'vitest';

import styles from '../../../corpus/ground-truth/table-styles.json' with { type: 'json' };

import { BUILTIN_TABLE_STYLES } from './builtin/table-styles.js';
import { loadDocument, type Document } from './document.js';
import { ModelError } from './errors.js';
import { parseTableStyle } from './parse/table.js';
import { builtinTableStyle, tableStyleOf } from './resolve/table.js';
import { TABLE_URI, type Table, type TableStyle } from './table.js';

/* -------------------------------------------------------------------------- */
/* the fixture                                                                */
/* -------------------------------------------------------------------------- */

interface Probe {
  readonly id: string;
  readonly theme: string;
  readonly control: boolean;
  readonly repaired: boolean;
  /** The table-style part: its name, whether the presentation relates to it, and what it holds. */
  readonly part: {
    readonly name: string | null;
    readonly rel: boolean;
    readonly xml: string | null;
  };
  /** One to a slide; none for a sweep, which is asked by itself. */
  readonly tables: readonly {
    readonly tblPr: string | null;
    readonly drawn: {
      /** The controls whose pixels the table's are. */
      readonly matches: readonly string[];
      /** The colour in the middle of all four cells of a row, or `null` where they differ. */
      readonly rows: readonly (string | null)[];
    };
  }[];
}

const probes: readonly Probe[] = styles.probes;
const clean = probes.filter((p) => !p.repaired && !p.control && p.tables.length > 0);

function probeOf(id: string): Probe {
  const probe = probes.find((p) => p.id === id);
  if (probe === undefined) throw new Error(`no probe ${id}`);
  return probe;
}

const styleNamed = (name: string): string => {
  const entry = styles.roster.styles.find((s) => s.name === name);
  if (entry === undefined) throw new Error(`no ${name}`);
  return entry.id;
};

/* -------------------------------------------------------------------------- */
/* building a file by hand                                                    */
/* -------------------------------------------------------------------------- */

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
  ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const CT = 'application/vnd.openxmlformats-officedocument.presentationml';
const PRESENTATION = '/ppt/presentation.xml';
const STYLES_PART = '/ppt/tableStyles.xml';

const tableXml = (tblPr: string | null): string =>
  `<a:tbl>${tblPr ?? ''}<a:tblGrid><a:gridCol w="1371600"/></a:tblGrid><a:tr h="457200"><a:tc>` +
  '<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl>';

const frameXml = (tblPr: string | null): string =>
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="table"/><p:cNvGraphicFramePr/>' +
  '<p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1371600" cy="457200"/>' +
  `</p:xfrm><a:graphic><a:graphicData uri="${TABLE_URI}">${tableXml(tblPr)}</a:graphicData>` +
  '</a:graphic></p:graphicFrame>';

const sheetXml = (root: string, shapes: string): string =>
  `<${root} ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>` +
  `</p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld></${root}>`;

/** A file of these slides and, where given, a table-style part, and a layout and a master of all. */
function fileOf(
  slides: readonly string[],
  part: Probe['part'] = NO_PART,
  under?: { readonly layout: string; readonly master: string },
): Document {
  const store = PartStore.create();
  const add = (name: string, type: string, xml: string): void => {
    store.addPart(name, `${CT}.${type}+xml`, new TextEncoder().encode(xml));
  };
  const list = slides.map((_, k) => `<p:sldId id="${String(256 + k)}" r:id="slide${String(k)}"/>`);
  add(
    PRESENTATION,
    'presentation.main',
    `<p:presentation ${NS}><p:sldIdLst>${list.join('')}</p:sldIdLst></p:presentation>`,
  );
  store.rootRelationships().addWithId('rId1', REL_TYPE.officeDocument, PRESENTATION.slice(1));
  const rels = store.relationships(PRESENTATION);
  slides.forEach((shapes, k) => {
    const slide = `slides/slide${String(k + 1)}.xml`;
    add(`/ppt/${slide}`, 'slide', sheetXml('p:sld', shapes));
    rels.addWithId(`slide${String(k)}`, REL_TYPE.slide, slide);
    if (under === undefined) return;
    store
      .relationships(`/ppt/${slide}`)
      .addWithId('rId1', REL_TYPE.slideLayout, '../slideLayouts/slideLayout1.xml');
  });
  if (under !== undefined) {
    const [layout, master] = ['slideLayouts/slideLayout1.xml', 'slideMasters/slideMaster1.xml'];
    add(`/ppt/${layout}`, 'slideLayout', sheetXml('p:sldLayout', under.layout));
    add(`/ppt/${master}`, 'slideMaster', sheetXml('p:sldMaster', under.master));
    rels.addWithId('master', REL_TYPE.slideMaster, master);
    for (const [from, type, target] of [
      [layout, REL_TYPE.slideMaster, master],
      [master, REL_TYPE.slideLayout, layout],
    ] as const) {
      store.relationships(`/ppt/${from}`).addWithId('rId1', type, `../${target}`);
    }
  }
  const name = part.name ?? STYLES_PART;
  if (part.xml !== null) add(name, 'tableStyles', part.xml);
  if (part.rel) rels.addWithId('styles', REL_TYPE.tableStyles, name.slice('/ppt/'.length));
  return loadDocument(store);
}

const NO_PART: Probe['part'] = { name: null, rel: false, xml: null };

const fileOfProbe = ({ tables, part }: Probe): Document =>
  fileOf(
    tables.map(({ tblPr }) => frameXml(tblPr)),
    part,
  );

/** The style the first table of a slide is drawn with. */
function styleOn(file: Document, slide: number): TableStyle | null {
  const sheet = file.slides[slide];
  const table = sheet?.shapes[0]?.table;
  if (sheet === undefined || table === undefined) throw new Error(`no table on ${String(slide)}`);
  return tableStyleOf(table, sheet.tableStyles);
}

const flat = (id: string, fill: string, element = 'a:tblStyle'): string =>
  `<${element} styleId="${id}" styleName="${fill}"><a:wholeTbl><a:tcStyle><a:fill><a:solidFill>` +
  `<a:srgbClr val="${fill}"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl></${element}>`;
const listOf = (...items: readonly string[]): Probe['part'] => ({
  name: STYLES_PART,
  rel: true,
  xml: `<a:tblStyleLst ${NS} def="${ONE}">${items.join('')}</a:tblStyleLst>`,
});
const named = (id: string): string =>
  frameXml(`<a:tblPr><a:tableStyleId>${id}</a:tableStyleId></a:tblPr>`);
const inline = (id: string, fill: string): string =>
  frameXml(`<a:tblPr>${flat(id, fill, 'a:tableStyle')}</a:tblPr>`);

const ONE = '{C8000000-0000-4000-8000-0000000000F1}';
const TWO = '{C8000000-0000-4000-8000-0000000000F2}';
const THREE = '{C8000000-0000-4000-8000-0000000000F3}';

/* -------------------------------------------------------------------------- */
/* what a style looks like                                                    */
/* -------------------------------------------------------------------------- */

/** What PowerPoint drew for a table without a style, in each theme C8 drew in. */
const DEFAULT_GRID: Readonly<Record<string, string>> = {
  s1: 'sweep-ctl#7',
  s2: 'ctl2-black-grid',
  s3: 'ctl3-black-grid',
};
const REFERENCE: Readonly<Record<string, string>> = {
  'Medium Style 2 - Accent 1': 'G1',
  'Dark Style 1': 'G2',
  'Medium Style 3 - Accent 2': 'G3',
};

/** The colour a style's own fill of a whole table has, where it names one no theme has. */
function ownFill(style: TableStyle): string | null {
  const fill = style.parts.wholeTbl?.cell?.fill;
  if (fill?.kind !== 'value' || fill.value.type !== 'solid') return null;
  return fill.value.color.space === 'srgb' ? fill.value.color.hex : null;
}

/** Whether the table of a probe's slide was drawn as a style says. */
function isDrawnIn(style: TableStyle | null, { theme, tables }: Probe, slide: number): boolean {
  const { tblPr, drawn } = tables[slide]!;
  if (style === null) return drawn.matches.includes(DEFAULT_GRID[theme] ?? '');
  const banded = tblPr?.includes('bandRow="1"') === true;
  const base = REFERENCE[style.name];
  const own = ownFill(style);
  if (own === null) {
    const control = `ctl${theme === 's1' ? '' : theme.slice(1)}-${base ?? ''}`;
    return drawn.matches.includes(
      base === undefined ? 'ctl-grey-grid' : `${control}${banded ? '-banded' : ''}`,
    );
  }
  // The probes that keep a band of a built-in are read against that built-in's own picture.
  const band =
    banded && style.parts.band1H !== undefined
      ? probeOf(`ctl-${base ?? ''}-banded`).tables[0]?.drawn.rows[0]
      : own;
  return drawn.rows.every((colour, row) => colour === (row % 2 === 0 ? band : own));
}

/** A style written here, with a custom id, parsed as a part's would be. */
function crafted(inner: string): TableStyle {
  const root = parseXmlString(
    `<a:tblStyleLst ${NS} def="${ONE}"><a:tblStyle styleId="${ONE}" styleName="crafted">${inner}` +
      '</a:tblStyle></a:tblStyleLst>',
  ).root;
  const element = root.children.find((n) => n.type === 'element');
  if (element?.type !== 'element') throw new Error('no a:tblStyle');
  return parseTableStyle(element, STYLES_PART);
}

/** The part names a built-in's XML carries, straight from the string. */
const partsWritten = (xml: string): string[] =>
  [
    ...xml.matchAll(
      /<a:(wholeTbl|band[12][HV]|lastCol|firstCol|lastRow|seCell|swCell|firstRow|neCell|nwCell)>/g,
    ),
  ].map((m) => m[1] ?? '');

/* -------------------------------------------------------------------------- */
/* the tests                                                                  */
/* -------------------------------------------------------------------------- */

describe('the 74 built-in table styles, as PowerPoint enumerated and wrote them (C8)', () => {
  it('ships the gallery PowerPoint offers, in its order, byte for byte as it writes each', () => {
    expect(BUILTIN_TABLE_STYLES).toHaveLength(74);
    expect(BUILTIN_TABLE_STYLES.map((s) => [s.id, s.name])).toEqual(
      styles.roster.styles.map((s) => [s.id, s.name]),
    );
    const definitions: Readonly<Record<string, string>> = styles.definitions;
    for (const style of BUILTIN_TABLE_STYLES)
      expect(style.xml, style.name).toBe(definitions[style.id]);
    expect(new Set(styles.roster.styles.map((s) => s.key)).size).toBe(74);
  });

  it('parses every one of them with the parser a package part would get', () => {
    for (const entry of BUILTIN_TABLE_STYLES) {
      const style = builtinTableStyle(entry.id);
      expect(style?.id, entry.name).toBe(entry.id);
      expect(style?.name, entry.name).toBe(entry.name);
      expect(Object.keys(style?.parts ?? {}).sort(), entry.name).toEqual(
        partsWritten(entry.xml).sort(),
      );
      expect(style?.background !== undefined, entry.name).toBe(entry.xml.includes('<a:tblBg>'));
    }
  });

  it('looks a GUID up in any case, and nothing else up at all', () => {
    const id = styleNamed('Dark Style 1');
    expect(builtinTableStyle(id.toLowerCase())?.name).toBe('Dark Style 1');
    expect(builtinTableStyle('{00000000-0000-0000-0000-00000000C700}')).toBeUndefined();
    expect(builtinTableStyle(id.slice(1, -1))).toBeUndefined();
  });

  it('reads a style into its parts, defaulting nothing the XML did not say', () => {
    const medium = builtinTableStyle(styleNamed('Medium Style 2 - Accent 1'))!;
    expect(medium.background).toBeUndefined();
    expect(medium.parts.wholeTbl?.cell?.fill).toEqual({
      kind: 'value',
      value: {
        type: 'solid',
        color: { space: 'scheme', name: 'accent1', transforms: [{ op: 'tint', val: 20000 }] },
      },
    });
    expect(medium.parts.wholeTbl?.cell?.borders?.insideV).toMatchObject({
      kind: 'value',
      value: { w: 12700, fill: { type: 'solid', color: { space: 'scheme', name: 'lt1' } } },
    });
    expect(medium.parts.wholeTbl?.cell?.borders?.tlToBr).toBeUndefined();
    expect(medium.parts.wholeTbl?.text).toEqual({
      b: undefined,
      i: undefined,
      font: {
        kind: 'ref',
        ref: { idx: 'minor', color: { space: 'prst', name: 'black', transforms: [] } },
      },
      color: { space: 'scheme', name: 'dk1', transforms: [] },
    });
    expect(medium.parts.firstRow?.text?.b).toBe('on');
    expect(medium.parts.band2H?.cell).toEqual({
      borders: {
        left: undefined,
        right: undefined,
        top: undefined,
        bottom: undefined,
        insideH: undefined,
        insideV: undefined,
        tlToBr: undefined,
        blToTr: undefined,
      },
      fill: undefined,
      cell3D: undefined,
    });
    expect(medium.parts.seCell).toBeUndefined();

    const themed = builtinTableStyle(styleNamed('Themed Style 1 - Accent 1'))!;
    expect(themed.background).toEqual({
      fill: {
        kind: 'ref',
        ref: { idx: 2, color: { space: 'scheme', name: 'accent1', transforms: [] } },
      },
      effect: {
        kind: 'ref',
        ref: { idx: 1, color: { space: 'scheme', name: 'accent1', transforms: [] } },
      },
    });
    expect(themed.parts.wholeTbl?.cell?.borders?.left).toEqual({
      kind: 'ref',
      ref: { idx: 1, color: { space: 'scheme', name: 'accent1', transforms: [] } },
    });
    expect(themed.parts.wholeTbl?.cell?.fill).toEqual({ kind: 'value', value: { type: 'none' } });
  });

  it('resolves each of the 74 by GUID with no definition in the package, in two themes', () => {
    for (const sweep of ['sweep-nopart', 'sweep-empty', 'sweep2-nopart']) {
      const swept = styles.probes.find((p) => p.id === sweep)?.swept?.matches;
      const control = sweep.startsWith('sweep2') ? 'sweep2-ctl' : 'sweep-ctl';
      const file = fileOf(styles.roster.styles.map(({ id }) => named(id)));
      styles.roster.styles.forEach((entry, k) => {
        expect(styleOn(file, k)?.id, `${sweep} ${entry.name}`).toBe(entry.id);
        expect(swept?.[k], `${sweep} ${entry.name}`).toContain(`${control}#${String(k)}`);
      });
    }
  });
});

describe("a table's style, as PowerPoint picks it (C8)", () => {
  it('is the one PowerPoint drew the table with, or none where it drew its grid', () => {
    const misfits: string[] = [];
    let tables = 0;
    for (const probe of clean) {
      const file = fileOfProbe(probe);
      probe.tables.forEach(({ drawn }, slide) => {
        const style = styleOn(file, slide);
        if (!isDrawnIn(style, probe, slide)) {
          misfits.push(
            `${probe.id}#${String(slide)}: ${style?.name ?? 'the grid'}, drawn ${JSON.stringify(drawn)}`,
          );
        }
        tables += 1;
      });
    }
    expect(misfits).toEqual([]);
    expect(tables).toBeGreaterThan(60);
  });

  it('is right where every rival reading is wrong', () => {
    const findings: Readonly<Record<string, unknown>> = styles.findings;
    for (const [question, winner] of [
      ['undefined-builtin', 'builtin'],
      ['modified-builtin', 'package'],
      ['custom-id', 'package'],
      ['custom-banded', 'package'],
      ['lookup', 'byId'],
      ['unknown-id', 'defaultGrid'],
      ['no-id', 'defaultGrid'],
      ['lexical-case', 'matched'],
      ['lexical-custom', 'matched'],
      ['duplicate', 'first'],
      ['inline', 'listed'],
      ['location', 'byRelationship'],
      ['fallback-colour', 'black'],
    ] as const) {
      const finding = findings[question];
      if (
        typeof finding !== 'object' ||
        finding === null ||
        !('candidates' in finding) ||
        !('winner' in finding)
      ) {
        throw new Error(question);
      }
      expect(finding.winner, question).toBe(winner);
      const candidates: unknown = finding.candidates;
      if (!Array.isArray(candidates)) throw new Error(question);
      for (const c of candidates) {
        if (typeof c !== 'object' || c === null || !('name' in c) || !('fits' in c) || !('of' in c))
          throw new Error(question);
        if (c.name === winner) expect(c.fits, question).toBe(c.of);
        else expect(c.fits, `${question}: ${String(c.name)}`).toBeLessThan(Number(c.of));
      }
    }
  });

  it('is in one list for the whole file, which every sheet carries', () => {
    const file = fileOf([inline(TWO, '222222'), named(ONE)], listOf(flat(ONE, '111111')));
    expect([...file.tableStyles.keys()]).toEqual([ONE, TWO]);
    for (const sheet of file.slides) expect(sheet.tableStyles).toBe(file.tableStyles);
    expect(styleOn(file, 1)?.name).toBe('111111');
  });

  it('may be on a layout or a master: a slide’s comes first, and a master’s last', () => {
    const file = fileOf([inline(ONE, '111111'), named(TWO), named(THREE)], NO_PART, {
      layout: inline(ONE, '222222') + inline(TWO, '333333'),
      master: inline(TWO, '444444') + inline(THREE, '555555'),
    });
    expect([0, 1, 2].map((slide) => styleOn(file, slide)?.name)).toEqual([
      '111111',
      '333333',
      '555555',
    ]);
  });

  it('may be written inside a table that stands in a group', () => {
    const group =
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      `<p:grpSpPr/>${inline(ONE, '333333')}</p:grpSp>`;
    expect(styleOn(fileOf([named(ONE), group]), 0)?.name).toBe('333333');
  });

  it('is an inline one by its own content where nothing lists it', () => {
    const table: Table | undefined = fileOf([inline(ONE, '444444')]).slides[0]?.shapes[0]?.table;
    if (table === undefined) throw new Error('no table');
    expect(tableStyleOf(table, new Map())?.name).toBe('444444');
  });

  it('is none in a file whose list PowerPoint repairs, and the file says what is wrong', () => {
    for (const [id, code, why] of [
      ['def-missing', 'MODEL_TABLE_STYLES', 'a:tblStyleLst has no @def'],
      ['styleid-missing', 'MODEL_TABLE_STYLES', 'a:tblStyle has no @styleId'],
      ['b-yes', 'MODEL_TABLE_STYLES', 'a:tcTxStyle/@b is "yes"'],
      ['edge-empty', 'MODEL_TABLE_STYLES', 'a:left has neither a:ln nor a:lnRef'],
      ['fill-empty', 'MODEL_TABLE_STYLES', 'a:fill holds no fill'],
      ['wrong-root', 'MODEL_TABLE_STYLES', 'a:tblStyle is no list of table styles'],
      ['shadow-empty', 'MODEL_TABLE_STYLES', 'a:outerShdw has no colour child'],
      ['cut-off', 'MODEL_TABLE_STYLES', 'an end tag needs a name'],
      ['no-bytes', 'MODEL_TABLE_STYLES', 'root'],
      ['rel-missing-target', 'MODEL_PART_MISSING', 'a table-style part that is not in the package'],
    ] as const) {
      const probe = probeOf(id);
      const file = fileOfProbe(probe);
      expect(probe.repaired, id).toBe(true);
      expect(file.tableStyles.size, id).toBe(0);
      const wrong = file.problems.filter((p) => p.partName === STYLES_PART);
      expect(
        wrong.map((p) => p.code),
        id,
      ).toEqual([code]);
      expect(wrong[0]?.message, id).toContain(why);
      expect(isDrawnIn(styleOn(file, 0), probe, 0), id).toBe(true);
    }
    // One style amiss takes the others of its list with it, as the repair does.
    const half = fileOf([named(ONE)], listOf(flat(ONE, '555555'), flat('F2', '666666')));
    expect(half.tableStyles.size).toBe(0);
  });

  it('is none where a fill or a line has no color, of which PowerPoint draws nothing', () => {
    const parts = {
      fill: '<a:fill><a:solidFill/></a:fill>',
      line: '<a:tcBdr><a:left><a:ln w="38100"><a:solidFill/></a:ln></a:left></a:tcBdr>',
    };
    for (const [name, part] of Object.entries(parts)) {
      const amiss = `<a:tblStyle styleId="${TWO}" styleName="amiss"><a:wholeTbl><a:tcStyle>${part}</a:tcStyle></a:wholeTbl></a:tblStyle>`;
      const file = fileOf([named(ONE)], listOf(flat(ONE, '111111'), amiss));
      expect(file.slides, name).toHaveLength(1);
      expect(file.tableStyles.size, name).toBe(0);
      const wrong = file.problems.filter((p) => p.partName === STYLES_PART);
      expect(
        wrong.map(({ code, message }) => [code, message]),
        name,
      ).toEqual([['MODEL_TABLE_STYLES', 'a:solidFill has no colour child']]);
    }
  });
});

describe('the forms of a table style', () => {
  it('refuses the id forms and the style forms PowerPoint repaired', () => {
    for (const id of ['lex-nobrace-G2', 'lex-space-G2', 'lex-newline-G2']) {
      expect(probeOf(id).repaired, id).toBe(true);
      expect(() => fileOfProbe(probeOf(id)), id).toThrow(ModelError);
    }
    // ST_Guid wants both braces; the nobrace probe measured the pair, this holds each alone.
    for (const id of [
      'E8034E78-7F5D-4C2E-B375-FC64B27BC917}',
      '{E8034E78-7F5D-4C2E-B375-FC64B27BC917',
    ]) {
      expect(() => fileOf([named(id)]), id).toThrow(ModelError);
    }
    const lower = fileOfProbe(probeOf('lex-lower-G2')).slides[0]?.shapes[0]?.table?.props?.style;
    expect(lower?.id).toBe(styleNamed('Dark Style 1').toLowerCase());
    for (const [id, code] of [
      ['styleid-missing', 'MODEL_TABLE_ATTR'],
      ['b-yes', 'MODEL_TABLE_ATTR'],
      ['edge-empty', 'MODEL_TABLE_STYLE'],
      ['fill-empty', 'MODEL_TABLE_STYLE'],
    ] as const) {
      const part = parseXmlString(probeOf(id).part.xml ?? '').root;
      const element = part.children.find((n) => n.type === 'element');
      if (element?.type !== 'element') throw new Error(id);
      let thrown: unknown;
      try {
        parseTableStyle(element, STYLES_PART);
      } catch (error) {
        thrown = error;
      }
      expect(thrown, id).toBeInstanceOf(ModelError);
      expect(thrown, id).toMatchObject({ code });
      expect(probeOf(id).repaired, id).toBe(true);
    }
  });

  it('maps each of the eight edges to its own key, and reads a font collection and an effect', () => {
    const edges = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV', 'tl2br', 'tr2bl'];
    const style = crafted(
      '<a:tblBg><a:fill><a:noFill/></a:fill><a:effect><a:effectLst/></a:effect></a:tblBg>' +
        '<a:wholeTbl><a:tcTxStyle i="off"><a:font><a:latin typeface="Georgia"/><a:ea typeface=""/><a:cs typeface=""/></a:font>' +
        '<a:srgbClr val="C8A001"/></a:tcTxStyle><a:tcStyle><a:tcBdr>' +
        edges.map((e, k) => `<a:${e}><a:ln w="${String(12700 * (k + 1))}"/></a:${e}>`).join('') +
        '</a:tcBdr><a:fillRef idx="3"/><a:cell3D/></a:tcStyle></a:wholeTbl>',
    );
    const borders = style.parts.wholeTbl?.cell?.borders;
    const widths = [
      borders?.left,
      borders?.right,
      borders?.top,
      borders?.bottom,
      borders?.insideH,
      borders?.insideV,
      borders?.tlToBr,
      borders?.blToTr,
    ].map((edge) => (edge?.kind === 'value' ? edge.value.w : null));
    expect(widths).toEqual(edges.map((_, k) => 12700 * (k + 1)));
    expect(style.parts.wholeTbl?.text).toMatchObject({
      i: 'off',
      b: undefined,
      font: { kind: 'value', value: { latin: 'Georgia', ea: '', cs: '' } },
      color: { space: 'srgb', hex: 'C8A001' },
    });
    expect(style.parts.wholeTbl?.cell?.fill).toEqual({ kind: 'ref', ref: { idx: 3, color: null } });
    expect(style.parts.wholeTbl?.cell?.cell3D?.qname).toBe('a:cell3D');
    expect(style.background).toEqual({
      fill: { kind: 'value', value: { type: 'none' } },
      effect: { kind: 'value', value: [] },
    });
  });

  it('refuses a style reference the schema requires an index on, or an index of the wrong kind', () => {
    const codeOf = (inner: string): unknown => {
      try {
        crafted(inner);
      } catch (error) {
        return error instanceof ModelError ? error.code : error;
      }
      return 'parsed';
    };
    expect(codeOf('<a:tblBg><a:fillRef/></a:tblBg>')).toBe('MODEL_TABLE_ATTR');
    expect(codeOf('<a:tblBg><a:fillRef idx="x"/></a:tblBg>')).toBe('MODEL_STYLE_IDX');
    expect(codeOf('<a:wholeTbl><a:tcTxStyle><a:fontRef idx="1"/></a:tcTxStyle></a:wholeTbl>')).toBe(
      'MODEL_FONT_COLLECTION',
    );
    expect(codeOf('<a:wholeTbl><a:tcTxStyle><a:fontRef/></a:tcTxStyle></a:wholeTbl>')).toBe(
      'MODEL_TABLE_ATTR',
    );
    expect(codeOf('<a:wholeTbl><a:tcTxStyle i="yes"/></a:wholeTbl>')).toBe('MODEL_TABLE_ATTR');
    expect(codeOf('<a:wholeTbl/>')).toBe('parsed');
  });
});
