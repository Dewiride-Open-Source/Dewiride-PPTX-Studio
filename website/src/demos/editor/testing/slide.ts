/** A slide written for a test, and an editing session over a deck that has it. */

import { readFileSync } from 'node:fs';
import { join } from 'node:path';

import { loadDocument } from '@pptx-studio/model';
import { PartStore } from '@pptx-studio/opc';
import { flatten, layoutSlide, type Placed } from '@pptx-studio/render-svg';

import { NS_A, NS_P } from '../edits/locate.ts';
import { Session, withOwnIds } from '../session.ts';

const DECK = join(import.meta.dirname, '../../../../public/decks/b03-text.pptx');
const THEME = '/ppt/theme/theme1.xml';
export const PART = '/ppt/slides/slide1.xml';

/** The deck's first accent, made the one PowerPoint's table styles were measured in (C8). */
export const ACCENT = '4472C4';

/** `a:xfrm`'s children, or a graphic frame's, for a box in EMU. */
export const box = (x: number, y: number, cx: number, cy: number): string =>
  `<a:off x="${String(x)}" y="${String(y)}"/><a:ext cx="${String(cx)}" cy="${String(cy)}"/>`;

/** A shape's non-visual properties, whichever kind it is. */
export const named = (kind: string, id: number, name: string): string =>
  `<p:nv${kind}Pr><p:cNvPr id="${String(id)}" name="${name}"/><p:cNv${kind}Pr/><p:nvPr/></p:nv${kind}Pr>`;

/** What a shape is besides its paragraphs: its box, its fill and its text's `a:bodyPr`. */
interface Look {
  readonly at?: string;
  readonly fill?: string;
  readonly body?: string;
}

/** A box of text, its paragraphs as they are written, or without a text at all. */
export const text = (id: number, name: string, paragraphs: string | null, look: Look = {}) =>
  `<p:sp>${named('Sp', id, name)}<p:spPr><a:xfrm>${look.at ?? box(100, 200, 3000, 1000)}</a:xfrm>` +
  `<a:prstGeom prst="rect"/>${look.fill ?? ''}</p:spPr>` +
  (paragraphs === null
    ? ''
    : `<p:txBody>${look.body ?? '<a:bodyPr/>'}<a:lstStyle/>${paragraphs}</p:txBody>`) +
  '</p:sp>';

export const group = (
  id: number,
  turned: string,
  at: string,
  children: string,
  inner: string,
): string =>
  `<p:grpSp>${named('GrpSp', id, `Group ${String(id)}`)}<p:grpSpPr><a:xfrm${turned}>${at}` +
  `${children}</a:xfrm></p:grpSpPr>${inner}</p:grpSp>`;

/** A frame around anything that is no shape: a table, a chart. */
export const frame = (id: number, name: string, uri: string, inner: string): string =>
  `<p:graphicFrame>${named('GraphicFrame', id, name)}<p:xfrm>${box(700, 900, 3000, 2000)}</p:xfrm>` +
  `<a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></p:graphicFrame>`;

/** A table of three columns, each row the cells it is given. */
export const table = (id: number, rows: readonly string[], props = ''): string =>
  frame(
    id,
    'Table',
    NS_A.replace('main', 'table'),
    `<a:tbl>${props}<a:tblGrid>${'<a:gridCol w="1000"/>'.repeat(3)}</a:tblGrid>` +
      `${rows.map((cells) => `<a:tr h="1000">${cells}</a:tr>`).join('')}</a:tbl>`,
  );

export const cell = (paragraphs: string, props = '<a:tcPr/>', spans = ''): string =>
  `<a:tc${spans}><a:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</a:txBody>${props}</a:tc>`;

export const run = (value: string, look = '', inner = ''): string =>
  `<a:r><a:rPr${look}>${inner}</a:rPr><a:t>${value}</a:t></a:r>`;

/** A session over a deck whose first slide holds this drawing, and what that slide says now. */
export function openedOn(background: string, ...shapes: readonly string[]) {
  const source =
    `<p:sld xmlns:a="${NS_A}" xmlns:p="${NS_P}"><p:cSld>${background}<p:spTree>` +
    `${named('GrpSp', 1, '')}<p:grpSpPr/>${shapes.join('')}</p:spTree></p:cSld></p:sld>`;
  const store = PartStore.open(new Uint8Array(readFileSync(DECK)));
  const theme = new TextDecoder().decode(store.read(THEME));
  const accent = /(?<=<a:accent1><a:srgbClr val=")[^"]*/;
  store.replacePart(THEME, new TextEncoder().encode(theme.replace(accent, ACCENT)));
  store.replacePart(PART, new TextEncoder().encode(source));
  const document = loadDocument(store);
  const session = new Session(store, { ...document, slides: document.slides.map(withOwnIds) });
  const now = (): string => new TextDecoder().decode(store.read(PART));
  const sheet = () => session.document.slides.find(({ partName }) => partName === PART)!;
  const placed = (): readonly Placed[] =>
    flatten(layoutSlide(sheet(), null)).filter((one) => one.sheet === sheet());
  const find = (id: number, among = placed()): Placed =>
    among.find(({ shape }) => shape.cNvPrId === id)!;
  return { session, source, now, sheet, placed, find };
}

/** The same on the background its master has. */
export const opened = (...shapes: readonly string[]) => openedOn('', ...shapes);
