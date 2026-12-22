import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { saveYrsDocx, type YrsSession } from './index';
import {
  buildDocxFromParts, buildFixtureDocx, createEditSession, edit, preloadProjectionWasm, random, seedParityFixtures,
} from './projectionParity.support';
import { createResidentEngineSession } from './residentEngineSession';
import { removePartDocument, type DocxPartTarget } from './residentParts';
import type { DocxDroppedStructure, DocxKeptParagraph, DocxSavedDocument } from './saveYrsDocx';
import { wrapSession } from './yrsSessionFacade';

const CLIENT = 48101;
const REVIEWER = { name: 'Reviewer', date: '2026-01-01T00:00:00Z' };
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = [
  `xmlns:w="${W}"`,
  `xmlns:r="${R}"`,
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
  'xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
  'mc:Ignorable="w14 w15 w16du"',
].join(' ');
const ALTERNATE = '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="7" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr/><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect style="width:72pt;height:36pt"/></w:pict></mc:Fallback></mc:AlternateContent></w:r>';
const BODY = [
  '<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:pPr><w:rPr><w14:ligatures w14:val="standard"/></w:rPr></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">Alpha first </w:t></w:r><w:r><w:t>paragraph</w:t></w:r></w:p>',
  `<w:p w14:paraId="1A000002" w14:textId="2B000002"><w:r><w:t>Beta keeps a shape</w:t></w:r>${ALTERNATE}</w:p>`,
  '<w:p w14:paraId="1A000003" w14:textId="2B000003"><w:r><w:rPr><w:b/><w15:collapsed/></w:rPr><w:t>Gamma bold</w:t></w:r></w:p>',
  '<w:p w14:paraId="1A000005" w14:textId="2B000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>',
  '<w:p w14:paraId="1A000006"><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
  '<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>',
  '<w:p w14:paraId="1A000004" w14:textId="2B000004" w16du:dateUtc="2026-01-01T00:00:00Z"><w:r><w:t>Delta untouched</w:t></w:r></w:p>',
].join('');
const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

const COMMENTED = '<w:p w14:paraId="1A000040" w14:textId="2B000040"><w:r><w:t xml:space="preserve">Eta before </w:t></w:r><w:commentRangeStart w:id="1"/><w:r><w:rPr><w:noProof/></w:rPr><w:t>selected words</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>';
const THETA = '<w:p w14:paraId="1A000041" w14:textId="2B000041"><w:r><w:t>Theta plain</w:t></w:r></w:p>';
const IOTA = '<w:p w14:paraId="1A000042" w14:textId="2B000042"><w:r><w:t>Iota untouched</w:t></w:r></w:p>';

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const HEADER = 'hf:rId5';

/** A resolved thread whose reply has no anchor or date, over a run with `property`; with a header when `headed`. */
function commentedDocx({ headed = false, property = '<w:noProof/>' } = {}): Uint8Array {
  const section = headed ? SECTION.replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="rId5"/>') : SECTION;
  const relationships = [
    ['rId1', `${R}/styles`, 'styles.xml'],
    ['rId2', `${R}/comments`, 'comments.xml'],
    ['rId3', 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended', 'commentsExtended.xml'],
    ['rId4', 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds', 'commentsIds.xml'],
    ...headed ? [['rId5', `${R}/header`, 'header1.xml']] : [],
  ].map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join('');
  const authored: Record<string, string> = {
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${COMMENTED.replace('<w:noProof/>', property)}${THETA}${IOTA}${section}</w:body></w:document>`,
    'word/comments.xml': `<w:comments ${NS}><w:comment w:id="1" w:author="Ada Lovelace" w:initials="AL" w:date="2026-02-01T10:00:00Z"><w:p w14:paraId="0D000001" w14:textId="0D000001"><w:r><w:t xml:space="preserve">Check </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>this</w:t></w:r></w:p></w:comment><w:comment w:id="2" w:author="Charles Babbage" w:initials="CB"><w:p w14:paraId="0D000002" w14:textId="0D000002"><w:r><w:t>Agreed</w:t></w:r></w:p></w:comment></w:comments>`,
    'word/commentsExtended.xml': `<w15:commentsEx ${NS}><w15:commentEx w15:paraId="0D000001" w15:done="1"/><w15:commentEx w15:paraId="0D000002" w15:paraIdParent="0D000001" w15:done="0"/></w15:commentsEx>`,
    'word/commentsIds.xml': '<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"><w16cid:commentId w16cid:paraId="0D000001" w16cid:durableId="3C000001"/><w16cid:commentId w16cid:paraId="0D000002" w16cid:durableId="3C000002"/></w16cid:commentsIds>',
    'word/_rels/document.xml.rels': `<Relationships xmlns="${RELATIONSHIPS}">${relationships}</Relationships>`,
  };
  if (headed) {
    authored['word/header1.xml'] = `<w:hdr ${NS}><w:p w14:paraId="1A000050"><w:r><w:t>Header plain</w:t></w:r></w:p></w:hdr>`;
  }
  return buildDocxFromParts(new Map(Object.entries(authored).map(([name, xml]) => [name, toBytes(xml)])));
}

function sourceDocx(): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${BODY}${SECTION}</w:body></w:document>`)],
  ])));
}

const SAVED = 'saved';
const SWEEP: Record<string, string[]> = {
  'bookmarks-fields': [
    'saved',
    'body paragraph # holding unprojected Fields/unsourcedField',
    'body paragraph # holding unprojected Markers/bookmarks',
    'body paragraph # holding unprojected Markers/bookmarks',
    'body paragraph # holding unprojected Markers/bookmarks',
  ],
  'comments': [
    'saved',
    'saved',
    'saved',
    'saved',
    'saved',
  ],
  'content-controls': [
    'body paragraph # holding unprojected Fields/sdt',
    'body paragraph # holding unprojected Fields/sdt',
    'body paragraph # holding unprojected Fields/sdt',
    'body paragraph # holding unprojected Fields/sdt',
    'body paragraph # holding unprojected Fields/sdt',
  ],
  'field-code-marks': [
    'body paragraph # holding unprojected Fields/spanningField',
    'body paragraph # holding unprojected Fields/spanningField',
    'body paragraph # holding unprojected Fields/spanningField',
    'an edit inside a table cell or content control',
    'body paragraph # holding unprojected Fields/spanningField',
  ],
  'hyperlinks': [
    'body paragraph # holding unprojected Fields/hyperlink',
    'body paragraph # holding unprojected Fields/hyperlink',
    'body paragraph # holding unprojected Fields/hyperlink',
    'body paragraph # holding unprojected Fields/hyperlink',
    'body paragraph # holding unprojected Fields/hyperlink',
  ],
  'images': [
    'body paragraph # holding unprojected Fields/image',
    'body paragraph # holding unprojected Fields/image',
    'body paragraph # holding unprojected Fields/image',
    'body paragraph # holding unprojected Fields/image',
    'body paragraph # holding unprojected Fields/image',
  ],
  'lists': [
    'saved',
    'saved',
    'saved',
    'saved',
    'saved',
  ],
  'math': [
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
  ],
  'notes': [
    'saved',
    'body paragraph # holding unprojected Fields/unsourcedNoteRef',
    'body paragraph # holding unprojected Fields/unsourcedNoteRef',
    'body paragraph # holding unprojected Fields/unsourcedNoteRef',
    'body paragraph # holding unprojected Fields/unsourcedNoteRef',
  ],
  'opaque-drawings': [
    'body paragraph # holding unprojected Fields/opaqueDrawing',
    'body paragraph # holding unprojected Fields/opaqueDrawing',
    'body paragraph # holding unprojected Fields/opaqueDrawing',
    'body paragraph # holding unprojected Fields/opaqueDrawing',
    'saved',
  ],
  'page-break-beside-field': [
    'body paragraph # holding unprojected Fields/pageBreak',
    'body paragraph # holding unprojected Fields/pageBreak',
    'body paragraph # holding unprojected Fields/pageBreak',
    'body paragraph # holding unprojected Fields/pageBreak',
    'body paragraph # holding unprojected Fields/pageBreak',
  ],
  'pagination-flags': [
    'saved',
    'saved',
    'saved',
    'saved',
    'saved',
  ],
  'rtl-cjk': [
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
    'a whole write of word/document.xml',
  ],
  'sections-headers': [
    'saved',
    'saved',
    'a section edit',
    'a section edit',
    'a section edit',
  ],
  'sections-next-column': [
    'saved',
    'saved',
    'a section edit',
    'a section edit',
    'a section edit',
  ],
  'shapes': [
    'body paragraph # holding unprojected Fields/shape',
    'body paragraph # holding unprojected Fields/shape',
    'body paragraph # holding unprojected Fields/shape',
    'body paragraph # holding unprojected Fields/shape',
    'body paragraph # holding unprojected Fields/shape',
  ],
  'tables': [
    'saved',
    'saved',
    'saved',
    'saved',
    'saved',
  ],
  'tracked-changes': [
    'body paragraph # holding unprojected Markers/ins',
    'body paragraph # holding unprojected Markers/ins',
    'body paragraph # holding unprojected Markers/ins',
    'body paragraph # holding unprojected Markers/ins',
    'body paragraph # holding unprojected Markers/ins',
  ],
  'tracked-moves': [
    'body paragraph # holding unprojected Markers/del',
    'body paragraph # holding unprojected Markers/del',
    'body paragraph # holding unprojected Markers/del',
    'body paragraph # holding unprojected Markers/del',
    'body paragraph # holding unprojected Markers/del',
  ],
};

type Raw = ReturnType<typeof createEditSession>;
type NativeSaver = Pick<Raw, 'save_docx_native_with_report'>;
interface NativeReport {
  changedParts: string[];
  keptUnchanged: Record<string, number>;
  keptParagraphs: DocxKeptParagraph[];
  structureDropped: DocxDroppedStructure[];
}
interface NativeSave { bytes: Uint8Array; report: NativeReport }
type Edit = (session: YrsSession, paraId: (text: string) => string) => void;

const at = (paraId: string, offset: number) => ({ paraId, offset });
const range = (paraId: string, start: number, end: number) => ({ story: 'body', start: at(paraId, start), end: at(paraId, end) });

const EDITS: Record<string, Edit> = {
  'typing': (session, id) => session.insertText({ story: 'body', ...at(id('Alpha'), 6) }, 'typed '),
  'a deletion': (session, id) => session.deleteRange(range(id('Gamma'), 0, 6)),
  'a replacement': (session, id) => session.replaceRange(range(id('Alpha'), 0, 5), 'Omega'),
  'bold formatting': (session, id) => session.toggleMark(range(id('Alpha'), 0, 5), { type: 'bold' }),
  'removing bold': (session, id) => session.toggleMark(range(id('Gamma'), 0, 5), { type: 'bold' }),
  'a paragraph split': (session, id) => session.splitParagraph({ story: 'body', ...at(id('Alpha'), 5) }),
  'a paragraph merge': (session, id) => session.mergeParagraphs('body', id('Gamma')),
  'typing beside a field': (session, id) => session.insertText({ story: 'body', ...at(id('Page'), 0) }, 'On '),
  'a suggested insertion': (session, id) => session.insertText({ story: 'body', ...at(id('Epsilon'), 8) }, 'typed ', REVIEWER),
  'a suggested deletion': (session, id) => session.deleteRange(range(id('Epsilon'), 0, 8), REVIEWER),
  'a suggested replacement': (session, id) => session.replaceRange(range(id('Gamma'), 0, 5), 'Omega', REVIEWER),
  'a suggested paragraph split': (session, id) => session.splitParagraph({ story: 'body', ...at(id('Alpha'), 5) }, REVIEWER),
  'a suggested paragraph merge': (session, id) => session.mergeParagraphs('body', id('Gamma'), REVIEWER),
  'typing beside source revisions': (session, id) => session.insertText({ story: 'body', ...at(id('Zeta'), 0) }, 'New '),
  'a suggestion beside source revisions': (session, id) => session.insertText({ story: 'body', ...at(id('Zeta'), 19) }, 'more ', REVIEWER),
  'accepting a source insertion': (session, id) => session.acceptChange(range(id('Zeta'), 5, 10)),
  'rejecting a source insertion': (session, id) => session.rejectChange(range(id('Zeta'), 5, 10)),
  'accepting a source deletion': (session, id) => session.acceptChange(range(id('Zeta'), 10, 17)),
  'rejecting a source deletion': (session, id) => session.rejectChange(range(id('Zeta'), 10, 17)),
  'accepting both source revisions': (session, id) => {
    const zeta = id('Zeta');
    session.acceptChange(range(zeta, 5, 10));
    session.acceptChange(range(zeta, 10, 17));
  },
  'accepting a suggestion': (session, id) => {
    session.insertText({ story: 'body', ...at(id('Epsilon'), 8) }, 'typed ', REVIEWER);
    session.acceptChange(range(id('Epsilon'), 8, 14));
  },
  'rejecting a suggestion': (session, id) => {
    session.deleteRange(range(id('Epsilon'), 0, 8), REVIEWER);
    session.rejectChange(range(id('Epsilon'), 0, 8));
  },
};

const SOURCE_REFUSALS: Record<string, string> = {
  'typing beside source revisions': 'ins',
  'a suggestion beside source revisions': 'ins',
  'accepting a source insertion': 'del',
  'rejecting a source insertion': 'del',
  'accepting a source deletion': 'ins',
  'rejecting a source deletion': 'ins',
};

function parts(bytes: Uint8Array): Map<string, string> {
  return new Map(Object.entries(unzipContainer(bytes)).map(([name, data]) => [name, Buffer.from(data).toString('hex')]));
}

function differences(native: Uint8Array, typescript: Uint8Array): string[] {
  return partDifferences(parts(native), parts(typescript));
}

/** Compares two packages' parts, each held as hex. */
function partDifferences(left: Map<string, string>, right: Map<string, string>): string[] {
  const names = [...new Set([...left.keys(), ...right.keys()])].sort();
  return names.flatMap((name) => {
    if (left.get(name) === right.get(name)) return [];
    const text = (hex: string | undefined) => hex === undefined ? '<missing>' : Buffer.from(hex, 'hex').toString('utf8');
    return [`${name}\n  native:     ${text(left.get(name))}\n  TypeScript: ${text(right.get(name))}`];
  });
}

const REFUSAL = 'the native session save does not write ';

function nativeSave(raw: NativeSaver): NativeSave | string {
  try {
    const { docx, report } = raw.save_docx_native_with_report();
    return { bytes: docx, report: JSON.parse(report) as NativeReport };
  } catch (error) {
    return String(error);
  }
}

function written(native: NativeSave | string): NativeSave {
  if (typeof native === 'string') throw new Error(native);
  return native;
}

function refusal(native: NativeSave | string): string | undefined {
  if (typeof native !== 'string') return undefined;
  if (!native.startsWith(REFUSAL)) throw new Error(`native save failed: ${native}`);
  return native.slice(REFUSAL.length).replace(/paragraph \d+/g, 'paragraph #');
}

function losses(native: NativeReport, typescript: DocxSavedDocument): string[] {
  return Object.entries({
    'native keptUnchanged': native.keptUnchanged,
    'native keptParagraphs': native.keptParagraphs,
    'native structureDropped': native.structureDropped,
    'TypeScript keptUnchanged': typescript.keptUnchanged ?? {},
    'TypeScript structureDropped': typescript.structureDropped ?? [],
  }).flatMap(([name, entries]) => Object.keys(entries).length ? [`${name} ${JSON.stringify(entries)}`] : []);
}

/** Saves both ways; a native save that succeeds rejects when either report names lost work. */
async function bothSaves(raw: NativeSaver, session: YrsSession, save: typeof saveYrsDocx = saveYrsDocx) {
  const native = nativeSave(raw);
  const typescript = await save(session, { updateModifiedDate: false });
  if (typeof native !== 'string') {
    const lost = losses(native.report, typescript);
    if (lost.length) throw new Error(`unexplained losses: ${lost.join('; ')}`);
  }
  return { native, typescript: typescript.bytes };
}

function open(bytes: Uint8Array): { raw: Raw; session: YrsSession } {
  const raw = createEditSession(CLIENT);
  const session = wrapSession(raw, CLIENT);
  session.seedFromDocx(bytes);
  return { raw, session };
}

function recover(source: Uint8Array, checkpoint: Uint8Array, tail: Uint8Array): { raw: Raw; session: YrsSession } {
  const raw = createEditSession(CLIENT + 1);
  const session = wrapSession(raw, CLIENT + 1);
  session.openDocx(source, false);
  session.loadState(checkpoint);
  session.applyUpdate(tail);
  return { raw, session };
}

const paragraphId = (session: YrsSession, text: string) =>
  session.paragraphs('body').find((paragraph) => paragraph.text.startsWith(text))!.paraId;
const documentXml = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
const typeInTheta = (session: YrsSession) =>
  session.insertText({ story: 'body', ...at(paragraphId(session, 'Theta'), 6) }, 'typed ');

/** The comments a session holds and where comment 1 sits, with the first paragraph's text it selects. */
function commentState(session: YrsSession) {
  const eta = session.paragraphs('body')[0]!.text;
  return {
    comments: session.listComments(),
    selections: session.resolveComment('1').map((anchor) => ({ ...anchor, text: eta.slice(anchor.start, anchor.end) })),
  };
}

/** A comment as its readers see it, naming its parent by that comment's text. */
interface Thread {
  text: string;
  author: string;
  date: string;
  done: boolean;
  parent: string | null;
  selected: string[];
}

const ROOT: Thread = {
  text: 'Check this', author: 'Ada Lovelace', date: '2026-02-01T10:00:00Z', done: true, parent: null, selected: ['selected words'],
};
const REPLY: Thread = {
  text: 'Agreed', author: 'Charles Babbage', date: '', done: false, parent: 'Check this', selected: [],
};
const ADDED: Thread = { text: 'Another', author: REVIEWER.name, date: REVIEWER.date, done: false, parent: null, selected: [] };
const IDENTITIES: Record<string, { paraId: string; durableId: string }> = {
  1: { paraId: '0D000001', durableId: '3C000001' },
  2: { paraId: '0D000002', durableId: '3C000002' },
};

const sorted = (threads: Thread[]) => threads.sort((left, right) => left.text < right.text ? -1 : 1);

function bodyText(body: unknown): string {
  if (typeof body === 'string') return body;
  if (Array.isArray(body)) return body.map(bodyText).join('');
  if (typeof body !== 'object' || body === null) return '';
  if ('text' in body && typeof body.text === 'string') return body.text;
  return 'content' in body ? bodyText(body.content) : '';
}

function selectedText(session: YrsSession, id: string): string[] {
  return session.resolveComment(id).map(({ story, start, end }) => {
    let offset = 0;
    let text = '';
    for (const segment of session.storySegments(story)) {
      const length = segment.kind === 'text' ? segment.text.length : 1;
      if (segment.kind === 'text') text += segment.text.slice(Math.max(0, start - offset), Math.max(0, end - offset));
      offset += length;
    }
    return text;
  });
}

function sessionThreads(session: YrsSession): Thread[] {
  const comments = session.listComments();
  return sorted(comments.map(({ id, author, date, done, parentId, body }) => ({
    text: bodyText(body), author, date, done,
    parent: parentId === null ? null : bodyText(comments.find((comment) => comment.id === parentId)?.body),
    selected: selectedText(session, id),
  })));
}

const partXml = (bytes: Uint8Array, name: string) => {
  const part = unzipContainer(bytes)[name];
  return part ? new TextDecoder().decode(part) : '';
};
const attribute = (tag: string, name: string) => new RegExp(` ${name}="([^"]*)"`).exec(tag)?.[1];
const plainText = (xml: string) => xml.replace(/<[^>]*>/g, '');
const commentElements = (bytes: Uint8Array) =>
  [...partXml(bytes, 'word/comments.xml').matchAll(/<w:comment [\s\S]*?<\/w:comment>/g)].map(([xml]) => ({
    xml, id: attribute(xml, 'w:id')!, paraId: [...xml.matchAll(/ w14:paraId="([^"]*)"/g)].at(-1)![1]!,
  }));

/** The comments the package's own XML holds, after checking that every marker and companion row has its comment. Only added ones have an extensible row. */
function savedThreads(bytes: Uint8Array): { threads: Thread[]; ids: string[] } {
  const comments = commentElements(bytes);
  const ids = comments.map(({ id }) => id);
  const paraIds = comments.map(({ paraId }) => paraId).sort();
  expect(new Set(ids).size).toBe(ids.length);
  expect(new Set(paraIds).size).toBe(paraIds.length);

  const rows = [...partXml(bytes, 'word/commentsExtended.xml').matchAll(/<w15:commentEx [^>]*>/g)].map(([row]) => row);
  expect(rows.map((row) => attribute(row, 'w15:paraId')!).sort()).toEqual(paraIds);
  const durable = new Map([...partXml(bytes, 'word/commentsIds.xml').matchAll(/<w16cid:commentId [^>]*>/g)]
    .map(([row]) => [attribute(row, 'w16cid:paraId')!, attribute(row, 'w16cid:durableId')!]));
  expect([...durable.keys()].sort()).toEqual(paraIds);
  expect(new Set(durable.values()).size).toBe(paraIds.length);
  for (const id of durable.values()) expect(id).toMatch(/^[0-9A-F]{8}$/i);
  const extensible = [...partXml(bytes, 'word/commentsExtensible.xml').matchAll(/<w16cex:commentExtensible [^>]*>/g)]
    .map(([row]) => attribute(row, 'w16cex:durableId'));
  expect(extensible).toEqual(comments.filter(({ id }) => !IDENTITIES[id]).map(({ paraId }) => durable.get(paraId)));
  for (const { id, paraId } of comments) {
    const source = IDENTITIES[id];
    if (source) expect({ paraId, durableId: durable.get(paraId) }).toEqual(source);
  }

  const markers = new Map<string, string[]>();
  const selected = new Map<string, string>();
  const open = new Set<string>();
  for (const [, text, marker, id] of documentXml(bytes).matchAll(
    /<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:comment(RangeStart|RangeEnd|Reference) w:id="(\d+)"\s*\/>/g
  )) {
    if (marker === undefined || id === undefined) {
      for (const comment of open) selected.set(comment, selected.get(comment)! + text);
      continue;
    }
    markers.set(id, [...markers.get(id) ?? [], marker]);
    if (marker === 'RangeStart') {
      open.add(id);
      selected.set(id, '');
    } else if (marker === 'RangeEnd') open.delete(id);
  }
  for (const [id, found] of markers) {
    expect(ids).toContain(id);
    expect([id, found]).toEqual([id, ['RangeStart', 'RangeEnd', 'Reference']]);
  }

  const threads = comments.map(({ xml, id, paraId }): Thread => {
    const opening = /^<w:comment [^>]*>/.exec(xml)![0];
    const row = rows.find((entry) => attribute(entry, 'w15:paraId') === paraId)!;
    const parent = attribute(row, 'w15:paraIdParent');
    return {
      text: plainText(xml),
      author: attribute(opening, 'w:author') ?? '<absent>',
      date: attribute(opening, 'w:date') ?? '',
      done: attribute(row, 'w15:done') === '1',
      parent: parent === undefined ? null : plainText(comments.find((comment) => comment.paraId === parent)!.xml),
      selected: selected.has(id) ? [selected.get(id)!] : [],
    };
  });
  return { threads: sorted(threads), ids };
}

function changedParts(source: Uint8Array, saved: Uint8Array): string[] {
  const before = parts(source);
  const after = parts(saved);
  return [...new Set([...before.keys(), ...after.keys()])].filter((name) => before.get(name) !== after.get(name)).sort();
}

const DOCUMENT = 'word/document.xml';
const THREAD_PARTS = ['word/comments.xml', 'word/commentsExtended.xml', 'word/commentsIds.xml'];
const ADDED_PARTS = [
  '[Content_Types].xml', 'word/_rels/document.xml.rels', 'word/commentsExtensible.xml', ...THREAD_PARTS,
];

interface CommentEdit {
  change: (session: YrsSession) => void;
  threads: Thread[];
  /** The Word IDs of the saved comments, when they are not the source's. */
  ids?: string[];
  /** The parts written beside the document. */
  writes?: string[];
  /** How the saved XML of comment 1 begins, given its source XML; all of it unless its body changed. */
  root?: (xml: string) => string;
}

const eta = (session: YrsSession, start: number, end: number) => range(paragraphId(session, 'Eta'), start, end);
const typeInEta = (offset: number, text = 'typed ') => (session: YrsSession) =>
  session.insertText({ story: 'body', ...at(paragraphId(session, 'Eta'), offset) }, text);
const selecting = (selected: string): Thread[] => [{ ...ROOT, selected: [selected] }, REPLY];
const addTo = (session: YrsSession, place: ReturnType<typeof range>, parentId?: string) => {
  const { commentId } = session.addComment([place], REVIEWER.name, REVIEWER.date, 'Another');
  if (parentId !== undefined) session.updateComment(commentId, { parentId });
};
const remove = (session: YrsSession, ...ids: string[]) =>
  session.applyRawOps('body', ids.map((id) => ({ op: 'removeComment' as const, id })));

const COMMENT_EDITS: Record<string, CommentEdit> = {
  'moving the comment to another paragraph': {
    change: (session) => session.setCommentRanges('1', [range(paragraphId(session, 'Iota'), 0, 4)]),
    threads: selecting('Iota'),
  },
  'narrowing the comment selection': {
    change: (session) => session.setCommentRanges('1', [eta(session, 11, 19)]),
    threads: selecting('selected'),
  },
  'reopening the thread': {
    change: (session) => session.updateComment('1', { done: false }),
    threads: [{ ...ROOT, done: false }, REPLY],
    writes: ['word/commentsExtended.xml'],
  },
  'resolving the unanchored reply': {
    change: (session) => session.updateComment('2', { done: true }),
    threads: [ROOT, { ...REPLY, done: true }],
    writes: ['word/commentsExtended.xml'],
  },
  'reopening the thread and replying to it': {
    change: (session) => {
      session.updateComment('1', { done: false });
      addTo(session, eta(session, 11, 25), '1');
    },
    threads: [{ ...ROOT, done: false }, REPLY, { ...ADDED, parent: 'Check this', selected: ['selected words'] }],
    ids: ['1', '2', '3'],
    writes: ADDED_PARTS,
  },
  'changing the comment author': {
    change: (session) => session.updateComment('1', { author: 'Grace Hopper' }),
    threads: [{ ...ROOT, author: 'Grace Hopper' }, REPLY],
    writes: ['word/comments.xml'],
    root: (xml) => xml.replace('w:author="Ada Lovelace"', 'w:author="Grace Hopper"'),
  },
  'clearing the comment author': {
    change: (session) => session.updateComment('1', { author: '' }),
    threads: [{ ...ROOT, author: '' }, REPLY],
    writes: ['word/comments.xml'],
    root: (xml) => xml.replace('w:author="Ada Lovelace"', 'w:author=""'),
  },
  'changing the comment date': {
    change: (session) => session.updateComment('1', { date: '2026-02-02T08:30:00Z' }),
    threads: [{ ...ROOT, date: '2026-02-02T08:30:00Z' }, REPLY],
    writes: ['word/comments.xml'],
    root: (xml) => xml.replace(ROOT.date, '2026-02-02T08:30:00Z'),
  },
  'changing the comment body': {
    change: (session) => session.updateComment('1', { body: 'Rewritten' }),
    threads: [{ ...ROOT, text: 'Rewritten' }, { ...REPLY, parent: 'Rewritten' }],
    writes: ['word/comments.xml'],
    root: (xml) => xml.slice(0, xml.indexOf('>') + 1),
  },
  'adding a comment': {
    change: (session) => addTo(session, range(paragraphId(session, 'Iota'), 0, 4)),
    threads: [ROOT, REPLY, { ...ADDED, selected: ['Iota'] }],
    ids: ['1', '2', '3'],
    writes: ADDED_PARTS,
  },
  'adding a comment that overlaps the thread': {
    change: (session) => addTo(session, eta(session, 4, 19)),
    threads: [ROOT, REPLY, { ...ADDED, selected: ['before selected'] }],
    ids: ['1', '2', '3'],
    writes: ADDED_PARTS,
  },
  'deleting the unanchored reply': {
    change: (session) => remove(session, '2'),
    threads: [ROOT],
    ids: ['1'],
    writes: THREAD_PARTS,
  },
  'deleting the whole thread': {
    change: (session) => remove(session, '1', '2'),
    threads: [],
    ids: [],
    writes: THREAD_PARTS,
  },
  'typing before the selection': { change: typeInEta(4), threads: selecting('selected words') },
  'typing at the start of the selection': { change: typeInEta(11), threads: selecting('selected words') },
  'typing inside the selection': { change: typeInEta(15), threads: selecting('seletyped cted words') },
  'typing astral text inside the selection': { change: typeInEta(15, '\u{1F642}'), threads: selecting('sele\u{1F642}cted words') },
  'typing at the end of the selection': { change: typeInEta(25), threads: selecting('selected words') },
  'deleting part of the selection': {
    change: (session) => session.deleteRange(eta(session, 15, 20)),
    threads: selecting('selewords'),
  },
  'deleting across the start of the selection': {
    change: (session) => session.deleteRange(eta(session, 4, 15)),
    threads: selecting('cted words'),
  },
  'splitting the paragraph inside the selection': {
    change: (session) => session.splitParagraph({ story: 'body', ...at(paragraphId(session, 'Eta'), 19) }),
    threads: selecting('selected words'),
  },
};

/** The text of the document's runs whose own properties hold `property`. */
const textWith = (bytes: Uint8Array, property: string) =>
  [...documentXml(bytes).matchAll(/<w:r(?: [^>]*)?>(?:<w:rPr>([\s\S]*?)<\/w:rPr>)?([\s\S]*?)<\/w:r>/g)]
    .map(([, properties = '', content = '']) => properties.includes(property) ? plainText(content) : '').join('');

/** Applies `edit` to a thread over a run with `property` and checks what `save` writes, live, recovered and reopened. */
async function expectSavedEdit(
  { change, threads, ids = ['1', '2'], writes = [], root = (xml: string) => xml }: CommentEdit,
  property: string,
  save: (replica: { raw: Raw; session: YrsSession }) => Promise<NativeSave>,
): Promise<void> {
  const source = commentedDocx({ property });
  const live = open(source);
  const replicas: YrsSession[] = [live.session];
  const expected = sorted([...threads]);
  try {
    expect(sessionThreads(live.session)).toEqual(sorted([ROOT, REPLY]));
    const checkpoint = live.session.encodeState();
    const vector = live.session.encodeStateVector();
    typeInTheta(live.session);
    change(live.session);
    const tail = live.session.encodeStateAsUpdate(vector);
    expect(sessionThreads(live.session)).toEqual(expected);
    const texts = live.session.paragraphs('body').map(({ text }) => text);
    expect(texts).toContain('Theta typed plain');

    const { bytes, report } = await save(live);
    const saved = savedThreads(bytes);
    expect(saved.threads).toEqual(expected);
    expect([...saved.ids].sort()).toEqual(ids);
    const changed = [DOCUMENT, ...writes].sort();
    expect(changedParts(source, bytes)).toEqual(changed);
    expect({ ...report, changedParts: [...report.changedParts].sort() })
      .toEqual({ changedParts: changed, keptUnchanged: {}, keptParagraphs: [], structureDropped: [] });
    const elements = new Map(commentElements(bytes).map(({ id, xml }) => [id, xml]));
    for (const { id, xml } of commentElements(source)) {
      if (!ids.includes(id)) continue;
      const kept = id === '1' ? root(xml) : xml;
      expect(elements.get(id)!.slice(0, kept.length)).toBe(kept);
    }

    const reopened = open(bytes);
    replicas.push(reopened.session);
    expect(sessionThreads(reopened.session)).toEqual(expected);
    expect(reopened.session.paragraphs('body').map(({ text }) => text)).toEqual(texts);
    expect(reopened.raw.save_docx_native()).toEqual(bytes);

    const recovered = recover(source, checkpoint, tail);
    replicas.push(recovered.session);
    expect(sessionThreads(recovered.session)).toEqual(expected);
    expect(differences((await save(recovered)).bytes, bytes)).toEqual([]);
  } finally {
    for (const replica of replicas) replica.destroy();
  }
}

const plainRun = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const plainParagraph = (paraId: string, text: string) => `<w:p w14:paraId="${paraId}">${plainRun(text)}</w:p>`;
const pageField = (paraId: string) =>
  `<w:p w14:paraId="${paraId}">${plainRun('Page ')}<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`;
const reference = (kind: 'footnote' | 'endnote', id: number) =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`;
const SOURCE_REVISION = '<w:ins w:id="40" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>';

function notesXml(kind: 'footnote' | 'endnote', notes: Array<[id: number, paraId: string, text: string]>): string {
  const separator = (id: number, type: string) =>
    `<w:${kind} w:type="${type}" w:id="${id}"><w:p><w:r><w:${type}/></w:r></w:p></w:${kind}>`;
  return `<w:${kind}s ${NS}>${separator(-1, 'separator')}${separator(0, 'continuationSeparator')}${notes.map(([id, paraId, text]) =>
    `<w:${kind} w:id="${id}"><w:p w14:paraId="${paraId}"><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>${plainRun(` ${text}`)}</w:p></w:${kind}>`
  ).join('')}</w:${kind}s>`;
}

const HEADER_PART = 'word/header1.xml';
const FIRST_HEADER_PART = 'word/header2.xml';
const FOOTER_PART = 'word/footer1.xml';
const FOOTNOTES_PART = 'word/footnotes.xml';
const ENDNOTES_PART = 'word/endnotes.xml';
const FOOTER = 'hf:rId7';

/** Two sections that share a header and a footer, with a first page header and two notes of each kind. */
function storiesDocx(): Uint8Array {
  const section = (first = '') => SECTION.replace(
    '<w:sectPr>',
    `<w:sectPr><w:headerReference w:type="default" r:id="rId5"/>${first}<w:footerReference w:type="default" r:id="rId7"/>`
  );
  const titled = section('<w:headerReference w:type="first" r:id="rId6"/>').replace('</w:sectPr>', '<w:titlePg/></w:sectPr>');
  const relationships = [
    ['rId1', 'styles'], ['rId5', 'header', 'header1'], ['rId6', 'header', 'header2'], ['rId7', 'footer', 'footer1'],
    ['rId8', 'footnotes'], ['rId9', 'endnotes'],
  ].map(([id, type, name = type]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${name}.xml"/>`).join('');
  const authored: Record<string, string> = {
    [DOCUMENT]: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${[
      plainParagraph('1A000060', 'Body plain words'),
      `<w:p w14:paraId="1A000061">${plainRun('Noted')}${reference('footnote', 2)}${reference('endnote', 2)}</w:p>`,
      `<w:p w14:paraId="1A000062"><w:pPr>${titled}</w:pPr>${plainRun('Section end')}</w:p>`,
      `<w:p w14:paraId="1A000063">${plainRun('Noted again')}${reference('footnote', 3)}${reference('endnote', 3)}</w:p>`,
    ].join('')}${section()}</w:body></w:document>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="${RELATIONSHIPS}">${relationships}</Relationships>`,
    [HEADER_PART]: `<w:hdr ${NS}>${plainParagraph('1A000070', 'Header plain words')}${pageField('1A000071')}</w:hdr>`,
    [FIRST_HEADER_PART]: `<w:hdr ${NS}>${plainParagraph('1A000072', 'First header plain')}<w:p w14:paraId="1A000073">${plainRun('Shape ')}${SOURCE_REVISION}${ALTERNATE}</w:p></w:hdr>`,
    [FOOTER_PART]: `<w:ftr ${NS}>${plainParagraph('1A000074', 'Footer plain words')}${pageField('1A000075')}</w:ftr>`,
    [FOOTNOTES_PART]: notesXml('footnote', [[2, '1A000080', 'Footnote plain words'], [3, '1A000081', 'Footnote sibling']]),
    [ENDNOTES_PART]: notesXml('endnote', [[2, '1A000082', 'Endnote plain words'], [3, '1A000083', 'Endnote sibling']]),
  };
  return buildDocxFromParts(new Map(Object.entries(authored).map(([name, xml]) => [name, toBytes(xml)])));
}

/** The range `text` covers in `story`, whose paragraph holds no embeds. */
function locate(session: YrsSession, story: string, text: string) {
  const { paraId, text: held } = session.paragraphs(story).find((paragraph) => paragraph.text.includes(text))!;
  const start = held.indexOf(text);
  return { story, start: at(paraId, start), end: at(paraId, start + text.length) };
}
const typeBefore = (session: YrsSession, story: string, text: string, typed: string, author?: typeof REVIEWER) => {
  const { start } = locate(session, story, text);
  session.insertText({ story, ...start }, typed, author);
};

/** Each story's paragraph texts. */
const storyTexts = (session: YrsSession) => Object.fromEntries(
  session.storyIds().sort().map((story) => [story, session.paragraphs(story).map(({ text }) => text)])
);

/** The run a save writes for the changed text of a story edit, with `xml:space` only where the text needs it. */
const savedRun = (text: string) => text === text.trim() ? `<w:r><w:t>${text}</w:t></w:r>` : plainRun(text);

interface StoryEdit {
  change: (session: YrsSession) => void;
  /** The run text each written part holds in place of its source's; every other byte stays. */
  writes: Record<string, [from: string, to: string]>;
}

const typedIn = (story: string, part: string, from: string): StoryEdit => ({
  change: (session) => typeBefore(session, story, 'plain', 'typed '),
  writes: { [part]: [from, from.replace('plain', 'typed plain')] },
});
const HEADER_EDIT = typedIn(HEADER, HEADER_PART, 'Header plain words');
const FOOTER_EDIT = typedIn(FOOTER, FOOTER_PART, 'Footer plain words');
const FOOTNOTE_EDIT = typedIn('fn:2', FOOTNOTES_PART, ' Footnote plain words');
const ENDNOTE_EDIT = typedIn('en:2', ENDNOTES_PART, ' Endnote plain words');
const EVERY_ROOT = [typedIn('body', DOCUMENT, 'Body plain words'), HEADER_EDIT, FOOTER_EDIT, FOOTNOTE_EDIT, ENDNOTE_EDIT];

const STORY_EDITS: Record<string, StoryEdit> = {
  'typing in a header two sections share': HEADER_EDIT,
  'typing in a first page header beside a shape and a revision': typedIn('hf:rId6', FIRST_HEADER_PART, 'First header plain'),
  'typing in a footer two sections share': FOOTER_EDIT,
  'typing in a footnote': FOOTNOTE_EDIT,
  'typing in an endnote': ENDNOTE_EDIT,
  'deleting text from a footnote': {
    change: (session) => session.deleteRange(locate(session, 'fn:2', ' plain')),
    writes: { [FOOTNOTES_PART]: [' Footnote plain words', ' Footnote words'] },
  },
  'typing in the body, a header, a footer and both kinds of note': {
    change: (session) => EVERY_ROOT.forEach(({ change }) => change(session)),
    writes: Object.fromEntries(EVERY_ROOT.flatMap(({ writes }) => Object.entries(writes))),
  },
};

const SUGGESTED: Array<[story: string, part: string, paraId: string]> = [
  ['body', DOCUMENT, '1A000060'], [HEADER, HEADER_PART, '1A000070'], ['fn:2', FOOTNOTES_PART, '1A000080'],
];

interface SavedRevision { part: string; kind: string; id: number; author: string; date: string; text: string }

/** The tracked insertions and deletions every part's own XML holds, after checking that each has its own Word ID. */
function savedRevisions(bytes: Uint8Array): SavedRevision[] {
  const revisions = Object.keys(unzipContainer(bytes)).filter((name) => name.endsWith('.xml')).sort().flatMap((part) =>
    [...partXml(bytes, part).matchAll(/<w:(ins|del) [^>]*>[\s\S]*?<\/w:\1>/g)].map(([xml, kind]) => ({
      part, kind: kind!, id: Number(attribute(xml, 'w:id')), author: attribute(xml, 'w:author')!,
      date: attribute(xml, 'w:date')!, text: plainText(xml),
    })));
  const ids = revisions.map(({ id }) => id);
  expect(new Set(ids).size).toBe(ids.length);
  for (const id of ids) {
    expect(Number.isInteger(id) && id > 0 && id < 2 ** 31).toBe(true);
  }
  return revisions;
}

/**
 * How the first `notes` trial's saves differ beyond two known browser flaws, each checked exactly:
 * it reuses the source's note ID 2 for a revision, where the native save reserves 2 and 3, and it
 * drops the style of the endnote reference beside the suggested deletion.
 */
function differencesBesidesBrowserNoteIdAndStyleFlaws(
  source: Uint8Array, native: Uint8Array, typescript: Uint8Array
): string[] {
  const numbered = (bytes: Uint8Array) => savedRevisions(bytes).map(({ part, kind, id }) => [part, kind, id]);
  expect(numbered(native)).toEqual([[DOCUMENT, 'del', 4], [ENDNOTES_PART, 'ins', 5]]);
  expect(numbered(typescript)).toEqual([[DOCUMENT, 'del', 1], [ENDNOTES_PART, 'ins', 2]]);

  const bare = '<w:r><w:endnoteReference w:id="2"/></w:r>';
  const styled = bare.replace('<w:r>', '<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr>');
  const runs = (bytes: Uint8Array) => [styled, bare].map((run) => documentXml(bytes).split(run).length - 1);
  expect(runs(source)).toEqual([1, 0]);
  expect(runs(native)).toEqual([1, 0]);
  // A browser save that keeps the style needs no restoring.
  const lost = runs(typescript)[0] === 0;
  expect(runs(typescript)).toEqual(lost ? [0, 1] : [1, 0]);

  const left = parts(native);
  const right = parts(typescript);
  const hex = (xml: string) => Buffer.from(xml).toString('hex');
  left.set(DOCUMENT, hex(documentXml(native).replace('<w:del w:id="4" ', '<w:del w:id="1" ')));
  left.set(ENDNOTES_PART, hex(partXml(native, ENDNOTES_PART).replace('<w:ins w:id="5" ', '<w:ins w:id="2" ')));
  if (lost) right.set(DOCUMENT, hex(documentXml(typescript).replace(bare, styled)));
  return partDifferences(left, right);
}

/** `xml` before and after the content of paragraph `paraId`. */
function outside(xml: string, paraId: string): string[] {
  const pieces = xml.split(`<w:p w14:paraId="${paraId}">`);
  expect(pieces).toHaveLength(2);
  return [pieces[0]!, pieces[1]!.slice(pieces[1]!.indexOf('</w:p>'))];
}

/** Saves both ways, checks that they agree on every part and that the report names `changed` and no loss. */
async function expectSameSave({ raw, session }: { raw: Raw; session: YrsSession }, changed: string[]): Promise<Uint8Array> {
  const { native, typescript } = await bothSaves(raw, session);
  const { bytes, report } = written(native);
  expect(differences(bytes, typescript)).toEqual([]);
  expect({ ...report, changedParts: [...report.changedParts].sort() })
    .toEqual({ changedParts: [...changed].sort(), keptUnchanged: {}, keptParagraphs: [], structureDropped: [] });
  return bytes;
}

type Replica = ReturnType<typeof open>;

/**
 * Applies `change` and checks that both saves agree, change only `parts` and report no loss, live
 * and recovered, and that the saved bytes reopen with every story's text.
 */
async function expectSavedAcrossRestart(
  source: Uint8Array,
  change: (session: YrsSession) => void,
  parts: string[],
  check: (bytes: Uint8Array, replicas: { reopened: Replica; recovered: Replica }) => void | Promise<void>,
): Promise<void> {
  const live = open(source);
  const replicas: YrsSession[] = [live.session];
  try {
    const checkpoint = live.session.encodeState();
    const vector = live.session.encodeStateVector();
    change(live.session);
    const tail = live.session.encodeStateAsUpdate(vector);
    const texts = storyTexts(live.session);
    const bytes = await expectSameSave(live, parts);
    expect(changedParts(source, bytes)).toEqual([...parts].sort());

    const reopened = open(bytes);
    replicas.push(reopened.session);
    expect(storyTexts(reopened.session)).toEqual(texts);
    expect(reopened.raw.save_docx_native()).toEqual(bytes);

    const recovered = recover(source, checkpoint, tail);
    replicas.push(recovered.session);
    expect(storyTexts(recovered.session)).toEqual(texts);
    expect(differences(await expectSameSave(recovered, parts), bytes)).toEqual([]);
    await check(bytes, { reopened, recovered });
  } finally {
    for (const replica of replicas) replica.destroy();
  }
}

/** Applies `change` and checks that the native save refuses it with `expected`, live and recovered, and leaves the session as it was. */
function expectRefusedAcrossRestart(source: Uint8Array, change: (session: YrsSession) => void, expected: string): void {
  const live = open(source);
  const replicas: YrsSession[] = [live.session];
  try {
    const checkpoint = live.session.encodeState();
    const vector = live.session.encodeStateVector();
    change(live.session);
    const recovered = recover(source, checkpoint, live.session.encodeStateAsUpdate(vector));
    replicas.push(recovered.session);
    for (const { raw, session } of [live, recovered]) {
      const state = session.encodeState();
      expect(refusal(nativeSave(raw))).toBe(expected);
      expect(session.encodeState()).toEqual(state);
    }
  } finally {
    for (const replica of replicas) replica.destroy();
  }
}

const textParagraph = (paraId: string, text: string, properties = '') =>
  `<w:p w14:paraId="${paraId}" w14:textId="77777777">${properties}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const tableCell = (content: string, properties = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`;
const table = (columns: number, rows: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`;
const control = (paragraph: string, properties = '') =>
  `<w:sdt><w:sdtPr><w:id w:val="20"/>${properties}</w:sdtPr><w:sdtContent>${paragraph}</w:sdtContent></w:sdt>`;

const TITLE = '1B000001';
const SPANNED = '1B000002';
const FIRST_LINE = '1B000004';
const SECOND_LINE = '1B000005';
const EMPTY = '1B000006';
const INNER = '1B000007';
const CONTROLLED = '1B000020';
const HEADER_CELL = '1B000030';

/** A table with spans, a vertical merge and a nested table beside a content control, and a table in the header. */
function nestedDocx({ controlProperties = '' } = {}): Uint8Array {
  const inner = table(1, [tableCell(textParagraph(INNER, 'Inner cell'))]);
  const body = [
    textParagraph('1B000040', 'Body words'),
    table(3, [
      tableCell(textParagraph(TITLE, 'Title cell')) + tableCell(textParagraph(SPANNED, 'Spanned cell'), '<w:gridSpan w:val="2"/>'),
      tableCell(textParagraph('1B000003', 'Merged cell'), '<w:vMerge w:val="restart"/>')
        + tableCell(textParagraph(FIRST_LINE, 'First line') + textParagraph(SECOND_LINE, 'Second line'))
        + tableCell(textParagraph('1B000010', '&#x4B;ept')),
      tableCell('<w:p w14:paraId="1B000011"/>', '<w:vMerge/>')
        + tableCell(`<w:p w14:paraId="${EMPTY}"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>`)
        + tableCell(textParagraph('1B000012', '&#x4B;ept too')),
      tableCell(inner + textParagraph('1B000008', 'Outer line'))
        + tableCell('<w:p w14:paraId="1B000013"/>') + tableCell('<w:p w14:paraId="1B000014"/>'),
    ]),
    control(textParagraph(CONTROLLED, 'Controlled words'), controlProperties),
    textParagraph('1B000041', '&#x4C;ast'),
  ].join('');
  const section = SECTION.replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="rId5"/>');
  return buildDocxFromParts(new Map(Object.entries({
    [DOCUMENT]: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}${section}</w:body></w:document>`,
    [DOCUMENT_LINKS]: `<Relationships xmlns="${RELATIONSHIPS}"><Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/><Relationship Id="rId5" Type="${R}/header" Target="header1.xml"/></Relationships>`,
    [HEADER_PART]: `<w:hdr ${NS}>${table(1, [tableCell(textParagraph(HEADER_CELL, 'Header cell'))])}${textParagraph('1B000031', '&#x48;eader')}</w:hdr>`,
  }).map(([name, xml]) => [name, toBytes(xml)])));
}

/** The story that holds paragraph `paraId`. */
const storyOf = (session: YrsSession, paraId: string) =>
  session.storyIds().find((story) => session.paragraphs(story).some((paragraph) => paragraph.paraId === paraId))!;
const typeInNested = (paraId: string, before: string, author?: typeof REVIEWER) => (session: YrsSession) =>
  typeBefore(session, storyOf(session, paraId), before, 'typed ', author);

interface NestedEdit {
  change: (session: YrsSession) => void;
  /** The first and last source paragraph each written part changes; every byte around them stays. */
  between: Record<string, [first: string, last: string]>;
  /** The text a part holds in place of its source's when nothing else changed. */
  exact?: Record<string, [from: string, to: string]>;
  /** Text the saved document's runs hold in bold. */
  bold?: string;
}

const typedInNested = (paraId: string, from: string, before: string, part = DOCUMENT): NestedEdit => ({
  change: typeInNested(paraId, before),
  between: { [part]: [paraId, paraId] },
  exact: { [part]: [`>${from}<`, `>${from.replace(before, `typed ${before}`)}<`] },
});

const NESTED_EDITS: Record<string, NestedEdit> = {
  'typing in a table cell': typedInNested(TITLE, 'Title cell', 'cell'),
  'typing in a cell that spans columns': typedInNested(SPANNED, 'Spanned cell', 'cell'),
  'typing in a cell that starts a vertical merge': typedInNested('1B000003', 'Merged cell', 'cell'),
  'typing in a table inside a cell': typedInNested(INNER, 'Inner cell', 'cell'),
  'typing in a content control': typedInNested(CONTROLLED, 'Controlled words', 'words'),
  'typing in a table cell of a header': typedInNested(HEADER_CELL, 'Header cell', 'cell', HEADER_PART),
  'typing in an empty cell with a bold mark': {
    change: (session) => session.insertText({ story: storyOf(session, EMPTY), ...at(EMPTY, 0) }, 'Filled'),
    between: { [DOCUMENT]: [EMPTY, EMPTY] },
    bold: 'Filled',
  },
  'bold formatting in a cell': {
    change: (session) => session.toggleMark(locate(session, storyOf(session, TITLE), 'cell'), { type: 'bold' }),
    between: { [DOCUMENT]: [TITLE, TITLE] },
    bold: 'cell',
  },
  'splitting a cell paragraph': {
    change: (session) => session.splitParagraph({ story: storyOf(session, FIRST_LINE), ...at(FIRST_LINE, 5) }),
    between: { [DOCUMENT]: [FIRST_LINE, SECOND_LINE] },
  },
  'deleting across the paragraphs of a cell': {
    change: (session) => session.deleteRange({
      story: storyOf(session, FIRST_LINE), start: at(FIRST_LINE, 5), end: at(SECOND_LINE, 6),
    }),
    between: { [DOCUMENT]: [FIRST_LINE, SECOND_LINE] },
  },
  'edits in the body, a cell, a table inside a cell and a header cell': {
    change: (session) => {
      typeBefore(session, 'body', 'words', 'typed ');
      typeInNested(TITLE, 'cell')(session);
      session.splitParagraph({ story: storyOf(session, FIRST_LINE), ...at(FIRST_LINE, 5) });
      typeInNested(INNER, 'cell')(session);
      typeInNested(HEADER_CELL, 'cell')(session);
    },
    between: { [DOCUMENT]: ['1B000040', INNER], [HEADER_PART]: [HEADER_CELL, HEADER_CELL] },
  },
};

/** Checks that `saved` keeps every byte of `source` before paragraph `first` and after paragraph `last`. */
function expectKeptAround(source: string, saved: string, [first, last]: [string, string]): void {
  const start = (paraId: string) => {
    const tag = `<w:p w14:paraId="${paraId}"`;
    expect(source.split(tag)).toHaveLength(2);
    return source.indexOf(tag);
  };
  const end = source.indexOf('</w:p>', start(last)) + '</w:p>'.length;
  expect(saved.slice(0, start(first))).toBe(source.slice(0, start(first)));
  expect(saved.slice(saved.length - (source.length - end))).toBe(source.slice(end));
}

const DOCUMENT_LINKS = 'word/_rels/document.xml.rels';
const TYPES_PART = '[Content_Types].xml';
const NUMBERING_PART = 'word/numbering.xml';
const STYLES_PART = 'word/styles.xml';
const LISTED_CELL = '1C000010';
const SOURCE_NUMBERING = [
  `<w:numbering ${NS}>`,
  '\n  <w:abstractNum w:abstractNumId="4" w15:restartNumberingAfterBreak="0"><w:nsid w:val="00AB00CD"/><w:multiLevelType w:val="hybridMultilevel"/>',
  '<w:lvl w:ilvl="0" w:tplc="04090001"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="(%1)"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><!-- between -->',
  '<w:num w:numId="1"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num>',
  '<w:num w:numId="6"><w:abstractNumId w:val="4"/></w:num><w:numIdMacAtCleanup w:val="1"/>\n</w:numbering>',
].join('');

/** Paragraphs off any list and one on list 1, the marker a created bullet list carries, with a table and a header. */
function listsDocx({ numbered = true, linked = numbered } = {}): Uint8Array {
  const body = [
    table(1, [tableCell(textParagraph(LISTED_CELL, 'Cell words'))]),
    ...['Lead', 'Alpha', 'Gap', 'Beta', 'Tail'].map((text, index) => textParagraph(`1C00000${index + 1}`, text)),
    textParagraph('1C000006', 'Source item', '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'),
  ].join('');
  const section = SECTION.replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="rId5"/>');
  const links = [['rId1', 'styles', 'styles.xml'], ['rId5', 'header', 'header1.xml'], ...linked ? [['rId6', 'numbering', 'numbering.xml']] : []]
    .map(([id, type, target]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`).join('');
  const authored: Record<string, string> = {
    [DOCUMENT]: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}${section}</w:body></w:document>`,
    [DOCUMENT_LINKS]: `<Relationships xmlns="${RELATIONSHIPS}">${links}</Relationships>`,
    [HEADER_PART]: `<w:hdr ${NS}>${textParagraph('1C000020', 'Header words')}</w:hdr>`,
  };
  if (numbered) authored[NUMBERING_PART] = SOURCE_NUMBERING;
  return buildDocxFromParts(new Map(Object.entries(authored).map(([name, xml]) => [name, toBytes(xml)])));
}

type ListKind = 'bullet' | 'numbered';

/** Puts the paragraph `text` on a list of `kind` as the toolbar does. */
function putOnList(session: YrsSession, story: string, text: string, kind: ListKind): void {
  const { paraId } = session.paragraphs(story).find((paragraph) => paragraph.text === text)!;
  const place = { story, start: at(paraId, 0), end: at(paraId, 0) };
  session.setParagraphAttrs(place, session.ensureListDefinition(story, paraId, kind));
}

/** The list the paragraph `text` of `part` is on, as the package's own XML defines it. */
function savedList(bytes: Uint8Array, part: string, text: string) {
  const paragraph = [...partXml(bytes, part).matchAll(/<w:p [\s\S]*?<\/w:p>/g)].map(([xml]) => xml).filter((xml) => plainText(xml) === text);
  expect(paragraph).toHaveLength(1);
  const value = (xml: string, element: string) => new RegExp(`<w:${element} w:val="([^"]*)"\\s*/>`).exec(xml)?.[1];
  const numId = Number(value(paragraph[0]!, 'numId'));
  const numbering = partXml(bytes, NUMBERING_PART);
  const nums = [...numbering.matchAll(/<w:num [\s\S]*?<\/w:num>/g)].filter(([xml]) => attribute(xml, 'w:numId') === String(numId));
  expect(nums).toHaveLength(1);
  const abstractNumId = Number(value(nums[0]![0], 'abstractNumId'));
  const abstracts = [...numbering.matchAll(/<w:abstractNum [\s\S]*?<\/w:abstractNum>/g)]
    .filter(([xml]) => attribute(xml, 'w:abstractNumId') === String(abstractNumId));
  expect(abstracts).toHaveLength(1);
  return { numId, abstractNumId, level: Number(value(paragraph[0]!, 'ilvl')), format: value(abstracts[0]![0], 'numFmt') };
}

/** The numbering part of `bytes` without the lists the editor created. */
const withoutCreatedLists = (bytes: Uint8Array, numIds: number[]) => numIds.reduce(
  (xml, numId) => xml.replace(new RegExp(`<w:num w:numId="${numId}"><w:abstractNumId w:val="\\d+"/></w:num>`), ''),
  partXml(bytes, NUMBERING_PART).replace(
    /<w:abstractNum w:abstractNumId="\d+"><w:multiLevelType w:val="hybridMultilevel"\/><w:name w:val="betteroffice-list:[^"]*"\/>[\s\S]*?<\/w:abstractNum>/g, ''
  )
);

beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, path)));
  await preloadProjectionWasm();
  await preloadEditWasm(wasm('../wasm/generated/edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('../wasm/generated/opc/ooxml_opc_bg.wasm'));
}, 30_000);

describe('native session save', () => {
  it('returns the source bytes for an unedited session', () => {
    const source = sourceDocx();
    const { raw, session } = open(source);
    try {
      expect(raw.save_docx_native()).toEqual(source);
      expect(nativeSave(raw)).toEqual({
        bytes: source, report: { changedParts: [], keptUnchanged: {}, keptParagraphs: [], structureDropped: [] },
      });
    } finally {
      session.destroy();
    }
  });

  for (const [name, apply] of Object.entries(EDITS)) {
    const sourceMark = SOURCE_REFUSALS[name];
    it(sourceMark ? `refuses to write after ${name}` : `writes the same parts as saveYrsDocx after ${name}`, async () => {
      const source = sourceDocx();
      const { raw, session } = open(source);
      try {
        apply(session, (text) => paragraphId(session, text));
        if (sourceMark) {
          expect(refusal(nativeSave(raw))).toBe(`body paragraph # holding unprojected Markers/${sourceMark}`);
          return;
        }
        const { native, typescript } = await bothSaves(raw, session);
        const { bytes } = written(native);
        expect(differences(bytes, typescript)).toEqual([]);
        expect(raw.save_docx_native()).toEqual(bytes);
        expect(documentXml(bytes)).toContain(BODY.slice(BODY.indexOf('<w:p w14:paraId="1A000004"')));
      } finally {
        session.destroy();
      }
    });
  }

  it('refuses to write a paragraph holding a shape', () => {
    const { raw, session } = open(sourceDocx());
    try {
      session.insertText({ story: 'body', ...at(paragraphId(session, 'Beta'), 4) }, ' still');
      expect(refusal(nativeSave(raw))).toBe('body paragraph # holding unprojected Fields/shape');
    } finally {
      session.destroy();
    }
  });

  it('refuses a typed tab that saveYrsDocx writes', async () => {
    const { raw, session } = open(sourceDocx());
    try {
      session.insertText({ story: 'body', ...at(paragraphId(session, 'Epsilon'), 0) }, 'A\tB');
      const { native, typescript } = await bothSaves(raw, session);
      expect(refusal(native)).toBe('body paragraph # holding unprojected Fields/unsourcedTab');
      expect(documentXml(typescript)).toContain('<w:tab/>');
    } finally {
      session.destroy();
    }
  });

  it('keeps a source comment through an edit elsewhere, live and recovered', async () => {
    const source = commentedDocx();
    const { raw, session } = open(source);
    const replicas: YrsSession[] = [session];
    try {
      const opened = commentState(session);
      expect(opened).toMatchObject({
        comments: [
          { id: '1', author: 'Ada Lovelace', date: '2026-02-01T10:00:00Z', done: true, parentId: null },
          { id: '2', author: 'Charles Babbage', date: '', done: false, parentId: '1' },
        ],
        selections: [{ story: 'body', text: 'selected words' }],
      });
      const checkpoint = session.encodeState();
      const vector = session.encodeStateVector();
      typeInTheta(session);
      const { native, typescript } = await bothSaves(raw, session);
      const { bytes, report } = written(native);
      expect(differences(bytes, typescript)).toEqual([]);
      expect(report.changedParts).toEqual(['word/document.xml']);
      const [before, after] = documentXml(source).split(THETA) as [string, string];
      const saved = documentXml(bytes);
      expect(saved.startsWith(before)).toBe(true);
      expect(saved.endsWith(after)).toBe(true);
      const theta = saved.slice(before.length, saved.length - after.length);
      expect(theta.match(/<w:p[ >]/g)).toHaveLength(1);
      expect(theta.replace(/<[^>]*>/g, '')).toBe('Theta typed plain');

      const reopened = open(bytes).session;
      replicas.push(reopened);
      expect(commentState(reopened)).toEqual(opened);
      expect(reopened.paragraphs('body').map(({ text }) => text))
        .toEqual(['Eta before selected words after', 'Theta typed plain', 'Iota untouched']);

      const recovered = recover(source, checkpoint, session.encodeStateAsUpdate(vector));
      replicas.push(recovered.session);
      expect(recovered.session.paragraphs('body')).toEqual(session.paragraphs('body'));
      expect(commentState(recovered.session)).toEqual(opened);
      const replayed = await bothSaves(recovered.raw, recovered.session);
      expect(differences(written(replayed.native).bytes, bytes)).toEqual([]);
      expect(differences(replayed.typescript, bytes)).toEqual([]);
    } finally {
      for (const replica of replicas) replica.destroy();
    }
  });

  for (const [name, edit] of Object.entries(COMMENT_EDITS)) {
    it(`saves ${name}, live, recovered and reopened`, () =>
      expectSavedEdit(edit, '<w:b/>', async ({ raw, session }) => {
        const { native, typescript } = await bothSaves(raw, session);
        expect(differences(written(native).bytes, typescript)).toEqual([]);
        return written(native);
      }));
  }

  // The browser save can lose the property, so only the native bytes are read.
  for (const name of [
    'moving the comment to another paragraph',
    'narrowing the comment selection',
    'adding a comment that overlaps the thread',
    'reopening the thread and replying to it',
    'deleting the whole thread',
  ]) {
    it(`keeps a run property the session does not hold after ${name}, live, recovered and reopened`, () =>
      expectSavedEdit(COMMENT_EDITS[name]!, '<w:noProof/>', async ({ raw }) => {
        const native = written(nativeSave(raw));
        expect(textWith(native.bytes, '<w:noProof/>')).toBe('selected words');
        return native;
      }));
  }

  it('keeps a run property the session does not hold when text changes inside a comment selection', async () => {
    const { raw, session } = open(commentedDocx());
    try {
      typeInEta(15, '\u{1F642}')(session);
      const { native, typescript } = await bothSaves(raw, session);
      const { bytes } = written(native);
      expect(differences(bytes, typescript)).toEqual([]);
      expect(documentXml(bytes))
        .toContain('<w:r><w:rPr><w:noProof/></w:rPr><w:t>sele\u{1F642}cted words</w:t></w:r>');
      expect(savedThreads(bytes).threads).toEqual(sorted(selecting('sele\u{1F642}cted words')));
    } finally {
      session.destroy();
    }
  });

  it('refuses a split that would drop a run property the session does not hold, live and recovered', () => {
    const source = commentedDocx();
    const live = open(source);
    const replicas: YrsSession[] = [live.session];
    try {
      const checkpoint = live.session.encodeState();
      const vector = live.session.encodeStateVector();
      live.session.splitParagraph({ story: 'body', ...at(paragraphId(live.session, 'Eta'), 19) });
      const recovered = recover(source, checkpoint, live.session.encodeStateAsUpdate(vector));
      replicas.push(recovered.session);
      for (const { raw, session } of [live, recovered]) {
        const state = session.encodeState();
        expect(refusal(nativeSave(raw))).toBe('comments');
        expect(session.encodeState()).toEqual(state);
      }
    } finally {
      for (const replica of replicas) replica.destroy();
    }
  });

  for (const [name, inBody] of [['in a header', false], ['across the body and a header', true]] as const) {
    it(`refuses a comment anchored ${name}, live and recovered, that saveYrsDocx writes`, async () => {
      const source = commentedDocx({ headed: true });
      const live = open(source);
      const replicas: YrsSession[] = [live.session];
      try {
        const checkpoint = live.session.encodeState();
        const vector = live.session.encodeStateVector();
        typeInTheta(live.session);
        written(nativeSave(live.raw));
        const { paraId } = live.session.paragraphs(HEADER)[0]!;
        const header = { story: HEADER, start: at(paraId, 0), end: at(paraId, 6) };
        const iota = range(paragraphId(live.session, 'Iota'), 0, 4);
        live.session.addComment(inBody ? [iota, header] : [header], REVIEWER.name, REVIEWER.date, 'Another');
        const recovered = recover(source, checkpoint, live.session.encodeStateAsUpdate(vector));
        replicas.push(recovered.session);
        for (const { raw, session } of [live, recovered]) {
          const state = session.encodeState();
          expect(refusal(nativeSave(raw))).toBe('comments');
          expect(session.encodeState()).toEqual(state);
          const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
          expect(partXml(bytes, 'word/header1.xml')).toContain('<w:commentRangeStart w:id="3"/>');
        }
      } finally {
        for (const replica of replicas) replica.destroy();
      }
    });
  }

  for (const [name, { change, writes }] of Object.entries(STORY_EDITS)) {
    it(`saves ${name}, live, recovered and reopened`, async () => {
      const source = storiesDocx();
      const live = open(source);
      const replicas: YrsSession[] = [live.session];
      try {
        const checkpoint = live.session.encodeState();
        const vector = live.session.encodeStateVector();
        change(live.session);
        const tail = live.session.encodeStateAsUpdate(vector);
        const texts = storyTexts(live.session);
        for (const [, to] of Object.values(writes)) {
          expect(Object.values(texts).flat()).toContain(to);
        }

        const parts = Object.keys(writes);
        const bytes = await expectSameSave(live, parts);
        expect(changedParts(source, bytes)).toEqual([...parts].sort());
        for (const [part, [from, to]] of Object.entries(writes)) {
          expect(partXml(source, part).split(plainRun(from))).toHaveLength(2);
          expect(partXml(bytes, part)).toBe(partXml(source, part).replace(plainRun(from), savedRun(to)));
        }

        const reopened = open(bytes);
        replicas.push(reopened.session);
        expect(storyTexts(reopened.session)).toEqual(texts);
        expect(reopened.raw.save_docx_native()).toEqual(bytes);

        const recovered = recover(source, checkpoint, tail);
        replicas.push(recovered.session);
        expect(storyTexts(recovered.session)).toEqual(texts);
        expect(differences(await expectSameSave(recovered, parts), bytes)).toEqual([]);
      } finally {
        for (const replica of replicas) replica.destroy();
      }
    });
  }

  it('gives suggestions in the body, a header and a footnote distinct Word IDs that a restart and later edits keep', async () => {
    const source = storiesDocx();
    const live = open(source);
    const replicas: YrsSession[] = [live.session];
    const suggest = (session: YrsSession, story: string) => {
      typeBefore(session, story, 'plain', 'typed ', REVIEWER);
      session.deleteRange(locate(session, story, 'words'), REVIEWER);
    };
    const unnumbered = (revisions: SavedRevision[]) => revisions.map(({ part, kind, author, date, text }) => ({ part, kind, author, date, text }));
    const suggested = (part: string) => [
      { part, kind: 'ins', author: REVIEWER.name, date: REVIEWER.date, text: 'typed ' },
      { part, kind: 'del', author: REVIEWER.name, date: REVIEWER.date, text: 'words' },
    ];
    try {
      const [original] = savedRevisions(source);
      expect(original).toMatchObject({ part: FIRST_HEADER_PART, kind: 'ins', id: 40, text: 'added' });
      const checkpoint = live.session.encodeState();
      const vector = live.session.encodeStateVector();
      for (const [story] of SUGGESTED) suggest(live.session, story);
      const tail = live.session.encodeStateAsUpdate(vector);

      const parts = SUGGESTED.map(([, part]) => part);
      const first = await expectSameSave(live, parts);
      expect(changedParts(source, first)).toEqual([...parts].sort());
      const revisions = savedRevisions(first);
      expect(revisions.filter(({ part }) => part === FIRST_HEADER_PART)).toEqual([original!]);
      for (const [, part, paraId] of SUGGESTED) {
        expect(unnumbered(revisions.filter((revision) => revision.part === part))).toEqual(suggested(part));
        expect(outside(partXml(first, part), paraId)).toEqual(outside(partXml(source, part), paraId));
      }

      const recovered = recover(source, checkpoint, tail);
      replicas.push(recovered.session);
      expect(differences(await expectSameSave(recovered, parts), first)).toEqual([]);
      typeBefore(recovered.session, FOOTER, 'plain', 'typed ');
      const second = await expectSameSave(recovered, [...parts, FOOTER_PART]);
      expect(savedRevisions(second)).toEqual(revisions);
      expect(changedParts(first, second)).toEqual([FOOTER_PART]);

      const reopened = open(second);
      replicas.push(reopened.session);
      expect(storyTexts(reopened.session)).toEqual(storyTexts(recovered.session));
      suggest(reopened.session, 'en:2');
      const third = await expectSameSave(reopened, [ENDNOTES_PART]);
      expect(changedParts(second, third)).toEqual([ENDNOTES_PART]);
      const later = savedRevisions(third);
      expect(later.filter(({ part }) => part !== ENDNOTES_PART)).toEqual(revisions);
      expect(unnumbered(later.filter(({ part }) => part === ENDNOTES_PART))).toEqual(suggested(ENDNOTES_PART));
    } finally {
      for (const replica of replicas) replica.destroy();
    }
  });

  it('refuses a body edit beside a header edit that is not XML and saves the body edit once it is gone', async () => {
    const source = storiesDocx();
    const live = open(source);
    const replicas: YrsSession[] = [live.session];
    try {
      const checkpoint = live.session.encodeState();
      const vector = live.session.encodeStateVector();
      typeBefore(live.session, 'body', 'plain', 'typed ');
      typeBefore(live.session, HEADER, 'plain', '\u0001');
      const recovered = recover(source, checkpoint, live.session.encodeStateAsUpdate(vector));
      replicas.push(recovered.session);
      for (const replica of [live, recovered]) {
        const state = replica.session.encodeState();
        expect(nativeSave(replica.raw)).toStartWith(`the save would write invalid XML to ${HEADER_PART}: `);
        expect(replica.session.encodeState()).toEqual(state);
        replica.session.deleteRange(locate(replica.session, HEADER, '\u0001'));
        const { bytes } = written(nativeSave(replica.raw));
        expect(partXml(bytes, DOCUMENT))
          .toBe(partXml(source, DOCUMENT).replace(plainRun('Body plain words'), savedRun('Body typed plain words')));
        expect(partXml(bytes, HEADER_PART)).toBe(partXml(source, HEADER_PART));
      }
    } finally {
      for (const replica of replicas) replica.destroy();
    }
  });

  it('saves typing beside note references and refuses it beside one with a custom mark', () => {
    const custom = '<w:footnoteReference w:id="3" w:customMarkFollows="1"/>';
    const document = documentXml(storiesDocx()).replace('<w:footnoteReference w:id="3"/>', custom);
    expect(document.split(custom)).toHaveLength(2);
    const source = new Uint8Array(rezipPartsToArrayBuffer(
      new Map(Object.entries({ ...unzipContainer(storiesDocx()), [DOCUMENT]: toBytes(document) }))
    ));
    const { raw, session } = open(source);
    try {
      typeBefore(session, 'body', 'Noted', 'Typed ');
      const { bytes } = written(nativeSave(raw));
      expect(changedParts(source, bytes)).toEqual([DOCUMENT]);
      expect(documentXml(bytes)).toBe(document.replace(plainRun('Noted'), plainRun('Typed Noted')));

      typeBefore(session, 'body', 'again', 'typed ');
      const state = session.encodeState();
      expect(refusal(nativeSave(raw))).toBe('body paragraph # holding unprojected Fields/unsourcedNoteRef');
      expect(session.encodeState()).toEqual(state);
    } finally {
      session.destroy();
    }
  });

  // The browser rewrites every part after a metadata edit, which drops alternate content and
  // reference formatting, so its bytes are no reference for writing one natively.
  for (const [kind, story] of [['footnote', 'fn:2'], ['endnote', 'en:2']] as const) {
    it(`refuses the removal of a whole ${kind} made in the browser and keeps the session as it was`, async () => {
      const source = storiesDocx();
      const resident = await createResidentEngineSession();
      const replicas: Array<{ destroy(): void }> = [resident];
      try {
        resident.openDocx(source);
        const checkpoint = resident.encodeState();
        const vector = resident.encodeStateVector();
        const target: DocxPartTarget = {
          kind, noteId: 2, section: 'final', page: 0, expectVersion: resident.proposalEngine.version(),
        };
        expect(resident.setPartDocument(removePartDocument(resident, target)!, [story])).toBe(true);
        const recovered = recover(source, checkpoint, resident.encodeStateAsUpdate(vector));
        replicas.push(recovered.session);
        expect(recovered.session.hasStory(story)).toBe(false);
        const state = recovered.session.encodeState();
        expect(refusal(nativeSave(recovered.raw))).toBe('package metadata edits');
        expect(recovered.session.encodeState()).toEqual(state);
      } finally {
        for (const replica of replicas) replica.destroy();
      }
    });
  }

  for (const [name, { change, between, exact = {}, bold }] of Object.entries(NESTED_EDITS)) {
    it(`saves ${name}, live, recovered and reopened`, () => {
      const source = nestedDocx();
      return expectSavedAcrossRestart(source, change, Object.keys(between), (bytes) => {
        for (const [part, paragraphs] of Object.entries(between)) {
          expectKeptAround(partXml(source, part), partXml(bytes, part), paragraphs);
        }
        for (const [part, [from, to]] of Object.entries(exact)) {
          expect(partXml(source, part).split(from)).toHaveLength(2);
          expect(partXml(bytes, part)).toBe(partXml(source, part).replace(from, to));
        }
        if (bold !== undefined) expect(textWith(bytes, '<w:b/>')).toBe(bold);
      });
    });
  }

  it('saves suggestions in a cell and a table inside a cell with Word IDs that a restart and a later edit keep', () => {
    const source = nestedDocx();
    const suggest = (session: YrsSession) => {
      for (const paraId of [TITLE, INNER]) {
        typeInNested(paraId, 'cell', REVIEWER)(session);
        session.deleteRange(locate(session, storyOf(session, paraId), 'cell'), REVIEWER);
      }
    };
    return expectSavedAcrossRestart(source, suggest, [DOCUMENT], async (bytes, { recovered }) => {
      expectKeptAround(documentXml(source), documentXml(bytes), [TITLE, INNER]);
      const stamp = { part: DOCUMENT, author: REVIEWER.name, date: REVIEWER.date };
      const revisions = savedRevisions(bytes);
      expect(revisions.map(({ part, author, date, kind, text }) => ({ part, author, date, kind, text }))).toEqual(
        [TITLE, INNER].flatMap(() => [{ ...stamp, kind: 'ins', text: 'typed ' }, { ...stamp, kind: 'del', text: 'cell' }])
      );
      typeInNested(CONTROLLED, 'words')(recovered.session);
      expect(savedRevisions(await expectSameSave(recovered, [DOCUMENT]))).toEqual(revisions);
    });
  });

  it('saves a header cell of the sections fixture and refuses it beside a suggestion that ends a section', async () => {
    const source = buildFixtureDocx('sections-headers');
    const header = 'word/header3.xml';
    const typeInHeader = (session: YrsSession) => {
      const cell = session.storyIds().find((story) => session.paragraphs(story).some(({ text }) => text === 'Section two header, left'))!;
      typeBefore(session, cell, 'left', 'typed ');
    };
    await expectSavedAcrossRestart(source, typeInHeader, [header], (bytes) => {
      expect(partXml(bytes, header))
        .toBe(partXml(source, header).replace('Section two header, left', 'Section two header, typed left'));
    });
    expectRefusedAcrossRestart(source, (session) => {
      typeInHeader(session);
      typeBefore(session, 'body', 'section one.', 'typed ', REVIEWER);
    }, 'a section edit');
  });

  it('refuses typing in a content control whose content is locked, live and recovered', () => {
    expectRefusedAcrossRestart(
      nestedDocx({ controlProperties: '<w:lock w:val="contentLocked"/>' }),
      typeInNested(CONTROLLED, 'words'),
      'an edit inside a table cell or content control'
    );
  });

  for (const numbered of [true, false]) {
    it(`saves created lists ${numbered ? 'beside the lists of' : 'into'} a document ${numbered ? 'that has' : 'without'} a numbering part, live, recovered and reopened`, () => {
      const source = listsDocx({ numbered });
      const lists: Array<[text: string, kind: ListKind]> = [['Alpha', 'bullet'], ['Beta', 'numbered']];
      const changed = [DOCUMENT, NUMBERING_PART, ...numbered ? [] : [DOCUMENT_LINKS, TYPES_PART]];
      return expectSavedAcrossRestart(source, (session) => {
        for (const [text, kind] of lists) putOnList(session, 'body', text, kind);
      }, changed, async (bytes, { reopened, recovered }) => {
        const saved = lists.map(([text, kind]) => {
          const list = savedList(bytes, DOCUMENT, text);
          expect(list).toMatchObject({ level: 0, format: kind === 'bullet' ? 'bullet' : 'decimal' });
          const { properties } = reopened.session.paragraphs('body').find((paragraph) => paragraph.text === text)!;
          expect(properties.numPr).toEqual({ numId: list.numId, ilvl: 0 });
          expect(properties.listIsBullet === true).toBe(kind === 'bullet');
          return list;
        });
        const numIds = saved.map(({ numId }) => numId);
        expect(new Set(numIds).size).toBe(2);
        expect(new Set(saved.map(({ abstractNumId }) => abstractNumId)).size).toBe(2);
        for (const numId of numIds) expect(numId).toBeGreaterThan(numbered ? 6 : 1);
        expect(reopened.session.createdListDefinitions()).toEqual([]);
        if (numbered) {
          expect(withoutCreatedLists(bytes, numIds)).toBe(SOURCE_NUMBERING);
        } else {
          const link = `<Relationship Id="rId2" Type="${R}/numbering" Target="numbering.xml"/>`;
          const type = '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>';
          for (const [part, added] of [[DOCUMENT_LINKS, link], [TYPES_PART, type]] as const) {
            expect(partXml(bytes, part).split(added)).toHaveLength(2);
            expect(partXml(bytes, part).replace(added, '')).toBe(partXml(source, part));
          }
        }

        typeBefore(recovered.session, 'body', 'Lead', 'typed ');
        const later = await expectSameSave(recovered, changed);
        expect(partXml(later, NUMBERING_PART)).toBe(partXml(bytes, NUMBERING_PART));
        typeBefore(reopened.session, 'body', 'Lead', 'typed ');
        const again = await expectSameSave(reopened, [DOCUMENT]);
        expect(lists.map(([text]) => savedList(again, DOCUMENT, text))).toEqual(saved);
      });
    });
  }

  it('saves created lists in a cell and a header, live, recovered and reopened', () => {
    const source = listsDocx();
    return expectSavedAcrossRestart(source, (session) => {
      putOnList(session, storyOf(session, LISTED_CELL), 'Cell words', 'bullet');
      putOnList(session, HEADER, 'Header words', 'numbered');
    }, [DOCUMENT, HEADER_PART, NUMBERING_PART], (bytes) => {
      expectKeptAround(documentXml(source), documentXml(bytes), [LISTED_CELL, LISTED_CELL]);
      const cell = savedList(bytes, DOCUMENT, 'Cell words');
      const header = savedList(bytes, HEADER_PART, 'Header words');
      expect([cell.format, header.format]).toEqual(['bullet', 'decimal']);
      expect(cell.numId).not.toBe(header.numId);
      expect(withoutCreatedLists(bytes, [cell.numId, header.numId])).toBe(SOURCE_NUMBERING);
    });
  });

  it('moves a paragraph off the source list whose id a created list is marked with, live, recovered and reopened', () => {
    const source = listsDocx();
    return expectSavedAcrossRestart(source, (session) => putOnList(session, 'body', 'Source item', 'bullet'),
      [DOCUMENT, NUMBERING_PART], (bytes) => {
        expect(savedList(source, DOCUMENT, 'Source item').numId).toBe(1);
        const { numId, format } = savedList(bytes, DOCUMENT, 'Source item');
        expect(numId).toBeGreaterThan(6);
        expect(format).toBe('bullet');
      });
  });

  it('refuses a created list beside a numbering part no relationship names, live and recovered, that saveYrsDocx writes', async () => {
    const source = listsDocx({ linked: false });
    const change = (session: YrsSession) => putOnList(session, 'body', 'Alpha', 'bullet');
    expectRefusedAcrossRestart(source, change, 'a created list definition');
    const { session } = open(source);
    try {
      change(session);
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      expect(partXml(bytes, DOCUMENT_LINKS)).toContain('Target="numbering.xml"');
    } finally {
      session.destroy();
    }
  });

  it('saves default and style languages alone, live, recovered and reopened', () => {
    const source = listsDocx();
    return expectSavedAcrossRestart(source, (session) => {
      expect(session.setStyleLanguage(null, { lang: 'sv-SE' })).toBe(true);
      expect(session.setStyleLanguage('Normal', { eastAsia: 'ja-JP' })).toBe(true);
    }, [STYLES_PART], (bytes) => {
      const styles = partXml(bytes, STYLES_PART);
      const added = ['<w:lang w:val="sv-SE"/>', '<w:rPr><w:lang w:eastAsia="ja-JP"/></w:rPr>'];
      for (const xml of added) expect(styles.split(xml)).toHaveLength(2);
      expect(/<w:rPrDefault>[\s\S]*?<\/w:rPrDefault>/.exec(styles)![0]).toContain(added[0]!);
      expect(/<w:style [^>]*w:styleId="Normal"[\s\S]*?<\/w:style>/.exec(styles)![0]).toContain(added[1]!);
      expect(added.reduce((xml, language) => xml.replace(language, ''), styles)).toBe(partXml(source, STYLES_PART));
    });
  });

  it('saves a language beside typing, a cell edit and a created list, live, recovered and reopened', () => {
    const source = listsDocx({ numbered: false });
    const changed = [DOCUMENT, NUMBERING_PART, STYLES_PART, DOCUMENT_LINKS, TYPES_PART];
    return expectSavedAcrossRestart(source, (session) => {
      typeBefore(session, 'body', 'Lead', 'typed ');
      typeInNested(LISTED_CELL, 'words')(session);
      putOnList(session, 'body', 'Alpha', 'numbered');
      session.setStyleLanguage(null, { lang: 'sv-SE' });
    }, changed, (bytes) => {
      expect(savedList(bytes, DOCUMENT, 'Alpha').format).toBe('decimal');
      expect(partXml(bytes, STYLES_PART)).toContain('<w:lang w:val="sv-SE"/>');
      expect(documentXml(bytes)).toContain('>Cell typed words<');
    });
  });

  it('refuses a language for a style the document lacks, live and recovered', () => {
    expectRefusedAcrossRestart(
      listsDocx(), (session) => { session.setStyleLanguage('Missing', { lang: 'sv-SE' }); }, 'a style language edit'
    );
  });

  it('rejects a reported loss although both saves wrote the same bytes', async () => {
    const { raw, session } = open(sourceDocx());
    try {
      session.insertText({ story: 'body', ...at(paragraphId(session, 'Epsilon'), 8) }, 'typed ');
      const { native, typescript } = await bothSaves(raw, session);
      const { bytes, report } = written(native);
      expect(differences(bytes, typescript)).toEqual([]);

      const part = 'word/document.xml';
      const kept: DocxKeptParagraph = { part, ordinal: 3, text: 'Epsilon', scope: 'paragraph', dropped: ['w:smartTag'] };
      const dropped: DocxDroppedStructure = { part, dropped: ['w:hyperlink'], paragraphs: [] };
      const nativeLosses: Partial<NativeReport>[] = [
        { keptUnchanged: { [part]: 1 } }, { keptParagraphs: [kept] }, { structureDropped: [dropped] },
      ];
      for (const loss of nativeLosses) {
        const warned: NativeSaver = {
          save_docx_native_with_report: () => ({ docx: bytes, report: JSON.stringify({ ...report, ...loss }) }),
        };
        await expect(bothSaves(warned, session)).rejects.toThrow(`unexplained losses: native ${Object.keys(loss)[0]}`);
      }
      const typescriptLosses: Partial<DocxSavedDocument>[] = [
        { keptUnchanged: { structure: 1, paragraphs: [kept] } }, { structureDropped: [dropped] },
      ];
      for (const loss of typescriptLosses) {
        await expect(bothSaves(raw, session, async (...args) => ({ ...await saveYrsDocx(...args), ...loss })))
          .rejects.toThrow(`unexplained losses: TypeScript ${Object.keys(loss)[0]}`);
      }
    } finally {
      session.destroy();
    }
  });

  it('writes the same parts as saveYrsDocx on every seed parity fixture it does not refuse', async () => {
    const outcomes: Record<string, string[]> = {};
    const failures: string[] = [];
    for (const fixture of seedParityFixtures()) {
      const next = random(`native-save:${fixture}`);
      outcomes[fixture] = [];
      for (let trial = 0; trial < 5; trial += 1) {
        const source = buildFixtureDocx(fixture);
        const { raw, session } = open(source);
        try {
          for (let batch = 0; batch <= trial; batch += 1) edit(session, next);
          const { native, typescript } = await bothSaves(raw, session).catch((cause: unknown) => {
            throw new Error(`${fixture}#${trial}: ${String(cause)}`, { cause });
          });
          outcomes[fixture].push(refusal(native) ?? SAVED);
          if (typeof native === 'string') continue;
          const found = fixture === 'notes' && trial === 0
            ? differencesBesidesBrowserNoteIdAndStyleFlaws(source, native.bytes, typescript)
            : differences(native.bytes, typescript);
          if (found.length) failures.push(`${fixture}#${trial}\n${found.join('\n')}`);
        } finally {
          session.destroy();
        }
      }
    }
    expect(failures, failures.join('\n\n')).toEqual([]);
    expect(outcomes, JSON.stringify(outcomes, null, 2)).toEqual(SWEEP);
  }, 120_000);
});
