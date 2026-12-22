import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { createEditSession, preloadEditWasm, type EditSession } from '../../../packages/docx/src/wasm/edit';

interface Input { source: string; seed: string }

const WASM = resolve(import.meta.dir, '../../../packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm');
const bytes = (text: string) => new Uint8Array(Buffer.from(text, 'base64'));
const headerStory = process.argv[2];
if (!headerStory) throw new Error('usage: edit_session_updates.ts <header story>');
const input = await Bun.stdin.json() as Input;
await preloadEditWasm(new Uint8Array(readFileSync(WASM)));

let clients = 20;
/** A new client that holds the seed and nothing else. */
function browser(): EditSession {
  const session = createEditSession(++clients);
  session.open_docx(bytes(input.source), false);
  session.load(bytes(input.seed));
  return session;
}

function key(session: EditSession, story: string, text: string): string {
  const paragraphs = JSON.parse(session.paragraphs(story)) as Array<{ paraId: string; text: string }>;
  const found = paragraphs.find(paragraph => paragraph.text.startsWith(text));
  if (!found) throw new Error(`no paragraph of ${story} starts with ${text}`);
  return found.paraId;
}

const updates: Record<string, string> = {};
function record(name: string, session: EditSession, edit: () => void): void {
  const before = session.encode_state_vector();
  edit();
  updates[name] = Buffer.from(session.encode_diff(before)).toString('base64');
}

function type(session: EditSession, story: string, paragraph: string, offset: number, text: string): void {
  session.insert_text(story, key(session, story, paragraph), offset, text);
}

function split(name: string, offset: number): void {
  const session = browser();
  record(name, session, () => session.split_paragraph('body', key(session, 'body', 'Gamma'), offset));
}

function delta(name: string, edit: (session: EditSession, delta: string) => void): void {
  const session = browser();
  record(name, session, () => edit(session, key(session, 'body', 'Delta')));
}

const typist = browser();
record('typed', typist, () => type(typist, 'body', 'Alpha', 5, ' edited'));
record('typed_next', typist, () => type(typist, 'body', 'Alpha', 12, ' twice'));
record('deleted', typist, () => {
  const alpha = key(typist, 'body', 'Alpha');
  typist.delete_range('body', alpha, 12, alpha, 18);
});

split('split_a', 3);
split('split_b', 5);
delta('bold_words', (session, id) => session.format_range('body', id, 6, id, 9, '{"bold":true}'));
delta('delete_bold_words', (session, id) => session.delete_range('body', id, 6, id, 9));

const headerEditor = browser();
record('header', headerEditor, () => type(headerEditor, headerStory, 'Header', 6, ' edited'));
record('after_header', headerEditor, () => type(headerEditor, 'body', 'Delta', 0, 'New '));

const controlTypist = browser();
record('control_character', controlTypist, () => type(controlTypist, 'body', 'Delta', 0, '\u0001'));

/** Replies to the source thread over the range it selects, as the editor's reply command does. */
function reply(session: EditSession, author: string, text: string): void {
  const paragraph = key(session, 'body', 'Keeps');
  const range = { story: 'body', startPara: paragraph, startOffset: 6, endPara: paragraph, endOffset: 12 };
  const added = session.add_comment(JSON.stringify([range]), author, '2026-04-01T09:00:00Z', JSON.stringify(text));
  const { commentId } = JSON.parse(added) as { commentId: string };
  session.update_comment_metadata_json(commentId, '{"parentId":"1"}');
}

function commentId(session: EditSession, text: string): string {
  const comments = JSON.parse(session.list_comments()) as Array<{ id: string; body: unknown }>;
  const found = comments.find(comment => comment.body === text);
  if (!found) throw new Error(`no comment reads ${text}`);
  return found.id;
}

const replier = browser();
record('first_reply', replier, () => reply(replier, 'Cy', 'First answer'));
record('second_reply', replier, () => reply(replier, 'Di', 'Second answer'));

const moderator = browser();
moderator.apply_update(replier.encode_state());
record('reopen_thread', moderator, () => moderator.update_comment_metadata_json('1', '{"done":false}'));
record('delete_first_reply', moderator, () => {
  moderator.apply_raw_ops('body', JSON.stringify([{ op: 'removeComment', id: commentId(moderator, 'First answer') }]));
});
record('resolve_second_reply', moderator, () => {
  moderator.update_comment_metadata_json(commentId(moderator, 'Second answer'), '{"done":true}');
});

const headerReviewer = browser();
record('header_comment', headerReviewer, () => {
  const paragraph = key(headerReviewer, headerStory, 'Header');
  const range = { story: headerStory, startPara: paragraph, startOffset: 0, endPara: paragraph, endOffset: 6 };
  headerReviewer.add_comment(JSON.stringify([range]), 'Cy', '2026-04-01T09:00:00Z', '"On the header"');
});
record('after_header_comment', headerReviewer, () => type(headerReviewer, 'body', 'Delta', 0, 'New '));

const headerControlTypist = browser();
record('header_control_character', headerControlTypist, () => {
  type(headerControlTypist, 'body', 'Delta', 0, 'New ');
  type(headerControlTypist, headerStory, 'Header', 0, '\u0001');
});

console.log(JSON.stringify(updates));
