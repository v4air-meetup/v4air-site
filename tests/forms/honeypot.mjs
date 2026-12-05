/* Hidden-field check: the real Worker on the in-memory Sheet. A save with the hidden field filled (a robot, or a person whose
   autofill filled it) is stored like any other and flagged in suspected_bot; a normal save is not flagged.
   Until 5 Dec 2026 such saves got a fake success and were dropped, which lost real applications.
   Run: cd tests && npm run honeypot */
import { generateKeyPairSync } from 'node:crypto';
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { Book, restHandler } from './fake-google.mjs';

const ROOT = path.resolve(new URL('../..', import.meta.url).pathname);
const HEAD = JSON.parse(readFileSync(new URL('./fixtures/sheet-headers.json', import.meta.url)));
const book = new Book();
book.seed('Applications', HEAD.Applications, []);
book.seed('Nominations', HEAD.Nominations, []);
book.seed('Nominees', HEAD.Nominees, []);
const google = restHandler(book), realFetch = globalThis.fetch;
globalThis.fetch = (u, i) => (/^https:\/\/(sheets|oauth2)\.googleapis\.com\//.test(String(u)) ? google(String(u), i) : realFetch(u, i));
const { privateKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
const env = { SHEET_ID: 'test', ALLOWED_ORIGINS: 'http://127.0.0.1', GOOGLE_SA_KEY: JSON.stringify({ client_email: 'ci@test', private_key: privateKey.export({ type: 'pkcs8', format: 'pem' }) }) };
const worker = (await import(path.join(ROOT, 'backend-worker/src/index.js'))).default;
const post = async body => (await worker.fetch(new Request('https://w.test/', { method: 'POST', body: JSON.stringify(body) }), env)).json();
const rows = t => { const x = book.tab(t); return x.rows.slice(1).map(r => Object.fromEntries(x.rows[0].map((h, i) => [h, r[i] ?? '']))); };

let failed = 0;
const check = (name, ok, extra) => { console.log((ok ? 'PASS ' : 'FAIL ') + name + (ok || extra === undefined ? '' : '  ' + JSON.stringify(extra))); if (!ok) failed++; };
const answers = email => ({ 'A1.name': 'Test Person', 'A1.email': email, __screen: 2 });

let a = await post({ action: 'save', form: 'A', id: '', token: '', answers: answers('autofill@example.org'), final: false, hp: 'https://kinit.sk' });
check('hidden field filled: a real id and token come back', /^V4A-/.test(a.id) && a.id !== 'V4X-0000-0000' && !!a.token, a);
a = await post({ action: 'save', form: 'A', id: a.id, token: a.token, answers: answers('autofill@example.org'), final: true, hp: 'https://kinit.sk' });
const flagged = rows('Applications').find(r => r['A1.email'] === 'autofill@example.org');
check('hidden field filled: the application is stored, sent, and flagged with what was in the field', !!flagged && flagged.status === 'submitted' && /kinit\.sk/.test(flagged.suspected_bot), flagged);
check('hidden field filled: one row, not one per save', rows('Applications').filter(r => r['A1.email'] === 'autofill@example.org').length === 1, rows('Applications').length);
await post({ action: 'save', form: 'A', id: '', token: '', answers: answers('normal@example.org'), final: true, hp: '' });
const normal = rows('Applications').find(r => r['A1.email'] === 'normal@example.org');
check('normal save: stored and not flagged', !!normal && !normal.suspected_bot, normal);
const b = await post({ action: 'save', form: 'B', id: '', token: '', answers: { 'B.name': 'Bot', 'B.email': 'bot@example.org', __cards: [{ type: 'researcher', name: 'N One', contact: 'n1@example.org', affiliation: 'U', why: 'W' }] }, final: true, hp: 'x' });
check('nomination with the hidden field filled: stored and flagged, nominees stored', /^V4N-/.test(b.id) && rows('Nominations').some(r => r.response_id === b.id && r.suspected_bot === 'x') && rows('Nominees').some(r => r.nomination_id === b.id), rows('Nominations'));

console.log(failed ? `\n${failed} check(s) failed` : '\nall checks passed');
process.exit(failed ? 1 : 0);
