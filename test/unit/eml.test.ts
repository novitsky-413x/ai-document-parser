import assert from 'node:assert/strict';
import { test } from 'node:test';
import { parseEml } from '../../src/parse/eml.js';

const message = [
  'From: =?UTF-8?Q?Jos=C3=A9?= <sender@example.test>',
  'To: a@example.test,',
  ' b@example.test',
  'Cc: c@example.test',
  'Date: Tue, 1 Dec 2026 10:00:00 +0000',
  'Subject: =?UTF-8?Q?Project_=E2=9C=93?= =?UTF-8?B?IQ==?=',
  'MIME-Version: 1.0',
  'Content-Type: multipart/mixed; boundary="outer.1"',
  '',
  'MIME preamble is not part of the body',
  '--outer.1',
  'Content-Type: multipart/alternative; boundary=alt',
  '',
  '--alt',
  'Content-Type: text/plain; charset=UTF-8',
  'Content-Transfer-Encoding: quoted-printable',
  '',
  'One line with caf=C3=A9 and a soft =',
  'line break.',
  '--alt',
  'Content-Type: text/html; charset=UTF-8',
  '',
  '<p>Formatted body</p>',
  '--alt--',
  '--outer.1',
  'Content-Type: text/plain',
  "Content-Disposition: attachment; filename*0*=UTF-8''caf%C3%A9; filename*1*=.txt",
  'Content-Transfer-Encoding: base64',
  '',
  'VGVzdA==',
  '--outer.1--',
  '',
].join('\r\n');

test('decodes folded and encoded EML headers and alternative MIME bodies', () => {
  const result = parseEml(Buffer.from(message));
  assert.equal(result.from, 'José <sender@example.test>');
  assert.equal(result.to, 'a@example.test, b@example.test');
  assert.equal(result.cc, 'c@example.test');
  assert.equal(result.subject, 'Project ✓!');
  assert.equal(result.date, 'Tue, 1 Dec 2026 10:00:00 +0000');
  assert.equal(result.text, 'One line with café and a soft line break.');
  assert.equal(result.html, '<p>Formatted body</p>');
  assert.deepEqual(result.attachments, [
    { filename: 'café.txt', contentType: 'text/plain', contentId: undefined, size: 4 },
  ]);
  assert.equal(parseEml(Buffer.from(message), true).attachments[0].contentBase64, 'VGVzdA==');
});

test('parses HTML-only mail and does not treat its body as headers', () => {
  const result = parseEml(Buffer.from(
    'From: sender@example.test\nContent-Type: text/html; charset=utf-8\n\n<p>Привет</p>'
  ));
  assert.equal(result.html, '<p>Привет</p>');
  assert.equal(result.text, undefined);
  assert.deepEqual(result.attachments, []);
});

test('fails explicitly when the MIME terminator is missing', () => {
  assert.throws(() => parseEml(Buffer.from(message.replace('--outer.1--', ''))), {
    code: 'PARSE_FAILED',
  });
});

test('defaults a MIME part without headers to plain text', () => {
  const part = 'From: sender@example.test\nContent-Type: multipart/mixed; boundary=plain\n\n' +
    '--plain\n\nDefault body\n--plain--\n';
  assert.equal(parseEml(Buffer.from(part)).text, 'Default body');
});
test('public EML routing supports detected bytes and explicit inline input', async () => {
  const { detectFormat, parseDocument, chunkDocument } = await import('../../src/index.js');
  const buf = Buffer.from(message);
  assert.equal(await detectFormat(buf), 'eml');
  const structured = await parseDocument(buf, { output: 'structured' });
  assert.equal(structured.format, 'eml');
  assert.equal((structured.structured as import('../../src/index.js').EmlStructured).subject, 'Project ✓!');
  assert.equal((structured.structured as import('../../src/index.js').EmlStructured).html, undefined);
  const inline = await parseDocument(message, {
    format: 'eml', inputType: 'text', output: 'structured',
    extractAttachments: true, includeRawContent: true,
  });
  assert.equal((inline.structured as import('../../src/index.js').EmlStructured).html, '<p>Formatted body</p>');
  const attachments = (inline.structured as import('../../src/index.js').EmlStructured).attachments as Array<{ contentBase64?: string }>;
  assert.equal(attachments[0].contentBase64, 'VGVzdA==');
  const chunks = await parseDocument(buf, { output: 'chunks' });
  assert.deepEqual(chunks.richChunks, chunkDocument(structured));
  assert.doesNotMatch(chunks.text, /VGVzdA==|café\.txt/);
  const ast = await parseDocument(buf, { output: 'ast' });
  assert.equal(ast.ast?.type, 'flow');
  const htmlOnly = await parseDocument('From: sender@example.test\nContent-Type: text/html\n\n<p>Hello</p>', {
    format: 'eml', inputType: 'text',
  });
  assert.equal(htmlOnly.text, 'Hello');
});
