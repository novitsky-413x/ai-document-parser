import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, symlinkSync, unlinkSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const repoRoot = process.cwd();
const tmpDir = mkdtempSync(path.join(os.tmpdir(), 'adp-pack-smoke-'));
let dependencyLink;

try {
  // 1. Pack tarball into isolated temp directory
  const packOut =
    process.platform === 'win32'
      ? execFileSync(
          'cmd.exe',
          ['/d', '/s', '/c', 'npm', 'pack', '--pack-destination', tmpDir, '--json'],
          { cwd: repoRoot, encoding: 'utf8' }
        )
      : execFileSync('npm', ['pack', '--pack-destination', tmpDir, '--json'], {
          cwd: repoRoot,
          encoding: 'utf8',
        });
  const packInfo = JSON.parse(packOut);
  assert.ok(Array.isArray(packInfo) && packInfo.length === 1, 'Expected single pack result');
  const entry = packInfo[0];
  const tarballPath = path.join(tmpDir, entry.filename);
  const packedFiles = entry.files.map((f) => f.path);

  // 2. Verify required files are present and no junk/test/source files are leaked
  const required = [
    'package.json',
    'README.md',
    'LICENSE',
    'LICENSES.md',
    'dist/index.js',
    'dist/index.d.ts',
    'dist/cli.js',
  ];
  for (const req of required) {
    assert.ok(packedFiles.includes(req), `Packed tarball missing required file: ${req}`);
  }

  const forbiddenPatterns = [
    /^src\//,
    /^test\//,
    /^\.git\//,
    /^node_modules\//,
    /\.test\./,
    /\.tmp/,
  ];
  for (const file of packedFiles) {
    for (const pat of forbiddenPatterns) {
      assert.ok(!pat.test(file), `Packed tarball contains forbidden file: ${file}`);
    }
  }

  // 3. Extract tarball into isolated directory and link node_modules for ESM import check
  execFileSync('tar', ['-xzf', tarballPath, '-C', tmpDir], { stdio: 'inherit' });
  const pkgRoot = path.join(tmpDir, 'package');
  symlinkSync(
    path.join(repoRoot, 'node_modules'),
    path.join(pkgRoot, 'node_modules'),
    process.platform === 'win32' ? 'junction' : 'dir'
  );
  dependencyLink = path.join(pkgRoot, 'node_modules');

  // 4. Verify every entrypoint declared in package.json exports imports cleanly
  const pkgJson = JSON.parse(readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));
  const exportKeys = Object.keys(pkgJson.exports);
  for (const key of exportKeys) {
    if (key === './package.json') continue;
    const spec = pkgJson.exports[key];
    const rel = typeof spec === 'string' ? spec : spec.import;
    assert.ok(rel, `Export ${key} has no import target`);
    const modUrl = pathToFileURL(path.join(pkgRoot, rel)).href;
    const mod = await import(modUrl);
    assert.ok(Object.keys(mod).length > 0, `Export ${key} had no exports`);
  }

  // 5. Run live smoke check through the unpacked root entrypoint
  const rootMod = await import(pathToFileURL(path.join(pkgRoot, 'dist/index.js')).href);
  assert.equal(typeof rootMod.parseDocument, 'function');
  assert.equal(typeof rootMod.streamPdf, 'function');
  const parseMod = await import(pathToFileURL(path.join(pkgRoot, 'dist/parse/index.js')).href);
  assert.equal(parseMod.streamPdf, rootMod.streamPdf);
  assert.equal(typeof rootMod.detectFormat, 'function');
  assert.equal(typeof rootMod.extractTables, 'function');
  assert.equal(typeof rootMod.convertDocument, 'function');
  assert.equal(typeof rootMod.editDocument, 'function');
  assert.equal(typeof rootMod.writeDocument, 'function');
  assert.equal(typeof rootMod.getCapabilities, 'function');

  const tsvDoc = await rootMod.parseDocument('Name\tScore\nAda\t100\n', {
    format: 'tsv',
    inputType: 'text',
    output: 'structured',
  });
  assert.equal(tsvDoc.format, 'tsv');
  const tables = rootMod.extractTables(tsvDoc);
  assert.equal(tables.length, 1);
  assert.deepEqual(tables[0].headers, ['Name', 'Score']);
  assert.deepEqual(tables[0].rows, [['Ada', '100']]);

  const cliJson = JSON.parse(execFileSync(process.execPath, [
    path.join(pkgRoot, 'dist/cli.js'), 'capabilities', '--format', 'pdf', '--json-v1',
  ], { cwd: pkgRoot, encoding: 'utf8' }));
  assert.equal(cliJson.schemaVersion, 1);
  assert.equal(cliJson.ok, true);
  assert.equal(cliJson.result[0].format, 'pdf');

  console.log(
    `pack-smoke OK: ${entry.filename} (${packedFiles.length} files, ${exportKeys.length} exports verified)`
  );
} finally {
  // Avoid ever recursing through the temporary link to the checkout dependencies.
  if (dependencyLink) unlinkSync(dependencyLink);
  rmSync(tmpDir, { recursive: true, force: true });
}
