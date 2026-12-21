import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../../', import.meta.url));
const apps = ['wordx', 'excelx', 'pptx'];

test('an isolated ESM host consumes the four npm archives without workspace aliases', () => {
  const cwd = mkdtempSync(join(tmpdir(), 'vibeoffice-consumer-'));
  try {
    // Use the already built outputs; do not run prepack against a concurrent build.
    const archives = JSON.parse(execFileSync('npm', ['pack', '--json', '--offline', '--ignore-scripts',
      '--pack-destination', cwd, ...['commonx', ...apps].map(name => `./${name}`)], { cwd: root, encoding: 'utf8' }));
    assert.equal(archives.length, 4);
    writeFileSync(join(cwd, 'package.json'), JSON.stringify({ private: true, type: 'module' }));
    execFileSync('npm', ['install', '--offline', '--ignore-scripts', '--no-audit', '--no-fund', '--legacy-peer-deps',
      ...archives.map(({ filename }) => `./${filename}`)], { cwd });
    // The consumer provides React. Do not link the workspace's @vibeoffice directory.
    for (const peer of ['react', 'react-dom', '@types']) {
      symlinkSync(join(root, 'node_modules', peer), join(cwd, 'node_modules', peer), 'junction');
    }
    copyFileSync(join(root, 'tests/vite/host-fixture.tsx'), join(cwd, 'host.tsx'));
    execFileSync(process.execPath, [join(root, 'node_modules/typescript/bin/tsc'), '--strict', '--noEmit',
      '--module', 'NodeNext', '--target', 'ES2022', '--types', 'react,react-dom', '--jsx', 'react-jsx', 'host.tsx'], { cwd, stdio: 'inherit' });
    execFileSync(process.execPath, ['--input-type=module', '-e', `
      import { createElement } from 'react';
      import { renderToStaticMarkup } from 'react-dom/server';
      import { accessSync } from 'node:fs';
      for (const id of ['core', 'wordx', 'excelx', 'pptx']) {
        const name = '@vibeoffice/' + id;
        accessSync(new URL(import.meta.resolve(name + '/style.css')));
        const api = await import(name);
        if (id === 'core') continue;
        const component = api[id[0].toUpperCase() + id.slice(1) + 'Editor'];
        const html = renderToStaticMarkup(createElement(component));
        if (!html.includes('data-vibe-editor="' + id + '"')) throw new Error(name);
      }
    `], { cwd, stdio: 'inherit' });
    for (const app of apps) {
      const tree = join(cwd, 'node_modules/@vibeoffice', app, 'standalone');
      const manifest = join(tree, app, 'runtime.json');
      const { scripts, styles } = JSON.parse(readFileSync(manifest, 'utf8'));
      assert.ok(existsSync(join(tree, 'index.html')), app);
      for (const url of [...scripts, ...styles.map(style => style.href).filter(Boolean)]) {
        assert.ok(existsSync(resolve(dirname(manifest), url)), `${app} missing runtime asset ${url}`);
      }
    }
  } finally {
    rmSync(cwd, { recursive: true, force: true });
  }
});
