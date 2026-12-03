// Isolated executable lifecycle. Fake WPS relay, no real WPS or Agent requests.
import assert from 'node:assert/strict';
import { Data, NtExecutable, NtExecutableResource, Resource } from 'resedit';
import { createServer } from 'node:http';
import { spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import { once } from 'node:events';
import {
  mkdtemp,
  readFile,
  rm,
  writeFile,
  access,
  mkdir,
} from 'node:fs/promises';
import { join, resolve, sep } from 'node:path';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import {
  DesktopLifecycle,
  profiles,
  getHealth,
} from '../dist/apps/bridge/src/desktop-lifecycle.js';

const root = fileURLToPath(new URL('../', import.meta.url));
const version = JSON.parse(
  await readFile(join(root, 'package.json'), 'utf8'),
).version;
const icon = Data.IconFile.from(
  await readFile(join(root, 'apps', 'bridge', 'desktop', 'officebridge.ico')),
);
const iconBytes = (image) =>
  Buffer.from(image.isRaw() ? image.bin : image.generate());
const temp = await mkdtemp(join(tmpdir(), 'OfficeBridge 桌面独立测试 '));
const records = [
  {
    name: 'UnrelatedAddin',
    addonType: 'et',
    url: 'http://127.0.0.1:1234/',
    online: 'true',
    enable: 'enable_dev',
  },
];
let writes = 0;
const relay = createServer(async (request, response) => {
  if (request.url === '/publishlist') {
    response.end(JSON.stringify(records));
    return;
  }
  assert.equal(request.url, '/deployaddons/runParams');
  let body = '';
  for await (const chunk of request) body += chunk;
  const entry = JSON.parse(Buffer.from(body, 'base64').toString());
  assert.ok(Object.values(profiles).some((p) => p.name === entry.name));
  writes++;
  const index = records.findIndex((item) => item.name === entry.name);
  if (index >= 0) records.splice(index, 1);
  if (entry.cmd === 'enable') records.push({ ...entry, enable: 'enable_dev' });
  else assert.equal(entry.cmd, 'disable');
  response.end('OK');
});
relay.listen(0, '127.0.0.1');
await once(relay, 'listening');
const relayBase = `http://127.0.0.1:${relay.address().port}`;
const instances = [];
try {
  for (const edition of process.argv.includes('--both')
    ? ['doubao', 'standard']
    : process.argv.includes('--doubao')
      ? ['doubao']
      : ['standard']) {
    const sourceExe = join(
      root,
      'release',
      ...(process.argv.includes('--versioned') ? [version] : []),
      profiles[edition].exe,
    );
    const bytes = await readFile(sourceExe);
    const { entries } = NtExecutableResource.from(NtExecutable.from(bytes));
    const iconGroups = Resource.IconGroupEntry.fromEntries(entries);
    assert.ok(iconGroups.length > 0, 'Embedded OfficeBridge icon group');
    for (const group of iconGroups)
      assert.deepEqual(
        group.getIconItemsFromEntries(entries).map(iconBytes),
        icon.icons.map(({ data }) => iconBytes(data)),
        'Every embedded icon size must match the OfficeBridge artwork',
      );
    assert.equal(
      bytes.readUInt16LE(bytes.readUInt32LE(0x3c) + 24 + 68),
      2,
      'GUI subsystem',
    );
    const reservation = createServer();
    reservation.listen(0, '127.0.0.1');
    await once(reservation, 'listening');
    const port = reservation.address().port;
    reservation.close();
    await once(reservation, 'close');
    const startup = [];
    const lifecycle = new DesktopLifecycle(edition, version, {
      sourceExe,
      localAppData: temp,
      port,
      relayBase,
      autostart: async (name, file, enabled) => {
        assert.equal(name, profiles[edition].name);
        assert.equal(file, lifecycle.executable);
        startup.push(enabled);
      },
      wakeRelay: async () => {
        throw Error('Fake relay must be available');
      },
    });
    instances.push(lifecycle);
    const originalPath = process.env.PATH;
    process.env.PATH = join(process.env.SystemRoot, 'System32');
    try {
      await lifecycle.run('install', true);
    } finally {
      process.env.PATH = originalPath;
    }
    const first = await getHealth(port);
    assert.equal(first.edition, edition);
    assert.equal(first.version, version);
    assert.equal((await lifecycle.status()).registered, true);
    const base = `http://127.0.0.1:${port}`;
    for (const asset of [
      'taskpane.html',
      'taskpane.js',
      'executor.js',
      'contract.js',
      'host-operations.js',
      'execution-worker.js',
      'ribbon.xml',
    ])
      assert.equal((await fetch(`${base}/wps/${asset}`)).status, 200, asset);
    const html = await (await fetch(base + '/wps/taskpane.html')).text();
    if (edition === 'doubao')
      assert.doesNotMatch(html, /<option value="(?:codex|workbuddy)"/);
    else assert.doesNotMatch(html, /<option value="doubao"/);
    // Explicit opt-in only: read metadata from an already connected client.
    // Never prepare/restart Doubao, send a chat request, or create a native turn.
    if (
      edition === 'doubao' &&
      process.argv.includes('--live-doubao-readonly')
    ) {
      const agents = await (await fetch(base + '/api/v1/agents')).json();
      assert.equal(
        agents.agents.find((a) => a.id === 'doubao')?.status,
        'ready',
      );
      const { token } = await (await fetch(base + '/api/v1/session')).json();
      const post = async (path, body) => {
        const reply = await fetch(base + path, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'X-OfficeBridge-Token': token,
            Origin: base,
          },
          body: JSON.stringify(body),
        });
        const result = await reply.json();
        assert.equal(reply.status, 200, result.message ?? result.error);
        return result;
      };
      const started = performance.now();
      const { models } = await post('/api/v1/agents/doubao/models', {});
      assert.ok(models.length > 0);
      const elapsed = Math.round(performance.now() - started);
      const automatic = await post('/api/v1/conversations', {
        agentId: 'doubao',
      });
      assert.ok(automatic.id);
      try {
        const selected =
          models.find((m) => m.name !== automatic.modelName) ?? models[0];
        const effort = selected.reasoningOptions?.find((o) => o.name === '低');
        const updated = await post('/api/v1/conversations/settings', {
          id: automatic.id,
          modelId: selected.id,
          ...(effort ? { reasoningEffort: effort.id } : {}),
        });
        assert.equal(updated.id, automatic.id);
        assert.equal(updated.modelName, selected.name);
        if (effort) assert.equal(updated.reasoningEffortName, effort.name);
        const operation = await post('/api/v1/conversations/settings', {
          id: automatic.id,
          operationType: 'data-entry',
        });
        assert.deepEqual(operation, {
          id: automatic.id,
          operationType: 'data-entry',
        });
      } finally {
        await post('/api/v1/conversations/close', { id: automatic.id });
      }
      console.info(
        `PASS live read-only Doubao: ${models.length} models in ${elapsed} ms, model and operation updated on one prepared session; no chat requests.`,
      );
    }
    await lifecycle.run('start');
    assert.equal((await getHealth(port)).pid, first.pid, 'reuse one service');
    // Reinstall exercises the replacement transaction using the actual SEA binary.
    await lifecycle.run('install', false);
    assert.notEqual((await getHealth(port)).pid, first.pid);
    assert.deepEqual(startup, [true, false]);
    await lifecycle.run('stop');
    assert.equal(await getHealth(port), null);
    await lifecycle.run('start');
    assert.equal((await lifecycle.status()).running, true);
    const ownFile = join(lifecycle.root, 'user-note.txt');
    await writeFile(ownFile, 'preserve');
    await lifecycle.run('uninstall');
    assert.equal(await getHealth(port), null);
    await assert.rejects(access(lifecycle.executable));
    assert.equal(await readFile(ownFile, 'utf8'), 'preserve');
    assert.equal(await lifecycle.read(), null);
    assert.equal(
      records.some((entry) => entry.name === profiles[edition].name),
      false,
    );
    assert.equal(records[0].name, 'UnrelatedAddin');
    await lifecycle.run('install', false);
    assert.equal(
      (await lifecycle.status()).running,
      true,
      'reinstall after uninstall',
    );
    await lifecycle.run('uninstall');
    console.info(
      `PASS ${edition}: GUI PE, no external Node, isolated install, start, reuse, replace, stop, uninstall, reinstall, real process exit; fake WPS registry only.`,
    );
  }
  assert.ok(writes >= 4);
  // Exercise the detached helper after its owning manager process exits.
  const helperModule = new URL(
    '../dist/apps/bridge/src/desktop-platform.js',
    import.meta.url,
  ).href;
  for (const replacement of [false, true]) {
    const cleanupRoot = join(
      temp,
      replacement ? 'replacement' : 'self-removal',
    );
    await mkdir(cleanupRoot);
    const executable = join(cleanupRoot, 'OfficeBridge-Doubao.exe');
    const bytes = Buffer.from('isolated executable cleanup fixture');
    await writeFile(executable, bytes);
    if (replacement)
      await writeFile(join(cleanupRoot, 'installation.json'), '{}');
    const child = spawn(
      process.execPath,
      [
        '--input-type=module',
        '-e',
        `import { scheduleSelfRemoval } from ${JSON.stringify(helperModule)}; await scheduleSelfRemoval(process.env.OB_TEST_EXE, process.env.OB_TEST_ROOT, process.env.OB_TEST_HASH);`,
      ],
      {
        windowsHide: true,
        stdio: 'ignore',
        env: {
          ...process.env,
          OB_TEST_EXE: executable,
          OB_TEST_ROOT: cleanupRoot,
          OB_TEST_HASH: createHash('sha256').update(bytes).digest('hex'),
        },
      },
    );
    assert.equal((await once(child, 'exit'))[0], 0);
    if (replacement) {
      await delay(2000);
      assert.deepEqual(
        await readFile(executable),
        bytes,
        'keep newer installation',
      );
    } else {
      let removed = false;
      for (let i = 0; i < 80; i++) {
        try {
          await access(executable);
        } catch (error) {
          if (error.code !== 'ENOENT') throw error;
          removed = true;
          break;
        }
        await delay(100);
      }
      assert.ok(removed, 'deferred self-removal completes after manager exit');
    }
  }
  console.info('PASS deferred self-removal and newer installation protection.');
} finally {
  for (const lifecycle of instances)
    if (await lifecycle.read()) await lifecycle.run('stop').catch(() => {});
  relay.close();
  relay.closeAllConnections();
  const absolute = resolve(temp);
  assert.ok(absolute.startsWith(resolve(tmpdir()) + sep));
  await rm(absolute, { recursive: true, force: true });
}
