import test from 'node:test';
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { mkdtemp, writeFile, mkdir, rm, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createServer } from 'node:http';
import { createBridgeServer } from '../apps/bridge/src/server.js';
import {
  DesktopLifecycle,
  profiles,
  sha256,
} from '../apps/bridge/src/desktop-lifecycle.js';
import type { AgentAdapter } from '../packages/agents/src/index.js';

test('a disconnected shutdown request falls back only to the recorded owned process', async () => {
  const root = await mkdtemp(join(tmpdir(), 'OfficeBridge stop '));
  const state = {
    edition: 'doubao',
    version: 'test',
    instance: '11111111-1111-1111-1111-111111111111',
    token: 'a'.repeat(64),
    sha256: 'b'.repeat(64),
    autostart: false,
    registered: false,
  };
  const service = createServer((request, response) => {
    if (request.url === '/api/v1/health')
      response.end(
        JSON.stringify({ service: 'office-bridge', status: 'ok', ...state }),
      );
    else request.socket.destroy();
  });
  service.listen(0, '127.0.0.1');
  await once(service, 'listening');
  const address = service.address();
  assert.ok(address && typeof address !== 'string');
  const calls: unknown[] = [];
  const lifecycle = new DesktopLifecycle('doubao', 'test', {
    localAppData: root,
    port: address.port,
    terminate: async (...args) => {
      calls.push(args);
      service.close();
      service.closeAllConnections();
      await once(service, 'close');
    },
  });
  try {
    await mkdir(lifecycle.root);
    await writeFile(
      join(lifecycle.root, 'installation.json'),
      JSON.stringify(state),
    );
    await assert.rejects(lifecycle.run('stop'), /缺少可核验/);
    assert.deepEqual(calls, []);
    await writeFile(
      join(lifecycle.root, 'runtime.json'),
      JSON.stringify({ pid: 12345, launchedAt: 123456789 }),
    );
    await lifecycle.run('stop');
    assert.deepEqual(calls, [[12345, lifecycle.executable, 123456789]]);
  } finally {
    service.close();
    service.closeAllConnections();
    await rm(root, { recursive: true, force: true });
  }
});

test('desktop editions expose only their own agents, UI and authenticated shutdown', async () => {
  for (const edition of ['doubao', 'standard'] as const) {
    const probes: string[] = [];
    let stopped = false;
    const adapters = ['codex', 'workbuddy', 'doubao'].map(
      (id) =>
        ({
          id,
          probe: async () => {
            probes.push(id);
            return { available: false };
          },
          dispose() {},
        }) as AgentAdapter,
    );
    const server = createBridgeServer({
      edition,
      adapters,
      lifecycle: {
        token: 'private-install-token',
        instance: 'fixture-instance',
        version: 'fixture-version',
        stop: () => {
          stopped = true;
        },
      },
    });
    server.listen(0, '127.0.0.1');
    await once(server, 'listening');
    const address = server.address();
    assert.ok(address && typeof address !== 'string');
    const base = `http://127.0.0.1:${address.port}`;
    try {
      const health: any = await (await fetch(base + '/api/v1/health')).json();
      assert.equal(health.edition, edition);
      assert.equal(health.version, 'fixture-version');
      assert.equal(
        JSON.stringify(health).includes('private-install-token'),
        false,
      );
      const agentReply: any = await (
        await fetch(base + '/api/v1/agents')
      ).json();
      const expected =
        edition === 'doubao' ? ['doubao'] : ['codex', 'workbuddy'];
      assert.deepEqual(
        agentReply.agents.map((agent: any) => agent.id),
        expected,
      );
      assert.deepEqual(probes, expected);
      const html = await (await fetch(base + '/wps/taskpane.html')).text();
      if (edition === 'doubao') {
        assert.match(html, /data-edition="doubao"/);
        assert.doesNotMatch(html, /<option value="(?:codex|workbuddy)"/);
      } else {
        assert.doesNotMatch(html, /<option value="doubao"/);
        assert.equal(
          (
            await fetch(base + '/api/v1/agents/doubao/connect', {
              method: 'POST',
            })
          ).status,
          404,
        );
      }
      assert.equal(
        (await fetch(base + '/api/v1/lifecycle/stop', { method: 'POST' }))
          .status,
        403,
      );
      assert.equal(stopped, false);
      assert.equal(
        (
          await fetch(base + '/api/v1/lifecycle/stop', {
            method: 'POST',
            headers: {
              'X-OfficeBridge-Lifecycle': 'private-install-token',
              Origin: 'http://untrusted.invalid',
            },
          })
        ).status,
        403,
      );
      assert.equal(stopped, false);
      assert.equal(
        (
          await fetch(base + '/api/v1/lifecycle/stop', {
            method: 'POST',
            headers: { 'X-OfficeBridge-Lifecycle': 'private-install-token' },
          })
        ).status,
        200,
      );
      await new Promise((resolve) => setImmediate(resolve));
      assert.equal(stopped, true);
    } finally {
      server.close();
      server.closeAllConnections();
    }
  }
});

test('desktop installation cannot overwrite an occupied port or unknown file, or accept a different product identity', async () => {
  const root = await mkdtemp(join(tmpdir(), 'OfficeBridge lifecycle '));
  const occupied = createServer((_request, response) => response.end('{}'));
  occupied.listen(0, '127.0.0.1');
  await once(occupied, 'listening');
  const address = occupied.address();
  assert.ok(address && typeof address !== 'string');
  const lifecycle = new DesktopLifecycle('doubao', 'test', {
    localAppData: root,
    port: address.port,
  });
  try {
    await assert.rejects(lifecycle.run('install'), /端口.*占用/);
    assert.equal(await lifecycle.read(), null);
    occupied.close();
    occupied.closeAllConnections();
    await once(occupied, 'close');
    const source = join(root, 'source.exe');
    await writeFile(source, 'fixture source');
    await writeFile(lifecycle.executable, 'not owned');
    const other = new DesktopLifecycle('doubao', 'test', {
      localAppData: root,
      port: address.port,
      sourceExe: source,
    });
    await assert.rejects(other.run('install'), /没有安装记录/);
    assert.equal(await readFile(lifecycle.executable, 'utf8'), 'not owned');
    await writeFile(
      join(lifecycle.root, 'installation.json'),
      JSON.stringify({ edition: 'standard', version: 'test' }),
    );
    await assert.rejects(lifecycle.read(), /身份不匹配/);
    assert.notEqual(profiles.doubao.port, profiles.standard.port);
    assert.notEqual(profiles.doubao.name, profiles.standard.name);
  } finally {
    occupied.close();
    occupied.closeAllConnections();
    await rm(root, { recursive: true, force: true });
  }
});

test('uninstall preserves unknown files and unrelated WPS registrations, and stops on unconfirmed removal', async () => {
  for (const refuse of [false, true]) {
    const root = await mkdtemp(join(tmpdir(), 'OfficeBridge uninstall '));
    const records = [
      {
        name: 'OtherAddin',
        addonType: 'et',
        enable: 'enable_dev',
        online: 'true',
        url: 'http://127.0.0.1:1234/',
      },
    ];
    let deployments = 0;
    const relay = createServer(async (request, response) => {
      if (request.url === '/publishlist') {
        response.end(JSON.stringify(records));
        return;
      }
      let body = '';
      for await (const chunk of request) body += chunk;
      const operation = JSON.parse(Buffer.from(body, 'base64').toString());
      assert.equal(operation.cmd, 'disable');
      assert.equal(operation.name, profiles.doubao.name);
      deployments++;
      if (!refuse) records.splice(1, 1);
      response.end('OK');
    });
    relay.listen(0, '127.0.0.1');
    await once(relay, 'listening');
    const address = relay.address();
    assert.ok(address && typeof address !== 'string');
    const free = createServer();
    free.listen(0, '127.0.0.1');
    await once(free, 'listening');
    const socket = free.address();
    assert.ok(socket && typeof socket !== 'string');
    free.close();
    await once(free, 'close');
    const startup: boolean[] = [];
    const lifecycle = new DesktopLifecycle('doubao', 'test', {
      localAppData: root,
      port: socket.port,
      relayBase: `http://127.0.0.1:${address.port}`,
      autostart: async (_name, _exe, enabled) => {
        startup.push(enabled);
      },
    });
    try {
      await mkdir(lifecycle.root);
      const bytes = Buffer.from('owned fixture executable');
      await writeFile(lifecycle.executable, bytes);
      await writeFile(join(lifecycle.root, 'keep.txt'), 'user-created');
      await writeFile(
        join(lifecycle.root, 'installation.json'),
        JSON.stringify({
          edition: 'doubao',
          version: 'test',
          instance: '11111111-1111-1111-1111-111111111111',
          token: 'a'.repeat(64),
          sha256: sha256(bytes),
          autostart: true,
          registered: true,
        }),
      );
      records.push({
        name: profiles.doubao.name,
        addonType: 'et',
        enable: 'enable_dev',
        online: 'true',
        url: `http://127.0.0.1:${socket.port}/wps/`,
      });
      if (refuse) {
        await assert.rejects(lifecycle.run('uninstall'), /状态.*不一致/);
        assert.ok(await lifecycle.read());
        assert.deepEqual(startup, []);
      } else {
        await lifecycle.run('uninstall');
        assert.equal(await lifecycle.read(), null);
        assert.deepEqual(startup, [false]);
      }
      assert.equal(deployments, 1);
      assert.equal(records[0]!.name, 'OtherAddin');
      assert.equal(
        await readFile(join(lifecycle.root, 'keep.txt'), 'utf8'),
        'user-created',
      );
    } finally {
      relay.close();
      relay.closeAllConnections();
      await rm(root, { recursive: true, force: true });
    }
  }
});
