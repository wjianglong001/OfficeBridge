import assert from 'node:assert/strict';
import { request } from 'node:http';
import { once } from 'node:events';
import test from 'node:test';
import { createBridgeServer } from '../apps/bridge/src/server.js';
import { fakeAdapter } from './fixtures.js';
import { loadWpsHost } from './wps-fixture.js';
import { DoubaoAdapter } from '../packages/agents/src/doubao.js';

test('Doubao settings updates address an existing owned conversation without closing or replacing it', async (t) => {
  let opens = 0;
  let closes = 0;
  let selected = '';
  const adapter = new DoubaoAdapter({
    fastPlanning: true,
    connect: async () => {
      opens++;
      return {
        conversationId: undefined,
        async selectModel(id, effort) {
          if (id !== 'other' || effort !== '4') throw new Error('模型不可用');
          selected = id;
          return 'Other model';
        },
        get reasoningEffortName() {
          return selected ? '中' : undefined;
        },
        async send() {
          throw new Error('must not send a model request');
        },
        async cancel() {
          return true;
        },
        close() {
          closes++;
        },
      };
    },
  });
  const server = createBridgeServer({ adapters: [adapter, fakeAdapter] });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => {
    server.close();
    server.closeAllConnections();
  });
  const address = server.address();
  assert.ok(address && typeof address === 'object');
  const base = `http://127.0.0.1:${address.port}/api/v1`;
  const { token } = (await (await fetch(base + '/session')).json()) as {
    token: string;
  };
  const post = (path: string, body: object, sessionToken = token) =>
    fetch(base + path, {
      method: 'POST',
      headers: {
        Origin: new URL(base).origin,
        'Content-Type': 'application/json',
        'X-OfficeBridge-Token': sessionToken,
      },
      body: JSON.stringify(body),
    });
  const { id } = (await (
    await post('/conversations', { agentId: 'doubao' })
  ).json()) as { id: string };
  const codex = (await (
    await post('/conversations', { agentId: 'codex' })
  ).json()) as { id: string };
  assert.equal(
    (
      await post(
        '/conversations/settings',
        { id, operationType: 'data-entry' },
        'invalid',
      )
    ).status,
    401,
  );
  assert.equal(
    (
      await post('/conversations/settings', {
        id: codex.id,
        operationType: 'data-entry',
      })
    ).status,
    404,
  );
  assert.equal(
    (
      await post('/conversations/settings', {
        id,
        operationType: 'data-entry',
        modelId: 'invalid',
      })
    ).status,
    503,
  );
  const model = await post('/conversations/settings', {
    id,
    modelId: 'other',
    reasoningEffort: '4',
  });
  assert.equal(model.status, 200);
  assert.deepEqual(await model.json(), {
    id,
    operationType: 'auto',
    modelName: 'Other model',
    reasoningEffortName: '中',
  });
  const type = await post('/conversations/settings', {
    id,
    operationType: 'data-entry',
  });
  assert.deepEqual(await type.json(), { id, operationType: 'data-entry' });
  assert.equal(selected, 'other');
  assert.equal(opens, 1);
  assert.equal(closes, 0);
  await post('/conversations/close', { id });
  assert.equal(closes, 1);
  assert.equal(
    (await post('/conversations/settings', { id, operationType: 'auto' }))
      .status,
    404,
  );
});

test('bridge serves health and assets without exposing execution or cross-origin access', async (t) => {
  const server = createBridgeServer({ adapter: fakeAdapter });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(
    () =>
      new Promise<void>((resolve, reject) => {
        server.close((error) => (error ? reject(error) : resolve()));
        server.closeAllConnections();
      }),
  );
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  const base = `http://127.0.0.1:${address.port}`;

  const health = await fetch(`${base}/api/v1/health`);
  assert.equal(health.status, 200);
  assert.deepEqual(await health.json(), {
    service: 'office-bridge',
    status: 'ok',
    protocolVersion: '0.6.0',
  });
  const agents = await fetch(`${base}/api/v1/agents`);
  const body = (await agents.json()) as { agents: { status: string }[] };
  assert.equal(body.agents.length, 5);
  assert.equal(body.agents[0]?.status, 'ready');
  assert.ok(
    body.agents.slice(1).every((agent) => agent.status === 'not_implemented'),
  );

  const page = await fetch(`${base}/wps/taskpane.html`);
  assert.match(await page.text(), /OfficeBridge/);
  assert.match(page.headers.get('content-type') ?? '', /text\/html/);
  const bootstrap = await fetch(`${base}/wps/index.html`);
  assert.equal(bootstrap.status, 200);
  assert.match(await bootstrap.text(), /src="\.\/main.js"/);
  const installer = await fetch(`${base}/wps/install.html`);
  assert.equal(installer.status, 200);
  const installerHtml = await installer.text();
  assert.ok(installerHtml.includes(`${base}/wps/`));
  assert.ok(installerHtml.includes('"name":"OfficeBridge"'));
  assert.ok(!installerHtml.includes('PUBLISH_REPLACE_STRING'));
  assert.ok(!installerHtml.includes('SERVERID_REPLEASE_STRING'));
  assert.ok(!installerHtml.includes('onclick="ClearAll()"'));
  assert.match(
    installer.headers.get('content-security-policy') ?? '',
    /127\.0\.0\.1:58890/,
  );
  assert.ok(
    !page.headers.get('content-security-policy')?.includes('unsafe-inline'),
  );
  assert.equal(
    (
      await fetch(`${base}/api/v1/health`, {
        headers: { Origin: 'https://example.com' },
      })
    ).status,
    403,
  );
  assert.equal(
    (await fetch(`${base}/api/v1/health`, { method: 'POST', body: '{}' }))
      .status,
    405,
  );
  assert.equal((await fetch(`${base}/wps/%2e%2e/package.json`)).status, 404);
  assert.equal((await fetch(`${base}/api/v1/execute`)).status, 404);

  const invalidHostStatus = await new Promise<number | undefined>(
    (resolve, reject) => {
      const req = request(
        `${base}/api/v1/health`,
        { headers: { Host: 'example.com' } },
        (res) => {
          res.resume();
          res.on('end', () => resolve(res.statusCode));
        },
      );
      req.on('error', reject);
      req.end();
    },
  );
  assert.equal(invalidHostStatus, 403);
});

test('each conversation routes to its chosen Agent and a failed switch preserves its previous owner', async (t) => {
  const seen: string[] = [],
    closed: string[] = [];
  let failWorkBuddy = false,
    count = 0;
  const make = (id: 'codex' | 'workbuddy') => ({
    ...fakeAdapter,
    id,
    async openConversation() {
      if (id === 'workbuddy' && failWorkBuddy) throw new Error('unavailable');
      return { id: `${id}-${++count}` };
    },
    async closeConversation(conversationId: string) {
      closed.push(conversationId);
    },
    async *run(request: any) {
      seen.push(`${id}:${request.conversationId}`);
      yield { type: 'complete' as const };
    },
  });
  const server = createBridgeServer({
    adapters: [make('codex'), make('workbuddy')],
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => {
    server.closeAllConnections();
    server.close();
  });
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  const base = `http://127.0.0.1:${address.port}`;
  const { token } = (await (
    await fetch(`${base}/api/v1/session`)
  ).json()) as any;
  const post = (path: string, body: unknown) =>
    fetch(base + path, {
      method: 'POST',
      headers: {
        Origin: base,
        'Content-Type': 'application/json',
        'X-OfficeBridge-Token': token,
      },
      body: JSON.stringify(body),
    });
  const agents = (await (await fetch(`${base}/api/v1/agents`)).json()) as any;
  assert.equal(
    agents.agents.find((a: any) => a.id === 'workbuddy').status,
    'ready',
  );
  const first = (await (
    await post('/api/v1/conversations', { agentId: 'codex' })
  ).json()) as any;
  const model = await loadWpsHost();
  const workbook = model.clone(model.host.capture('sheet'));
  const run = async (id: string) => {
    const response = await post('/api/v1/run', {
      conversationId: id,
      prompt: 'test',
      workbook,
    });
    await response.text();
    return response.status;
  };
  failWorkBuddy = true;
  assert.equal(
    (
      await post('/api/v1/conversations', {
        id: first.id,
        agentId: 'workbuddy',
      })
    ).status,
    503,
  );
  assert.equal(await run(first.id), 200);
  assert.deepEqual(closed, []);
  failWorkBuddy = false;
  const second = (await (
    await post('/api/v1/conversations', { id: first.id, agentId: 'workbuddy' })
  ).json()) as any;
  assert.equal(second.agentId, 'workbuddy');
  assert.deepEqual(closed, [first.id]);
  assert.equal(await run(second.id), 200);
  assert.equal(await run(second.id), 200);
  assert.equal(await run(first.id), 410);
  assert.deepEqual(seen, [
    `codex:${first.id}`,
    `workbuddy:${second.id}`,
    `workbuddy:${second.id}`,
  ]);
  assert.equal(
    (
      await post('/api/v1/conversations', {
        id: second.id,
        agentId: 'claude-code',
      })
    ).status,
    400,
  );
  assert.equal(await run(second.id), 200);
  await post('/api/v1/conversations/close', { id: second.id });
  assert.equal(closed.at(-1), second.id);
});

test('conversation lifecycle is authenticated, replacement failures preserve the old conversation and closed IDs cannot run', async (t) => {
  const live = new Set<string>(),
    closed: string[] = [],
    requests: any[] = [];
  let count = 0,
    failOpen = false,
    disposed = false;
  const adapter = {
    ...fakeAdapter,
    async openConversation() {
      if (failOpen) throw new Error('agent unavailable');
      const id = 'conversation-' + ++count;
      live.add(id);
      return { id };
    },
    async closeConversation(id: string) {
      live.delete(id);
      closed.push(id);
    },
    dispose() {
      disposed = true;
      live.clear();
    },
    async *run(request: any) {
      requests.push(request);
      assert.ok(live.has(request.conversationId));
      yield { type: 'complete' as const };
    },
  };
  const server = createBridgeServer({ adapter });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => {
    server.closeAllConnections();
    server.close();
  });
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  const base = `http://127.0.0.1:${address.port}`;
  const { token } = (await (
    await fetch(`${base}/api/v1/session`)
  ).json()) as any;
  const headers = {
    Origin: base,
    'Content-Type': 'application/json',
    'X-OfficeBridge-Token': token,
  };
  const post = (path: string, body: unknown, custom = headers) =>
    fetch(base + path, {
      method: 'POST',
      headers: custom,
      body: JSON.stringify(body),
    });
  assert.equal(
    (
      await post(
        '/api/v1/conversations',
        {},
        { ...headers, 'X-OfficeBridge-Token': 'wrong' },
      )
    ).status,
    401,
  );
  assert.equal(count, 0);
  const first = (await (await post('/api/v1/conversations', {})).json()) as any;
  const model = await loadWpsHost();
  const workbook = model.clone(model.host.capture('sheet'));
  const run = async (id: string, feedback = '') => {
    const response = await post('/api/v1/run', {
      prompt: 'continue',
      workbook,
      conversationId: id,
      operationFeedback: feedback,
    });
    await response.text();
    return response.status;
  };
  assert.equal(await run(first.id), 200);
  assert.equal(await run(first.id, 'applied'), 200);
  assert.equal(count, 1);
  assert.equal(requests[0].conversationId, requests[1].conversationId);
  assert.equal(requests[1].operationFeedback, 'applied');
  assert.equal(requests[1].history, undefined);
  failOpen = true;
  assert.equal(
    (await post('/api/v1/conversations', { id: first.id })).status,
    503,
  );
  assert.equal(await run(first.id), 200);
  assert.deepEqual(closed, []);
  failOpen = false;
  const second = (await (
    await post('/api/v1/conversations', { id: first.id })
  ).json()) as any;
  assert.notEqual(first.id, second.id);
  assert.deepEqual(closed, [first.id]);
  assert.equal(await run(first.id), 410);
  assert.equal(await run(second.id), 200);
  assert.equal(
    (await post('/api/v1/conversations/close', { id: second.id })).status,
    200,
  );
  assert.equal(await run(second.id), 410);
  server.closeAllConnections();
  await new Promise<void>((resolve) => server.close(() => resolve()));
  assert.ok(disposed);
});

test('Doubao model catalog requires same-origin authentication and passes selection through conversation creation', async (t) => {
  let selected: string | undefined;
  let selectedEffort: string | undefined;
  let listed = 0;
  const adapter = {
    ...fakeAdapter,
    id: 'doubao' as const,
    async listModels() {
      listed++;
      return [{ id: 'live-model', name: 'Live model' }];
    },
    async openConversation(
      _replace?: string,
      modelId?: string,
      reasoningEffort?: string,
    ) {
      selected = modelId;
      selectedEffort = reasoningEffort;
      return { id: 'model-chat', modelName: 'Live model' };
    },
  };
  const server = createBridgeServer({ adapters: [adapter] });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => {
    server.closeAllConnections();
    server.close();
  });
  const address = server.address();
  assert.ok(address && typeof address !== 'string');
  const base = `http://127.0.0.1:${address.port}`;
  const path = base + '/api/v1/agents/doubao/models';
  assert.equal((await fetch(path)).status, 405);
  assert.equal((await fetch(path, { method: 'POST', body: '{}' })).status, 401);
  const { token } = (await (await fetch(base + '/api/v1/session')).json()) as {
    token: string;
  };
  const headers = {
    Origin: base,
    'Content-Type': 'application/json',
    'X-OfficeBridge-Token': token,
  };
  const response = await fetch(path, { method: 'POST', headers, body: '{}' });
  assert.equal(response.status, 200);
  assert.deepEqual(await response.json(), {
    models: [{ id: 'live-model', name: 'Live model' }],
  });
  assert.equal(listed, 1);
  const created = await fetch(base + '/api/v1/conversations', {
    method: 'POST',
    headers,
    body: JSON.stringify({
      agentId: 'doubao',
      modelId: 'live-model',
      reasoningEffort: '3',
    }),
  });
  assert.equal(created.status, 200);
  assert.equal(selected, 'live-model');
  assert.equal(selectedEffort, '3');
  assert.equal(
    ((await created.json()) as { modelName: string }).modelName,
    'Live model',
  );
  const invalid = await fetch(base + '/api/v1/conversations', {
    method: 'POST',
    headers,
    body: JSON.stringify({ agentId: 'codex', modelId: 'live-model' }),
  });
  assert.equal(invalid.status, 400);
  for (const input of [
    { agentId: 'doubao', reasoningEffort: '3' },
    { agentId: 'doubao', modelId: 'live-model', reasoningEffort: 3 },
    { agentId: 'doubao', modelId: 'live-model', reasoningEffort: '' },
    { agentId: 'codex', reasoningEffort: '3' },
  ]) {
    const response = await fetch(base + '/api/v1/conversations', {
      method: 'POST',
      headers,
      body: JSON.stringify(input),
    });
    assert.equal(response.status, 400);
  }
});
