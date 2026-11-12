import assert from 'node:assert/strict';
import test from 'node:test';
import { createContext, runInContext } from 'node:vm';
import { DoubaoAdapter } from '../packages/agents/src/doubao.js';
import { loadWpsHost } from './wps-fixture.js';
import type { AgentEvent } from '../packages/agents/src/index.js';
import type { NativeMcpEndpoint } from '../packages/agents/src/doubao-native-mcp.js';
import { APP_MODULE_BOOTSTRAP } from '../packages/agents/vendor/doubao-cli/app-modules.mjs';

async function rpc(endpoint: NativeMcpEndpoint, method: string, params = {}) {
  const response = await fetch(endpoint.url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      ...Object.fromEntries(endpoint.headers.map((h) => [h.name, h.value])),
    },
    body: JSON.stringify({ jsonrpc: '2.0', id: 1, method, params }),
  });
  assert.equal(response.status, 200);
  return ((await response.json()) as any).result;
}

test('native MCP stages a plan through HTTP tools in one send and never applies before user confirmation', async () => {
  const host = await loadWpsHost({ Data: [[' name ']] });
  host.select(1, 1);
  const workbook = host.clone(host.host.beginRead('context'));
  let endpoint!: NativeMcpEndpoint;
  let sends = 0;
  const adapter = new DoubaoAdapter({
    nativeMcp: true,
    connect: async (mcp) => {
      assert.ok(mcp);
      endpoint = mcp;
      return {
        conversationId: undefined,
        async send(text) {
          sends++;
          const body = JSON.parse(text);
          assert.equal(body.tools, undefined);
          assert.ok(!body.instructions.includes('每次回复仅返回一个 JSON'));
          await rpc(endpoint, 'initialize');
          assert.equal((await rpc(endpoint, 'tools/list')).tools.length, 17);
          const result = await rpc(endpoint, 'tools/call', {
            name: 'officebridge_propose_edits',
            arguments: {
              edits: [
                {
                  rangeId: workbook.ranges[0].id,
                  row: 0,
                  column: 0,
                  value: 'name',
                },
              ],
            },
          });
          assert.ok(!result.isError);
          return {
            conversationId: '7333333333333',
            runId: '8333333333333',
            text: '清理方案已生成，请点击应用。',
          };
        },
        async cancel() {
          return true;
        },
        close() {},
      };
    },
  });
  const { id } = await adapter.openConversation();
  try {
    const events: AgentEvent[] = [];
    for await (const event of adapter.run({
      requestId: 'test',
      prompt: '去空格',
      workbook,
      conversationId: id,
      signal: new AbortController().signal,
      hostTool: async (name, args) =>
        host.clone(host.host.executeQuery(workbook.snapshotId, name, args)),
    }))
      events.push(event);
    assert.equal(sends, 1);
    assert.equal(events.at(-1)?.type, 'complete');
    const proposal = events.find((e) => e.type === 'proposal');
    assert.ok(proposal?.type === 'proposal');
    assert.equal(host.sheets[0].Cells.Item(1, 1).Value2, ' name ');
    host.host.apply(proposal.plan);
    assert.equal(host.sheets[0].Cells.Item(1, 1).Value2, 'name');
    assert.equal(
      (
        await rpc(endpoint, 'tools/call', {
          name: 'officebridge_list_ranges',
          arguments: {},
        })
      ).isError,
      true,
    );
  } finally {
    await adapter.closeConversation(id);
    adapter.dispose();
  }
});

test('native MCP host failure stops further reads and discards proposals with the original cause', async () => {
  const host = await loadWpsHost();
  host.select(1, 1);
  const workbook = host.clone(host.host.beginRead('context'));
  let calls = 0;
  const adapter = new DoubaoAdapter({
    nativeMcp: true,
    connect: async (endpoint) => ({
      conversationId: undefined,
      async send() {
        const call = {
          name: 'officebridge_read_range',
          arguments: { rangeId: workbook.ranges[0].id },
        };
        assert.equal((await rpc(endpoint!, 'tools/call', call)).isError, true);
        assert.equal((await rpc(endpoint!, 'tools/call', call)).isError, true);
        return {
          conversationId: '7333333333333',
          runId: '8333333333333',
          text: 'must not complete',
        };
      },
      async cancel() {
        return true;
      },
      close() {},
    }),
  });
  const { id } = await adapter.openConversation();
  try {
    const events: AgentEvent[] = [];
    for await (const event of adapter.run({
      requestId: 'test',
      prompt: '读取',
      workbook,
      conversationId: id,
      signal: new AbortController().signal,
      hostTool: async () => {
        calls++;
        throw Error('synthetic WPS read failed');
      },
    }))
      events.push(event);
    assert.equal(calls, 1);
    assert.ok(
      !events.some((e) => e.type === 'proposal' || e.type === 'complete'),
    );
    const error = events.find((e) => e.type === 'error');
    assert.ok(error?.type === 'error');
    assert.match(error.message, /synthetic WPS read failed/);
  } finally {
    await adapter.closeConversation(id);
    adapter.dispose();
  }
});

test('module discovery supports renamed registries and string module ids without reading unrelated getters', () => {
  const modules = {
    'binding-new': function () {
      return 'cua.local_file.sandbox_instance.update_conversation';
    },
    'sandbox-new': function () {
      return 'resolvedSharedFolders sandboxAuthType globalSkillPath';
    },
  };
  const require = (id: string) => {
    assert.equal(id, 'sandbox-new');
    return { renamed: () => ({ sandboxId: 'synthetic' }) };
  };
  require.m = modules;
  const registry: any[] = [[[1], modules]];
  registry.push = function (...items: any[]) {
    items.forEach((item) => item[2]?.(require));
    return this.length;
  };
  const window: any = { future_registry_name: registry, irrelevant: [] };
  Object.defineProperty(window, 'unrelated', {
    get() {
      throw Error('must not inspect getters');
    },
    enumerable: true,
  });
  const context = createContext({ window, require });
  runInContext(APP_MODULE_BOOTSTRAP, context);
  assert.equal(runInContext('desktopChunks()', context), registry);
  assert.equal(
    runInContext('appModule(require,"sandbox").H().sandboxId', context),
    'synthetic',
  );
  window.ambiguous = Object.assign([...registry], { push: registry.push });
  assert.throws(() => runInContext('desktopChunks()', context), /ambiguous/);
});
