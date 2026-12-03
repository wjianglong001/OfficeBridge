import test from 'node:test';
import assert from 'node:assert/strict';
import { runInNewContext } from 'node:vm';
import {
  parseDoubaoModelCatalog,
  readDoubaoModels,
} from '../packages/agents/src/doubao-models.js';
import type { DoubaoRpc } from '../packages/agents/src/doubao-driver.js';
import { withApp } from '../packages/agents/vendor/doubao-cli/app.mjs';

const model = (id: string, extra: Record<string, unknown> = {}) => ({
  model_item_key: id,
  name: 'Fixture ' + id,
  item_id: 10001,
  conversation_mode_list: ['office'],
  show_task_tools: 1,
  model_extra_params: { provider_id: 'fixture' },
  reasoning_effort_config: {
    default_level: 4,
    option_list: [
      { level: 3, name: '低' },
      { level: 4, name: '中' },
      { level: 5, name: '高', disabled: true },
      { level: 0, name: '未知' },
    ],
  },
  ...extra,
});
const response = (config: Record<string, unknown>) => ({
  code: 0,
  data: {
    entry_list: [
      { action_type: 11, active_switch_conf: { switch_type: 1, ...config } },
    ],
  },
});
const v2 = (items: unknown[]) => ({
  use_menu_conf_v2: true,
  menu_conf_v2: {
    use_mode_model_list: true,
    model_list: { item_list: [model('wrong-global')] },
    mode_list: {
      item_list: [
        {
          mode_id: '1',
          conversation_mode_list: ['chat'],
          model_list: { item_list: [model('wrong-chat')] },
        },
        {
          mode_id: '3',
          conversation_mode_list: ['office'],
          show_task_tools: 1,
          model_list: { item_list: items },
        },
      ],
    },
  },
});

test('v2 catalog uses office membership and excludes upgrade, disabled and incompatible models', () => {
  const models = parseDoubaoModelCatalog(
    response(
      v2([
        model('allowed'),
        model('upgrade', { subscribe_config: { need_upgrade: true } }),
        model('legacy-upgrade-tag', { tag_list: [{ type: 3 }] }),
        model('disabled', { disabled: true }),
        model('no-tools', { show_task_tools: 0 }),
        model('chat-only', { conversation_mode_list: ['chat'] }),
        model('invalid', { model_extra_params: null }),
      ]),
    ),
  );
  assert.deepEqual(
    models.map((m) => m.id),
    ['allowed'],
  );
  assert.deepEqual(models[0]?.reasoningOptions, [
    { id: '3', name: '低' },
    { id: '4', name: '中' },
  ]);
  assert.equal(models[0]?.reasoningEffort, '4');
  assert.deepEqual(models[0]?.protocol, {
    key: 'allowed',
    ndt: 10001,
    provider: 'fixture',
  });
});

test('legacy catalog preserves explicit entitlement and provider metadata without inventing defaults', () => {
  const models = parseDoubaoModelCatalog(
    response({
      menu_conf: {
        item_list: [
          model('legacy', {
            model_extra_params: '{"provider_id":"vendor"}',
            reasoning_effort_config: {
              default_level: 9,
              option_list: [{ level: 3, name: '低' }],
            },
          }),
          model('entitled', {
            tag_list: [{ type: 3 }],
            subscribe_config: { need_upgrade: false },
          }),
          model('bad-extra', { model_extra_params: 'not json' }),
          model('bad-id', { item_id: '10001' }),
        ],
      },
    }),
  );
  assert.deepEqual(
    models.map((m) => m.id),
    ['legacy', 'entitled'],
  );
  assert.equal(models[0]?.protocol.provider, 'vendor');
  assert.equal(models[0]?.reasoningEffort, undefined);
});

test('catalog rejects failed or ambiguous responses and never falls back to a different mode', () => {
  assert.deepEqual(parseDoubaoModelCatalog(response(v2([]))), []);
  assert.throws(
    () =>
      parseDoubaoModelCatalog({ ...response(v2([model('ok')])), code: 401 }),
    /rejected/,
  );
  assert.throws(
    () =>
      parseDoubaoModelCatalog(
        response({
          use_menu_conf_v2: true,
          menu_conf: { item_list: [model('legacy')] },
        }),
      ),
    /invalid/,
  );
  assert.throws(
    () =>
      parseDoubaoModelCatalog(
        response(v2([model('duplicate'), model('duplicate', { item_id: 42 })])),
      ),
    /ambiguous/,
  );
  assert.deepEqual(
    parseDoubaoModelCatalog(response(v2([model('same'), model('same')]))).map(
      (m) => m.id,
    ),
    ['same'],
  );
});

test('model reader uses only one authenticated metadata request, strips account links, and never operates UI or sends a message', async () => {
  for (const http of [200, 403]) {
    let requests = 0,
      rpcResult = '';
    const payload = response(
      v2([
        model('live-fixture', {
          icon: { url: 'private-icon' },
          subscribe_config: {
            need_upgrade: false,
            jump_url: 'private-account-link',
          },
        }),
      ]),
    );
    const client: DoubaoRpc = {
      async evaluate(expression: string) {
        if (!expression.includes('/alice/slot/action_bar_v3/brief_list'))
          return {
            params: { aid: '582478', device_id: 'fixture-device' },
            clientEnvId: '',
            accountId: 'fixture-account',
          };
        assert.doesNotMatch(
          expression,
          /document\.|dispatchEvent|dispatchKeyEvent/,
        );
        const value = await runInNewContext(expression, {
          AbortSignal,
          fetch: async (url: string, options: any) => {
            requests++;
            assert.equal(
              new URL(url).pathname,
              '/alice/slot/action_bar_v3/brief_list',
            );
            assert.equal(options.credentials, 'include');
            assert.equal(options.redirect, 'error');
            assert.deepEqual(JSON.parse(options.body), {
              language_code: 'zh',
              bot_id: '7338286299411103781',
            });
            return {
              ok: http === 200,
              status: http,
              text: async () => JSON.stringify(payload),
            };
          },
        });
        rpcResult = JSON.stringify(value);
        return value;
      },
      async send() {
        throw new Error('No UI or model calls allowed');
      },
      subscribe() {
        return () => {};
      },
      close() {},
    };
    const read = () =>
      withApp({ id: 'doubao', aid: '582478', name: 'Doubao' }, () =>
        readDoubaoModels(client),
      );
    if (http === 200)
      assert.deepEqual(
        (await read()).map((m) => m.id),
        ['live-fixture'],
      );
    else await assert.rejects(read(), /HTTP 403/);
    assert.equal(requests, 1);
    assert.doesNotMatch(
      rpcResult,
      /private-account-link|private-icon|fixture-account|fixture-device/,
    );
  }
});
