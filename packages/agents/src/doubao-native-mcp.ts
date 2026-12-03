import { randomUUID } from 'node:crypto';
import { mkdtemp, rmdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { DoubaoRpc } from './doubao-driver.js';
import { tableTools } from './table-tools.js';
import { APP_MODULE_BOOTSTRAP } from '../vendor/doubao-cli/app-modules.mjs';
import { runtimeParameters } from '../vendor/doubao-cli/protocol.mjs';
import { withApp } from '../vendor/doubao-cli/app.mjs';

const app = { id: 'doubao', name: 'Doubao', aid: '582478' };
export interface NativeMcpEndpoint {
  url: string;
  headers: { name: string; value: string }[];
}

/** One owned connector and immutable tool catalog per sidebar session. */
export class DoubaoNativeMcp {
  private connectorId = '';
  private workspace = '';
  private sandboxId = '';
  private registration: Promise<void> | undefined;
  private toolsReady:
    | Promise<
        Array<{
          connectorId: string;
          mcpToolsList: Array<{
            name: string;
            description: string;
            inputSchema: string;
          }>;
        }>
      >
    | undefined;
  private closing = false;
  private closeTask: Promise<void> | undefined;
  constructor(
    private client: DoubaoRpc,
    private endpoint: NativeMcpEndpoint,
    private identity: () => Promise<void>,
  ) {}

  private async request(action: string, body: unknown) {
    await this.identity();
    const runtime = await withApp(app, () => runtimeParameters(this.client));
    const url =
      'https://www.doubao.com/alice/office/skills/manage/connector/' +
      action +
      '?' +
      runtime.query;
    const result = await this.client.evaluate(`(async () => {
      if (localStorage.getItem('flow_tea_user_id') !== ${JSON.stringify(runtime.accountId)}) throw Error('account_changed');
      const response = await fetch(${JSON.stringify(url)}, {
        method: 'POST', credentials: 'include', headers: {'content-type':'application/json'},
        body: ${JSON.stringify(JSON.stringify(body))}, signal: AbortSignal.timeout(10000)
      });
      if (!response.ok) throw Error('connector_request_failed');
      const result = await response.json();
      if (localStorage.getItem('flow_tea_user_id') !== ${JSON.stringify(runtime.accountId)}) throw Error('account_changed');
      return result;
    })()`);
    if (!result || result.code !== 0)
      throw new Error('豆包 MCP 连接器接口未确认成功。');
    return result.data;
  }

  private async register() {
    const endpoint = new URL(this.endpoint.url);
    if (
      endpoint.protocol !== 'http:' ||
      endpoint.hostname !== '127.0.0.1' ||
      endpoint.pathname !== '/mcp'
    )
      throw new Error('MCP 工具地址必须属于本机办公桥。');
    const created = await this.request('create_personal', {
      name: 'OfficeBridge session ' + randomUUID(),
      mcp_config: {
        transport_type: 1,
        endpoint: this.endpoint.url,
        headers: Object.fromEntries(
          this.endpoint.headers.map((h) => [h.name, h.value]),
        ),
      },
    });
    const id = created?.connector?.connector_id;
    if (typeof id !== 'string' || !id)
      throw new Error('豆包未返回 MCP 连接器编号。');
    this.connectorId = id;
    if (this.closing) throw new Error('MCP 会话已关闭。');
    await this.client.evaluate(
      'window.neotix.taskMode.runtime.triggerUpdate()',
    );
  }

  async warmup() {
    await this.identity();
    if (this.closing) throw new Error('MCP 会话已关闭。');
    this.toolsReady ??= this.discoverTools();
    return this.toolsReady;
  }

  private async discoverTools() {
    this.registration ??= this.register();
    await this.registration;
    const deadline = Date.now() + 15000;
    let tools: any[] | undefined;
    while (!tools) {
      await this.identity();
      if (this.closing || Date.now() >= deadline)
        throw new Error('豆包 MCP 工具未就绪，请新建对话重试。');
      const result = await this.client.evaluate(`(async () => {
        const {connectors} = await window.neotix.mcp.getAllTools();
        const entry = connectors.find(item => item.connectorId === ${JSON.stringify(this.connectorId)});
        if (!entry) return null;
        const parsed = JSON.parse(entry.toolsJson);
        return Array.isArray(parsed) ? parsed : parsed.tools;
      })()`);
      if (Array.isArray(result)) tools = result;
      else await new Promise((resolve) => setTimeout(resolve, 250));
    }
    const names = tools.map((tool) => tool.name).sort();
    if (
      JSON.stringify(names) !==
      JSON.stringify(tableTools.map((tool) => tool.name).sort())
    )
      throw new Error('豆包加载的 MCP 工具清单与办公桥不匹配。');
    return [
      {
        connectorId: this.connectorId,
        mcpToolsList: tools.map((tool) => ({
          name: tool.name,
          description: tool.description || '',
          inputSchema: JSON.stringify(tool.inputSchema || {}),
        })),
      },
    ];
  }

  async prepare(conversationId?: string) {
    const localConnectors = await this.warmup();
    if (this.closing) throw new Error('MCP 会话已关闭。');
    this.workspace ||= await mkdtemp(join(tmpdir(), 'OfficeBridge-MCP-'));
    const localMessageId = randomUUID();
    const localConversationId = 'officebridge_' + randomUUID();
    const sendContext = conversationId
      ? { conversationId, localMessageId }
      : { localConversationId, localMessageId };
    if (!this.sandboxId) {
      await this.identity();
      const sandbox = await this.client.evaluate(`(async () => {
        ${APP_MODULE_BOOTSTRAP}
        let timer;
        try {
          const req = await Promise.race([
            new Promise(resolve => desktopChunks().push([['officebridge_mcp_' + crypto.randomUUID()], {}, resolve])),
            new Promise((_, reject) => {timer=setTimeout(()=>reject(Error('module_runtime_timeout')),2000)})
          ]);
          const runtime = await window.neotix.taskMode.runtime.queryRuntimeInfo({env:true});
          const prepare = appModule(req, 'sandbox').H;
          const result = await prepare({cwd:${JSON.stringify(this.workspace)},envId:runtime?.env?.environmentId || '',from:'main',
            globalSkillPath:'',projectFolders:[],sandboxAuthType:0,sendContext:${JSON.stringify(sendContext)}});
          return {sandboxId:result?.sandboxId};
        } finally {clearTimeout(timer)}
      })()`);
      if (!sandbox?.sandboxId || typeof sandbox.sandboxId !== 'string')
        throw new Error('豆包未确认本次 MCP 执行环境。');
      this.sandboxId = sandbox.sandboxId;
    }
    if (this.closing) throw new Error('MCP 会话已关闭。');
    return {
      localConnectors,
      sandboxId: this.sandboxId,
      workspace: this.workspace,
      sharedFolderPath: [],
      localConversationId,
      localMessageId,
    };
  }

  close() {
    this.closing = true;
    this.closeTask ??= this.cleanup();
    return this.closeTask;
  }
  private async cleanup() {
    await this.toolsReady?.catch(() => {});
    await this.registration?.catch(() => {});
    try {
      if (this.connectorId) {
        await this.request('disconnect', {
          connector_id: this.connectorId,
          skill_type: 1,
        });
        const list = await this.request('list_by_user', {
          keyword: 'OfficeBridge session',
          page_size: 100,
          page_token: '',
        });
        if (
          !Array.isArray(list?.items) ||
          list.has_more ||
          list.items.some(
            (item: any) =>
              item.connector_id === this.connectorId && item.enabled !== false,
          )
        )
          throw new Error(
            '豆包 MCP 连接器清理尚未确认，请在豆包连接器中移除本次 OfficeBridge session。',
          );
        await this.client.evaluate(
          'window.neotix.taskMode.runtime.triggerUpdate()',
        );
        this.connectorId = '';
      }
    } finally {
      if (this.workspace) await rmdir(this.workspace).catch(() => {});
    }
  }
}
