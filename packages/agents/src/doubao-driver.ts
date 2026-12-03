import { createHash } from 'node:crypto';
import {
  DoubaoModelCatalogUnavailableError,
  readDoubaoModels,
  type DoubaoModel,
} from './doubao-models.js';
import {
  DoubaoCdp,
  doubaoEndpoint,
  findDoubaoTarget,
  DoubaoDiscoveryError,
} from './doubao-cdp.js';
import { withApp } from '../vendor/doubao-cli/app.mjs';
import {
  AUTOMATIC_MODEL_PROTOCOL,
  runtimeParameters,
  sendChatCompletion,
  switchConversationModel,
} from '../vendor/doubao-cli/protocol.mjs';
import { readTurn, stopTurn } from '../vendor/doubao-cli/turns.mjs';
import {
  DoubaoNativeMcp,
  type NativeMcpEndpoint,
} from './doubao-native-mcp.js';

export interface DoubaoDriver {
  readonly conversationId: string | undefined;
  listModels?(): Promise<DoubaoModel[]>;
  prepareDefaultModel?(): Promise<string>;
  selectModel?(id: string, reasoningEffort?: string): Promise<string>;
  readonly reasoningEffortName?: string | undefined;
  warmup?(): Promise<void>;
  send(
    message: string,
    conversationId?: string,
  ): Promise<{
    conversationId: string;
    runId: string;
    text: string;
    readbackMs?: number;
    prepareMs?: number;
    completionMs?: number;
    confirmationMs?: number;
  }>;
  cancel(): Promise<boolean>;
  close(): void | Promise<void>;
}
export type DoubaoRpc = Pick<
  DoubaoCdp,
  'evaluate' | 'send' | 'subscribe' | 'close'
>;

const identityExpression = `(() => {
  if (!['doubao:', 'chrome:'].includes(location.protocol) || location.hostname !== 'doubao-chat' || !/^\\/chat(?:\\/|$)/.test(location.pathname)) return null;
  const account = localStorage.getItem('flow_tea_user_id');
  if (!account || account === '0') return { error: 'not_logged_in' };
  if (typeof fetch !== 'function' || typeof TextDecoder !== 'function' ||
    typeof AbortController !== 'function' || typeof AbortSignal?.timeout !== 'function')
    return { error: 'runtime_unavailable' };
  return { account };
})()`;

export class DoubaoSetupError extends Error {
  override name = 'DoubaoSetupError';
}

// Explicit context: neither the upstream app scanner nor its CLI is loaded.
const app = {
  id: 'doubao',
  name: 'Doubao',
  scheme: 'doubao',
  aid: '582478',
  profile: 'Default',
  dataDir: '',
};
export const doubaoCloudContext = Object.freeze({
  runtime: 'cloud',
  projectId: '',
  previousProjectId: '',
  previousAgentParam: { runtime_type: 1 },
  projectContext: {},
});

async function fingerprint(client: DoubaoRpc) {
  const identity = await client.evaluate(identityExpression);
  if (identity?.error === 'runtime_unavailable')
    throw new DoubaoSetupError(
      '豆包客户端缺少请求或流式读取能力，请更新客户端后重新连接。',
    );
  if (!identity || typeof identity.account !== 'string' || !identity.account)
    throw new DoubaoSetupError('请打开豆包主对话窗口并完成登录，再重新连接。');
  return createHash('sha256').update(identity.account).digest('hex');
}

class NativeDoubaoDriver implements DoubaoDriver {
  private model: DoubaoModel | undefined;
  private receipt: any;
  private nativeId: string | undefined;
  private closed = false;
  private active = false;
  private selectingModel = false;
  private inFlight = false;
  private stopping: Promise<boolean> | undefined;
  private nativeMcp: DoubaoNativeMcp | undefined;
  private cancelled = false;
  constructor(
    private client: DoubaoRpc,
    private account: string,
    mcp?: NativeMcpEndpoint,
  ) {
    if (mcp)
      this.nativeMcp = new DoubaoNativeMcp(client, mcp, async () => {
        if ((await fingerprint(client)) !== account)
          throw new Error('account_changed');
      });
  }
  get conversationId() {
    return this.nativeId;
  }

  async listModels(timeoutMs?: number) {
    await this.identity();
    const models = await withApp(app, () =>
      readDoubaoModels(this.client, timeoutMs),
    );
    await this.identity();
    return models;
  }

  async prepareDefaultModel() {
    if (this.nativeId || this.active || this.model)
      throw new Error('默认模型只能在新会话准备时设置。');
    let models: DoubaoModel[];
    try {
      models = await this.listModels(3000);
    } catch (error) {
      if (!(error instanceof DoubaoModelCatalogUnavailableError)) throw error;
      await this.identity();
      return '自动';
    }
    const model = models.find(
      (item) => item.id === AUTOMATIC_MODEL_PROTOCOL.key,
    );
    const low = model?.reasoningOptions?.find((option) => option.name === '低');
    this.model = model && low ? { ...model, reasoningEffort: low.id } : model;
    return model?.name ?? '自动';
  }

  get reasoningEffortName() {
    return this.model?.reasoningOptions?.find(
      (option) => option.id === this.model?.reasoningEffort,
    )?.name;
  }

  async selectModel(id: string, reasoningEffort?: string) {
    if (this.active || this.inFlight || this.selectingModel)
      throw new Error('请等待当前豆包任务或模型切换完成。');
    this.selectingModel = true;
    try {
      const model = (await this.listModels()).find((item) => item.id === id);
      if (!model) throw new Error('这个模型当前不可选，请刷新豆包模型列表。');
      if (
        reasoningEffort !== undefined &&
        !model.reasoningOptions?.some((option) => option.id === reasoningEffort)
      )
        throw new Error(
          '这个模型当前不支持所选推理强度，请刷新模型列表后重选。',
        );
      const selected =
        reasoningEffort === undefined ? model : { ...model, reasoningEffort };
      if (this.nativeId) {
        try {
          await withApp(app, () =>
            switchConversationModel(
              this.client,
              this.nativeId!,
              selected.id,
              selected.reasoningEffort,
            ),
          );
        } catch {
          throw new Error(
            '豆包未确认当前对话的模型切换，请核对可用模型后重试。',
          );
        }
        await this.identity();
      }
      this.model = selected;
      return selected.name;
    } finally {
      this.selectingModel = false;
    }
  }

  private async identity() {
    if (this.closed || (await fingerprint(this.client)) !== this.account)
      throw new Error('account_changed');
  }

  async warmup() {
    await this.identity();
    await this.nativeMcp?.warmup();
    await this.identity();
  }

  private async completedReply(runId: string, wait = false) {
    let readbackMs = 0;
    await this.identity();
    if (!this.nativeId || !/^\d{12,24}$/.test(runId))
      throw new Error('native_reply_not_confirmed');
    const deadline = Date.now() + (wait ? 90000 : 10000);
    let stored: any;
    do {
      if (this.cancelled || this.closed) throw new Error('cancelled');
      const readStarted = performance.now();
      ({ result: stored } = await withApp(app, () =>
        readTurn(this.client, this.nativeId!, {
          runId,
          receipt: this.receipt,
          deadline,
        }),
      ));
      readbackMs += performance.now() - readStarted;
      if (
        !wait ||
        !['running', 'waiting_input'].includes(stored.status) ||
        Date.now() >= deadline
      )
        break;
      await new Promise((resolve) => setTimeout(resolve, 500));
    } while (true);
    await this.identity();
    if (
      stored?.conversationId !== this.nativeId ||
      stored?.runId !== runId ||
      stored?.status !== 'completed' ||
      typeof stored?.reply?.text !== 'string' ||
      !stored.reply.text.trim()
    )
      throw new Error('native_reply_not_confirmed');
    this.inFlight = false;
    return {
      conversationId: this.nativeId,
      runId,
      text: stored.reply.text,
      readbackMs: Math.round(readbackMs),
    };
  }

  async send(message: string, conversationId?: string) {
    if (
      this.selectingModel ||
      this.active ||
      this.closed ||
      this.nativeId !== conversationId
    )
      throw new Error('native_conversation_mismatch');
    this.active = true;
    this.cancelled = false;
    this.inFlight = true;
    this.stopping = undefined;
    this.receipt = undefined;
    try {
      await this.identity();
      const prepareStarted = performance.now();
      const native = await this.nativeMcp?.prepare(conversationId);
      const prepareMs = Math.round(performance.now() - prepareStarted);
      if (this.cancelled || this.closed) throw new Error('cancelled');
      const completionStarted = performance.now();
      let recoveryConfirmationStarted: number | undefined;
      const result = await withApp(app, () =>
        sendChatCompletion(this.client, {
          conversationId,
          message,
          model: this.model?.protocol ?? AUTOMATIC_MODEL_PROTOCOL,
          ...(this.model?.reasoningEffort
            ? { reasoningEffort: this.model.reasoningEffort }
            : {}),
          timeoutMs: 90000,
          waitForReply: true,
          workspace: '/officebridge',
          skillPaths: [],
          permission: 'AlwaysAsk',
          localConnectors: [],
          sharedFolderPath: [],
          taskContext: native
            ? {
                runtime: 'local',
                projectId: '',
                previousProjectId: '',
                projectContext: {},
                previousAgentParam: conversationId
                  ? {
                      runtime_type: 2,
                      sandbox_auth_type: 0,
                      workspace: native.workspace,
                    }
                  : {},
              }
            : doubaoCloudContext,
          ...native,
          debug: false,
          onReceipt: (receipt: any) => {
            this.receipt = receipt;
            if (receipt.conversationId) {
              if (
                !/^\d{12,24}$/.test(receipt.conversationId) ||
                (this.nativeId && receipt.conversationId !== this.nativeId)
              )
                throw new Error('native_conversation_mismatch');
              this.nativeId = receipt.conversationId;
            }
          },
        }),
      ).catch(async (error: unknown) => {
        // A lost completion event does not necessarily mean inference is still
        // running. Observe this exact acknowledged run once; never resend it.
        if (
          error instanceof Error &&
          'code' in error &&
          error.code === 'timeout' &&
          this.receipt?.conversationId === this.nativeId &&
          /^\d{12,24}$/.test(this.receipt?.runId ?? '')
        ) {
          recoveryConfirmationStarted = performance.now();
          const recovered = await this.completedReply(
            String(this.receipt.runId),
          ).catch(() => undefined);
          if (recovered) return { recovered };
        }
        throw error;
      });
      if ('recovered' in result)
        return {
          ...result.recovered,
          prepareMs,
          completionMs: Math.round(
            recoveryConfirmationStarted! - completionStarted,
          ),
          confirmationMs: Math.round(
            performance.now() - recoveryConfirmationStarted!,
          ),
        };
      const completionMs = Math.round(performance.now() - completionStarted);
      await this.identity();
      if (
        (!result.completed && !this.nativeMcp) ||
        (!this.nativeMcp && result.waitingInput) ||
        (!this.nativeMcp && result.handoffs?.length) ||
        !result.conversationId ||
        !result.runId ||
        typeof result.answer !== 'string'
      )
        throw new Error('native_turn_not_completed');
      if (
        !/^\d{12,24}$/.test(result.conversationId) ||
        !/^\d{12,24}$/.test(String(result.runId)) ||
        (this.nativeId && result.conversationId !== this.nativeId)
      )
        throw new Error('native_conversation_mismatch');
      this.nativeId = result.conversationId;
      if (!this.nativeMcp) this.inFlight = false;
      // The desktop stream can omit text deltas, and brief is only a preview.
      // Read the exact completed turn, never another chat or an inferred turn.
      const confirmationStarted = performance.now();
      const reply = await this.completedReply(
        String(result.runId),
        !!this.nativeMcp,
      );
      return {
        ...reply,
        prepareMs,
        completionMs,
        confirmationMs: Math.round(performance.now() - confirmationStarted),
      };
    } finally {
      this.active = false;
    }
  }

  cancel(): Promise<boolean> {
    this.cancelled = true;
    if (this.stopping) return this.stopping;
    this.stopping = (async () => {
      if (!this.inFlight) return true;
      if (
        !this.receipt?.conversationId ||
        !this.receipt?.runId ||
        this.receipt.conversationId !== this.nativeId
      )
        return false;
      await this.identity();
      const result = await withApp(app, () =>
        stopTurn(this.client, this.receipt.conversationId, {
          runId: this.receipt.runId,
          receipt: this.receipt,
          timeoutMs: 5000,
        }),
      );
      if (result?.stopped === true) this.inFlight = false;
      return result?.stopped === true;
    })().catch(() => false);
    return this.stopping;
  }

  close() {
    this.closed = true;
    if (!this.nativeMcp) {
      this.client.close();
      return;
    }
    return this.nativeMcp.close().finally(() => this.client.close());
  }
}

export async function connectDoubao(
  options: {
    endpoint?: string;
    client?: DoubaoRpc;
    mcp?: NativeMcpEndpoint;
  } = {},
): Promise<DoubaoDriver> {
  let client: DoubaoRpc | undefined;
  let endpoint: string;
  try {
    endpoint = doubaoEndpoint(options.endpoint);
  } catch {
    throw new DoubaoSetupError(
      '豆包接口地址配置无效，只允许 http://127.0.0.1:端口。',
    );
  }
  try {
    client =
      options.client ??
      (await DoubaoCdp.connect(await findDoubaoTarget(endpoint)));
    const account = await fingerprint(client);
    // Metadata only: validates the native protocol's non-secret app identity.
    await withApp(app, () => runtimeParameters(client));
    return new NativeDoubaoDriver(client, account, options.mcp);
  } catch (error) {
    client?.close();
    if (error instanceof DoubaoSetupError) throw error;
    if (error instanceof DoubaoDiscoveryError)
      throw new DoubaoSetupError(error.message);
    throw new DoubaoSetupError(
      '豆包接口参数读取失败或客户端协议不兼容。请打开豆包主窗口后重新连接，持续失败时需检查客户端适配。',
    );
  }
}
