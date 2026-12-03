import type { AnalysisSelection } from '../../protocol/src/index.js';
import type { EditPlan, WorkbookSnapshot } from '../../protocol/src/table.js';
import type { TaskContinuation } from '../../protocol/src/continuation.js';
import type {
  WorkbookDescriptor,
  HostToolCall,
} from '../../protocol/src/on-demand.js';

export type AgentId = 'codex' | 'claude-code' | 'dsh' | 'workbuddy' | 'doubao';

export interface AgentRequest {
  requestId: string;
  prompt: string;
  context?: AnalysisSelection;
  workbook?: WorkbookSnapshot | WorkbookDescriptor;
  hostTool?: HostToolCall;
  conversationId?: string;
  operationFeedback?: string;
  signal: AbortSignal;
}

export type AgentEvent =
  | {
      type: 'timing';
      phase:
        | 'native_round'
        | 'native_readback'
        | 'table_tool'
        | 'local_order'
        | 'local_data_entry'
        | 'table_context'
        | 'native_prepare'
        | 'native_completion'
        | 'native_confirmation'
        | 'mcp_first_tool'
        | 'mcp_tools'
        | 'mcp_after_tools';
      round: number;
      durationMs: number;
    }
  | { type: 'activity'; phase: 'thinking' | 'tool' }
  | { type: 'status'; message: string }
  | { type: 'text'; text: string }
  | {
      type: 'proposal';
      plan: EditPlan;
      snapshot?: WorkbookSnapshot | undefined;
      continuation?: TaskContinuation | undefined;
    }
  | { type: 'complete'; notice?: string }
  | { type: 'error'; code: string; message: string };

export interface ConversationSettings {
  modelId?: string;
  reasoningEffort?: string;
  operationType?: 'auto' | 'data-entry';
}

/** Each implementation owns its supported invocation interface, not user credentials. */
export interface AgentAdapter {
  readonly id: AgentId;
  probe(): Promise<{ available: boolean; reason?: string }>;
  /** The agent owns conversation history. IDs only address conversations opened here. */
  openConversation(
    replaceId?: string,
    modelId?: string,
    reasoningEffort?: string,
    operationType?: 'auto' | 'data-entry',
  ): Promise<{ id: string; modelName?: string; reasoningEffortName?: string }>;
  updateConversationSettings?(
    id: string,
    settings: ConversationSettings,
  ): Promise<{
    id: string;
    operationType: 'auto' | 'data-entry';
    modelName?: string;
    reasoningEffortName?: string;
  }>;
  listModels?(): Promise<
    Array<{
      id: string;
      name: string;
      reasoningEffort?: string;
      reasoningOptions?: Array<{ id: string; name: string }>;
    }>
  >;
  closeConversation(id: string): Promise<void>;
  dispose(): void;
  run(request: AgentRequest): AsyncIterable<AgentEvent>;
}

/** Roadmap metadata only; this is not installed-agent discovery. */
export const plannedAgents = [
  { id: 'codex', name: 'Codex', status: 'not_implemented' },
  { id: 'claude-code', name: 'Claude Code', status: 'not_implemented' },
  { id: 'dsh', name: 'DSH', status: 'not_implemented' },
  { id: 'workbuddy', name: 'WorkBuddy', status: 'not_implemented' },
  { id: 'doubao', name: '豆包', status: 'not_implemented' },
] as const;
