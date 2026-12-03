import type { DoubaoRpc } from './doubao-driver.js';
import { runtimeParameters } from '../vendor/doubao-cli/protocol.mjs';

export interface DoubaoModel {
  id: string;
  name: string;
  protocol: { key: string; ndt: number; provider: string };
  reasoningEffort?: string;
  reasoningOptions?: Array<{ id: string; name: string }>;
}

export class DoubaoModelCatalogUnavailableError extends Error {}

// Validate only the allowlisted model metadata returned by the renderer.
export function parseDoubaoModelCatalog(body: any): DoubaoModel[] {
  if (
    !body ||
    (body.code !== 0 && body.status_code !== 0) ||
    (body.code !== undefined && body.code !== 0) ||
    (body.status_code !== undefined && body.status_code !== 0)
  )
    throw new Error('model_catalog_rejected');
  const entries = body.data?.entry_list;
  if (!Array.isArray(entries)) throw new Error('model_catalog_invalid');
  const configs = entries.filter(
    (entry: any) =>
      entry?.action_type === 11 && entry.active_switch_conf?.switch_type === 1,
  );
  if (configs.length !== 1) throw new Error('model_catalog_ambiguous');
  const config = configs[0].active_switch_conf;
  const unavailable = (item: any) =>
    !item ||
    item.disabled === true ||
    item.disabled === 1 ||
    item.show === false ||
    item.available === false ||
    (item.subscribe_config?.need_upgrade ??
      (Array.isArray(item.tag_list) &&
        item.tag_list.some((tag: any) => tag?.type === 3)));
  let items: any[];
  let inheritedOffice = false;
  if (config.use_menu_conf_v2 === true) {
    const v2 = config.menu_conf_v2;
    const modes = v2?.mode_list?.item_list;
    if (!Array.isArray(modes)) throw new Error('model_catalog_invalid');
    // Native requests use office mode_id=3; other modes are not interchangeable.
    const office = modes.find(
      (mode: any) =>
        mode?.mode_id === '3' &&
        Array.isArray(mode.conversation_mode_list) &&
        mode.conversation_mode_list.includes('office'),
    );
    if (!office || unavailable(office) || office.show_task_tools === 0)
      return [];
    if (v2.use_mode_model_list === true) {
      items = office.model_list?.item_list;
      inheritedOffice = true;
    } else {
      items = v2.model_list?.item_list;
      if (Array.isArray(items) && Array.isArray(office.support_models)) {
        const keys = new Set(
          office.support_models.map((item: any) => item?.model_item_key),
        );
        items = items.filter((item: any) => keys.has(item?.model_item_key));
        inheritedOffice = true;
      }
    }
  } else {
    items = config.menu_conf?.item_list;
  }
  if (!Array.isArray(items) || items.length > 200)
    throw new Error('model_catalog_invalid');
  const models: DoubaoModel[] = [];
  for (const item of items) {
    if (unavailable(item) || item.show_task_tools === 0) continue;
    if (item.conversation_mode_list !== undefined) {
      if (
        !Array.isArray(item.conversation_mode_list) ||
        !item.conversation_mode_list.includes('office')
      )
        continue;
    } else if (!inheritedOffice && item.show_task_tools !== 1) continue;
    const id = item.model_item_key,
      name = item.name,
      ndt = item.item_id;
    if (
      typeof id !== 'string' ||
      !id.trim() ||
      id.length > 150 ||
      typeof name !== 'string' ||
      !name.trim() ||
      name.length > 100 ||
      !Number.isInteger(ndt) ||
      ndt < 0
    )
      continue;
    let extra =
      item.model_extra_params === undefined ? {} : item.model_extra_params;
    try {
      if (typeof extra === 'string') extra = JSON.parse(extra);
    } catch {
      continue;
    }
    if (!extra || typeof extra !== 'object' || Array.isArray(extra)) continue;
    const provider = extra.provider_id ?? '';
    if (typeof provider !== 'string' || provider.length > 150) continue;
    const options = item.reasoning_effort_config?.option_list ?? [];
    if (!Array.isArray(options) || options.length > 30) continue;
    const reasoningOptions = [
      ...new Map<string, { id: string; name: string }>(
        options
          .filter(
            (option: any) =>
              Number.isInteger(option?.level) &&
              option.level > 0 &&
              typeof option.name === 'string' &&
              option.name.trim() &&
              option.name.length <= 100 &&
              !option.disabled,
          )
          .map((option: any) => [
            String(option.level),
            { id: String(option.level), name: option.name },
          ]),
      ).values(),
    ];
    const defaultLevel = String(item.reasoning_effort_config?.default_level);
    const model: DoubaoModel = {
      id,
      name,
      protocol: { key: id, ndt, provider },
      reasoningOptions,
      ...(reasoningOptions.some((option) => option.id === defaultLevel)
        ? { reasoningEffort: defaultLevel }
        : {}),
    };
    const previous = models.find((model) => model.id === id);
    if (previous && JSON.stringify(previous) !== JSON.stringify(model))
      throw new Error('model_catalog_ambiguous');
    if (!previous) models.push(model);
  }
  return models;
}

export async function readDoubaoModels(
  client: DoubaoRpc,
  timeoutMs = 10000,
): Promise<DoubaoModel[]> {
  const runtime = await runtimeParameters(client);
  const result = await client.evaluate(`(async () => {
    const signal = AbortSignal.timeout(${JSON.stringify(timeoutMs)});
    let response, raw;
    try {
      response = await fetch('https://www.doubao.com/alice/slot/action_bar_v3/brief_list?' + ${JSON.stringify(runtime.query)}, {
        method: 'POST', credentials: 'include', redirect: 'error',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ language_code: 'zh', bot_id: '7338286299411103781' }),
        signal
      });
      if (!response.ok) return { status: 'http_error', http: response.status };
      raw = await response.text();
    } catch (error) {
      if (signal.aborted) return { status: 'timeout' };
      if (error?.name === 'TypeError' || error?.name === 'NetworkError') return { status: 'network_error' };
      throw error;
    }
    try {
      const body = JSON.parse(raw);
      if ((body.code !== 0 && body.status_code !== 0) ||
          (body.code !== undefined && body.code !== 0) ||
          (body.status_code !== undefined && body.status_code !== 0)) return { status: 'rejected' };
      const configs = body.data?.entry_list?.filter(e => e?.action_type === 11 && e.active_switch_conf?.switch_type === 1);
      if (configs?.length !== 1) return { status: 'invalid_catalog' };
      const list = (value, project, limit = 200) => Array.isArray(value) && value.length <= limit ? value.map(project) : null;
      const availability = m => ({ disabled:m.disabled, show:m.show, available:m.available,
        subscribe_config:{need_upgrade:m.subscribe_config?.need_upgrade},
        tag_list:list(m.tag_list, t=>({type:t?.type}),30) });
      const model = m => {
        let extra=m.model_extra_params??{};
        try { if(typeof extra==='string')extra=JSON.parse(extra); } catch { extra=null; }
        return { ...availability(m), model_item_key:m.model_item_key, name:m.name, item_id:m.item_id,
          conversation_mode_list:m.conversation_mode_list, show_task_tools:m.show_task_tools,
          model_extra_params:extra && typeof extra==='object' && !Array.isArray(extra) ? {provider_id:extra.provider_id} : null,
          reasoning_effort_config:{default_level:m.reasoning_effort_config?.default_level,
            option_list:list(m.reasoning_effort_config?.option_list??[], o=>({level:o?.level,name:o?.name,disabled:o?.disabled}),30)} };
      };
      const config=configs[0].active_switch_conf, v2=config.menu_conf_v2;
      const selected = { use_menu_conf_v2:config.use_menu_conf_v2,
        menu_conf:{item_list:list(config.menu_conf?.item_list,model)},
        menu_conf_v2:v2 ? {use_mode_model_list:v2.use_mode_model_list,
          model_list:{item_list:list(v2.model_list?.item_list,model)},
          mode_list:{item_list:list(v2.mode_list?.item_list,m=>({...availability(m),mode_id:m.mode_id,
            conversation_mode_list:m.conversation_mode_list,show_task_tools:m.show_task_tools,
            support_models:Array.isArray(m.support_models) ? list(m.support_models,s=>({model_item_key:s?.model_item_key})) : undefined,
            model_list:{item_list:list(m.model_list?.item_list,model)}}))}} : undefined };
      return { status:'ok', catalog:{code:0,data:{entry_list:[{action_type:11,active_switch_conf:{switch_type:1,...selected}}]}} };
    } catch { return { status: 'invalid_catalog' }; }
  })()`);
  if (result?.status === 'timeout')
    throw new DoubaoModelCatalogUnavailableError(
      '读取豆包模型列表超时，请在模型菜单重试。',
    );
  if (result?.status === 'network_error')
    throw new DoubaoModelCatalogUnavailableError(
      '豆包模型列表请求暂时无法完成，请在模型菜单重试。',
    );
  if (result?.status === 'http_error' && Number.isInteger(result.http)) {
    const message = `读取豆包模型配置失败（HTTP ${result.http}）。`;
    if (result.http === 429 || result.http >= 500)
      throw new DoubaoModelCatalogUnavailableError(
        `${message}请稍后刷新模型列表。`,
      );
    throw new Error(message);
  }
  if (result?.status !== 'ok')
    throw new Error(
      '豆包模型配置无法识别或请求未通过，请重新连接或更新办公桥。',
    );
  let models: DoubaoModel[];
  try {
    models = parseDoubaoModelCatalog(result.catalog);
  } catch {
    throw new Error('豆包模型配置无法识别，请更新办公桥后重试。');
  }
  if (!models.length) throw new Error('当前豆包账号没有可用于办公任务的模型。');
  return models;
}
