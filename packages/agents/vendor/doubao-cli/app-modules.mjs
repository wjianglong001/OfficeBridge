// These modules have moved between desktop builds. Resolve by the observed
// source/export contract before requiring; requiring a missing id poisons cache.
export function appModule(req, kind) {
  const definitions = {
    stores: { ids: [110872, 521109], match: s => s.includes('Wp:') && s.includes('chat-ioc-manager: store') },
    attachments: { ids: [284642, 109595], match: s => s.includes('getAttachmentActions:') && s.includes('attachmentStatesSelector:') },
    attachmentBlock: { ids: [907216, 613922], match: s => s.includes('S:') && s.includes('transform:') && s.includes('BLOCK_ATTACHMENT') && s.includes('attachmentStates:') },
    skills: { ids: [359531, 609347], match: s => s.includes('Sf:') && s.includes('SI:') },
    sandbox: { ids: [987391, 876207], match: s => s.includes('resolvedSharedFolders') && s.includes('sandboxAuthType') && s.includes('globalSkillPath') && s.length < 2000 },
    // ProjectStoreService exports th(), whose instance owns createProject().
    // The old error string was removed from newer desktop bundles.
    projects: { ids: [], match: s => s.includes('th:') && s.includes('async createProject(') && s.includes('async deleteProject(') },
    projectDevice: { ids: [193447, 670245, 82197, 554995], match: s => s.includes('U:') && s.includes('project_shared_get_device_error') && s.includes('getDeviceInfo()') && s.length < 1500 },
  };
  if (kind === 'communication') {
    if (!req.m) return req(763283);
    const sources = Object.values(req.m).map(f => f.toString()).filter(s => s.includes('cua.local_file.sandbox_instance.update_conversation') && s.length < 1500);
    if (sources.length !== 1) throw new Error('Doubao sandbox communication module is ambiguous');
    const source = sources[0];
    const dependency = source.match(/var (\w+)=\w+\((?:"([^"]+)"|(\d+))\)/);
    const accessor = source.match(/communicate:\(0,(\w+)\.([\w$]+)\)\(\)/);
    if (dependency && accessor && dependency[1] === accessor[1]) {
      const module = req(dependency[2] || Number(dependency[3]));
      if (typeof module[accessor[2]] === 'function') return { _: module[accessor[2]] };
    }
    throw new Error('Doubao sandbox communication module is unavailable');
  }
  const def = definitions[kind];
  if (!def) throw new Error('Unknown Doubao module: ' + kind);
  if (!req.m) {
    if (def.ids.length) return req(def.ids[0]);
    throw new Error('Doubao ' + kind + ' module discovery is unavailable');
  }
  const matches = Object.entries(req.m).filter(([, f]) => def.match(f.toString()));
  if (matches.length !== 1) throw new Error('Doubao ' + kind + ' module is unavailable or ambiguous; update the CLI');
  const module = req(matches[0][0]);
  if (kind === 'sandbox') {
    const methods = Object.values(module).filter(value => typeof value === 'function');
    if (methods.length !== 1) throw new Error('Doubao sandbox exports are ambiguous');
    return { H: methods[0] };
  }
  return module;
}

// Inspect data descriptors and module contracts before invoking a registry.
export function desktopChunks() {
  const candidates = new Set();
  for (const descriptor of Object.values(Object.getOwnPropertyDescriptors(window))) {
    const value = descriptor.value;
    if (!Array.isArray(value) || typeof Object.getOwnPropertyDescriptor(value, 'push')?.value !== 'function') continue;
    const factories = value.flatMap(chunk => chunk && chunk[1] && typeof chunk[1] === 'object' ? Object.values(chunk[1]) : []);
    if (factories.some(factory => typeof factory === 'function' && factory.toString().includes('cua.local_file.sandbox_instance.update_conversation')))
      candidates.add(value);
  }
  if (candidates.size !== 1) throw new Error('Doubao desktop module registry is unavailable or ambiguous');
  return [...candidates][0];
}

// tsx may add this naming-only helper to stringified functions during development.
export const APP_MODULE_BOOTSTRAP = `const __name = value => value; const appModule = ${appModule.toString()}; const desktopChunks = ${desktopChunks.toString()};`;
