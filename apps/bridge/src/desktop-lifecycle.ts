import {
  copyFile,
  mkdir,
  readFile,
  writeFile,
  rename,
  unlink,
  lstat,
  rmdir,
  open,
} from 'node:fs/promises';
import { createHash, randomBytes, randomUUID } from 'node:crypto';
import { spawn } from 'node:child_process';
import { join, resolve, dirname, parse } from 'node:path';
import { createConnection } from 'node:net';
import { setTimeout as delay } from 'node:timers/promises';
import {
  configureAutostart,
  forceOwnedProcess,
  wakeWpsRelay,
} from './desktop-platform.js';

export type Edition = 'doubao' | 'standard';
export const profiles = {
  doubao: {
    title: '办公桥 · 豆包',
    name: 'OfficeBridgeDoubao',
    directory: 'OfficeBridge-Doubao',
    exe: 'OfficeBridge-Doubao.exe',
    port: 47631,
  },
  standard: {
    title: '办公桥',
    name: 'OfficeBridgeDesktop',
    directory: 'OfficeBridge-Desktop',
    exe: 'OfficeBridge.exe',
    port: 47632,
  },
};
export interface Installation {
  edition: Edition;
  version: string;
  instance: string;
  token: string;
  sha256: string;
  autostart: boolean;
  registered: boolean;
}
export async function safeDirectory(root: string, create = false) {
  const absolute = resolve(root);
  let current = parse(absolute).root;
  for (const part of absolute
    .slice(current.length)
    .split(/[\\/]/)
    .filter(Boolean)) {
    current = join(current, part);
    if (create)
      await mkdir(current).catch((error: NodeJS.ErrnoException) => {
        if (error.code !== 'EEXIST') throw error;
      });
    const stat = await lstat(current);
    if (!stat.isDirectory() || stat.isSymbolicLink())
      throw new Error('安装路径包含链接或非目录，已停止。');
  }
}
export async function regularFile(file: string) {
  const stat = await lstat(file);
  if (!stat.isFile() || stat.isSymbolicLink())
    throw new Error('程序文件不是普通文件，已停止。');
}
export const sha256 = (bytes: Buffer) =>
  createHash('sha256').update(bytes).digest('hex');
export async function portOpen(port: number) {
  return new Promise<boolean>((done) => {
    const socket = createConnection({ host: '127.0.0.1', port });
    const finish = (open: boolean) => {
      socket.destroy();
      done(open);
    };
    socket.setTimeout(700, () => finish(false));
    socket.once('connect', () => finish(true));
    socket.once('error', () => finish(false));
  });
}
export async function getHealth(port: number): Promise<any | null> {
  try {
    const response = await fetch(`http://127.0.0.1:${port}/api/v1/health`, {
      redirect: 'error',
      signal: AbortSignal.timeout(700),
    });
    return response.ok ? await response.json() : null;
  } catch {
    return null;
  }
}

export class DesktopLifecycle {
  readonly profile;
  readonly root: string;
  readonly executable: string;
  readonly port: number;
  private queue = Promise.resolve<unknown>(undefined);
  constructor(
    readonly edition: Edition,
    readonly version: string,
    readonly options: {
      localAppData?: string;
      sourceExe?: string;
      port?: number;
      relayBase?: string;
      autostart?: typeof configureAutostart;
      wakeRelay?: typeof wakeWpsRelay;
      terminate?: typeof forceOwnedProcess;
    } = {},
  ) {
    this.profile = profiles[edition];
    const local = options.localAppData ?? process.env.LOCALAPPDATA;
    if (!local) throw new Error('无法确定当前用户安装目录。');
    this.root = resolve(local, this.profile.directory);
    this.executable = join(this.root, this.profile.exe);
    this.port = options.port ?? this.profile.port;
  }
  async read(): Promise<Installation | null> {
    try {
      await safeDirectory(this.root);
      const file = join(this.root, 'installation.json');
      await regularFile(file);
      const state = JSON.parse(await readFile(file, 'utf8')) as Installation;
      if (
        state.edition !== this.edition ||
        !/^[\w.+-]+$/.test(state.version) ||
        !/^[0-9a-f-]{36}$/.test(state.instance) ||
        !/^[0-9a-f]{64}$/.test(state.token) ||
        !/^[0-9a-f]{64}$/.test(state.sha256)
      )
        throw new Error('安装记录损坏或身份不匹配。');
      return state;
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') return null;
      throw error;
    }
  }
  private async save(state: Installation) {
    await safeDirectory(this.root, true);
    const temp = join(this.root, 'installation-' + randomUUID() + '.tmp');
    await writeFile(temp, JSON.stringify(state), { flag: 'wx', mode: 0o600 });
    await rename(temp, join(this.root, 'installation.json'));
  }
  owns(health: any, state: Installation) {
    return (
      health?.service === 'office-bridge' &&
      health.edition === this.edition &&
      health.instance === state.instance &&
      health.status === 'ok'
    );
  }
  async status() {
    const state = await this.read();
    const health = await getHealth(this.port);
    return {
      title: this.profile.title,
      version: this.version,
      installedVersion: state?.version ?? null,
      installed: !!state,
      registered: state?.registered ?? false,
      autostart: state?.autostart ?? false,
      running: !!state && this.owns(health, state),
      runningVersion: health?.version ?? null,
      conflict:
        (await portOpen(this.port)) && !(state && this.owns(health, state)),
      port: this.port,
    };
  }
  async run(
    action: 'install' | 'start' | 'stop' | 'uninstall',
    autostart = false,
  ) {
    const work = this.queue.then(async () => {
      await safeDirectory(this.root, true);
      const lockPath = join(this.root, 'operation.lock');
      let lock;
      try {
        lock = await open(lockPath, 'wx');
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
        await regularFile(lockPath);
        const owner = Number(await readFile(lockPath, 'utf8'));
        if (!Number.isSafeInteger(owner) || owner <= 0)
          throw new Error('管理锁无法核验，请关闭其他管理窗口。');
        let alive = true;
        try {
          process.kill(owner, 0);
        } catch (error) {
          if ((error as NodeJS.ErrnoException).code === 'ESRCH') alive = false;
          else throw error;
        }
        if (alive) throw new Error('另一个管理窗口正在操作，请稍后重试。');
        await unlink(lockPath);
        lock = await open(lockPath, 'wx');
      }
      await lock.writeFile(String(process.pid));
      try {
        if (action === 'install') return await this.install(autostart);
        if (action === 'start') return await this.start();
        if (action === 'stop') return await this.stop();
        return await this.uninstall();
      } finally {
        await lock.close();
        await unlink(lockPath);
        if (action === 'uninstall' && !(await this.read()))
          await rmdir(this.root).catch((error: NodeJS.ErrnoException) => {
            if (!['ENOENT', 'ENOTEMPTY'].includes(error.code ?? ''))
              throw error;
          });
      }
    });
    this.queue = work.catch(() => {});
    return work;
  }
  private async relay(path: string, body: string, timeout = 5000) {
    const base = this.options.relayBase ?? 'http://127.0.0.1:58890';
    const url = new URL(base);
    if (url.hostname !== '127.0.0.1' || url.protocol !== 'http:')
      throw new Error('WPS 发布接口必须位于本机。');
    const response = await fetch(base + path, {
      method: 'POST',
      body,
      redirect: 'error',
      signal: AbortSignal.timeout(timeout),
    });
    if (!response.ok)
      throw new Error(`WPS 发布接口返回 HTTP ${response.status}。`);
    return response.text();
  }
  private async records(wake: boolean): Promise<any[]> {
    let body: string;
    try {
      body = await this.relay('/publishlist', '');
    } catch (error) {
      if (!wake) throw new Error('无法连接 WPS 安装服务，请打开 WPS 后重试。');
      await (this.options.wakeRelay ?? wakeWpsRelay)();
      let found: string | undefined;
      for (let i = 0; i < 20; i++) {
        await delay(250);
        try {
          found = await this.relay('/publishlist', '', 500);
          break;
        } catch {}
      }
      if (found === undefined)
        throw new Error(
          'WPS 安装服务没有启动，请确认已安装 WPS，并允许其启动后重试。',
        );
      body = found;
    }
    const records: unknown = JSON.parse(body);
    if (!Array.isArray(records)) throw new Error('WPS 安装列表无法核验。');
    return records;
  }
  private async registration(enable: boolean) {
    const records = await this.records(true);
    const matches = records.filter(
      (record) =>
        record?.name === this.profile.name && record.addonType === 'et',
    );
    const url = `http://127.0.0.1:${this.port}/wps/`;
    if (
      matches.length > 1 ||
      matches.some((record) => record.url !== url || record.online !== 'true')
    )
      throw new Error('同名 WPS 加载项的地址或类型不符，未覆盖其他安装。');
    const active = matches.some((record) => record.enable !== 'false');
    if (active === enable) return;
    const payload = {
      cmd: enable ? 'enable' : 'disable',
      name: this.profile.name,
      addonType: 'et',
      online: 'true',
      multiUser: 'false',
      url,
      version: '',
      customDomain: '',
    };
    const reply = await this.relay(
      '/deployaddons/runParams',
      Buffer.from(JSON.stringify(payload)).toString('base64'),
      120000,
    );
    if (reply !== '' && reply !== 'OK')
      throw new Error('WPS 未确认安装操作，未自动重试。');
    const after = (await this.records(false)).filter(
      (record) =>
        record?.name === this.profile.name &&
        record.addonType === 'et' &&
        record.enable !== 'false',
    );
    if (
      enable
        ? after.length !== 1 ||
          after[0].url !== url ||
          after[0].online !== 'true'
        : after.length !== 0
    )
      throw new Error('WPS 加载项状态与操作结果不一致，请重开 WPS 后检查。');
  }
  private async install(autostart: boolean) {
    const previous = await this.read();
    if (previous) await this.stop();
    else if (await portOpen(this.port))
      throw new Error(`端口 ${this.port} 已被占用，未停止其他程序。`);
    await safeDirectory(this.root, true);
    const source = resolve(this.options.sourceExe ?? process.execPath);
    await regularFile(source);
    const digest = sha256(await readFile(source));
    if (source.toLowerCase() !== this.executable.toLowerCase()) {
      try {
        await regularFile(this.executable);
        if (!previous)
          throw new Error('目标程序已有文件但没有安装记录，未覆盖。');
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
      }
      const temp = join(this.root, 'program-' + randomUUID() + '.tmp');
      await copyFile(source, temp);
      await rename(temp, this.executable);
    }
    const state: Installation = {
      edition: this.edition,
      version: this.version,
      instance: previous?.instance ?? randomUUID(),
      token: previous?.token ?? randomBytes(32).toString('hex'),
      sha256: digest,
      autostart: false,
      registered: false,
    };
    await this.save(state);
    await this.start();
    await this.registration(true);
    state.registered = true;
    await this.save(state);
    await (this.options.autostart ?? configureAutostart)(
      this.profile.name,
      this.executable,
      autostart,
    );
    state.autostart = autostart;
    await this.save(state);
    return {
      message:
        '安装完成，后台已启动。请重新打开 WPS 表格，从办公桥选项卡进入。',
      ...(await this.status()),
    };
  }
  private async start() {
    const state = await this.read();
    if (!state) throw new Error('请先点击“安装并启动”。');
    const health = await getHealth(this.port);
    if (this.owns(health, state) && health.version === state.version)
      return { message: '后台已在运行，已复用。', ...(await this.status()) };
    if (this.owns(health, state)) await this.stop();
    if (await portOpen(this.port))
      throw new Error(`端口 ${this.port} 已被其他程序占用，未停止它。`);
    await regularFile(this.executable);
    if (sha256(await readFile(this.executable)) !== state.sha256)
      throw new Error('程序校验不一致，请使用安装包重新安装。');
    const launchedAt = Date.now();
    const child = spawn(this.executable, ['--service'], {
      cwd: this.root,
      stdio: 'ignore',
      windowsHide: true,
      detached: true,
      env: {
        ...process.env,
        LOCALAPPDATA: this.options.localAppData ?? process.env.LOCALAPPDATA,
        OFFICEBRIDGE_DESKTOP_PORT: String(this.port),
      },
    });
    let failure: Error | undefined;
    child.once('error', (error) => {
      failure = error;
    });
    await new Promise<void>((resolve, reject) => {
      child.once('spawn', resolve);
      child.once('error', reject);
    });
    await writeFile(
      join(this.root, 'runtime.json'),
      JSON.stringify({ pid: child.pid, launchedAt }),
      { mode: 0o600 },
    );
    child.unref();
    for (let i = 0; i < 80; i++) {
      if (failure || child.exitCode !== null)
        throw new Error('后台启动失败，请检查端口及程序文件。');
      const current = await getHealth(this.port);
      if (
        this.owns(current, state) &&
        current.version === state.version &&
        current.pid === child.pid
      )
        return {
          message: '后台已启动，可以在 WPS 中使用。',
          ...(await this.status()),
        };
      await delay(100);
    }
    throw new Error('后台健康检查超时，未自动重启。');
  }
  private async stop() {
    const state = await this.read();
    if (!state) return { message: '尚未安装。' };
    let runtime: { pid: number; launchedAt: number } | undefined;
    try {
      await regularFile(join(this.root, 'runtime.json'));
      runtime = JSON.parse(
        await readFile(join(this.root, 'runtime.json'), 'utf8'),
      );
      if (
        !runtime ||
        !Number.isSafeInteger(runtime.pid) ||
        runtime.pid <= 0 ||
        !Number.isSafeInteger(runtime.launchedAt)
      )
        throw new Error('后台记录无法核验。');
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
    }
    const health = await getHealth(this.port);
    if (this.owns(health, state)) {
      const response = await fetch(
        `http://127.0.0.1:${this.port}/api/v1/lifecycle/stop`,
        {
          method: 'POST',
          headers: { 'X-OfficeBridge-Lifecycle': state.token },
          redirect: 'error',
          signal: AbortSignal.timeout(3000),
        },
      ).catch(() => null);
      if (response && !response.ok)
        throw new Error('后台拒绝停止请求，未结束不明进程。');
      if (!response && !runtime)
        throw new Error('后台未响应，缺少可核验的进程记录，未结束不明进程。');
      for (let i = 0; response && i < 40 && (await portOpen(this.port)); i++)
        await delay(100);
    }
    // Stale PIDs cannot authorize killing a different executable or a later process.
    if (runtime) {
      await (this.options.terminate ?? forceOwnedProcess)(
        runtime.pid,
        this.executable,
        runtime.launchedAt,
      );
      await unlink(join(this.root, 'runtime.json')).catch(
        (error: NodeJS.ErrnoException) => {
          if (error.code !== 'ENOENT') throw error;
        },
      );
    }
    if (await portOpen(this.port))
      throw new Error('端口仍被占用，未宣称后台已完全退出。');
    return { message: '后台已停止。', ...(await this.status()) };
  }
  private async uninstall() {
    const state = await this.read();
    if (!state) return { message: '尚未安装。' };
    await this.stop();
    await this.registration(false);
    await (this.options.autostart ?? configureAutostart)(
      this.profile.name,
      this.executable,
      false,
    );
    await safeDirectory(this.root);
    await regularFile(this.executable);
    if (sha256(await readFile(this.executable)) !== state.sha256)
      throw new Error('程序文件与安装记录不符，未删除未知文件。');
    const self =
      resolve(process.execPath).toLowerCase() === this.executable.toLowerCase();
    if (!self) await unlink(this.executable);
    await unlink(join(this.root, 'installation.json'));
    // Retain diagnostics or unknown/user-created files; never recursively remove an installation tree.
    if (!self)
      await rmdir(this.root).catch((error: NodeJS.ErrnoException) => {
        if (error.code !== 'ENOTEMPTY') throw error;
      });
    return {
      message: self
        ? '后台和加载项已移除。关闭此窗口后删除正在使用的程序文件。'
        : '卸载完成，后台和加载项已移除。',
      selfRemoval: self,
      ...(self ? { removalHash: state.sha256 } : {}),
    };
  }
}
