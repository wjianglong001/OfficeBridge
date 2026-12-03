import { createServer } from 'node:http';
import { randomBytes } from 'node:crypto';
import { once } from 'node:events';
import { readFile, writeFile, unlink } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { isSea, getAsset } from 'node:sea';
import {
  DesktopLifecycle,
  type Edition,
  regularFile,
  sha256,
} from './desktop-lifecycle.js';
import { powershell, scheduleSelfRemoval } from './desktop-platform.js';
import { createBridgeServer } from './server.js';

declare const OFFICEBRIDGE_BUILD_VERSION: string;
const version =
  typeof OFFICEBRIDGE_BUILD_VERSION === 'string'
    ? OFFICEBRIDGE_BUILD_VERSION
    : 'development';

export async function desktopMain(
  edition: Edition,
  args = process.argv.slice(2),
) {
  const portText = process.env.OFFICEBRIDGE_DESKTOP_PORT;
  if (
    portText &&
    (!/^\d+$/.test(portText) ||
      Number(portText) < 1 ||
      Number(portText) > 65535)
  )
    throw new Error('桌面版端口无效。');
  const lifecycle = new DesktopLifecycle(
    edition,
    version,
    portText ? { port: Number(portText) } : {},
  );
  if (args.length === 1 && args[0] === '--service') {
    const state = await lifecycle.read();
    if (
      !state ||
      state.version !== version ||
      resolve(process.execPath).toLowerCase() !==
        lifecycle.executable.toLowerCase()
    )
      throw new Error('后台必须从本产品安装目录启动，且版本必须匹配。');
    await regularFile(lifecycle.executable);
    if (sha256(await readFile(lifecycle.executable)) !== state.sha256)
      throw new Error('后台文件校验失败。');
    process.env.OFFICEBRIDGE_DATA_DIR = join(lifecycle.root, 'data');
    process.env.OFFICEBRIDGE_DOUBAO_TRANSPORT =
      edition === 'doubao' ? 'fast' : 'cloud';
    let stopping = false;
    const stop = () => {
      if (stopping) return;
      stopping = true;
      server.close();
      server.closeAllConnections();
      setTimeout(() => process.exit(0), 5000).unref();
    };
    const server = createBridgeServer({
      edition,
      lifecycle: {
        token: state.token,
        instance: state.instance,
        version,
        stop,
      },
    });
    server.listen(lifecycle.port, '127.0.0.1');
    await once(server, 'listening');
    await writeFile(
      join(lifecycle.root, 'runtime.json'),
      JSON.stringify({
        pid: process.pid,
        launchedAt: Date.now() - Math.round(process.uptime() * 1000) - 1000,
      }),
      { mode: 0o600 },
    );
    process.once('SIGINT', stop);
    process.once('SIGTERM', stop);
    await once(server, 'close');
    // Do not remove a replacement service's record.
    try {
      const runtime = JSON.parse(
        await readFile(join(lifecycle.root, 'runtime.json'), 'utf8'),
      );
      if (runtime.pid === process.pid)
        await unlink(join(lifecycle.root, 'runtime.json'));
    } catch {}
    return;
  }
  if (args.length) throw new Error('请双击程序打开管理窗口。');
  let selfRemoval = false;
  let removalHash = '';
  let busy = false;
  const token = randomBytes(32).toString('hex');
  const manager = createServer(async (request, response) => {
    response.setHeader('Content-Type', 'application/json; charset=utf-8');
    response.setHeader('Cache-Control', 'no-store');
    const expected = `127.0.0.1:${request.socket.localPort}`;
    const send = (code: number, body: unknown) => {
      response.writeHead(code);
      response.end(JSON.stringify(body));
    };
    if (
      request.headers.host !== expected ||
      request.headers.origin ||
      request.headers['x-officebridge-manager'] !== token
    ) {
      send(403, { message: '管理请求未授权。' });
      return;
    }
    try {
      if (request.method === 'GET' && request.url === '/status') {
        send(200, await lifecycle.status());
        return;
      }
      const action = request.url?.slice(1);
      if (
        request.method !== 'POST' ||
        !['install', 'start', 'stop', 'uninstall'].includes(action ?? '')
      ) {
        send(404, { message: '操作不存在。' });
        return;
      }
      if (busy || selfRemoval) {
        send(409, { message: '请等待当前操作完成，或关闭卸载窗口。' });
        return;
      }
      busy = true;
      try {
        const result = await lifecycle.run(
          action as 'install' | 'start' | 'stop' | 'uninstall',
          request.headers['x-officebridge-autostart'] === 'true',
        );
        selfRemoval = 'selfRemoval' in result && result.selfRemoval === true;
        if ('removalHash' in result && typeof result.removalHash === 'string')
          removalHash = result.removalHash;
        send(200, result);
      } finally {
        busy = false;
      }
    } catch (error) {
      send(500, {
        message: error instanceof Error ? error.message : '操作失败。',
      });
    }
  });
  manager.listen(0, '127.0.0.1');
  await once(manager, 'listening');
  const address = manager.address();
  if (!address || typeof address === 'string')
    throw new Error('管理服务启动失败。');
  const script = isSea()
    ? Buffer.from(getAsset('desktop/manager.ps1')).toString('utf8')
    : await readFile(
        new URL('../desktop/manager.ps1', import.meta.url),
        'utf8',
      );
  try {
    await powershell(script, {
      OB_MANAGER_URL: `http://127.0.0.1:${address.port}`,
      OB_MANAGER_TOKEN: token,
      OB_TITLE: lifecycle.profile.title,
      OB_VERSION: version,
    });
  } finally {
    manager.close();
    manager.closeAllConnections();
    if (selfRemoval)
      await scheduleSelfRemoval(
        lifecycle.executable,
        lifecycle.root,
        removalHash,
      );
  }
}

export async function desktopError(error: unknown) {
  const message = error instanceof Error ? error.message : '无法启动办公桥。';
  if (!process.argv.includes('--service'))
    await powershell(
      `Add-Type -AssemblyName System.Windows.Forms; [void][System.Windows.Forms.MessageBox]::Show($env:OB_ERROR,'办公桥',0,16)`,
      { OB_ERROR: message },
    );
  process.exitCode = 1;
}
