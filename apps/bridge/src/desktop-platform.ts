import { spawn } from 'node:child_process';
import { join } from 'node:path';

export function powershell(
  script: string,
  variables: Record<string, string> = {},
) {
  return new Promise<string>((resolve, reject) => {
    const child = spawn(
      join(
        process.env.SystemRoot ?? 'C:\\Windows',
        'System32/WindowsPowerShell/v1.0/powershell.exe',
      ),
      [
        '-NoProfile',
        '-NonInteractive',
        '-STA',
        '-WindowStyle',
        'Hidden',
        '-OutputFormat',
        'Text',
        '-EncodedCommand',
        Buffer.from(
          "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; try { [Console]::OutputEncoding=[Text.Encoding]::UTF8 } catch {}; " +
            script,
          'utf16le',
        ).toString('base64'),
      ],
      {
        windowsHide: true,
        env: {
          ...process.env,
          // Do not inherit PowerShell 7 module resolution into Windows PowerShell 5.
          PSModulePath: join(
            process.env.SystemRoot ?? 'C:\\Windows',
            'System32/WindowsPowerShell/v1.0/Modules',
          ),
          ...variables,
        },
        stdio: ['ignore', 'pipe', 'pipe'],
      },
    );
    let output = '',
      error = '';
    child.stdout!.setEncoding('utf8').on('data', (chunk) => {
      output += chunk;
    });
    child.stderr!.setEncoding('utf8').on('data', (chunk) => {
      error += chunk;
    });
    child.once('error', reject);
    child.once('exit', (code) =>
      code === 0
        ? resolve(output.trim())
        : reject(new Error(error.trim() || 'Windows 操作失败。')),
    );
  });
}

export async function configureAutostart(
  name: string,
  executable: string,
  enabled: boolean,
) {
  await powershell(
    `
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey('Software\\Microsoft\\Windows\\CurrentVersion\\Run');
    try {
      if ($env:OB_ENABLED -eq 'true') { $key.SetValue($env:OB_NAME, '"' + $env:OB_EXE + '" --service') }
      else { $key.DeleteValue($env:OB_NAME, $false) }
    } finally { $key.Close() }
  `,
    { OB_NAME: name, OB_EXE: executable, OB_ENABLED: String(enabled) },
  );
}

export async function forceOwnedProcess(
  pid: number,
  executable: string,
  launchedAt: number,
) {
  await powershell(
    `
    $p = Get-CimInstance Win32_Process -Filter ('ProcessId=' + $env:OB_PID);
    if ($null -eq $p) { exit 0 }
    $created = ([DateTimeOffset]$p.CreationDate).ToUnixTimeMilliseconds();
    if ($p.ExecutablePath -ine $env:OB_EXE -or $created -lt [double]$env:OB_STARTED -or $created -gt ([double]$env:OB_STARTED + 15000)) { throw '后台身份不匹配，未结束进程。' }
    $process = [System.Diagnostics.Process]::GetProcessById([int]$env:OB_PID);
    if ($process.MainModule.FileName -ine $env:OB_EXE -or ([DateTimeOffset]$process.StartTime).ToUnixTimeMilliseconds() -ne $created) { throw '后台身份已变化。' }
    $process.Kill(); if (-not $process.WaitForExit(5000)) { throw '后台没有退出。' }
  `,
    { OB_PID: String(pid), OB_EXE: executable, OB_STARTED: String(launchedAt) },
  );
}

export async function wakeWpsRelay() {
  await powershell(
    `Start-Process 'ksoWPSCloudSvr://start=RelayHttpServer' -WindowStyle Hidden`,
  );
}

// The only deferred deletion is the running installed executable itself.
// No recursive deletion, wildcards, user-data paths or cross-shell commands.
export function scheduleSelfRemoval(
  executable: string,
  root: string,
  hash: string,
) {
  const cleanupScript = `$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue';
    $target = [IO.Path]::GetFullPath($env:OB_EXE);
    $root = [IO.Path]::GetFullPath($env:OB_ROOT);
    if ([IO.Path]::GetDirectoryName($target) -ine $root -or [IO.Path]::GetFileName($target) -notin @('OfficeBridge.exe','OfficeBridge-Doubao.exe')) { throw '拒绝清理无关路径。' }
    $parent = Get-Process -Id ([int]$env:OB_PID) -ErrorAction SilentlyContinue;
    if ($parent) { $parent.WaitForExit() }
    if (-not (Test-Path -LiteralPath $root)) { exit 0 }
    if (((Get-Item -LiteralPath $root).Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) { throw '清理目录已变化。' }
    $lockPath = [IO.Path]::Combine($root, 'operation.lock');
    try { $lock = [IO.File]::Open($lockPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::Read) } catch { exit 0 }
    try {
    $owner = [Text.Encoding]::ASCII.GetBytes([string]$PID); $lock.Write($owner, 0, $owner.Length); $lock.Flush();
    if (Test-Path -LiteralPath ([IO.Path]::Combine($root, 'installation.json'))) { exit 0 }
    if (Test-Path -LiteralPath $target) {
      if (((Get-Item -LiteralPath $target).Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0 -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ine $env:OB_HASH) { throw '程序文件已变化，未删除。' }
    }
    for ($attempt=0; $attempt -lt 30; $attempt++) {
      try { if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }; break } catch { Start-Sleep -Milliseconds 200 }
    }
    if (Test-Path -LiteralPath $target) { throw '程序文件仍被占用。' }
    } finally { $lock.Dispose(); Remove-Item -LiteralPath $lockPath }
    if ((Test-Path -LiteralPath $root) -and @(Get-ChildItem -LiteralPath $root -Force).Count -eq 0) { Remove-Item -LiteralPath $root }
  `;
  // Start-Process creates a separate hidden Windows console lifetime. Node's
  // DETACHED_PROCESS can silently skip PowerShell's command on some hosts.
  return powershell(
    `Start-Process -FilePath ([IO.Path]::Combine($PSHOME, 'powershell.exe')) -WindowStyle Hidden -ArgumentList @('-NoProfile','-NonInteractive','-WindowStyle','Hidden','-EncodedCommand',$env:OB_CLEANUP_SCRIPT)`,
    {
      OB_EXE: executable,
      OB_ROOT: root,
      OB_PID: String(process.pid),
      OB_HASH: hash,
      OB_CLEANUP_SCRIPT: Buffer.from(cleanupScript, 'utf16le').toString(
        'base64',
      ),
    },
  );
}
