/**
 * transport.js — 把一段 PowerShell 送到“装了 Word + EndNote 的 Windows”。
 *
 * 两种后端：
 *   local  本机就是 Windows（DSH 桌面版），直接起 powershell。
 *   ssh    DSH 跑在 Linux/macOS/服务器上，通过 SSH 到那台 Windows（对方需开启 OpenSSH Server）。
 */
import { spawn } from 'node:child_process';

export function resolveBackend(config) {
  if (config.backend === 'local' || config.backend === 'ssh') return config.backend;
  return process.platform === 'win32' ? 'local' : 'ssh';
}

/** local 后端只能用在 Windows 本机：macOS 的 EndNote 没有 CWYW 自动化接口，Linux 没有 PowerShell。 */
export const LOCAL_UNSUPPORTED =
  'backend: local 只能在 Windows 本机上用（DSH 与 Word 同机）。' +
  'macOS 的 EndNote 不提供 CWYW 自动化接口，Linux 没有 PowerShell——' +
  '请把 backend 改成 ssh，并指向一台装了 Word + EndNote 的 Windows。';

export function describeBackend(config) {
  const backend = resolveBackend(config);
  if (backend === 'local') return { backend, target: 'local Windows' };
  return { backend, target: `${config.ssh.user ? `${config.ssh.user}@` : ''}${config.ssh.host || '(未配置)'}` };
}

function buildSsh(config, remote) {
  const ssh = config.ssh ?? {};
  if (!ssh.host) throw new Error('远程模式需要配置 ssh.host（装了 Word+EndNote 的 Windows 主机）');
  const args = ['-o', 'BatchMode=yes', '-o', 'StrictHostKeyChecking=no'];
  if (ssh.knownHosts) args.push('-o', `UserKnownHostsFile=${ssh.knownHosts}`);
  if (ssh.port) args.push('-p', String(ssh.port));
  if (ssh.keyPath) args.push('-i', String(ssh.keyPath));
  for (const extra of ssh.extraArgs ?? []) args.push(String(extra));
  args.push(`${ssh.user ? `${ssh.user}@` : ''}${ssh.host}`, ...remote);
  return ['ssh', args];
}

// 固定的小引导：脚本本身走 stdin（base64），避免 Windows sshd 对命令行长度有限制。
const BOOTSTRAP =
  "$ErrorActionPreference='Stop';" +
  '$b=[Console]::In.ReadToEnd();' +
  '$s=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($b.Trim()));' +
  'Invoke-Expression $s';

/** 运行 PowerShell 脚本，返回 {ok, code, stdout, stderr}。脚本自己负责输出 JSON。 */
export function runPowerShell(config, script, timeoutMs = 120000) {
  const backend = resolveBackend(config);
  if (backend === 'local' && process.platform !== 'win32') {
    return Promise.resolve({ ok: false, code: -1, stdout: '', stderr: LOCAL_UNSUPPORTED });
  }
  const payload = Buffer.from(script, 'utf8').toString('base64');
  const remote = ['powershell', '-NoProfile', '-NonInteractive', '-Command', BOOTSTRAP];
  let command;
  let args;
  try {
    [command, args] = backend === 'local' ? ['powershell', remote] : buildSsh(config, remote);
  } catch (error) {
    return Promise.resolve({ ok: false, code: -1, stdout: '', stderr: error.message });
  }

  return new Promise((resolve) => {
    let child;
    try {
      child = spawn(command, args, { stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true });
    } catch (error) {
      return resolve({ ok: false, code: -1, stdout: '', stderr: error.message });
    }
    let stdout = '';
    let stderr = '';
    let settled = false;
    const finish = (value) => {
      if (settled) return;
      settled = true;
      resolve(value);
    };
    const timer = setTimeout(() => {
      try { child.kill('SIGKILL'); } catch { /* ignore */ }
      finish({ ok: false, code: -2, stdout, stderr: 'timeout' });
    }, timeoutMs);
    try {
      child.stdin.end(payload);
    } catch {
      /* ignore */
    }
    child.stdout.on('data', (chunk) => { stdout += chunk.toString('utf8'); });
    child.stderr.on('data', (chunk) => { stderr += chunk.toString('utf8'); });
    child.on('error', (error) => {
      clearTimeout(timer);
      finish({ ok: false, code: -1, stdout, stderr: String(error?.message ?? error) });
    });
    child.on('close', (code) => {
      clearTimeout(timer);
      finish({ ok: code === 0, code, stdout, stderr });
    });
  });
}
