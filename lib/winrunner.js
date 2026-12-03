/**
 * winrunner.js — 远程（Linux/macOS → Windows）执行 PowerShell 的“交互会话”通道。
 *
 * 为什么不能直接 SSH 跑：SSH 落在 session 0，Word 的 COM 对象只在用户登录的
 * 交互会话（session 1）里注册，GetActiveObject 会报 MK_E_UNAVAILABLE。
 *
 * 做法：在 Windows 上放一个计划任务（Interactive），SSH 侧只负责写请求、触发任务、
 * 等结果文件。任务用 wscript 隐藏窗口启动 PowerShell，桌面不会闪黑框。
 */
import { runPowerShell } from './transport.js';

const TASK = 'DSH-ENDNOTE-CWYW';
const DIR_EXPR = "Join-Path $env:TEMP 'dsh-endnote-cwyw'";

let prepared = false;

function remoteDirBlock() {
  return `$dir = ${DIR_EXPR}
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }`;
}

const PREPARE_SCRIPT = `$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
function Emit($o) { $o | ConvertTo-Json -Compress -Depth 6 }
${remoteDirBlock()}
$runner = Join-Path $dir 'runner.ps1'
$vbs = Join-Path $dir 'hidden.vbs'
$cmd = Join-Path $dir 'run.cmd'

$runnerText = @'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$reqPath = Join-Path $dir 'req.json'
$outPath = Join-Path $dir 'out.json'
$req = Get-Content -Raw -LiteralPath $reqPath | ConvertFrom-Json
$output = & powershell -NoProfile -NonInteractive -EncodedCommand $req.encoded 2>$null | Out-String
$result = @{ id = $req.id; output = $output }
$result | ConvertTo-Json -Compress | Set-Content -LiteralPath $outPath -Encoding UTF8
'@
Set-Content -LiteralPath $runner -Value $runnerText -Encoding UTF8

$vbsText = @'
Set sh = CreateObject("WScript.Shell")
sh.Run "powershell -NoProfile -ExecutionPolicy Bypass -File """ & WScript.Arguments(0) & """", 0, False
'@
Set-Content -LiteralPath $vbs -Value $vbsText -Encoding ASCII

$cmdText = '@echo off' + [Environment]::NewLine + 'wscript.exe //B //Nologo "%~dp0hidden.vbs" "%~dp0runner.ps1"' + [Environment]::NewLine
Set-Content -LiteralPath $cmd -Value $cmdText -Encoding ASCII

$action = '"' + $cmd + '"'
schtasks.exe /create /tn '${TASK}' /tr $action /sc once /st 23:59 /f /it 2>&1 | Out-Null
$list = schtasks.exe /query /tn '${TASK}' /fo LIST 2>&1 | Out-String
Emit @{ ok = $true; dir = $dir; status = ($list -replace '\r?\n', ' ').Trim() }
`;

export async function prepareRemote(config, timeoutMs = 60000) {
  if (prepared) return { ok: true, cached: true };
  const result = await runPowerShell(config, PREPARE_SCRIPT, timeoutMs);
  const data = parseJson(result);
  if (data?.ok) prepared = true;
  return data ?? { ok: false, error: `远程初始化失败：${(result.stderr || result.stdout).slice(0, 300)}` };
}

function parseJson(result) {
  const text = String(result?.stdout ?? '').trim();
  const line = text.split(/\r?\n/).filter(Boolean).pop() ?? '';
  try {
    return JSON.parse(line);
  } catch {
    return null;
  }
}

/** 在交互会话里执行一段 PowerShell，返回其 stdout（脚本自己输出 JSON）。 */
export async function runInteractive(config, script, timeoutMs = 120000) {
  const ready = await prepareRemote(config);
  if (!ready?.ok) return { ok: false, stdout: '', stderr: ready?.error ?? 'prepare failed' };

  const id = `${Date.now()}-${Math.random().toString(16).slice(2, 8)}`;
  const encoded = Buffer.from(script, 'utf16le').toString('base64');
  const payload = Buffer.from(JSON.stringify({ id, encoded }), 'utf8').toString('base64');

  const submit = `$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
function Emit($o) { $o | ConvertTo-Json -Compress -Depth 6 }
${remoteDirBlock()}
[IO.File]::WriteAllBytes((Join-Path $dir 'req.tmp'), [Convert]::FromBase64String('${payload}'))
Move-Item -LiteralPath (Join-Path $dir 'req.tmp') -Destination (Join-Path $dir 'req.json') -Force
schtasks.exe /run /tn '${TASK}' 2>&1 | Out-Null
Emit @{ ok = $true; id = '${id}' }
`;

  let submitted = null;
  let lastError = '';
  for (let attempt = 0; attempt < 3 && !submitted?.ok; attempt += 1) {
    if (attempt > 0) await new Promise((resolve) => setTimeout(resolve, 500));
    const submitResult = await runPowerShell(config, submit, 60000);
    submitted = parseJson(submitResult);
    if (!submitted?.ok) {
      lastError = String(submitResult.stderr ?? '')
        .replace(/[\s\S]*CLIXML/, '')
        .replace(/\*\* WARNING[\s\S]*?\*\*\n?/g, '')
        .slice(0, 200);
    }
  }
  if (!submitted?.ok) {
    return { ok: false, stdout: '', stderr: `task dispatch failed: ${lastError}` };
  }

  const seconds = Math.max(10, Math.ceil(timeoutMs / 1000));
  const wait = `$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
function Emit($o) { $o | ConvertTo-Json -Compress -Depth 6 }
${remoteDirBlock()}
$deadline = (Get-Date).AddSeconds(${seconds})
while ((Get-Date) -lt $deadline) {
  $outPath = Join-Path $dir 'out.json'
  if (Test-Path $outPath) {
    try { $o = Get-Content -Raw -LiteralPath $outPath | ConvertFrom-Json } catch { $o = $null }
    if ($o -and $o.id -eq '${id}') {
      [Console]::Out.Write($o.output)
      exit 0
    }
  }
  Start-Sleep -Milliseconds 250
}
[Console]::Out.Write('{"ok":false,"error":"interactive_timeout: 计划任务未在超时内返回（确认 Windows 已登录且任务 DSH-ENDNOTE-CWYW 可用）"}')
`;

  const waited = await runPowerShell(config, wait, timeoutMs + 30000);
  return { ok: waited.ok, stdout: waited.stdout, stderr: waited.stderr, code: waited.code };
}
