/**
 * winrunner.js — 远程（Linux/macOS → Windows）执行 PowerShell 的“交互会话”通道。
 *
 * 为什么不能直接 SSH 跑：SSH 落在 session 0，Word 的 COM 对象只在用户登录的
 * 交互会话（session 1）里注册，GetActiveObject 会报 MK_E_UNAVAILABLE。
 *
 * 做法：在 Windows 上放一个计划任务（Interactive），SSH 侧只负责写请求、触发任务、
 * 等结果文件。任务用 wscript 隐藏窗口启动 PowerShell，桌面不会闪黑框。
 *
 * 通道设计（0.1.4 起）：
 *   - 每个请求一个独立队列目录 queue/<id>/，里面放 req.json、产出 out.json。
 *     旧版所有请求共用一个 req.json/out.json，两个请求并发就会互相覆盖。
 *   - runner 启动时扫一遍 queue，处理所有“有 req、没 out”的目录，因此计划任务
 *     被多次触发、多个实例并行、或某个实例中途崩掉，都不会丢掉后来的请求。
 *   - 任务设置成 MultipleInstances=Parallel：卡住的一次执行不能堵住后续请求
 *     （旧版是 IgnoreNew，两个没退出的 runner 就能让整条通道排队不动）。
 *   - runner 内部对每次执行设超时（Start-Job + Wait-Job），超时也一定写 out.json，
 *     不留僵尸进程；prepare 时顺手清掉 >10 分钟的残留 runner 和 >1 小时的队列目录。
 */
import { runPowerShell } from './transport.js';

const TASK = 'DSH-ENDNOTE-CWYW';
const BASE_EXPR = "Join-Path $env:TEMP 'dsh-endnote-cwyw'";

let prepared = false;

function baseBlock() {
  return `$base = ${BASE_EXPR}
$queue = Join-Path $base 'queue'
if (-not (Test-Path $queue)) { New-Item -ItemType Directory -Path $queue -Force | Out-Null }`;
}

const PREPARE_SCRIPT = `$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
function Emit($o) { $o | ConvertTo-Json -Compress -Depth 6 }
${baseBlock()}

# 清掉放太久的队列目录（请求方已放弃）
Get-ChildItem -LiteralPath $queue -Directory -ErrorAction SilentlyContinue |
  Where-Object { $_.CreationTime -lt (Get-Date).AddHours(-1) } |
  ForEach-Object { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction SilentlyContinue }

# 清掉卡死的 runner（>10 分钟；Word 有模态对话框时它可能永远不返回）
try {
  Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction Stop |
    Where-Object { $_.CommandLine -and ($_.CommandLine -like '*dsh-endnote-cwyw*') -and ($_.CommandLine -like '*runner.ps1*') -and $_.CreationDate -and $_.CreationDate -lt (Get-Date).AddMinutes(-10) } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
} catch { }

$runner = Join-Path $base 'runner.ps1'
$vbs = Join-Path $base 'hidden.vbs'
$cmd = Join-Path $base 'run.cmd'

$runnerText = @'
$ErrorActionPreference = "Continue"
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$base = Split-Path -Parent $MyInvocation.MyCommand.Path
$queue = Join-Path $base "queue"
if (-not (Test-Path -LiteralPath $queue)) { exit 0 }
$pending = Get-ChildItem -LiteralPath $queue -Directory -ErrorAction SilentlyContinue |
  Where-Object { (Test-Path -LiteralPath (Join-Path $_.FullName "req.json")) -and -not (Test-Path -LiteralPath (Join-Path $_.FullName "out.json")) } |
  Sort-Object CreationTime
foreach ($jobDir in $pending) {
  $outPath = Join-Path $jobDir.FullName "out.json"
  $req = $null
  try { $req = Get-Content -Raw -LiteralPath (Join-Path $jobDir.FullName "req.json") | ConvertFrom-Json } catch { }
  if (-not $req) { continue }
  $timeoutSec = 120
  if ($req.timeoutSec) { $timeoutSec = [int]$req.timeoutSec }
  $output = ""
  try {
    $exe = Join-Path $PSHOME 'powershell.exe'
    if (-not (Test-Path -LiteralPath $exe)) { $exe = (Get-Command powershell.exe).Source }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $exe
    $psi.Arguments = "-NoProfile -NonInteractive -EncodedCommand " + $req.encoded
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    $outTask = $proc.StandardOutput.ReadToEndAsync()
    $errTask = $proc.StandardError.ReadToEndAsync()
    if ($proc.WaitForExit($timeoutSec * 1000)) {
      $output = $outTask.Result
      $errText = $errTask.Result
      if ((-not $output) -and $errText) { $output = $errText }
    } else {
      try { $proc.Kill() } catch { }
      $output = '{"ok":false,"error":"interactive_timeout_inner: 电脑端执行超时（Word 可能被模态对话框占住）；先在电脑上点掉对话框再重试"}'
    }
  } catch {
    $msg = $_.Exception.Message -replace '"', "'"
    $output = '{"ok":false,"error":"runner_failed: ' + $msg + '"}'
  }
  try {
    $tmp = Join-Path $jobDir.FullName "out.tmp"
    @{ id = $req.id; output = [string]$output } | ConvertTo-Json -Compress | Set-Content -LiteralPath $tmp -Encoding UTF8
    Move-Item -LiteralPath $tmp -Destination $outPath -Force
  } catch { }
}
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

# 关键：允许并行实例，否则一次卡住的执行会把后续所有请求排队（IgnoreNew）
try {
  $task = Get-ScheduledTask -TaskName '${TASK}' -ErrorAction Stop
  $settings = $task.Settings
  if ($settings.MultipleInstances -ne 'Parallel') {
    $settings.MultipleInstances = 'Parallel'
    $settings.ExecutionTimeLimit = 'PT30M'
    Set-ScheduledTask -TaskName '${TASK}' -Settings $settings | Out-Null
  }
} catch { }

$list = schtasks.exe /query /tn '${TASK}' /fo LIST 2>&1 | Out-String
Emit @{ ok = $true; dir = $base; task = '${TASK}'; status = ($list -replace '\\r?\\n', ' ').Trim() }
`;

export async function prepareRemote(config, timeoutMs = 60000, force = false) {
  if (prepared && !force) return { ok: true, cached: true };
  const result = await runPowerShell(config, PREPARE_SCRIPT, timeoutMs);
  const data = parseJson(result);
  if (data?.ok) {
    prepared = true;
    return data;
  }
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
  const encoded = Buffer.from(script, 'utf16le').toString('base64');
  const id = `${Date.now()}-${Math.random().toString(16).slice(2, 8)}`;
  const request = { id, encoded, timeoutSec: Math.max(15, Math.ceil(timeoutMs / 1000)) };
  const payload = Buffer.from(JSON.stringify(request), 'utf8').toString('base64');
  const seconds = Math.max(10, Math.ceil(timeoutMs / 1000));

  // 一次 SSH 往返里完成「写请求 → 触发任务 → 等结果」，省掉原来第二条 SSH 的开销。
  const body = `$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
${baseBlock()}
$jobDir = Join-Path $queue '${id}'
New-Item -ItemType Directory -Path $jobDir -Force | Out-Null
[IO.File]::WriteAllBytes((Join-Path $jobDir 'req.tmp'), [Convert]::FromBase64String('${payload}'))
Move-Item -LiteralPath (Join-Path $jobDir 'req.tmp') -Destination (Join-Path $jobDir 'req.json') -Force
$runText = & schtasks.exe /run /tn '${TASK}' 2>&1 | Out-String
if ($LASTEXITCODE -ne 0) {
  $clean = (($runText -replace '[\\r\\n]+', ' ').Trim()) -replace '"', "'"
  [Console]::Out.Write('{"ok":false,"error":"task_dispatch_failed: ' + $clean + '"}')
  exit 0
}
$outPath = Join-Path $jobDir 'out.json'
$deadline = (Get-Date).AddSeconds(${seconds})
while ((Get-Date) -lt $deadline) {
  if (Test-Path -LiteralPath $outPath) {
    try { $o = Get-Content -Raw -LiteralPath $outPath | ConvertFrom-Json } catch { $o = $null }
    if ($o -and $o.id -eq '${id}') {
      [Console]::Out.Write([string]$o.output)
      exit 0
    }
  }
  Start-Sleep -Milliseconds 200
}
[Console]::Out.Write('{"ok":false,"error":"interactive_timeout: 电脑端在超时内没有返回（Word 可能被模态对话框占住，或计划任务 ${TASK} 被禁用）"}')
`;

  let result = null;
  for (let attempt = 0; attempt < 2; attempt += 1) {
    if (attempt === 0) {
      const ready = await prepareRemote(config, 60000);
      if (!ready?.ok) return { ok: false, stdout: '', stderr: ready?.error ?? 'prepare failed' };
    } else {
      // 第一次只剩 dispatch 失败（例如电脑重启后计划任务没了）：重建通道再试一次
      await prepareRemote(config, 90000, true);
    }
    result = await runPowerShell(config, body, timeoutMs + 60000);
    const data = parseJson(result);
    const dispatchFailed = /^task_dispatch_failed/.test(String(data?.error ?? ''));
    if (!dispatchFailed) break;
  }

  // SSH 半路断掉（stdout 空）时，结果可能已经躺在电脑上：补一次“只取结果”
  if (!String(result?.stdout ?? '').trim()) {
    const collect = `$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
${baseBlock()}
$outPath = Join-Path $queue '${id}/out.json'
if (Test-Path -LiteralPath $outPath) {
  try { $o = Get-Content -Raw -LiteralPath $outPath | ConvertFrom-Json } catch { $o = $null }
  if ($o -and $o.id -eq '${id}') { [Console]::Out.Write([string]$o.output); exit 0 }
}
[Console]::Out.Write('{"ok":false,"error":"interactive_timeout: 电脑端没有返回结果（SSH 可能中断）；先确认计划任务 ${TASK} 在跑"}')
`;
    const second = await runPowerShell(config, collect, 60000);
    if (String(second.stdout ?? '').trim()) result = second;
  }

  return { ok: result?.ok ?? false, stdout: result?.stdout ?? '', stderr: result?.stderr ?? '', code: result?.code };
}
