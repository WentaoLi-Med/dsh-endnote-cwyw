/**
 * word.js — 在 Windows 上驱动 Word（COM）与 EndNote CWYW。
 *
 * 所有操作都写成一段 PowerShell，通过 transport 送过去；脚本自带 try/catch，
 * 始终输出一行 JSON，Node 侧解析。
 */
import { runPowerShell, resolveBackend } from './transport.js';
import { runInteractive } from './winrunner.js';

const PRELUDE = `$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
function Emit($o) { $o | ConvertTo-Json -Compress -Depth 8 }
`;

const DOC_HELPERS = `
function Get-Doc($app, $name) {
  if ([string]::IsNullOrWhiteSpace($name)) { return $app.ActiveDocument }
  foreach ($d in $app.Documents) { if ($d.Name -like "*$name*") { return $d } }
  foreach ($d in $app.Documents) { if ($d.FullName -like "*$name*") { return $d } }
  throw "doc_not_found:$name"
}
function Get-Range($doc, $anchor) {
  if ([string]::IsNullOrWhiteSpace($anchor)) {
    $r = $doc.Content
    $r.Collapse(0) | Out-Null
    return $r
  }
  $parts = $anchor.Split(':')
  if ($parts.Count -lt 2 -or $parts[0] -ne 'p') { throw "bad_anchor:$anchor" }
  $range = $doc.Paragraphs([int]$parts[1]).Range
  $text = $range.Text
  $body = $text
  if ($body.EndsWith([string][char]13)) { $body = $body.Substring(0, $body.Length - 1) }
  $L = $body.Length
  $s = 0
  $e = $L
  if ($parts.Count -ge 3 -and $parts[2] -ne '') {
    if ($parts[2] -eq 'end') { $s = $L } elseif ($parts[2] -eq 'start') { $s = 0 } else { $s = [int]$parts[2] }
  }
  if ($parts.Count -ge 4 -and $parts[3] -ne '') {
    if ($parts[3] -eq 'end') { $e = $L } elseif ($parts[3] -eq 'start') { $e = 0 } else { $e = [int]$parts[3] }
  }
  if ($e -lt $s) { $t = $s; $s = $e; $e = $t }
  return $doc.Range($range.Start + $s, $range.Start + $e)
}
`;

function withPayload(payload, body) {
  const encoded = Buffer.from(JSON.stringify(payload ?? {}), 'utf8').toString('base64');
  return `${PRELUDE}
$p = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('${encoded}')) | ConvertFrom-Json
${DOC_HELPERS}
${body}
`;
}

function tryCatch(body) {
  return `try {
${body}
} catch {
  Emit @{ ok = $false; error = ($_.Exception.Message) }
}
`;
}

const SCRIPTS = {
  docs() {
    return withPayload({}, tryCatch(`
  $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
  $list = @()
  foreach ($d in $app.Documents) { $list += @{ name = $d.Name; path = $d.FullName; saved = $d.Saved } }
  $active = $null
  if ($app.Documents.Count -gt 0) { $active = $app.ActiveDocument.Name }
  Emit @{ ok = $true; docs = $list; active = $active }`));
  },

  insertText(payload) {
    return withPayload(payload, tryCatch(`
  $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
  $doc = Get-Doc $app $p.doc
  $doc.Activate()
  $rng = Get-Range $doc $p.anchor
  $rng.InsertAfter($p.text)
  Emit @{ ok = $true; doc = $doc.Name }`));
  },

  insertTexts(payload) {
    return withPayload(payload, tryCatch(`
  $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
  $doc = Get-Doc $app $p.doc
  $doc.Activate()
  $done = @()
  foreach ($item in $p.items) {
    $rng = Get-Range $doc $item.anchor
    $rng.InsertAfter($item.text)
    $done += [string]$item.text
  }
  Emit @{ ok = $true; doc = $doc.Name; inserted = $done.Count }`));
  },

  insertField(payload) {
    return withPayload(payload, tryCatch(`
  $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
  $doc = Get-Doc $app $p.doc
  $doc.Activate()
  $rng = Get-Range $doc $p.anchor
  $fld = $doc.Fields.Add($rng, -1, $p.code, $true)
  try { $fld.Update() } catch { }
  if ($p.resultText) { try { $fld.Result.Text = $p.resultText } catch { } }
  Emit @{ ok = $true; doc = $doc.Name; index = [int]$fld.Index; fields = $doc.Fields.Count }`));
  },

  runMacro(payload) {
    return withPayload(payload, tryCatch(`
  $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
  $doc = Get-Doc $app $p.doc
  $doc.Activate()
  $app.Run($p.macro)
  if ($p.readBack) {
    $out = @()
    for ($i = 1; $i -le $doc.Fields.Count; $i++) {
      $f = $doc.Fields.Item($i)
      $code = ''
      $res = ''
      try { if ($null -ne $f.Code.Text) { $code = [string]$f.Code.Text } } catch { }
      try { if ($null -ne $f.Result.Text) { $res = [string]$f.Result.Text } } catch { }
      $out += @{ i = $i; type = [int]$f.Type; code = $code.Trim(); result = $res.Trim() }
    }
    Emit @{ ok = $true; doc = $doc.Name; macro = $p.macro; fields = $out }
  } else {
    Emit @{ ok = $true; doc = $doc.Name; macro = $p.macro }
  }`));
  },

  loadTemplate(payload) {
    return withPayload(payload, tryCatch(`
  $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
  $addin = $app.AddIns.Add($p.path, $true)
  Emit @{ ok = $true; name = $addin.Name }`));
  },

  readFields(payload) {
    return withPayload(payload, tryCatch(`
  $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
  $doc = Get-Doc $app $p.doc
  $out = @()
  for ($i = 1; $i -le $doc.Fields.Count; $i++) {
    $f = $doc.Fields.Item($i)
    $code = ''
    $res = ''
    try { if ($null -ne $f.Code.Text) { $code = [string]$f.Code.Text } } catch { }
    try { if ($null -ne $f.Result.Text) { $res = [string]$f.Result.Text } } catch { }
    $out += @{ i = $i; type = [int]$f.Type; code = $code.Trim(); result = $res.Trim() }
  }
  Emit @{ ok = $true; doc = $doc.Name; fields = $out }`));
  },

  readDb(payload) {
    return withPayload(payload, tryCatch(`
  $src = Join-Path $p.dataPath 'sdb\\sdb.eni'
  if (-not (Test-Path $src)) { throw "library_not_found:$src" }
  $tmp = Join-Path $env:TEMP ([IO.Path]::GetRandomFileName())
  if (Test-Path $tmp) { Remove-Item $tmp -Force }
  & esentutl.exe /y $src /d $tmp /o | Out-Null
  if (-not (Test-Path $tmp)) { Copy-Item -LiteralPath $src -Destination $tmp -Force }
  $bytes = [IO.File]::ReadAllBytes($tmp)
  Remove-Item $tmp -Force -ErrorAction SilentlyContinue
  Emit @{ ok = $true; bytes = $bytes.Length; data = [Convert]::ToBase64String($bytes) }`));
  },

  discover(payload) {
    return withPayload(payload, tryCatch(`
  $roots = @($p.root)
  $cands = @()
  # 1) EndNote 自己的「最近使用的库」列表：与库放在哪个盘、是否 OneDrive 无关
  try {
    $recent = Get-Item 'HKCU:\\Software\\ISI ResearchSoft\\EndNote\\Recent Libraries' -ErrorAction Stop
    foreach ($name in $recent.GetValueNames()) { $cands += [string]($recent.GetValue($name)) }
  } catch { }
  # 2) 「文档」用系统已知文件夹（自动跟随 OneDrive/文件夹重定向），再扫一层
  $scanRoots = @()
  if (-not [string]::IsNullOrWhiteSpace($roots[0])) {
    $scanRoots = @([string]$roots[0])
  } else {
    try { $scanRoots += [Environment]::GetFolderPath('MyDocuments') } catch { }
    $scanRoots += @((Join-Path $env:USERPROFILE 'Documents'), (Join-Path $env:USERPROFILE 'Desktop'))
  }
  foreach ($r in $scanRoots) {
    if ([string]::IsNullOrWhiteSpace($r)) { continue }
    if (-not (Test-Path -LiteralPath $r)) { continue }
    Get-ChildItem -LiteralPath $r -Filter '*.enl' -ErrorAction SilentlyContinue | ForEach-Object { $cands += $_.FullName }
    Get-ChildItem -LiteralPath $r -Directory -Filter '*.Data' -ErrorAction SilentlyContinue | ForEach-Object { $cands += $_.FullName }
  }
  $found = @()
  foreach ($c in $cands) {
    if ([string]::IsNullOrWhiteSpace($c)) { continue }
    $d = [string]$c
    if ($d.EndsWith('.enl', [StringComparison]::OrdinalIgnoreCase)) { $d = $d.Substring(0, $d.Length - 4) + '.Data' }
    if (-not $d.EndsWith('.Data', [StringComparison]::OrdinalIgnoreCase)) { continue }
    if (-not (Test-Path -LiteralPath (Join-Path $d 'sdb\\sdb.eni'))) { continue }
    if ($found -contains $d) { continue }
    $found += $d
  }
  Emit @{ ok = $true; paths = $found }`));
  },

  hasWord() {
    return withPayload({}, tryCatch(`
  $en = @()
  Get-Process EndNote -ErrorAction SilentlyContinue | ForEach-Object { if ($_.MainWindowTitle) { $en += $_.MainWindowTitle } }
  $app = $null
  $wordOk = $true
  try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { $wordOk = $false }
  if ($wordOk) {
    Emit @{ ok = $true; version = $app.Version; documents = $app.Documents.Count; endnoteWindows = $en }
  } else {
    Emit @{ ok = $false; error = 'word_not_running: 请先在电脑上打开 Microsoft Word'; endnoteWindows = $en }
  }`));
  },
};

/** 调一个 Word 侧操作，返回解析后的 JSON。 */
export async function callWord(config, op, payload = {}, timeoutMs = 120000) {
  const build = SCRIPTS[op];
  if (!build) throw new Error(`未知操作: ${op}`);
  const script = build(payload);
  const result =
    resolveBackend(config) === 'ssh'
      ? await runInteractive(config, script, timeoutMs)
      : await runPowerShell(config, script, timeoutMs);
  const text = result.stdout.trim();
  const lines = text.split(/\r?\n/).filter((line) => line.trim().startsWith('{'));
  const line = lines.pop() ?? text.split(/\r?\n/).filter(Boolean).pop() ?? '';
  let data;
  try {
    data = JSON.parse(line);
  } catch {
    const detail = String(result.stderr || text).replace(/[\s\S]*CLIXML/, '').trim();
    return { ok: false, error: friendlyError(detail.slice(0, 400) || 'PowerShell 没有返回可解析的输出') };
  }
  if (!data.ok) data.error = friendlyError(data.error);
  return data;
}

export function friendlyError(message) {
  const text = String(message ?? '');
  if (/0x80010001|Call was rejected by callee|被调用方拒绝|RPC_E_CALL_REJECTED/i.test(text)) {
    return 'word_busy: Word 正忙，多半是弹着模态对话框（「加载项出现问题」或 EndNote 的「选择文献库」）。先在电脑上点掉它，再重试';
  }
  if (/interactive_timeout|timeout|超时/i.test(text)) {
    return 'word_timeout: 等不到电脑端返回。常见原因：Word 有模态对话框没点掉、EndNote 在等输入、或计划任务被禁用。先在电脑上处理对话框再重试';
  }
  if (/0x800401E3|Operation unavailable|无法获取|Could not get ActiveObject/i.test(text)) {
    return 'word_not_running: 请先在电脑上打开 Microsoft Word（人工启动，别让脚本代劳）';
  }
  return text;
}
