<#
  in.torma Jersey Studio v3.1 — Local Chromium UI + CorelDRAW COM Bridge
  Menjalankan server lokal http://127.0.0.1:47890 untuk UI Geist/Nyx
  dan meneruskan perintah langsung ke CorelDRAW.Application via COM (tanpa build C#).
#>
param(
  [int]$Port = 47890
)

$ErrorActionPreference = 'Stop'
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$UiDir = Join-Path (Split-Path -Parent $ScriptDir) 'docker-ui'
$TmpDir = [System.IO.Path]::GetTempPath()
$CmdIni = Join-Path $TmpDir 'intorma_bridge_cmd.ini'
$ResJson = Join-Path $TmpDir 'intorma_bridge_result.json'
$TmpCsv = Join-Path $TmpDir 'intorma_bridge_order.csv'

function Get-CorelApp {
  try {
    return [Runtime.InteropServices.Marshal]::GetActiveObject('CorelDRAW.Application')
  } catch {
    return $null
  }
}

function Run-CorelMacro([string]$macroName) {
  $app = Get-CorelApp
  if ($null -eq $app) {
    return '{"ok":false,"code":"NO_COREL","message":"CorelDRAW belum dibuka. Jalankan CorelDRAW dan buka file master dulu."}'
  }
  if (Test-Path $ResJson) { Remove-Item $ResJson -Force }
  try {
    $app.GMSManager.RunMacro('GlobalMacros', "inTormaJerseyStudio.$macroName")
  } catch {
    $errMsg = $_.Exception.Message -replace '"', '\"'
    return "{`"ok`":false,`"code`":`"MACRO_ERR`",`"message`":`"Gagal memanggil ${macroName}: $errMsg (Pastikan inTorma_JerseyStudio_v3.bas sudah di-import ke GlobalMacros).`"}"
  }
  if (Test-Path $ResJson) {
    return [System.IO.File]::ReadAllText($ResJson, [System.Text.Encoding]::Default)
  }
  return '{"ok":false,"code":"NO_RESULT","message":"Macro selesai tapi file result JSON tidak ditemukan."}'
}

$listener = New-Object System.Net.HttpListener
$prefix = "http://127.0.0.1:$Port/"
$listener.Prefixes.Add($prefix)
$listener.Start()
Write-Host "in.torma Jersey Studio v3.1 Bridge running at $prefix" -ForegroundColor Cyan
Write-Host "Serving UI from $UiDir (Ctrl+C untuk stop)" -ForegroundColor DarkGray

# Auto-launch Edge/Chrome frameless window if available
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
if (-not (Test-Path $edge)) { $edge = "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe" }
if (Test-Path $edge) {
  Start-Process $edge "--app=$prefix --window-size=400,820"
} else {
  Start-Process $prefix
}

$mimeMap = @{
  '.html' = 'text/html; charset=utf-8'
  '.css'  = 'text/css; charset=utf-8'
  '.js'   = 'application/javascript; charset=utf-8'
  '.json' = 'application/json; charset=utf-8'
  '.svg'  = 'image/svg+xml'
  '.ttf'  = 'font/ttf'
  '.woff2' = 'font/woff2'
}

while ($listener.IsListening) {
  $ctx = $listener.GetContext()
  $req = $ctx.Request
  $res = $ctx.Response
  $res.Headers.Add('Access-Control-Allow-Origin', '*')
  $res.Headers.Add('Access-Control-Allow-Headers', 'Content-Type')
  $res.Headers.Add('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')

  if ($req.HttpMethod -eq 'OPTIONS') {
    $res.StatusCode = 204
    $res.Close()
    continue
  }

  $path = $req.Url.AbsolutePath
  $body = ''
  if ($req.HasEntityBody) {
    $sr = New-Object System.IO.StreamReader($req.InputStream, [System.Text.Encoding]::UTF8)
    $body = $sr.ReadToEnd()
    $sr.Close()
  }

  try {
    if ($path -eq '/api/status') {
      $app = Get-CorelApp
      if ($null -eq $app) {
        $out = '{"ok":false,"corelRunning":false,"docName":"","selCount":0}'
      } else {
        $docName = ''
        $selCnt = 0
        try {
          if ($null -ne $app.ActiveDocument) {
            $docName = ($app.ActiveDocument.Name -replace '"', '\"')
            $selCnt = $app.ActiveSelectionRange.Count
          }
        } catch {}
        $out = "{`"ok`":true,`"corelRunning`":true,`"docName`":`"$docName`",`"selCount`":$selCnt}"
      }
      $bytes = [System.Text.Encoding]::UTF8.GetBytes($out)
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    elseif ($path -eq '/api/run') {
      $cfg = $body | ConvertFrom-Json
      $sourceMode = 1
      $dataPayload = $TmpCsv
      if ($cfg.sizeQty) {
        # Mode 3: input cepat SIZE:QTY (LoadOrdersFromSizeQty_V3 di VBA)
        $sourceMode = 3
        $dataPayload = [string]$cfg.sizeQty
      } elseif ($cfg.csvText) {
        [System.IO.File]::WriteAllText($TmpCsv, [string]$cfg.csvText, [System.Text.Encoding]::UTF8)
      }
      $iniLines = @(
        "BASE_SIZE=$($cfg.baseSize)"
        "PRESET=$($cfg.presetId)"
        "SOURCE_MODE=$sourceMode"
        "CSV_PATH=$dataPayload"
        "ROLL_WIDTH=$($cfg.rollWidth)"
        "GAP=$($cfg.gap)"
        "SPLIT_MAX_M=$($cfg.splitMaxM)"
        "NEST_MODE=$($cfg.nestMode)"
        "ROT_POLICY=$($cfg.rotPolicy)"
        "ADD_CUT_LABEL=$(if($cfg.addCutLabel){'1'}else{'0'})"
        "ALT_ROT_180=$(if($cfg.altRot180){'1'}else{'0'})"
      )
      [System.IO.File]::WriteAllLines($CmdIni, $iniLines, [System.Text.Encoding]::ASCII)
      $out = Run-CorelMacro 'BridgeRunFromConfig'
      $bytes = [System.Text.Encoding]::UTF8.GetBytes($out)
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    elseif ($path -eq '/api/tag') {
      $p = $body | ConvertFrom-Json
      [System.IO.File]::WriteAllLines($CmdIni, @("TAG_NAME=$($p.tagName)"), [System.Text.Encoding]::ASCII)
      $out = Run-CorelMacro 'BridgeApplyTag'
      $bytes = [System.Text.Encoding]::UTF8.GetBytes($out)
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    elseif ($path -eq '/api/preflight') {
      $out = Run-CorelMacro 'BridgePreFlight'
      $bytes = [System.Text.Encoding]::UTF8.GetBytes($out)
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    elseif ($path -eq '/api/autosusun') {
      $p = $body | ConvertFrom-Json
      [System.IO.File]::WriteAllLines($CmdIni, @("ROLL_WIDTH=$($p.rollWidth)", "GAP=$($p.gap)"), [System.Text.Encoding]::ASCII)
      $out = Run-CorelMacro 'BridgeAutoSusun'
      $bytes = [System.Text.Encoding]::UTF8.GetBytes($out)
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    elseif ($path -eq '/api/csv-template') {
      $out = Run-CorelMacro 'BridgeExportCSV'
      $bytes = [System.Text.Encoding]::UTF8.GetBytes($out)
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    elseif ($path -eq '/api/undo') {
      $out = Run-CorelMacro 'BridgeUndo'
      $bytes = [System.Text.Encoding]::UTF8.GetBytes($out)
      $res.ContentType = 'application/json; charset=utf-8'
      $res.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    else {
      $rel = if ($path -eq '/') { 'index.html' } else { $path.TrimStart('/') }
      $full = Join-Path $UiDir $rel
      if (Test-Path $full -PathType Leaf) {
        $ext = [System.IO.Path]::GetExtension($full).ToLower()
        $res.ContentType = if ($mimeMap.ContainsKey($ext)) { $mimeMap[$ext] } else { 'application/octet-stream' }
        $bytes = [System.IO.File]::ReadAllBytes($full)
        $res.OutputStream.Write($bytes, 0, $bytes.Length)
      } else {
        $res.StatusCode = 404
        $bytes = [System.Text.Encoding]::UTF8.GetBytes('Not found')
        $res.OutputStream.Write($bytes, 0, $bytes.Length)
      }
    }
  } catch {
    $res.StatusCode = 500
    $err = $_.Exception.Message -replace '"', '\"'
    $bytes = [System.Text.Encoding]::UTF8.GetBytes("{`"ok`":false,`"code`":`"SERVER_ERR`",`"message`":`"$err`"}")
    $res.ContentType = 'application/json; charset=utf-8'
    $res.OutputStream.Write($bytes, 0, $bytes.Length)
  } finally {
    $res.Close()
  }
}
