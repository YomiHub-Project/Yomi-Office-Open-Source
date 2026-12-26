# Yomi-Office Open Source v0.1.9 - Headless Edge/Chrome #selftest runner (stderr console capture)
param(
  [string]$Portable,
  [string]$Tag = 'v019',
  [string]$DistDir,
  [ValidateSet('auto', 'edge', 'chrome')]
  [string]$Browser = 'auto',
  [int]$TimeoutSec = 120
)

$ErrorActionPreference = 'Continue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Find-HeadlessBrowser([string]$pref) {
  $chromeCands = @(
    "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
    "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe"
  )
  $edgeCands = @(
    "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
    "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe"
  )
  if ($pref -eq 'edge') { return ($edgeCands | Where-Object { Test-Path $_ } | Select-Object -First 1) }
  if ($pref -eq 'chrome') { return ($chromeCands | Where-Object { Test-Path $_ } | Select-Object -First 1) }
  return (($chromeCands + $edgeCands) | Where-Object { Test-Path $_ } | Select-Object -First 1)
}

Add-Type -TypeDefinition @"
using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;

public sealed class OosMiniStaticServer : IDisposable {
  private readonly TcpListener listener;
  private readonly string root;
  private volatile bool running = true;
  public int Port { get; private set; }

  public OosMiniStaticServer(string rootDir) {
    root = Path.GetFullPath(rootDir);
    listener = new TcpListener(IPAddress.Loopback, 0);
    listener.Start();
    Port = ((IPEndPoint)listener.LocalEndpoint).Port;
    Thread t = new Thread(AcceptLoop) { IsBackground = true };
    t.Start();
  }

  private void AcceptLoop() {
    while (running) {
      TcpClient c;
      try { c = listener.AcceptTcpClient(); } catch { return; }
      ThreadPool.QueueUserWorkItem(o => Handle((TcpClient)o), c);
    }
  }

  private void Handle(TcpClient c) {
    using (c)
    using (NetworkStream ns = c.GetStream()) {
      c.ReceiveTimeout = 15000;
      MemoryStream hb = new MemoryStream();
      int last4 = 0;
      while (true) {
        int b = ns.ReadByte();
        if (b < 0) return;
        hb.WriteByte((byte)b);
        last4 = (last4 << 8) | b;
        if (last4 == 0x0D0A0D0A) break;
        if (hb.Length > 65536) return;
      }
      string head = Encoding.ASCII.GetString(hb.ToArray());
      string first = head.Split(new[] { "\r\n" }, StringSplitOptions.None)[0];
      string[] rl = first.Split(' ');
      if (rl.Length < 2) return;
      string reqPath = Uri.UnescapeDataString(rl[1].Split('?')[0]);
      if (reqPath == "/") reqPath = "/index.html";
      string full = Path.GetFullPath(Path.Combine(root, reqPath.TrimStart('/').Replace('/', '\\')));
      if (!full.StartsWith(root, StringComparison.OrdinalIgnoreCase) || !File.Exists(full)) {
        byte[] nf = Encoding.UTF8.GetBytes("Not found");
        Write(ns, 404, "text/plain", nf);
        return;
      }
      Write(ns, 200, Mime(full), File.ReadAllBytes(full));
    }
  }

  private static void Write(Stream s, int code, string ct, byte[] data) {
    string h = "HTTP/1.1 " + code + (code == 200 ? " OK" : " Not Found") +
      "\r\nContent-Type: " + ct + "\r\nContent-Length: " + data.Length +
      "\r\nCache-Control: no-cache\r\nConnection: close\r\n\r\n";
    byte[] hb = Encoding.ASCII.GetBytes(h);
    s.Write(hb, 0, hb.Length);
    s.Write(data, 0, data.Length);
    s.Flush();
  }

  private static string Mime(string f) {
    switch (Path.GetExtension(f).ToLowerInvariant()) {
      case ".html": return "text/html; charset=utf-8";
      case ".js": return "application/javascript; charset=utf-8";
      case ".css": return "text/css; charset=utf-8";
      case ".json": return "application/json";
      case ".png": return "image/png";
      case ".jpg": return "image/jpeg";
      case ".svg": return "image/svg+xml";
      case ".ico": return "image/x-icon";
      case ".woff2": return "font/woff2";
      case ".woff": return "font/woff";
      case ".ttf": return "font/ttf";
      case ".wasm": return "application/wasm";
      default: return "application/octet-stream";
    }
  }

  public void Dispose() {
    running = false;
    try { listener.Stop(); } catch {}
  }
}
"@

$browserExe = Find-HeadlessBrowser $Browser
if (-not $browserExe) { Write-Error "No Edge or Chrome executable found."; exit 2 }

$dir = "$env:TEMP\OOS019_st_$Tag"
$brProf = "$env:TEMP\oos_sth_$Tag"
$log = "$env:TEMP\oos_st_$Tag.log"
$outNull = "$env:TEMP\oos_st_out_$Tag.txt"
Remove-Item $dir, $brProf, $log, $outNull -Recurse -Force -EA SilentlyContinue
New-Item -ItemType Directory -Force -Path $brProf | Out-Null

$lp = $null
$srv = $null
$bp = $null
$port = 0

try {
  if ($Portable -and (Test-Path $Portable)) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::ExtractToDirectory($Portable, $dir)
    $lp = Start-Process "$dir\OfficeOpenSource.exe" -PassThru
    for ($n = 0; $n -lt 60 -and -not (Test-Path "$dir\data\server.port"); $n++) { Start-Sleep -Milliseconds 250 }
    if (Test-Path "$dir\data\server.port") { $port = [int](Get-Content "$dir\data\server.port" -Raw).Trim() }
  } else {
    if (-not $DistDir) { $DistDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist' }
    if (-not (Test-Path (Join-Path $DistDir 'index.html'))) { Write-Error "Missing dist directory: $DistDir"; exit 2 }
    $srv = New-Object OosMiniStaticServer($DistDir)
    $port = $srv.Port
  }

  if ($port -le 0) { Write-Error "Failed to obtain local server port."; exit 3 }

  $url = "http://127.0.0.1:$port/index.html?host=win#selftest"
  $bp = Start-Process $browserExe -ArgumentList "--headless=new --disable-gpu --user-data-dir=`"$brProf`" --enable-logging=stderr --v=0 --window-size=1366,800 --remote-debugging-port=0 `"$url`"" -RedirectStandardError $log -RedirectStandardOutput $outNull -PassThru -WindowStyle Hidden

  $deadline = (Get-Date).AddSeconds($TimeoutSec)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Seconds 1
    if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'OOSTEST DONE' -Quiet)) { break }
    if ($bp.HasExited) { break }
  }
  Start-Sleep -Milliseconds 400

  $lines = @()
  if (Test-Path $log) {
    $lines = @(Get-Content $log -Encoding UTF8 | Select-String 'OOSTEST' | ForEach-Object {
      ($_.Line -replace '^.*?"OOSTEST', 'OOSTEST' -replace '", source:.*$', '')
    })
  }

  foreach ($ln in $lines) { Write-Output "[$Tag] $ln" }
  $doneLine = $lines | Where-Object { $_ -match '^OOSTEST DONE' } | Select-Object -Last 1
  if (-not $doneLine) {
    Write-Output "[$Tag] ERROR: OOSTEST DONE not captured within ${TimeoutSec}s (browser=$(Split-Path -Leaf $browserExe))"
    exit 1
  }
  exit 0
}
finally {
  if ($bp -and -not $bp.HasExited) { try { Stop-Process -Id $bp.Id -Force -EA SilentlyContinue } catch {} }
  Get-CimInstance Win32_Process -Filter "Name='msedge.exe' OR Name='chrome.exe'" -EA SilentlyContinue |
    Where-Object { $_.CommandLine -match [regex]::Escape("oos_sth_$Tag") } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -EA SilentlyContinue }
  if ($lp -and -not $lp.HasExited) { try { Stop-Process -Id $lp.Id -Force -EA SilentlyContinue } catch {} }
  if ($srv) { try { $srv.Dispose() } catch {} }
  Start-Sleep -Milliseconds 300
  Remove-Item $dir, $brProf, $log, $outNull -Recurse -Force -EA SilentlyContinue
}
