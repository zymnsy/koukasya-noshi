# 光菓舎 のし紙印刷ツール: Windows用紙サイズ自動登録スクリプト
# 実行すると、のし紙の用紙サイズを Windows のフォーム一覧に登録します。
# 管理者権限が必要です。右クリック→「PowerShellで実行」または管理者権限PowerShellから実行してください。

#requires -RunAsAdministrator

# ------- 自動的に管理者権限で再実行 -------
$current = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = New-Object Security.Principal.WindowsPrincipal($current)
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host "管理者権限で再起動します..." -ForegroundColor Yellow
    Start-Process powershell.exe -Verb RunAs -ArgumentList "-NoExit","-ExecutionPolicy","Bypass","-File","`"$PSCommandPath`""
    exit
}

Write-Host "==================================" -ForegroundColor Cyan
Write-Host " のし紙 用紙サイズ登録スクリプト" -ForegroundColor Cyan
Write-Host "==================================" -ForegroundColor Cyan
Write-Host ""

# ------- Win32 API バインディング -------
$apiCode = @'
using System;
using System.Runtime.InteropServices;

public static class WinPrintForm {
    [StructLayout(LayoutKind.Sequential)]
    public struct SIZEL { public int cx; public int cy; }

    [StructLayout(LayoutKind.Sequential)]
    public struct RECTL { public int left; public int top; public int right; public int bottom; }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct FORM_INFO_1 {
        public uint Flags;
        [MarshalAs(UnmanagedType.LPWStr)] public string pName;
        public SIZEL Size;
        public RECTL ImageableArea;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct PRINTER_DEFAULTS {
        public IntPtr pDatatype;
        public IntPtr pDevMode;
        public int DesiredAccess;
    }

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint="OpenPrinterW")]
    public static extern bool OpenPrinter(
        [MarshalAs(UnmanagedType.LPWStr)] string pPrinterName,
        out IntPtr phPrinter,
        ref PRINTER_DEFAULTS pDefault);

    [DllImport("winspool.drv", SetLastError = true)]
    public static extern bool ClosePrinter(IntPtr hPrinter);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint="AddFormW")]
    public static extern bool AddForm(IntPtr hPrinter, uint Level, ref FORM_INFO_1 pForm);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint="DeleteFormW")]
    public static extern bool DeleteForm(
        IntPtr hPrinter,
        [MarshalAs(UnmanagedType.LPWStr)] string pFormName);
}
'@

if (-not ([System.Management.Automation.PSTypeName]'WinPrintForm').Type) {
    Add-Type -TypeDefinition $apiCode -Language CSharp
}

# ------- 登録するフォーム定義 -------
# Windows のフォーム単位は 0.001mm
$forms = @(
    @{ Name = "のし豆判 267x151";        W = 267; H = 151 },
    @{ Name = "のし京特厚8号 210x120";   W = 210; H = 120 },
    @{ Name = "のし京特厚7号 210x105";   W = 210; H = 105 }
)

# ------- 印刷サーバーをオープン -------
$serverName = "\\$env:COMPUTERNAME"
$defaults = New-Object WinPrintForm+PRINTER_DEFAULTS
$defaults.pDatatype = [IntPtr]::Zero
$defaults.pDevMode = [IntPtr]::Zero
# SERVER_ACCESS_ADMINISTER = 0x00000001
$defaults.DesiredAccess = 0x00000001

$hPrinter = [IntPtr]::Zero
$opened = [WinPrintForm]::OpenPrinter($serverName, [ref]$hPrinter, [ref]$defaults)
if (-not $opened) {
    $err = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
    Write-Host "✗ 印刷サーバーのオープンに失敗しました（エラーコード: $err）" -ForegroundColor Red
    Read-Host "Enterで終了"
    exit 1
}
Write-Host "✓ 印刷サーバーをオープンしました: $serverName" -ForegroundColor Green
Write-Host ""

# ------- 各フォームを登録（既存があれば上書き） -------
$success = 0
$failed = 0

foreach ($f in $forms) {
    $info = New-Object WinPrintForm+FORM_INFO_1
    $info.Flags = 0
    $info.pName = $f.Name
    $size = New-Object WinPrintForm+SIZEL
    $size.cx = $f.W * 1000
    $size.cy = $f.H * 1000
    $info.Size = $size
    $rect = New-Object WinPrintForm+RECTL
    $rect.left = 0
    $rect.top = 0
    $rect.right = $f.W * 1000
    $rect.bottom = $f.H * 1000
    $info.ImageableArea = $rect

    # 既存があれば一旦削除
    [WinPrintForm]::DeleteForm($hPrinter, $f.Name) | Out-Null

    # 追加
    $ok = [WinPrintForm]::AddForm($hPrinter, 1, [ref]$info)
    if ($ok) {
        Write-Host ("  ✓ 登録: {0,-30}  {1}×{2} mm" -f $f.Name, $f.W, $f.H) -ForegroundColor Green
        $success++
    } else {
        $err = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
        Write-Host ("  ✗ 失敗: {0}  (エラー: {1})" -f $f.Name, $err) -ForegroundColor Red
        $failed++
    }
}

[WinPrintForm]::ClosePrinter($hPrinter) | Out-Null

Write-Host ""
Write-Host "==================================" -ForegroundColor Cyan
Write-Host "完了: 成功 $success 件 / 失敗 $failed 件" -ForegroundColor Cyan
Write-Host "==================================" -ForegroundColor Cyan
Write-Host ""

if ($success -gt 0) {
    Write-Host "確認方法:" -ForegroundColor Yellow
    Write-Host "  「コントロールパネル」→「デバイスとプリンター」→ 任意のプリンタを選択"
    Write-Host "  → 上部「印刷サーバー プロパティ」→「フォーム」タブで一覧確認できます"
    Write-Host ""
    Write-Host "印刷時:" -ForegroundColor Yellow
    Write-Host "  Chromeの印刷ダイアログ → 「詳細設定」→「用紙サイズ」のプルダウンで"
    Write-Host "  「のし豆判 267x151」等を選択 → 印刷"
    Write-Host ""
    Write-Host "プリンタの手差しトレイに のし紙 をセットして印刷してください。"
}

Write-Host ""
Read-Host "Enterで終了"
