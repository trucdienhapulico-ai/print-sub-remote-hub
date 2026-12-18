<#
.SYNOPSIS
  Cài đặt nhanh bộ công cụ in từ xa Antigravity cho SubHub Print_sub & Hub Chính CMMSCORE.

.DESCRIPTION
  Hỗ trợ 2 chế độ:
    - Sender  : Máy tính bất kỳ (không cần máy in) -> chỉ gửi lệnh in từ xa vào Print_sub / CMMSCORE.
    - Station : Máy trạm có cắm máy in -> tải SumatraPDF portable, đặt khổ A4 mặc định, cấu hình máy in cục bộ.

.EXAMPLE
  # Cài đặt tương tác (hỏi chế độ và máy in):
  .\setup.ps1

.EXAMPLE
  # Cài đặt nhanh máy gửi lệnh từ xa (không cần máy in):
  .\setup.ps1 -Mode Sender -NonInteractive

.EXAMPLE
  # Cài đặt máy trạm có máy in và đăng ký lên Hub:
  .\setup.ps1 -Mode Station -PrinterId PRN-VP-02 -PrinterName "HP LaserJet Pro" -Location "VP Tang 2" -RegisterOnHub -NonInteractive
#>
[CmdletBinding()]
param(
    [ValidateSet("", "Sender", "Station")]
    [string]$Mode = "",
    [string]$PrinterId = "",
    [string]$PrinterName = "",
    [string]$Location = "",
    [string]$GSheetsAccount = "",
    [string]$MasterAccount = "",
    [string]$RequestedBy = "",
    [switch]$SkipDeps,
    [switch]$SkipSumatra,
    [switch]$SkipSkill,
    [switch]$RegisterOnHub,
    [switch]$NonInteractive
)

$ErrorActionPreference = "Stop"
$RepoDir = (Resolve-Path $PSScriptRoot).Path
$LocalCfgPath = Join-Path $RepoDir "config.local.json"
$BinDir = Join-Path $RepoDir "bin"
$SumatraExe = Join-Path $BinDir "SumatraPDF.exe"
$SumatraUrl = "https://www.sumatrapdfreader.org/dl/rel/3.6.1/SumatraPDF-3.6.1-64.zip"

Write-Host "=========================================================" -ForegroundColor Cyan
Write-Host "  ANTIGRAVITY REMOTE PRINT HUB - SETUP (Print_sub/CMMS)" -ForegroundColor Cyan
Write-Host "=========================================================" -ForegroundColor Cyan
Write-Host "Thu muc cai dat: $RepoDir"

# 1. Check Python
$pyCmd = Get-Command python -ErrorAction SilentlyContinue
if (-not $pyCmd) {
    throw "Khong tim thay Python 3 trong PATH. Hay cai Python 3.10+ (tich Add to PATH) roi chay lai setup.ps1."
}
$pyVer = & python --version 2>&1
Write-Host "[OK] $pyVer" -ForegroundColor Green

# 2. Choose Mode
if (-not $Mode) {
    if ($NonInteractive) {
        $Mode = "Sender"
    } else {
        Write-Host ""
        Write-Host "Chon vai tro cho may tinh nay:" -ForegroundColor Yellow
        Write-Host "  [1] Sender  - Chi gui lenh in tu xa len SubHub Print_sub / CMMSCORE (khong can may in)"
        Write-Host "  [2] Station - May tram co cam may in (nhan lenh tu Hub va in ra giay)"
        $choice = Read-Host "Nhap lua chon (1 hoac 2, mac dinh 1)"
        if ($choice -eq "2") { $Mode = "Station" } else { $Mode = "Sender" }
    }
}
Write-Host "[INFO] Che do cai dat: $Mode" -ForegroundColor Cyan

# 3. Install Python dependencies if needed
if (-not $SkipDeps) {
    Write-Host "[STEP] Kiem tra thu vien Python (pywin32, pypdf, Pillow)..."
    $checkCode = "import importlib.util as u, sys; req = ['pypdf','PIL'] + (['win32print','win32com'] if '$Mode'=='Station' else []); miss=[m for m in req if not u.find_spec(m)]; print(','.join(miss)); sys.exit(1 if miss else 0)"
    $missOut = & python -c $checkCode 2>&1
    if ($LASTEXITCODE -ne 0) {
        Write-Host "  Dang cai thu vien thieu: $missOut" -ForegroundColor Yellow
        & python -m pip install --upgrade -r (Join-Path $RepoDir "requirements.txt")
        if ($LASTEXITCODE -ne 0) { throw "Cai dat requirements.txt that bai." }
    }
    Write-Host "[OK] Thu vien Python san sang." -ForegroundColor Green
}

# 4. Load existing config.local.json if present
$localCfg = [ordered]@{}
if (Test-Path $LocalCfgPath) {
    try {
        $raw = Get-Content $LocalCfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($prop in $raw.PSObject.Properties) {
            $localCfg[$prop.Name] = $prop.Value
        }
        Write-Host "[INFO] Da tai config.local.json hien co."
    } catch {
        Write-Warning "Khong doc duoc config.local.json cu, se tao moi."
    }
}

if (-not $localCfg.Contains("subhub")) { $localCfg["subhub"] = [ordered]@{} }
if (-not $localCfg.Contains("master_hub")) { $localCfg["master_hub"] = [ordered]@{} }
if (-not $localCfg.Contains("printers")) { $localCfg["printers"] = [ordered]@{} }

if ($GSheetsAccount) {
    $localCfg["subhub"] = [ordered]@{ gsheets_account = $GSheetsAccount }
}
if ($MasterAccount) {
    $localCfg["master_hub"] = [ordered]@{ gsheets_account = $MasterAccount }
}
if ($RequestedBy) {
    $localCfg["default_requested_by"] = $RequestedBy
} elseif (-not $localCfg.Contains("default_requested_by")) {
    $localCfg["default_requested_by"] = $env:USERNAME
}

# 5. Station-specific setup: SumatraPDF + Local Printer + A4 DevMode
$selectedPort = ""
$selectedDuplex = $true
$selectedColor = $false
if ($Mode -eq "Station") {
    if (-not $SkipSumatra -and -not (Test-Path $SumatraExe)) {
        Write-Host "[STEP] Dang tai SumatraPDF 3.6.1 portable..."
        New-Item -ItemType Directory -Force -Path $BinDir | Out-Null
        $zipPath = Join-Path $BinDir "SumatraPDF.zip"
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $SumatraUrl -OutFile $zipPath -UseBasicParsing
        Expand-Archive -Path $zipPath -DestinationPath $BinDir -Force
        Remove-Item $zipPath -Force
        $exe = Get-ChildItem $BinDir -Filter "SumatraPDF*.exe" | Select-Object -First 1
        if ($exe -and $exe.Name -ne "SumatraPDF.exe") {
            Move-Item $exe.FullName $SumatraExe -Force
        }
        if (-not (Test-Path $SumatraExe)) { throw "Khong tim thay SumatraPDF.exe sau khi giai nen." }
        Write-Host "[OK] Da cai SumatraPDF.exe tai $SumatraExe" -ForegroundColor Green
    } elseif (Test-Path $SumatraExe) {
        Write-Host "[OK] Da co san SumatraPDF.exe" -ForegroundColor Green
    }

    $printers = @(Get-Printer | Sort-Object Name)
    if ($printers.Count -eq 0) {
        throw "Khong tim thay may in nao tren Windows nay."
    }

    if (-not $PrinterName) {
        if ($NonInteractive) {
            $def = (Get-CimInstance Win32_Printer | Where-Object { $_.Default -eq $true } | Select-Object -First 1).Name
            $PrinterName = if ($def) { $def } else { $printers[0].Name }
        } else {
            Write-Host ""
            Write-Host "Danh sach may in tren Windows:" -ForegroundColor Yellow
            for ($i = 0; $i -lt $printers.Count; $i++) {
                Write-Host ("  [{0}] {1} (Port: {2})" -f ($i + 1), $printers[$i].Name, $printers[$i].PortName)
            }
            $idxRaw = Read-Host "Chon so thu tu may in (mac dinh 1)"
            $idx = 1
            if ($idxRaw -match '^\d+$') { $idx = [int]$idxRaw }
            if ($idx -lt 1 -or $idx -gt $printers.Count) { $idx = 1 }
            $PrinterName = $printers[$idx - 1].Name
        }
    }

    $chosen = $printers | Where-Object { $_.Name -eq $PrinterName } | Select-Object -First 1
    if (-not $chosen) {
        throw "Khong tim thay may in co ten '$PrinterName' trong Windows."
    }
    $selectedPort = $chosen.PortName

    if (-not $PrinterId) {
        $suggestedId = "PRN-" + ($env:COMPUTERNAME -replace '[^A-Za-z0-9]', '').ToUpper()
        if ($NonInteractive) {
            $PrinterId = $suggestedId
        } else {
            $inId = Read-Host "Dat ma may in tren Hub (VD: PRN-VP-02, mac dinh $suggestedId)"
            $PrinterId = if ($inId.Trim()) { $inId.Trim().ToUpper() } else { $suggestedId }
        }
    }

    if (-not $Location) {
        $defaultLoc = "PC $($env:COMPUTERNAME) ($selectedPort)"
        if ($NonInteractive) {
            $Location = $defaultLoc
        } else {
            $inLoc = Read-Host "Vi tri / khu vuc dat may in (mac dinh '$defaultLoc')"
            $Location = if ($inLoc.Trim()) { $inLoc.Trim() } else { $defaultLoc }
        }
    }

    # Query capabilities & set per-user A4 DevMode
    Write-Host "[STEP] Kiem tra kha nang may in va dat kho mac dinh A4 (Win32 DevMode)..."
    $pyCap = @"
import json, sys, win32print, win32con
name = sys.argv[1]
port = sys.argv[2]
duplex = bool(win32print.DeviceCapabilities(name, port, 7))
color = bool(win32print.DeviceCapabilities(name, port, 32))
h = win32print.OpenPrinter(name)
try:
    info2 = win32print.GetPrinter(h, 2)
    dm = info2['pDevMode']
    dm.PaperSize = win32con.DMPAPER_A4
    dm.PaperWidth = 2100
    dm.PaperLength = 2970
    dm.Fields |= win32con.DM_PAPERSIZE | win32con.DM_PAPERLENGTH | win32con.DM_PAPERWIDTH
    win32print.DocumentProperties(0, h, name, dm, dm, win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER)
    win32print.SetPrinter(h, 9, {'pDevMode': dm}, 0)
finally:
    win32print.ClosePrinter(h)
print(json.dumps({'duplex': duplex, 'color': color}))
"@
    $capJson = & python -c $pyCap $PrinterName $selectedPort
    if ($LASTEXITCODE -eq 0 -and $capJson) {
        $cap = $capJson | ConvertFrom-Json
        $selectedDuplex = [bool]$cap.duplex
        $selectedColor = [bool]$cap.color
        Write-Host ("[OK] Da dat DevMode A4 | In 2 mat: {0} | Mau: {1}" -f $selectedDuplex, $selectedColor) -ForegroundColor Green
    }

    # Preserve existing printers dict as hashtable
    $printersMap = [ordered]@{}
    if ($localCfg["printers"] -is [System.Collections.IDictionary]) {
        foreach ($k in $localCfg["printers"].Keys) { $printersMap[$k] = $localCfg["printers"][$k] }
    } elseif ($localCfg["printers"]) {
        foreach ($prop in $localCfg["printers"].PSObject.Properties) { $printersMap[$prop.Name] = $prop.Value }
    }

    $printersMap[$PrinterId] = [ordered]@{
        printer_id       = $PrinterId
        system_name      = $PrinterName
        port             = $selectedPort
        usb_vid_pid      = ""
        location         = $Location
        default_paper    = "A4"
        supported_papers = @("A4", "A5", "Letter")
        duplex           = $selectedDuplex
        color            = $selectedColor
        host             = $env:COMPUTERNAME
    }
    $localCfg["printers"] = $printersMap
    $localCfg["default_printer_id"] = $PrinterId
} else {
    if ($PrinterId) {
        $localCfg["default_printer_id"] = $PrinterId
    } elseif (-not $localCfg.Contains("default_printer_id")) {
        $localCfg["default_printer_id"] = "PRN-BROTHER-USB"
    }
}

# 6. Write config.local.json (UTF-8 without BOM)
$jsonText = ConvertTo-Json -InputObject $localCfg -Depth 8
[System.IO.File]::WriteAllText($LocalCfgPath, $jsonText, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "[OK] Da luu cau hinh may cuc bo tai $LocalCfgPath" -ForegroundColor Green

# 7. Install global Antigravity skill
if (-not $SkipSkill) {
    $tplPath = Join-Path $RepoDir "skill\SKILL.template.md"
    $skillDir = Join-Path $env:USERPROFILE ".gemini\config\skills\remote-print-hub"
    $skillDest = Join-Path $skillDir "SKILL.md"
    if (Test-Path $tplPath) {
        New-Item -ItemType Directory -Force -Path $skillDir | Out-Null
        $tplContent = [System.IO.File]::ReadAllText($tplPath, [System.Text.Encoding]::UTF8)
        $rendered = $tplContent.Replace("{{REPO_DIR}}", $RepoDir)
        [System.IO.File]::WriteAllText($skillDest, $rendered, (New-Object System.Text.UTF8Encoding($false)))
        Write-Host "[OK] Da cai skill Antigravity tai $skillDest" -ForegroundColor Green
    }
}

# 8. Optional Hub Registration
if ($Mode -eq "Station" -and $RegisterOnHub) {
    Write-Host "[STEP] Dang dang ky may in $PrinterId len Print_sub va CMMSCORE!Printers..."
    $regArgs = @(
        (Join-Path $RepoDir "print_hub.py"), "register-printer",
        "--printer-id", $PrinterId,
        "--system-name", $PrinterName,
        "--location", $Location,
        "--port", $selectedPort,
        "--papers", "A4, A5, Letter"
    )
    if ($selectedDuplex) { $regArgs += "--duplex" }
    & python @regArgs
}

Write-Host ""
Write-Host "================ HOAN TAT CAI DAT ================" -ForegroundColor Green
if ($Mode -eq "Station") {
    Write-Host "Kiem tra may in:  python `"$RepoDir\print_hub.py`" status"
    Write-Host "Xem hang doi in:  python `"$RepoDir\print_hub.py`" list"
    Write-Host "In lenh PENDING:  python `"$RepoDir\print_hub.py`" run"
} else {
    Write-Host "Xem may in Hub:   python `"$RepoDir\print_hub.py`" printers"
    Write-Host "Gui lenh in moi:  python `"$RepoDir\print_hub.py`" submit `"<LINK_DRIVE_HOAC_PDF>`" --printer PRN-BROTHER-USB --title `"Ten tai lieu`""
}
