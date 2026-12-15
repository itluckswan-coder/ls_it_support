<#
  Epson L3210 / L3250 waste ink counter reset (USB, Windows)

  Wraps the open-source epson_print_conf (https://github.com/Ircama/epson_print_conf)
  pinned to one commit, talking to the printer over the USB cable (IEEE 1284.4 / D4).

  Usage: double-click OneClick-Reset.bat (automatic) or Reset-WasteInk.bat (menu), or
    powershell -ExecutionPolicy Bypass -File reset-waste-ink.ps1 [-Auto] [-Model ET-2812] [-Device "<path>"]
#>
param(
    # L3210 / L3250 are the same family as ET-2810 / ET-2812 / ET-2814
    # (epson_print_conf's ET-2812 profile is built from the L3250 entry of devices.xml).
    [string]$Model = "ET-2812",
    # Optional: pin one USB device (copy it from menu 1). Empty = let the tool choose.
    [string]$Device = "",
    # One click: install, check, back up, reset (temporary reset as fallback), report.
    [switch]$Auto
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$env:PYTHONIOENCODING = "utf-8"
$env:PYTHONUTF8 = "1"

$PinnedCommit = "2dc3bebacf314f22bd6484acdb2a7434c7cc00ad"
$Root    = $PSScriptRoot
$Runtime = Join-Path $Root ".runtime"
$Logs    = Join-Path $Root "logs"
$SrcDir  = Join-Path $Runtime "epson_print_conf-$PinnedCommit"
$Venv    = Join-Path $Runtime "venv"
$VenvPy  = Join-Path $Venv "Scripts\python.exe"
$Tool    = Join-Path $SrcDir "epson_print_conf.py"

# EEPROM cells the ET-2812 profile rewrites on a reset (raw_waste_reset + waste_reset_commit 0x100).
$ResetCells = "28,47,48,49,50,51,52,53,54,55,252,253,254,255,256"

function Write-Title($text) { Write-Host ""; Write-Host "=== $text ===" -ForegroundColor Cyan }
function Pause-Key { Write-Host ""; Read-Host "กด Enter เพื่อกลับเมนู" | Out-Null }

function Find-Python {
    $cands = @(@("py", "-3"), @("python"))
    # Fresh per-user installs (winget / python.org) that PATH of this window does not know yet.
    foreach ($pat in @("$env:LOCALAPPDATA\Programs\Python\Launcher\py.exe",
                       "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe",
                       "$env:ProgramFiles\Python3*\python.exe")) {
        Get-ChildItem -Path $pat -ErrorAction SilentlyContinue | Sort-Object FullName -Descending |
            ForEach-Object { $cands += ,@($_.FullName) }
    }
    foreach ($cand in $cands) {
        $exe = Get-Command $cand[0] -ErrorAction SilentlyContinue
        if (-not $exe) { continue }
        $extraArgs = @(); if ($cand.Count -gt 1) { $extraArgs = @($cand[1..($cand.Count - 1)]) }
        try {
            $ver = & $cand[0] @extraArgs -c "import sys;print('%d.%d' % sys.version_info[:2])" 2>$null
            if ($LASTEXITCODE -eq 0 -and $ver -and [version]$ver -ge [version]"3.9") {
                return @($cand[0]) + $extraArgs
            }
        } catch { }
    }
    return $null
}

function Ensure-Runtime {
    if ((Test-Path $VenvPy) -and (Test-Path $Tool) -and (Test-Path (Join-Path $Runtime "ready.txt"))) { return }

    Write-Title "ติดตั้งครั้งแรก (ทำครั้งเดียว ต้องต่ออินเทอร์เน็ต)"
    $py = @(Find-Python | Where-Object { $_ })
    if ($py.Count -eq 0 -and (Get-Command winget -ErrorAction SilentlyContinue)) {
        Write-Host "ไม่พบ Python กำลังติดตั้งให้อัตโนมัติ (ถ้ามีหน้าต่างถามสิทธิ์ ให้กด Yes)..."
        $prev = $ErrorActionPreference; $ErrorActionPreference = "Continue"
        & winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements | Out-Host
        $ErrorActionPreference = $prev
        $py = @(Find-Python | Where-Object { $_ })
    }
    if ($py.Count -eq 0) {
        Write-Host "ไม่พบ Python 3.9 ขึ้นไปในเครื่องนี้" -ForegroundColor Red
        Write-Host "ติดตั้งได้ด้วยคำสั่ง:  winget install Python.Python.3.12"
        Write-Host "หรือโหลดจาก https://www.python.org/downloads/ (ติ๊ก 'Add python.exe to PATH')"
        Write-Host "ติดตั้งเสร็จแล้วปิดหน้าต่างนี้ แล้วเปิด Reset-WasteInk.bat ใหม่"
        Read-Host "กด Enter เพื่อออก" | Out-Null
        exit 1
    }

    New-Item -ItemType Directory -Force -Path $Runtime | Out-Null
    if (-not (Test-Path $Tool)) {
        $zip = Join-Path $Runtime "epson_print_conf.zip"
        $url = "https://github.com/Ircama/epson_print_conf/archive/$PinnedCommit.zip"
        Write-Host "ดาวน์โหลด epson_print_conf ($($PinnedCommit.Substring(0,7)))..."
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $url -OutFile $zip -UseBasicParsing
        Expand-Archive -Path $zip -DestinationPath $Runtime -Force
        Remove-Item $zip
    }

    if (-not (Test-Path $VenvPy)) {
        Write-Host "สร้าง Python virtual environment..."
        $pyExe = $py[0]; $pyArgs = @(); if ($py.Count -gt 1) { $pyArgs = $py[1..($py.Count - 1)] }
        & $pyExe @pyArgs -m venv $Venv
        if ($LASTEXITCODE -ne 0) { throw "สร้าง venv ไม่สำเร็จ" }
    }

    Write-Host "ติดตั้งไลบรารีที่ต้องใช้ (อาจใช้เวลา 1-3 นาที)..."
    & $VenvPy -m pip install --disable-pip-version-check -q --upgrade pip
    & $VenvPy -m pip install --disable-pip-version-check -q -r (Join-Path $SrcDir "requirements.txt")
    if ($LASTEXITCODE -ne 0) { throw "ติดตั้งไลบรารีไม่สำเร็จ ดูข้อความด้านบน" }
    Set-Content -Path (Join-Path $Runtime "ready.txt") -Value $PinnedCommit
    Write-Host "ติดตั้งเสร็จ" -ForegroundColor Green
}

function Invoke-Tool([string]$label, [string[]]$extra, [switch]$NoModel, [switch]$Quiet) {
    New-Item -ItemType Directory -Force -Path $Logs | Out-Null
    $log = Join-Path $Logs ("{0}-{1}.log" -f (Get-Date -Format "yyyyMMdd-HHmmss"), $label)
    $argv = @($Tool)
    if (-not $NoModel) { $argv += @("-m", $Model) }
    $argv += "--usb"
    if ($Device) { $argv += @("--device", $Device) }
    $argv += $extra
    "# $(Get-Date -Format s)  model=$Model  args: $($argv[1..($argv.Count-1)] -join ' ')" | Out-File -FilePath $log -Encoding utf8
    $prev = $ErrorActionPreference; $ErrorActionPreference = "Continue"
    $out = @(& $VenvPy @argv 2>&1 | ForEach-Object { "$_" })
    $ErrorActionPreference = $prev
    $out | Out-File -FilePath $log -Append -Encoding utf8
    $script:LastOutput = $out -join "`n"
    if (-not $Quiet) { $out | Out-Host }
    Write-Host "บันทึก log ไว้ที่: $log" -ForegroundColor DarkGray
}

function Backup-Cells {
    Write-Title "สำรองค่า EEPROM ก่อนแก้ไข"
    Invoke-Tool "backup" @("-R", $ResetCells)
}

function Menu {
    while ($true) {
        Clear-Host
        Write-Host "Epson L3210 / L3250  -  Reset Waste Ink Counter (USB)" -ForegroundColor Yellow
        Write-Host "โปรไฟล์ที่ใช้: $Model" -NoNewline
        if ($Device) { Write-Host "   อุปกรณ์: $Device" } else { Write-Host "   อุปกรณ์: เลือกอัตโนมัติ" }
        Write-Host ""
        Write-Host " 1) ตรวจว่าเห็นเครื่องพิมพ์ทาง USB"
        Write-Host " 2) อ่านสถานะ / ระดับ waste ink ปัจจุบัน"
        Write-Host " 3) สำรองค่า EEPROM ส่วนตัวนับ (backup)"
        Write-Host " 4) ทดลองรีเซ็ต (dry run - ไม่เขียนจริง)"
        Write-Host " 5) รีเซ็ต waste ink counter เป็น 0 (ถาวร)" -ForegroundColor Green
        Write-Host " 6) รีเซ็ตชั่วคราว (ใช้เมื่อข้อ 5 ไม่ผ่าน / EEPROM ถูกล็อก)"
        Write-Host " 0) ออก"
        Write-Host ""
        $c = Read-Host "เลือก"
        switch ($c) {
            "1" { Write-Title "อุปกรณ์ USB"; Invoke-Tool "list-usb" @("--list-usb") -NoModel ; Pause-Key }
            "2" { Write-Title "สถานะเครื่องพิมพ์"; Invoke-Tool "status" @("-i") ; Pause-Key }
            "3" { Backup-Cells; Pause-Key }
            "4" { Write-Title "Dry run"; Invoke-Tool "dry-run" @("--dry-run", "--reset_waste_ink") ; Pause-Key }
            "5" {
                Write-Title "รีเซ็ต waste ink counter"
                Write-Host "ก่อนทำ: เปลี่ยน/ล้างฟองน้ำซับหมึกเสีย (waste ink pad) แล้วหรือยัง?" -ForegroundColor Yellow
                Write-Host "ถ้ายังไม่ได้ทำ หมึกอาจล้นออกนอกเครื่องได้ การรีเซ็ตแค่ล้างตัวเลขนับ ไม่ได้ล้างฟองน้ำ"
                Write-Host "ห้ามปิดเครื่องพิมพ์หรือดึงสาย USB ระหว่างทำงาน"
                $ok = Read-Host "พิมพ์ YES เพื่อยืนยัน"
                if ($ok -ceq "YES") {
                    Backup-Cells
                    Write-Title "กำลังรีเซ็ต"
                    Invoke-Tool "reset" @("--reset_waste_ink")
                    Write-Host ""
                    Write-Host "ถ้าขึ้น 'Reset waste ink levels done.' ให้ปิดเครื่องพิมพ์ รอ 10 วินาที แล้วเปิดใหม่" -ForegroundColor Green
                    Write-Host "จากนั้นใช้ข้อ 2 ตรวจว่าระดับ waste ink เป็น 0%"
                    Write-Host "ถ้าขึ้น Failed ให้ลองข้อ 6 (รีเซ็ตชั่วคราว) และเก็บไฟล์ใน logs ไว้"
                } else { Write-Host "ยกเลิก" }
                Pause-Key
            }
            "6" {
                Write-Title "รีเซ็ตชั่วคราว"
                Write-Host "คำสั่งนี้ให้เครื่องพิมพ์ได้ต่อชั่วคราว (ตัวนับจริงไม่ถูกล้าง เครื่องอาจเตือนอีกเมื่อใช้ไปสักพัก)"
                $ok = Read-Host "พิมพ์ YES เพื่อยืนยัน"
                if ($ok -ceq "YES") {
                    Invoke-Tool "temp-reset" @("--temp_reset_waste_ink")
                    Write-Host "ปิด-เปิดเครื่องพิมพ์ 1 ครั้งหลังทำเสร็จ" -ForegroundColor Green
                } else { Write-Host "ยกเลิก" }
                Pause-Key
            }
            "0" { return }
            default { }
        }
    }
}

function Write-Big([string]$text, [string]$color) {
    Write-Host ""
    Write-Host ("=" * 60) -ForegroundColor $color
    Write-Host "  $text" -ForegroundColor $color
    Write-Host ("=" * 60) -ForegroundColor $color
}

function Auto-Reset {
    Write-Host "Epson L3210 / L3250  -  Reset Waste Ink Counter (One Click)" -ForegroundColor Yellow
    Write-Host "อย่าปิดเครื่องพิมพ์หรือดึงสาย USB จนกว่าจะขึ้นผลลัพธ์"

    Write-Title "1/4 ค้นหาเครื่องพิมพ์ทาง USB"
    Invoke-Tool "list-usb" @("--list-usb") -NoModel -Quiet
    if ($script:LastOutput -notmatch "04b8") {
        Write-Big "ไม่เจอเครื่องพิมพ์ Epson ทาง USB" Red
        Write-Host "เช็กว่าเปิดเครื่องพิมพ์แล้ว ต่อสาย USB ตรงเข้าคอม (ไม่ผ่าน hub) แล้วลองใหม่"
        return
    }
    Write-Host "เจอเครื่องพิมพ์" -ForegroundColor Green

    Write-Title "2/4 อ่านสถานะก่อนรีเซ็ต"
    Invoke-Tool "status-before" @("-i") -Quiet
    $m = [regex]::Match($script:LastOutput, "main_waste[^0-9]*([0-9.]+)")
    if ($m.Success) { Write-Host "ระดับ waste ink ตอนนี้: $($m.Groups[1].Value)%" }

    Write-Title "3/4 สำรองค่าเดิม"
    Invoke-Tool "backup" @("-R", $ResetCells) -Quiet

    Write-Title "4/4 รีเซ็ต"
    Invoke-Tool "reset" @("--reset_waste_ink")
    if ($script:LastOutput -match "Reset waste ink levels done") {
        Write-Big "รีเซ็ตสำเร็จ  ->  ปิดเครื่องพิมพ์ รอ 10 วินาที แล้วเปิดใหม่" Green
    } else {
        Write-Host "รีเซ็ตถาวรไม่ผ่าน ลองแบบชั่วคราวแทน..." -ForegroundColor Yellow
        Invoke-Tool "temp-reset" @("--temp_reset_waste_ink")
        if ($script:LastOutput -match "Temporary reset waste ink levels done") {
            Write-Big "รีเซ็ตชั่วคราวสำเร็จ  ->  ปิดเครื่องพิมพ์ รอ 10 วินาที แล้วเปิดใหม่" Green
            Write-Host "หมายเหตุ: เป็นการรีเซ็ตชั่วคราว ใช้ไปสักพักเครื่องอาจเตือนอีก ให้กดอีกครั้ง"
        } else {
            Write-Big "รีเซ็ตไม่สำเร็จ" Red
            Write-Host "ส่งไฟล์ในโฟลเดอร์ logs ให้ IT ดู: $Logs"
            return
        }
    }
    Write-Host ""
    Write-Host "อย่าลืม: เปลี่ยนหรือล้างฟองน้ำซับหมึกเสีย ไม่อย่างนั้นหมึกอาจล้นออกใต้เครื่อง" -ForegroundColor Yellow
}

try {
    Ensure-Runtime
    if ($Auto) {
        Auto-Reset
        Write-Host ""
        Read-Host "กด Enter เพื่อปิดหน้าต่าง" | Out-Null
    } else {
        Menu
    }
} catch {
    Write-Host ""
    Write-Host "เกิดข้อผิดพลาด: $($_.Exception.Message)" -ForegroundColor Red
    Read-Host "กด Enter เพื่อออก" | Out-Null
    exit 1
}
