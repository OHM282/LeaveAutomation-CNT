"""
CNT STAFF TIME AUTOMATION SUITE
Module: auto_updater.py
Author: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK)
Description: ระบบ Auto-Update อัจฉริยะแบบ Atomic Deployment พร้อม Health Check และ Rollback อัตโนมัติ

เป้าหมาย 6 ขั้นตอน:
1. Download ไฟล์อัปเดต (.exe หรือ .zip) พร้อมแสดงความคืบหน้าแบบ Realtime
2. ตรวจสอบความสมบูรณ์ของไฟล์ (Integrity Check: ขนาดไฟล์, DOS MZ Header, PE Signature, ZIP Testzip)
3. ปิดโปรแกรมเก่าอย่างถูกต้อง (Graceful Shutdown รอจนกว่าไฟล์จะคลายล็อค)
4. ติดตั้งและแทนที่ไฟล์ (Atomic Replace: สำรอง .bak ก่อนแทนที่ไฟล์ใหม่)
5. เปิดโปรแกรมใหม่เพียงครั้งเดียว (Single Process Launch พร้อมเคลียร์ PyInstaller Environment)
6. ตรวจสอบว่าเปิดสำเร็จ หากไม่สำเร็จให้ Rollback ทันที (Health Check 5 วินาที พร้อมกู้คืนไฟล์เดิม)
"""

import os
import sys
import struct
import zipfile
import shutil
import subprocess
import logging

logger = logging.getLogger("AutoUpdater")


def verify_exe_integrity(filepath):
    """
    ตรวจสอบความสมบูรณ์ของไฟล์ .exe บน Windows (Portable Executable Integrity)
    คืนค่า (bool, message)
    """
    if not os.path.exists(filepath):
        return False, "ไม่พบไฟล์ที่ระบุ"

    try:
        size = os.path.getsize(filepath)
        # ไฟล์ .exe ที่ผ่าน PyInstaller ต้องมีขนาดอย่างน้อย 15 MB
        if size < 15 * 1024 * 1024:
            return False, f"ขนาดไฟล์เล็กผิดปกติ ({size:,} ไบต์) อาจดาวน์โหลดมาไม่ครบถ้วน"

        with open(filepath, 'rb') as f:
            # 1. ตรวจสอบ DOS Header (ต้องขึ้นต้นด้วย 'MZ' = 0x4D, 0x5A)
            magic = f.read(2)
            if magic != b'MZ':
                return False, "โครงสร้างไฟล์ไม่ใช่ไฟล์โปรแกรม Windows (Missing DOS MZ Header)"

            # 2. ตรวจสอบตำแหน่งชี้ไปยัง PE Header ที่ Offset 0x3C
            f.seek(0x3C)
            pe_offset_bytes = f.read(4)
            if len(pe_offset_bytes) < 4:
                return False, "ส่วนหัวของไฟล์เสียหาย (Truncated DOS Header)"

            pe_offset = struct.unpack('<I', pe_offset_bytes)[0]
            if pe_offset + 4 > size:
                return False, "ตำแหน่ง PE Header ชี้ออกนอกขนาดไฟล์"

            # 3. ตรวจสอบ PE Signature (ต้องเป็น 'PE\0\0')
            f.seek(pe_offset)
            pe_sig = f.read(4)
            if pe_sig != b'PE\x00\x00':
                return False, "ลายเซ็นไฟล์โปรแกรมเสียหาย (Invalid PE Signature)"

        return True, "ไฟล์ .exe สมบูรณ์ 100%"
    except Exception as e:
        return False, f"เกิดข้อผิดพลาดในการตรวจสอบไฟล์: {str(e)}"


def verify_zip_integrity(filepath):
    """
    ตรวจสอบความสมบูรณ์ของไฟล์ .zip และตรวจสอบว่ามีไฟล์ .exe อยู่ภายใน
    คืนค่า (bool, message, exe_name_inside)
    """
    if not os.path.exists(filepath):
        return False, "ไม่พบไฟล์ที่ระบุ", None

    try:
        size = os.path.getsize(filepath)
        if size < 15 * 1024 * 1024:
            return False, f"ขนาดไฟล์ .zip เล็กผิดปกติ ({size:,} ไบต์)", None

        with zipfile.ZipFile(filepath, 'r') as zf:
            # ตรวจสอบ CRC32 Checksum ของทุกไฟล์ใน ZIP
            corrupt = zf.testzip()
            if corrupt is not None:
                return False, f"ไฟล์ .zip เสียหายที่ข้อมูลส่วน: {corrupt}", None

            exe_names = [n for n in zf.namelist() if n.lower().endswith('.exe')]
            if not exe_names:
                return False, "ไม่พบไฟล์ .exe ในไฟล์ .zip ที่ดาวน์โหลดมา", None

            # คัดเลือกไฟล์ LeaveAutomation.exe หรือไฟล์ .exe ตัวแรก
            target_exe = exe_names[0]
            for n in exe_names:
                if "leaveautomation" in n.lower():
                    target_exe = n
                    break

        return True, "ไฟล์ .zip สมบูรณ์ 100%", target_exe
    except zipfile.BadZipFile:
        return False, "ไฟล์ .zip เสียหายหรือไม่สมบูรณ์ (Corrupted Zip Archive)", None
    except Exception as e:
        return False, f"เกิดข้อผิดพลาดในการตรวจสอบไฟล์ .zip: {str(e)}", None


def extract_exe_from_zip(zip_path, target_exe_path):
    """
    แตกไฟล์ .exe จากไฟล์ .zip ไปยังเป้าหมาย target_exe_path
    คืนค่า (bool, message)
    """
    ok, msg, exe_inside = verify_zip_integrity(zip_path)
    if not ok or not exe_inside:
        return False, msg

    try:
        with zipfile.ZipFile(zip_path, 'r') as zf:
            with zf.open(exe_inside) as src, open(target_exe_path, 'wb') as dst:
                shutil.copyfileobj(src, dst)

        # ตรวจสอบไฟล์ .exe ที่แตกออกมาซ้ำอีกครั้ง
        ok_exe, msg_exe = verify_exe_integrity(target_exe_path)
        if not ok_exe:
            if os.path.exists(target_exe_path):
                os.remove(target_exe_path)
            return False, f"ไฟล์ .exe ที่แตกออกมาไม่สมบูรณ์: {msg_exe}"

        return True, "แตกและตรวจสอบไฟล์ .exe เรียบร้อยสมบูรณ์"
    except Exception as e:
        if os.path.exists(target_exe_path):
            try:
                os.remove(target_exe_path)
            except Exception:
                pass
        return False, f"ไม่สามารถแตกไฟล์ .zip ได้: {str(e)}"


def build_powershell_updater_script(current_exe, new_exe, old_pid, script_path):
    """
    สร้างสคริปต์ PowerShell สำหรับทำหน้าที่ Auto-Update อย่างสมบูรณ์แบบ
    ครอบคลุมขั้นตอนที่ 3, 4, 5, และ 6 (Shutdown, Atomic Replace, Single Launch, Health Check & Rollback)
    """
    current_exe_escaped = current_exe.replace("'", "''")
    new_exe_escaped = new_exe.replace("'", "''")

    ps_content = f"""# CNT STAFF TIME AUTOMATION - LIVE ATOMIC AUTO-UPDATER
# Author: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$Host.UI.RawUI.WindowTitle = "ระบบอัปเดตโปรแกรมอัตโนมัติ (Live Auto-Updater)"

$CurrentExe = '{current_exe_escaped}'
$NewExe = '{new_exe_escaped}'
$OldPid = {old_pid}

$ExeDir = Split-Path -Path $CurrentExe -Parent
$ExeName = Split-Path -Path $CurrentExe -Leaf
$BackupExe = "$CurrentExe.bak"

Clear-Host
Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "    CNT STAFF TIME AUTOMATION - LIVE ATOMIC AUTO-UPDATER        " -ForegroundColor Cyan
Write-Host "    ระบบอัปเดตโปรแกรมอัตโนมัติ พร้อมระบบป้องกันและ Rollback      " -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan

# -----------------------------------------------------------------
# ขั้นตอนที่ 3: ปิดโปรแกรมเก่าอย่างถูกต้อง (Graceful Shutdown)
# -----------------------------------------------------------------
Write-Host "`n[ขั้นตอนที่ 3/6] รอให้โปรแกรมเดิมปิดตัวอย่างสมบูรณ์ (PID: $OldPid)..." -ForegroundColor Yellow
if ($OldPid -gt 0) {{
    $oldProc = Get-Process -Id $OldPid -ErrorAction SilentlyContinue
    if ($oldProc) {{
        $waited = $oldProc.WaitForExit(15000)
        if (-not $waited) {{
            Write-Host "โปรแกรมไม่ปิดตัวภายใน 15 วินาที กำลังสั่งปิดการทำงาน..." -ForegroundColor DarkYellow
            Stop-Process -Id $OldPid -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 1
        }}
    }}
}}

# ตรวจสอบการคลายล็อคไฟล์
$maxRetries = 12
$retryCount = 0
$fileUnlocked = $false
while ($retryCount -lt $maxRetries) {{
    try {{
        if (Test-Path $CurrentExe) {{
            $stream = [System.IO.File]::Open($CurrentExe, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
            if ($stream) {{
                $stream.Close()
                $stream.Dispose()
                $fileUnlocked = $true
                break
            }}
        }} else {{
            $fileUnlocked = $true
            break
        }}
    }} catch {{
        Write-Host "  • กำลังรอคลายล็อคไฟล์... ($($retryCount + 1)/$maxRetries)" -ForegroundColor Gray
        Start-Sleep -Milliseconds 800
        $retryCount++
    }}
}}

if (-not $fileUnlocked) {{
    Write-Host "❌ ไฟล์ $ExeName ยังถูกล็อคโดยกระบวนการอื่น ยกเลิกเพื่อความปลอดภัย" -ForegroundColor Red
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show(
        "ไม่สามารถปิดหรือคลายล็อคไฟล์โปรแกรมเดิมได้ กรุณาลองใหม่อีกครั้ง",
        "Auto-Updater Warning",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    )
    exit 1
}}

# -----------------------------------------------------------------
# ขั้นตอนที่ 4: ติดตั้งและแทนที่ไฟล์ (Atomic Replace with Backup)
# -----------------------------------------------------------------
Write-Host "`n[ขั้นตอนที่ 4/6] กำลังสำรองไฟล์เวอร์ชันเดิมและติดตั้งไฟล์เวอร์ชันใหม่..." -ForegroundColor Yellow
if (Test-Path $BackupExe) {{
    Remove-Item -Path $BackupExe -Force -ErrorAction SilentlyContinue
}}

try {{
    # 4a: ย้ายไฟล์เดิมไปเป็น .bak
    if (Test-Path $CurrentExe) {{
        Move-Item -Path $CurrentExe -Destination $BackupExe -Force
        Write-Host "  • สำรองไฟล์เดิมเป็น $ExeName.bak เรียบร้อย" -ForegroundColor Gray
    }}

    # 4b: ย้ายไฟล์ .new มาเป็นไฟล์โปรแกรมหลัก
    Move-Item -Path $NewExe -Destination $CurrentExe -Force
    Write-Host "  • ติดตั้งไฟล์เวอร์ชันใหม่เข้าประจำที่เรียบร้อย!" -ForegroundColor Green
}} catch {{
    Write-Host "❌ เกิดข้อผิดพลาดในการแทนที่ไฟล์: $_" -ForegroundColor Red
    # คืนค่าไฟล์เดิมทันทีหากล้มเหลว
    if (-not (Test-Path $CurrentExe) -and (Test-Path $BackupExe)) {{
        Move-Item -Path $BackupExe -Destination $CurrentExe -Force
    }}
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show(
        "ไม่สามารถติดตั้งไฟล์เวอร์ชันใหม่ได้: $_`nระบบได้กู้คืนไฟล์เดิมกลับมาเรียบร้อยแล้ว",
        "Auto-Updater Error",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    )
    exit 1
}}

# -----------------------------------------------------------------
# ขั้นตอนที่ 5: เปิดโปรแกรมใหม่เพียงครั้งเดียว (Single Launch)
# -----------------------------------------------------------------
Write-Host "`n[ขั้นตอนที่ 5/6] กำลังเปิดโปรแกรมเวอร์ชันใหม่..." -ForegroundColor Yellow
# เคลียร์ Environment Variables ของ PyInstaller เดิมทั้งหมด (ป้องกันข้อผิดพลาดการดึง Python เวอร์ชั่นเก่า)
[System.Environment]::SetEnvironmentVariable("_MEIPASS2", $null, "Process")
[System.Environment]::SetEnvironmentVariable("_MEIPASS", $null, "Process")
[System.Environment]::SetEnvironmentVariable("PYI_PARENT_PID", $null, "Process")
[System.Environment]::SetEnvironmentVariable("PYTHONPATH", $null, "Process")
[System.Environment]::SetEnvironmentVariable("PYTHONHOME", $null, "Process")

$newProc = $null
try {{
    # ใช้ ProcessStartInfo พร้อม UseShellExecute = $true เพื่อให้ Windows Shell สร้างกระบวนการใหม่เอี่ยม ไม่ปนเปื้อน Runtime เดิม
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $CurrentExe
    $psi.WorkingDirectory = $ExeDir
    $psi.UseShellExecute = $true
    $newProc = [System.Diagnostics.Process]::Start($psi)
}} catch {{
    Write-Host "❌ ไม่สามารถเริ่มโปรแกรมใหม่ได้: $_" -ForegroundColor Red
}}

if (-not $newProc -or $newProc.HasExited) {{
    $crashed = $true
    $exitCode = if ($newProc) {{ $newProc.ExitCode }} else {{ -1 }}
}} else {{
    $newPid = $newProc.Id
    Write-Host "  • เปิดโปรแกรมใหม่เรียบร้อย (PID: $newPid)" -ForegroundColor Green

    # -----------------------------------------------------------------
    # ขั้นตอนที่ 6: ตรวจสอบว่าเปิดสำเร็จ หากไม่สำเร็จให้ Rollback (Health Check)
    # -----------------------------------------------------------------
    Write-Host "`n[ขั้นตอนที่ 6/6] กำลังตรวจสอบความเสถียรของโปรแกรมใหม่ (Health Check 5 วินาที)..." -ForegroundColor Yellow
    $crashed = $false
    for ($i = 1; $i -le 5; $i++) {{
        Start-Sleep -Seconds 1
        Write-Host "  • ตรวจสอบสถานะการทำงาน... วินาทีที่ $i/5" -ForegroundColor Gray
        if ($newProc.HasExited) {{
            $crashed = $true
            $exitCode = $newProc.ExitCode
            break
        }}
    }}
}}

if ($crashed) {{
    Write-Host "`n❌ ตรวจพบว่าโปรแกรมใหม่เกิดข้อผิดพลาดและปิดตัวลงกะทันหัน! (Exit Code: $exitCode)" -ForegroundColor Red
    Write-Host "🚨 กำลังดำเนินการ Rollback คืนค่าโปรแกรมเป็นเวอร์ชันเดิมทันที..." -ForegroundColor Yellow

    # 1. ปิด Process ใหม่ที่อาจค้าง
    if ($newProc -and -not $newProc.HasExited) {{
        Stop-Process -Id $newProc.Id -Force -ErrorAction SilentlyContinue
    }}

    # 2. ลบไฟล์ใหม่ที่มีปัญหา
    Remove-Item -Path $CurrentExe -Force -ErrorAction SilentlyContinue

    # 3. ย้ายไฟล์ Backup กลับคืนมา
    if (Test-Path $BackupExe) {{
        Move-Item -Path $BackupExe -Destination $CurrentExe -Force
        Write-Host "  • คืนค่าไฟล์โปรแกรมเดิมเรียบร้อยแล้ว กำลังเปิดโปรแกรมเดิม..." -ForegroundColor Green
        $psiOld = New-Object System.Diagnostics.ProcessStartInfo
        $psiOld.FileName = $CurrentExe
        $psiOld.WorkingDirectory = $ExeDir
        $psiOld.UseShellExecute = $true
        [System.Diagnostics.Process]::Start($psiOld)
    }}

    # 4. แสดงกล่องข้อความแจ้งเตือนผู้ใช้งาน
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show(
        "การเปิดโปรแกรมเวอร์ชันใหม่ล้มเหลว (ตรวจพบการปิดตัวกะทันหัน Exit Code: $exitCode)`n`nระบบได้ทำ Rollback คืนค่าโปรแกรมเป็นเวอร์ชันเดิมอย่างปลอดภัยให้คุณเรียบร้อยแล้ว",
        "แจ้งเตือนการคืนค่าโปรแกรม (Rollback Successful)",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    )
    exit 1
}} else {{
    Write-Host "`n🎉 ตรวจสอบผ่านสมบูรณ์ 100%! โปรแกรมเวอร์ชันใหม่ทำงานได้อย่างเสถียร" -ForegroundColor Green
    # ลบไฟล์ Backup เมื่อผ่าน Health Check อย่างสมบูรณ์
    if (Test-Path $BackupExe) {{
        Remove-Item -Path $BackupExe -Force -ErrorAction SilentlyContinue
    }}
    if (Test-Path $NewExe) {{
        Remove-Item -Path $NewExe -Force -ErrorAction SilentlyContinue
    }}
    Start-Sleep -Seconds 2
    # ลบตัวเอง
    $scriptSelf = $MyInvocation.MyCommand.Path
    if ($scriptSelf -and (Test-Path $scriptSelf)) {{
        Remove-Item -Path $scriptSelf -Force -ErrorAction SilentlyContinue
    }}
}}
"""
    with open(script_path, "w", encoding="utf-8") as f:
        f.write(ps_content)

    return script_path


def execute_powershell_updater(script_path, exe_dir):
    """
    รันสคริปต์ PowerShell ใน Process อิสระ แยกขาดจากโปรแกรมเดิม
    """
    clean_env = os.environ.copy()
    for pyi_var in ['_MEIPASS2', '_MEIPASS', 'PYI_PARENT_PID', 'PYTHONPATH', 'PYTHONHOME']:
        clean_env.pop(pyi_var, None)

    cmd = [
        "powershell.exe",
        "-NoProfile",
        "-ExecutionPolicy", "Bypass",
        "-File", script_path
    ]

    creation_flags = 0
    if hasattr(subprocess, 'CREATE_NEW_CONSOLE'):
        creation_flags |= subprocess.CREATE_NEW_CONSOLE

    proc = subprocess.Popen(
        cmd,
        cwd=exe_dir,
        env=clean_env,
        creationflags=creation_flags
    )
    return proc
