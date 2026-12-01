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
import re
import json
import time
import struct
import hashlib
import zipfile
import shutil
import subprocess
import logging
from html import unescape
from urllib.parse import unquote

try:
    import requests
except ImportError:
    requests = None

logger = logging.getLogger("AutoUpdater")

DEFAULT_GDRIVE_FOLDER_ID = "1EmeLDa8UQrkTeTBcy9X4FwE6IvhcSwq8"
DEFAULT_GDRIVE_SOURCE = f"https://drive.google.com/drive/folders/{DEFAULT_GDRIVE_FOLDER_ID}"
DEFAULT_GITHUB_REPO = "OHM282/LeaveAutomation-CNT"
BROWSER_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)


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


# -----------------------------------------------------------------
# Google Drive Auto-Updater Engine (แทนที่ GitHub ที่ถูกบล็อก)
# -----------------------------------------------------------------

def parse_version_tuple(v_str):
    """แปลงข้อความเวอร์ชัน เช่น 'v1.4.6' เป็น tuple ตัวเลข (1, 4, 6)"""
    nums = re.findall(r'\d+', str(v_str or ''))
    if not nums:
        return (0, 0, 0)
    return tuple(int(x) for x in nums)


def is_newer_version(remote_ver, local_ver):
    """ส่งคืน True หาก remote_ver ใหม่กว่า local_ver"""
    r_parts = parse_version_tuple(remote_ver)
    l_parts = parse_version_tuple(local_ver)
    max_len = max(len(r_parts), len(l_parts))
    r_padded = r_parts + (0,) * (max_len - len(r_parts))
    l_padded = l_parts + (0,) * (max_len - len(l_parts))
    return r_padded > l_padded


def extract_version_from_filename(filename):
    """ดึงเลขเวอร์ชันจากชื่อไฟล์ เช่น LeaveAutomation_v1.4.6.zip -> '1.4.6'"""
    if not filename:
        return ""
    m = re.search(r'[vV]?(\d+\.\d+(?:\.\d+){0,2})', str(filename))
    return m.group(1) if m else ""


def _parse_content_disposition_filename(header_val):
    """ดึงชื่อไฟล์จาก HTTP Content-Disposition header"""
    if not header_val:
        return ""
    m_star = re.search(r"filename\*\s*=\s*(?:UTF-8''|utf-8'')([^;\r\n]+)", header_val)
    if m_star:
        return unquote(m_star.group(1)).strip().strip('"').strip("'")
    m_plain = re.search(r'filename\s*=\s*"([^"]+)"|filename\s*=\s*([^;\r\n]+)', header_val)
    if m_plain:
        return (m_plain.group(1) or m_plain.group(2) or "").strip().strip('"').strip("'")
    return ""


def _parse_human_size_to_bytes(size_str):
    """แปลงข้อความขนาดไฟล์ เช่น '131M', '137.5 MB', '512 KB' เป็นจำนวนไบต์โดยประมาณ"""
    if not size_str:
        return 0
    m = re.match(r'^\s*([\d.]+)\s*([KMGTP]?B?)\s*$', str(size_str).strip(), re.IGNORECASE)
    if not m:
        return 0
    num = float(m.group(1))
    unit = m.group(2).upper()
    scale = {'': 1, 'B': 1, 'K': 1024, 'KB': 1024, 'M': 1024**2, 'MB': 1024**2, 'G': 1024**3, 'GB': 1024**3}
    return int(num * scale.get(unit, 1))


def parse_gdrive_source(raw_source):
    """
    วิเคราะห์ลิงก์หรือ ID ของ Google Drive รองรับทุกรูปแบบ:
    - ลิงก์โฟลเดอร์: https://drive.google.com/drive/u/0/folders/<ID> หรือ /drive/folders/<ID>
    - ลิงก์ไฟล์: https://drive.google.com/file/d/<ID>/view หรือ ?id=<ID>
    - Raw ID เดี่ยวๆ
    - ลิงก์ HTTP/HTTPS ตรง
    """
    src = (raw_source or "").strip()
    if not src:
        return {'kind': 'invalid', 'id': '', 'url': ''}

    m_folder = re.search(r'(?:folders/|folderview\?(?:[^#]*&)?id=)([A-Za-z0-9_-]{10,})', src)
    if m_folder:
        fid = m_folder.group(1)
        return {'kind': 'folder', 'id': fid, 'url': f"https://drive.google.com/drive/folders/{fid}"}

    m_file = re.search(r'(?:/file/d/|/d/|download\?(?:[^#]*&)?id=|(?:open|uc)\?(?:[^#]*&)?id=)([A-Za-z0-9_-]{10,})', src)
    if m_file:
        fid = m_file.group(1)
        return {'kind': 'file', 'id': fid, 'url': f"https://drive.google.com/file/d/{fid}/view"}

    if src.lower().startswith(('http://', 'https://')):
        return {'kind': 'direct_url', 'id': '', 'url': src}

    if re.fullmatch(r'[A-Za-z0-9_-]{18,}', src):
        return {'kind': 'unknown_id', 'id': src, 'url': src}

    return {'kind': 'invalid', 'id': '', 'url': src}


def parse_embedded_folder_html(html_text):
    """ดึงรายการไฟล์ (id, name, url) จากหน้า Google Drive embeddedfolderview HTML"""
    if not html_text:
        return []
    items = []
    seen_ids = set()

    # Pattern 1: entry block with id="entry-<FILE_ID>"
    p1 = re.compile(
        r'id=["\']entry-([A-Za-z0-9_-]{10,})["\'][^>]*>.*?<div[^>]*class=["\'][^"\']*flip-entry-title[^"\']*["\'][^>]*>(.*?)</div>',
        re.DOTALL | re.IGNORECASE
    )
    for fid, title in p1.findall(html_text):
        clean_name = unescape(re.sub(r'<[^>]+>', '', title)).strip()
        if fid not in seen_ids and clean_name:
            seen_ids.add(fid)
            items.append({
                'id': fid,
                'name': clean_name,
                'url': f"https://drive.google.com/file/d/{fid}/view"
            })

    # Pattern 2: anchor href containing file/folder ID paired with flip-entry-title
    if not items:
        p2 = re.compile(
            r'<a[^>]+href=["\'](https://drive\.google\.com/[^"\']+)["\'][^>]*>.*?<div[^>]*class=["\'][^"\']*flip-entry-title[^"\']*["\'][^>]*>(.*?)</div>',
            re.DOTALL | re.IGNORECASE
        )
        for link, title in p2.findall(html_text):
            m_id = re.search(r'(?:/file/d/|/folders/|id=)([A-Za-z0-9_-]{10,})', link)
            if not m_id:
                continue
            fid = m_id.group(1)
            clean_name = unescape(re.sub(r'<[^>]+>', '', title)).strip()
            if fid not in seen_ids and clean_name:
                seen_ids.add(fid)
                items.append({'id': fid, 'name': clean_name, 'url': link})

    return items


def parse_drive_folder_ivd_html(html_text, folder_id=""):
    """Fallback parser สำหรับดึงรายชื่อไฟล์ .json/.exe/.zip/.md/.txt จากหน้าโฟลเดอร์ Google Drive ปกติ"""
    if not html_text:
        return []
    cleaned = unescape(html_text).replace('\\"', '"').replace('\\/', '/').replace('\\u0022', '"').replace('\\u002f', '/')
    # ค้นหา pattern แบบ ["FILE_ID",[null,"FOLDER_ID"],... หรือ ["FILE_ID",...,"FILENAME"]
    items = []
    seen = set()
    p = re.compile(r'\["([A-Za-z0-9_-]{20,60})"[^\]]*?,"([^"\r\n]{3,120}\.(?:json|exe|zip|md|txt))"', re.IGNORECASE)
    for fid, name in p.findall(cleaned):
        if fid == folder_id or fid in seen:
            continue
        seen.add(fid)
        items.append({
            'id': fid,
            'name': name.strip(),
            'url': f"https://drive.google.com/file/d/{fid}/view"
        })
    return items


def _ensure_requests():
    if requests is None:
        raise RuntimeError("ไม่พบไลบรารี requests ในระบบ กรุณาติดตั้งก่อนใช้งาน")
    s = requests.Session()
    s.headers.update({"User-Agent": BROWSER_USER_AGENT})
    return s


def _check_drive_auth_or_quota(status_code, final_url, body_text=""):
    """ตรวจสอบว่า Response ของ Google Drive ติดสิทธิ์การแชร์ หรือโควต้าดาวน์โหลดหรือไม่"""
    low_url = str(final_url or "").lower()
    low_body = str(body_text or "").lower()
    if status_code in (401, 403) or "accounts.google.com" in low_url or "servicelogin" in low_url:
        return "unauthorized", (
            "โฟลเดอร์หรือไฟล์ Google Drive ยังไม่ได้เปิดแชร์สาธารณะ "
            "(ต้องตั้งสิทธิ์เป็น 'ทุกคนที่มีลิงก์สามารถดูได้ / Anyone with the link - Viewer')"
        )
    if "request access" in low_body or "you need access" in low_body or "ขอสิทธิ์เข้าถึง" in low_body:
        return "unauthorized", (
            "ไฟล์ Google Drive ติดสิทธิ์จำกัดการเข้าถึง กรุณาเปิดแชร์แบบ 'ทุกคนที่มีลิงก์สามารถดูได้'"
        )
    if status_code == 404 or "error 404" in low_body or "file not found" in low_body:
        return "not_found", "ไม่พบโฟลเดอร์หรือไฟล์บน Google Drive (กรุณาตรวจสอบลิงก์หรือ Folder ID)"
    if "too many users have viewed or downloaded" in low_body or "download quota exceeded" in low_body:
        return "quota_exceeded", "ยอดดาวน์โหลดไฟล์นี้บน Google Drive เกินโควต้าชั่วคราว กรุณารอสักครู่แล้วลองใหม่"
    return "", ""


def list_gdrive_public_folder(folder_id, session=None, timeout=15):
    """ดึงรายชื่อไฟล์จากโฟลเดอร์ Google Drive ที่เปิดแชร์สาธารณะ"""
    sess = session or _ensure_requests()
    embed_url = f"https://drive.google.com/embeddedfolderview?id={folder_id}#list"
    try:
        resp = sess.get(embed_url, timeout=timeout, allow_redirects=True)
        err_code, err_msg = _check_drive_auth_or_quota(resp.status_code, resp.url, resp.text[:4000])
        if err_code:
            return {'success': False, 'items': [], 'error_code': err_code, 'error_msg': err_msg}

        items = parse_embedded_folder_html(resp.text)
        if not items:
            # ลอง Fallback หน้าโฟลเดอร์หลัก
            resp2 = sess.get(f"https://drive.google.com/drive/folders/{folder_id}?usp=sharing", timeout=timeout, allow_redirects=True)
            err2, msg2 = _check_drive_auth_or_quota(resp2.status_code, resp2.url, resp2.text[:4000])
            if err2:
                return {'success': False, 'items': [], 'error_code': err2, 'error_msg': msg2}
            items = parse_drive_folder_ivd_html(resp2.text, folder_id=folder_id)

        return {'success': True, 'items': items, 'error_code': '', 'error_msg': ''}
    except Exception as e:
        return {
            'success': False,
            'items': [],
            'error_code': 'network_error',
            'error_msg': f"ไม่สามารถเชื่อมต่อ Google Drive ได้ ({str(e)})"
        }


def _parse_virus_warning_form(html_text):
    """ดึง action URL, hidden inputs และชื่อไฟล์/ขนาดไฟล์จากหน้า Virus Scan Warning ของ Google Drive"""
    form_match = re.search(
        r'<form[^>]*id=["\']download-form["\'][^>]*action=["\']([^"\']+)["\'][^>]*>(.*?)</form>',
        html_text,
        re.DOTALL | re.IGNORECASE
    )
    action_url = unescape(form_match.group(1)) if form_match else ""
    params = {}
    if form_match:
        for inp_tag in re.findall(r'<input[^>]+>', form_match.group(2), re.IGNORECASE):
            m_n = re.search(r'name=["\']([^"\']+)["\']', inp_tag, re.IGNORECASE)
            m_v = re.search(r'value=["\']([^"\']*)["\']', inp_tag, re.IGNORECASE)
            if m_n:
                params[m_n.group(1)] = unescape(m_v.group(1)) if m_v else ""

    # ดึงชื่อไฟล์และขนาดไฟล์ที่แสดงบนหน้าคำเตือนของ Google Drive
    m_name_size = re.search(
        r'<a[^>]+href=["\']/open\?id=[^"\']+["\'][^>]*>([^<]+)</a>\s*\(([^)]+)\)',
        html_text,
        re.IGNORECASE
    )
    filename = unescape(m_name_size.group(1).strip()) if m_name_size else ""
    size_bytes = _parse_human_size_to_bytes(m_name_size.group(2)) if m_name_size else 0
    return action_url, params, filename, size_bytes


def _fetch_gdrive_text(file_id, session=None, timeout=15):
    """ดาวน์โหลดไฟล์ข้อความขนาดเล็ก เช่น version.json หรือ RELEASE_NOTES.md จาก Google Drive"""
    sess = session or _ensure_requests()
    url = f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t"
    resp = sess.get(url, timeout=timeout, allow_redirects=True)
    err_code, err_msg = _check_drive_auth_or_quota(resp.status_code, resp.url, resp.text[:4000])
    if err_code:
        return None, err_code, err_msg
    ctype = (resp.headers.get("Content-Type") or "").lower()
    if "text/html" in ctype:
        # เผื่อเป็น Google Docs text file (ไม่ใช่ Raw JSON upload)
        doc_url = f"https://docs.google.com/document/d/{file_id}/export?format=txt"
        resp_doc = sess.get(doc_url, timeout=timeout, allow_redirects=True)
        if resp_doc.status_code == 200 and "text/html" not in (resp_doc.headers.get("Content-Type") or "").lower():
            return resp_doc.content.decode("utf-8-sig", errors="replace"), "", ""
        return None, "html_unexpected", "ไฟล์ไม่ใช่รูปแบบข้อความ/JSON ที่ถูกต้อง"
    return resp.content.decode("utf-8-sig", errors="replace"), "", ""


def probe_gdrive_file_meta(file_id, session=None, timeout=15):
    """ตรวจสอบข้อมูลเมตาของไฟล์ Google Drive โดยไม่ดาวน์โหลดไฟล์ขนาดใหญ่ทั้งก้อน"""
    sess = session or _ensure_requests()
    url = f"https://drive.usercontent.google.com/download?id={file_id}&export=download"
    resp = None
    try:
        resp = sess.get(url, stream=True, timeout=timeout, allow_redirects=True)
        ctype = (resp.headers.get("Content-Type") or "").lower()
        disp_name = _parse_content_disposition_filename(resp.headers.get("Content-Disposition", ""))
        clen = int(resp.headers.get("Content-Length") or 0)

        if "text/html" in ctype or "text/html" in (resp.headers.get("Content-Type", "").lower()):
            html_chunk = resp.raw.read(65536).decode("utf-8", errors="ignore")
            err_code, err_msg = _check_drive_auth_or_quota(resp.status_code, resp.url, html_chunk)
            if err_code:
                return {'success': False, 'error_code': err_code, 'error_msg': err_msg}
            action_url, params, warn_name, warn_size = _parse_virus_warning_form(html_chunk)
            return {
                'success': True,
                'is_json': False,
                'name': warn_name or disp_name,
                'size': warn_size or clen,
                'json_data': None,
                'error_code': '',
                'error_msg': ''
            }

        is_small_json = (
            "application/json" in ctype
            or disp_name.lower().endswith(".json")
            or (0 < clen <= 256 * 1024 and "text/plain" in ctype)
        )
        if is_small_json:
            raw_bytes = resp.content
            txt = raw_bytes.decode("utf-8-sig", errors="replace").strip()
            if txt.startswith("{"):
                try:
                    jdata = json.loads(txt)
                    return {
                        'success': True,
                        'is_json': True,
                        'name': disp_name or "version.json",
                        'size': len(raw_bytes),
                        'json_data': jdata,
                        'error_code': '',
                        'error_msg': ''
                    }
                except Exception:
                    pass

        return {
            'success': True,
            'is_json': False,
            'name': disp_name,
            'size': clen,
            'json_data': None,
            'error_code': '',
            'error_msg': ''
        }
    except Exception as e:
        return {'success': False, 'error_code': 'network_error', 'error_msg': f"ตรวจสอบไฟล์ไม่สำเร็จ: {str(e)}"}
    finally:
        if resp is not None:
            try:
                resp.close()
            except Exception:
                pass


def _build_manifest_result(jdata, current_version, folder_items=None):
    """สร้างโครงสร้างผลลัพธ์มาตรฐานจาก JSON Manifest บน Google Drive"""
    raw_ver = str(jdata.get("tag_name") or jdata.get("version") or jdata.get("latest_version") or "").strip()
    tag_name = raw_ver if raw_ver.lower().startswith("v") else (f"v{raw_ver}" if raw_ver else "")
    release_name = str(jdata.get("release_name") or jdata.get("name") or tag_name or "อัปเดตเวอร์ชันใหม่").strip()
    body = str(jdata.get("changelog") or jdata.get("body") or jdata.get("release_notes") or "ไม่มีบันทึกการเปลี่ยนแปลง").strip()
    published_at = str(jdata.get("published_at") or jdata.get("date") or "").strip()
    sha256 = str(jdata.get("sha256") or "").strip().lower()

    asset_name = str(jdata.get("file_name") or jdata.get("asset_name") or "").strip()
    file_id = str(jdata.get("file_id") or jdata.get("asset_id") or "").strip()
    raw_dl_url = str(jdata.get("download_url") or jdata.get("asset_url") or "").strip()
    if not file_id and raw_dl_url:
        parsed_dl = parse_gdrive_source(raw_dl_url)
        if parsed_dl['id']:
            file_id = parsed_dl['id']

    # Fallback: ค้นหาไฟล์ .exe / .zip ในโฟลเดอร์เดียวกันหาก Manifest ไม่ได้ระบุ file_id ตรงๆ
    if not file_id and not raw_dl_url and folder_items:
        candidates = [it for it in folder_items if it['name'].lower().endswith(('.exe', '.zip'))]
        chosen = None
        if asset_name:
            for c in candidates:
                if c['name'].lower() == asset_name.lower():
                    chosen = c
                    break
        if not chosen and candidates:
            exes = [c for c in candidates if c['name'].lower().endswith('.exe')]
            zips = [c for c in candidates if c['name'].lower().endswith('.zip')]
            chosen = (exes[0] if exes else zips[0])
        if chosen:
            file_id = chosen['id']
            asset_name = asset_name or chosen['name']

    asset_size = int(jdata.get("file_size") or jdata.get("size") or 0)
    asset_url = f"gdrive:{file_id}" if file_id else raw_dl_url
    update_avail = is_newer_version(raw_ver, current_version) if raw_ver else bool(asset_url)

    return {
        'success': True,
        'source_kind': 'folder' if folder_items is not None else 'file',
        'tag_name': tag_name or "ไม่ระบุเวอร์ชัน",
        'release_name': release_name,
        'published_at': published_at,
        'body': body,
        'update_available': update_avail,
        'version_unknown': not bool(raw_ver),
        'asset_url': asset_url,
        'file_id': file_id,
        'asset_name': asset_name or ("LeaveAutomation.exe" if file_id else ""),
        'asset_size': asset_size,
        'sha256': sha256,
        'error_code': '',
        'error_msg': ''
    }


def _select_best_binary_from_folder(items):
    """คัดเลือกไฟล์อัปเดต (.exe หรือ .zip) ที่ดีที่สุดและใหม่ที่สุดจากโฟลเดอร์ Google Drive"""
    candidates = [it for it in items if it['name'].lower().endswith(('.exe', '.zip'))]
    if not candidates:
        return None

    def _rank(it):
        name_low = it['name'].lower()
        ver = extract_version_from_filename(it['name'])
        ver_tup = parse_version_tuple(ver) if ver else (0, 0, 0)
        is_main = 1 if 'leaveautomation' in name_low else 0
        is_exe = 1 if name_low.endswith('.exe') else 0
        return (1 if ver else 0, ver_tup, is_main, is_exe, name_low)

    candidates.sort(key=_rank, reverse=True)
    return candidates[0]


def check_gdrive_update(gdrive_source, current_version):
    """
    ตรวจสอบการอัปเดตเวอร์ชันล่าสุดจาก Google Drive (รองรับทั้งลิงก์โฟลเดอร์, ลิงก์ version.json, และลิงก์ไฟล์ .exe/.zip โดยตรง)
    """
    parsed = parse_gdrive_source(gdrive_source)
    if parsed['kind'] == 'invalid':
        return {
            'success': False,
            'error_code': 'invalid_url',
            'error_msg': (
                "รูปแบบลิงก์หรือ ID ของ Google Drive ไม่ถูกต้อง\n"
                "กรุณาวางลิงก์โฟลเดอร์ หรือลิงก์ไฟล์ Google Drive (https://drive.google.com/...)"
            )
        }

    try:
        sess = _ensure_requests()
    except Exception as e:
        return {'success': False, 'error_code': 'missing_dep', 'error_msg': str(e)}

    # กรณี Direct HTTP URL ที่ไม่ใช่ลิงก์มาตรฐาน Drive (เช่น direct manifest URL)
    if parsed['kind'] == 'direct_url':
        try:
            r = sess.get(parsed['url'], timeout=15)
            r.raise_for_status()
            if r.text.strip().startswith("{"):
                return _build_manifest_result(json.loads(r.text), current_version)
            fname = _parse_content_disposition_filename(r.headers.get("Content-Disposition", "")) or os.path.basename(parsed['url'].split("?")[0])
            ver = extract_version_from_filename(fname)
            return {
                'success': True,
                'source_kind': 'direct_url',
                'tag_name': f"v{ver}" if ver else "ไฟล์ล่าสุดจากลิงก์",
                'release_name': fname or "ไฟล์อัปเดตล่าสุด",
                'published_at': "",
                'body': f"พร้อมดาวน์โหลดไฟล์อัปเดตโดยตรง: {fname}",
                'update_available': is_newer_version(ver, current_version) if ver else True,
                'version_unknown': not bool(ver),
                'asset_url': parsed['url'],
                'file_id': "",
                'asset_name': fname or "LeaveAutomation.exe",
                'asset_size': int(r.headers.get("Content-Length") or 0),
                'sha256': "",
                'error_code': '',
                'error_msg': ''
            }
        except Exception as e:
            return {'success': False, 'error_code': 'network_error', 'error_msg': f"ไม่สามารถเชื่อมต่อ URL ได้: {str(e)}"}

    # กรณี Folder หรือ unknown_id -> ลองตรวจสอบแบบโฟลเดอร์ก่อน
    if parsed['kind'] in ('folder', 'unknown_id'):
        folder_res = list_gdrive_public_folder(parsed['id'], session=sess)
        if folder_res['success']:
            items = folder_res['items']
            # 1) ค้นหา version.json / update.json / manifest.json
            manifest_item = None
            for it in items:
                if it['name'].lower() in ('version.json', 'update.json', 'manifest.json'):
                    manifest_item = it
                    break

            if manifest_item:
                txt, e_code, e_msg = _fetch_gdrive_text(manifest_item['id'], session=sess)
                if txt:
                    try:
                        jdata = json.loads(txt)
                        res = _build_manifest_result(jdata, current_version, folder_items=items)
                        if res.get('file_id') and not res.get('asset_size'):
                            meta = probe_gdrive_file_meta(res['file_id'], session=sess)
                            if meta.get('success') and meta.get('size'):
                                res['asset_size'] = meta['size']
                        return res
                    except Exception:
                        pass

            # 2) ไม่มี version.json -> คัดเลือกไฟล์ .exe / .zip ล่าสุดในโฟลเดอร์อัตโนมัติ
            best_bin = _select_best_binary_from_folder(items)
            if not best_bin:
                return {
                    'success': True,
                    'source_kind': 'folder',
                    'tag_name': f"v{current_version}",
                    'release_name': "เชื่อมต่อโฟลเดอร์ Google Drive สำเร็จ (ยังไม่มีไฟล์อัปเดต)",
                    'published_at': "",
                    'body': (
                        "เชื่อมต่อโฟลเดอร์ Google Drive สำเร็จแล้ว แต่ยังไม่มีไฟล์ LeaveAutomation.exe, "
                        "LeaveAutomation.zip หรือ version.json อยู่ภายในโฟลเดอร์\n\n"
                        "วิธีปล่อยอัปเดต: อัปโหลดไฟล์ LeaveAutomation.zip (หรือ .exe) และ version.json "
                        "ลงในโฟลเดอร์นี้ได้ทันที"
                    ),
                    'update_available': False,
                    'version_unknown': False,
                    'asset_url': "",
                    'file_id': "",
                    'asset_name': "",
                    'asset_size': 0,
                    'sha256': "",
                    'error_code': '',
                    'error_msg': ''
                }

            meta = probe_gdrive_file_meta(best_bin['id'], session=sess)
            bin_size = meta.get('size', 0) if meta.get('success') else 0
            bin_ver = extract_version_from_filename(best_bin['name'])

            # ตรวจสอบไฟล์ Release Notes / Changelog ในโฟลเดอร์เดียวกัน (ถ้ามี)
            notes_body = ""
            for it in items:
                if it['name'].lower() in ('release_notes.md', 'changelog.md', 'notes.txt', 'changelog.txt'):
                    ntxt, _, _ = _fetch_gdrive_text(it['id'], session=sess)
                    if ntxt:
                        notes_body = ntxt.strip()[:2500]
                        break

            if not notes_body:
                if bin_ver:
                    notes_body = f"ตรวจพบไฟล์โปรแกรมเวอร์ชัน {bin_ver} บน Google Drive: {best_bin['name']}"
                else:
                    notes_body = (
                        f"ตรวจพบไฟล์โปรแกรมล่าสุดบน Google Drive: {best_bin['name']}\n"
                        "(ไม่พบไฟล์ version.json หรือเลขเวอร์ชันในชื่อไฟล์ ท่านสามารถกดอัปเดตเพื่อติดตั้งไฟล์ล่าสุดนี้ได้ทันที)"
                    )

            return {
                'success': True,
                'source_kind': 'folder',
                'tag_name': f"v{bin_ver}" if bin_ver else "ไฟล์ล่าสุดใน Drive",
                'release_name': f"{best_bin['name']}",
                'published_at': "",
                'body': notes_body,
                'update_available': is_newer_version(bin_ver, current_version) if bin_ver else True,
                'version_unknown': not bool(bin_ver),
                'asset_url': f"gdrive:{best_bin['id']}",
                'file_id': best_bin['id'],
                'asset_name': best_bin['name'],
                'asset_size': bin_size,
                'sha256': "",
                'error_code': '',
                'error_msg': ''
            }

        # ถ้าเป็น folder ชัดเจนแล้ว error (เช่น 401 unauthorized) ให้คืน error กลับไปทันที
        if parsed['kind'] == 'folder':
            return {
                'success': False,
                'error_code': folder_res.get('error_code', 'error'),
                'error_msg': folder_res.get('error_msg', 'ไม่สามารถตรวจสอบโฟลเดอร์ Google Drive ได้')
            }

    # กรณีเป็นลิงก์ไฟล์เดี่ยว (File Link หรือ unknown_id ที่ไม่ใช่ folder)
    fid = parsed['id']
    meta = probe_gdrive_file_meta(fid, session=sess)
    if not meta.get('success'):
        return {
            'success': False,
            'error_code': meta.get('error_code', 'error'),
            'error_msg': meta.get('error_msg', 'ไม่สามารถตรวจสอบไฟล์บน Google Drive ได้')
        }

    if meta.get('is_json') and meta.get('json_data'):
        return _build_manifest_result(meta['json_data'], current_version)

    fname = meta.get('name') or "LeaveAutomation.exe"
    fver = extract_version_from_filename(fname)
    return {
        'success': True,
        'source_kind': 'file',
        'tag_name': f"v{fver}" if fver else "ไฟล์ล่าสุดใน Drive",
        'release_name': fname,
        'published_at': "",
        'body': f"พร้อมดาวน์โหลดไฟล์อัปเดตจาก Google Drive: {fname}",
        'update_available': is_newer_version(fver, current_version) if fver else True,
        'version_unknown': not bool(fver),
        'asset_url': f"gdrive:{fid}",
        'file_id': fid,
        'asset_name': fname,
        'asset_size': meta.get('size', 0),
        'sha256': "",
        'error_code': '',
        'error_msg': ''
    }


def _resolve_gdrive_download_stream(sess, file_id, timeout=60):
    """เปิดสตรีมดาวน์โหลดไฟล์ Google Drive รองรับทั้งไฟล์เล็กและไฟล์ใหญ่ (>100 MB Virus Scan Confirm)"""
    base_url = f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t"
    resp = sess.get(base_url, stream=True, timeout=timeout, allow_redirects=True)
    ctype = (resp.headers.get("Content-Type") or "").lower()

    if "text/html" in ctype:
        html_text = resp.text
        resp.close()
        err_code, err_msg = _check_drive_auth_or_quota(resp.status_code, resp.url, html_text)
        if err_code:
            raise RuntimeError(err_msg)

        action_url, params, _, _ = _parse_virus_warning_form(html_text)
        if action_url:
            resp = sess.get(action_url, params=params, stream=True, timeout=timeout, allow_redirects=True)
            ctype2 = (resp.headers.get("Content-Type") or "").lower()
            if "text/html" in ctype2:
                err_html = resp.text[:4000]
                resp.close()
                e2, m2 = _check_drive_auth_or_quota(resp.status_code, resp.url, err_html)
                raise RuntimeError(m2 or "Google Drive ส่งกลับหน้า HTML แทนไฟล์โปรแกรม (ตรวจสอบสิทธิ์การแชร์หรือโควต้าดาวน์โหลด)")
        else:
            raise RuntimeError("ไม่สามารถดาวน์โหลดไฟล์จาก Google Drive ได้ (ไฟล์อาจติดสิทธิ์เข้าถึงหรือโควต้าดาวน์โหลดเต็ม)")

    return resp


def download_gdrive_file_with_progress(
    file_id_or_url,
    dest_path,
    progress_cb=None,
    cancel_check=None,
    expected_size=0,
    expected_sha256="",
    timeout=60
):
    """
    ดาวน์โหลดไฟล์อัปเดตจาก Google Drive (หรือ HTTP URL) พร้อมคำนวณ SHA-256 และตรวจสอบ Header ไฟล์ทันที
    คืนค่า (bool, message)
    """
    sess = _ensure_requests()
    target = str(file_id_or_url or "").strip()
    is_zip = dest_path.lower().endswith(".zip")
    is_exe = dest_path.lower().endswith(".exe") or dest_path.lower().endswith(".tmp")

    file_id = ""
    if target.startswith("gdrive:"):
        file_id = target[len("gdrive:"):].strip()
    else:
        parsed = parse_gdrive_source(target)
        if parsed['kind'] in ('file', 'unknown_id'):
            file_id = parsed['id']

    resp = None
    try:
        if file_id:
            resp = _resolve_gdrive_download_stream(sess, file_id, timeout=timeout)
        else:
            resp = sess.get(target, stream=True, timeout=timeout, allow_redirects=True)
            resp.raise_for_status()
            if "text/html" in (resp.headers.get("Content-Type") or "").lower():
                raise RuntimeError("ลิงก์ปลายทางส่งกลับมาเป็นหน้าเว็บ HTML ไม่ใช่ไฟล์ติดตั้ง")

        actual_size = int(resp.headers.get("Content-Length") or expected_size or 0)
        downloaded = 0
        sha_hasher = hashlib.sha256()
        first_chunk_checked = False
        chunk_size = 128 * 1024

        with open(dest_path, "wb") as f:
            for chunk in resp.iter_content(chunk_size=chunk_size):
                if cancel_check and cancel_check():
                    return False, "ยกเลิกการดาวน์โหลดโดยผู้ใช้"
                if not chunk:
                    continue

                if not first_chunk_checked:
                    first_chunk_checked = True
                    low_head = chunk[:256].lstrip().lower()
                    if low_head.startswith(b'<!doctype html') or low_head.startswith(b'<html'):
                        raise RuntimeError("ไฟล์ที่ดาวน์โหลดเป็นหน้า HTML แทนไฟล์ติดตั้ง (ตรวจสอบสิทธิ์การแชร์บน Google Drive)")
                    if is_zip and not chunk.startswith(b'PK'):
                        raise RuntimeError("หัวไฟล์ไม่ตรงตามโครงสร้าง ZIP (อาจได้รับไฟล์ผิดประเภทจากเซิร์ฟเวอร์)")
                    if is_exe and not is_zip and not chunk.startswith(b'MZ'):
                        raise RuntimeError("หัวไฟล์ไม่ตรงตามโครงสร้าง Windows Executable (MZ Header ไม่ถูกต้อง)")

                f.write(chunk)
                sha_hasher.update(chunk)
                downloaded += len(chunk)
                if progress_cb:
                    progress_cb(downloaded, actual_size)

        if downloaded == 0:
            raise RuntimeError("ดาวน์โหลดไฟล์สำเร็จแต่มีขนาด 0 ไบต์")

        if expected_sha256:
            actual_sha = sha_hasher.hexdigest().lower()
            if actual_sha != str(expected_sha256).strip().lower():
                raise RuntimeError(f"ค่า SHA-256 ไม่ตรงกัน (ไฟล์อาจเสียหายระหว่างส่ง): {actual_sha[:12]} != {expected_sha256[:12]}")

        return True, "ดาวน์โหลดไฟล์สำเร็จสมบูรณ์"
    except Exception as e:
        if os.path.exists(dest_path):
            try:
                os.remove(dest_path)
            except Exception:
                pass
        return False, str(e)
    finally:
        if resp is not None:
            try:
                resp.close()
            except Exception:
                pass


def generate_version_manifest(binary_path, version, changelog="", file_id="", published_at="", output_json_path=None):
    """
    สร้างข้อมูลและไฟล์ version.json (Manifest) สำหรับอัปโหลดขึ้นโฟลเดอร์ Google Drive
    """
    size_bytes = os.path.getsize(binary_path) if os.path.exists(binary_path) else 0
    sha256_hex = ""
    if os.path.exists(binary_path):
        h = hashlib.sha256()
        with open(binary_path, "rb") as f:
            for blk in iter(lambda: f.read(1024 * 1024), b""):
                h.update(blk)
        sha256_hex = h.hexdigest()

    ver_clean = str(version).lstrip("vV").strip()
    manifest = {
        "version": ver_clean,
        "tag_name": f"v{ver_clean}",
        "release_name": f"CNT Leave Automation v{ver_clean}",
        "published_at": published_at or time.strftime("%Y-%m-%d"),
        "file_name": os.path.basename(binary_path),
        "file_id": file_id or "",
        "file_size": size_bytes,
        "sha256": sha256_hex,
        "changelog": changelog or ""
    }
    if output_json_path:
        with open(output_json_path, "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
    return manifest


# -------------------------------------------------------------
# GitHub Releases + Dual-Source Auto-Updater Engine
# -------------------------------------------------------------

def parse_github_repo(source):
    """
    แปลงค่า GitHub Repo / URL (เช่น 'OHM282/LeaveAutomation-CNT' หรือ 'https://github.com/OHM282/LeaveAutomation-CNT')
    ให้เป็นรูปแบบ 'owner/repo' หากไม่ถูกต้องคืนค่า ''
    """
    s = str(source or "").strip()
    if not s:
        return ""
    m_url = re.match(r'^https?://(?:www\.)?github\.com/([^/\s]+)/([^/\s?#]+)', s, re.I)
    if m_url:
        owner = m_url.group(1).strip()
        repo = re.sub(r'\.git$', '', m_url.group(2).strip(), flags=re.I)
        return f"{owner}/{repo}" if owner and repo else ""
    m_slug = re.match(r'^([A-Za-z0-9_.-]+)/([A-Za-z0-9_.-]+?)(?:\.git)?/?$', s)
    if m_slug:
        return f"{m_slug.group(1)}/{m_slug.group(2)}"
    return ""


def _pick_best_github_asset(assets):
    """เลือกไฟล์ติดตั้งที่ดีที่สุดจาก GitHub Release assets (.zip ก่อน .exe)"""
    candidates = []
    for a in (assets or []):
        name = str(a.get("name") or "").strip()
        low = name.lower()
        if low.endswith((".zip", ".exe")):
            candidates.append(a)
    if not candidates:
        return None
    candidates.sort(key=lambda a: (
        0 if "leaveautomation" in str(a.get("name") or "").lower() else 1,
        0 if str(a.get("name") or "").lower().endswith(".zip") else 1,
    ))
    return candidates[0]


def check_github_update(github_repo, current_version, timeout=12):
    """ตรวจสอบเวอร์ชันล่าสุดจาก GitHub Releases API (เช่น OHM282/LeaveAutomation-CNT)"""
    repo = parse_github_repo(github_repo)
    if not repo:
        return {
            'success': False,
            'channel': 'github',
            'error_code': 'invalid_repo',
            'error_msg': "รูปแบบ GitHub Repository ไม่ถูกต้อง (ตัวอย่าง: OHM282/LeaveAutomation-CNT)"
        }

    try:
        sess = _ensure_requests()
    except Exception as e:
        return {'success': False, 'channel': 'github', 'error_code': 'missing_dep', 'error_msg': str(e)}

    api_url = f"https://api.github.com/repos/{repo}/releases/latest"
    try:
        r = sess.get(
            api_url,
            headers={"Accept": "application/vnd.github.v3+json"},
            timeout=timeout
        )
        if r.status_code == 404:
            return {
                'success': False,
                'channel': 'github',
                'error_code': 'not_found',
                'error_msg': f"ไม่พบ Release บน GitHub ({repo})"
            }
        if r.status_code in (403, 429):
            return {
                'success': False,
                'channel': 'github',
                'error_code': 'rate_limit',
                'error_msg': "GitHub API เกินโควต้าชั่วคราว (Rate Limit)"
            }
        r.raise_for_status()
        data = r.json()
    except Exception as e:
        return {
            'success': False,
            'channel': 'github',
            'error_code': 'network_error',
            'error_msg': f"ไม่สามารถเชื่อมต่อ GitHub ได้: {str(e)}"
        }

    tag_name = str(data.get("tag_name") or "").strip()
    ver_str = tag_name.lstrip("vV").strip()
    release_name = str(data.get("name") or tag_name or f"Release {repo}").strip()
    published_at = str(data.get("published_at") or "").strip()
    body = str(data.get("body") or "").strip()

    best_asset = _pick_best_github_asset(data.get("assets") or [])
    asset_url = str(best_asset.get("browser_download_url") or "") if best_asset else ""
    asset_name = str(best_asset.get("name") or "") if best_asset else ""
    asset_size = int(best_asset.get("size") or 0) if best_asset else 0

    sha256_hex = ""
    if best_asset:
        digest = str(best_asset.get("digest") or "").strip()
        if digest.lower().startswith("sha256:"):
            sha256_hex = digest.split(":", 1)[1].strip().lower()

    if not ver_str and asset_name:
        ver_str = extract_version_from_filename(asset_name)
    if ver_str and not tag_name:
        tag_name = f"v{ver_str}"

    if not body:
        body = f"ตรวจพบเวอร์ชัน {tag_name or asset_name} บน GitHub ({repo})"

    return {
        'success': True,
        'source_kind': 'github',
        'channel': 'github',
        'channel_label': 'GitHub',
        'tag_name': tag_name or "ไฟล์ล่าสุดบน GitHub",
        'version': ver_str,
        'release_name': release_name,
        'published_at': published_at,
        'body': body,
        'update_available': is_newer_version(ver_str, current_version) if ver_str else bool(asset_url),
        'version_unknown': not bool(ver_str),
        'asset_url': asset_url,
        'file_id': "",
        'asset_name': asset_name,
        'asset_size': asset_size,
        'sha256': sha256_hex,
        'error_code': '',
        'error_msg': ''
    }


def _extract_result_version(res):
    """ดึงเลขเวอร์ชันที่สะอาดจากผลลัพธ์การตรวจสอบอัปเดต"""
    if not res:
        return ""
    ver = str(res.get("version") or "").strip()
    if ver:
        return ver
    tag = str(res.get("tag_name") or "").lstrip("vV").strip()
    if re.match(r'^\d+(?:\.\d+)+$', tag):
        return tag
    return extract_version_from_filename(res.get("asset_name", ""))


def check_dual_source_update(
    current_version,
    github_repo=DEFAULT_GITHUB_REPO,
    gdrive_source=DEFAULT_GDRIVE_SOURCE,
    preferred_channel="auto"
):
    """
    ตรวจสอบอัปเดตได้ทั้ง 2 ช่องทาง (GitHub Releases และ Google Drive):
    - preferred_channel='auto': ตรวจสอบทั้ง GitHub และ Google Drive พร้อมกัน เลือกเวอร์ชันที่ใหม่กว่า
      (หากเวอร์ชันเท่ากัน เลือก GitHub ก่อนและแนบ Google Drive เป็น fallback อัตโนมัติ)
    - preferred_channel='github': ตรวจสอบเฉพาะ GitHub
    - preferred_channel='gdrive': ตรวจสอบเฉพาะ Google Drive
    """
    mode = str(preferred_channel or "auto").strip().lower()
    if mode == "github":
        res = check_github_update(github_repo, current_version)
        res.setdefault("channel", "github")
        res.setdefault("channel_label", "GitHub")
        return res
    if mode == "gdrive":
        res = check_gdrive_update(gdrive_source, current_version)
        res.setdefault("channel", "gdrive")
        res.setdefault("channel_label", "Google Drive")
        return res

    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=2) as pool:
        fut_gh = pool.submit(check_github_update, github_repo, current_version)
        fut_gd = pool.submit(check_gdrive_update, gdrive_source, current_version)
        res_gh = fut_gh.result()
        res_gd = fut_gd.result()

    res_gh.setdefault("channel", "github")
    res_gh.setdefault("channel_label", "GitHub")
    res_gd.setdefault("channel", "gdrive")
    res_gd.setdefault("channel_label", "Google Drive")

    gh_ok = bool(res_gh.get("success") and res_gh.get("asset_url"))
    gd_ok = bool(res_gd.get("success") and res_gd.get("asset_url"))

    if gh_ok and gd_ok:
        v_gh = _extract_result_version(res_gh)
        v_gd = _extract_result_version(res_gd)
        if v_gd and (not v_gh or is_newer_version(v_gd, v_gh)):
            chosen = dict(res_gd)
            chosen['fallback'] = res_gh
            chosen['dual_note'] = f"Google Drive มีเวอร์ชันใหม่กว่า (v{v_gd} vs GitHub v{v_gh or '?'})"
        else:
            chosen = dict(res_gh)
            chosen['fallback'] = res_gd
            if v_gh == v_gd:
                chosen['dual_note'] = "พร้อมใช้งานทั้ง GitHub และ Google Drive"
            else:
                chosen['dual_note'] = f"GitHub มีเวอร์ชันใหม่กว่า (v{v_gh} vs Drive v{v_gd or '?'})"
        return chosen

    if gh_ok:
        chosen = dict(res_gh)
        gd_err = res_gd.get("error_msg") or "ไม่มีไฟล์อัปเดต"
        chosen['dual_note'] = f"ใช้ GitHub (Google Drive ไม่พร้อม: {gd_err})"
        return chosen

    if gd_ok:
        chosen = dict(res_gd)
        gh_err = res_gh.get("error_msg") or "ไม่มีไฟล์อัปเดต"
        chosen['dual_note'] = f"ใช้ Google Drive (GitHub ไม่พร้อม: {gh_err})"
        return chosen

    # กรณีไม่มี asset_url ทั้งคู่ แต่มีตัวใดตัวหนึ่งเชื่อมต่อสำเร็จ
    if res_gh.get("success"):
        return res_gh
    if res_gd.get("success"):
        return res_gd

    return {
        'success': False,
        'channel': 'auto',
        'error_code': res_gd.get('error_code') or res_gh.get('error_code') or 'network_error',
        'error_msg': (
            f"ไม่สามารถตรวจสอบอัปเดตจากทั้ง 2 ช่องทางได้\n"
            f"- GitHub: {res_gh.get('error_msg', 'ไม่สำเร็จ')}\n"
            f"- Google Drive: {res_gd.get('error_msg', 'ไม่สำเร็จ')}"
        )
    }


download_update_file_with_progress = download_gdrive_file_with_progress
