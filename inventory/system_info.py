import json
import os
import subprocess
from pathlib import Path

from .models import today


def local_pc():
    if os.name != "nt":
        raise ValueError("Сбор сведений доступен только на Windows")
    script = """
    $ErrorActionPreference = 'Stop'
    [Console]::OutputEncoding = [Text.Encoding]::UTF8
    $pc=Get-CimInstance Win32_ComputerSystem
    $bios=Get-CimInstance Win32_BIOS
    $cpu=Get-CimInstance Win32_Processor | Select-Object -First 1
    [PSCustomObject]@{
        model="$($pc.Manufacturer) $($pc.Model)"
        serial_number=$bios.SerialNumber
        comments="$($pc.Name) / $($cpu.Name) / $([math]::Round($pc.TotalPhysicalMemory/1GB)) GB RAM"
        portable=($pc.PCSystemType -eq 2)
    } | ConvertTo-Json -Compress
    """
    shell = Path(os.environ["SystemRoot"]) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    result = subprocess.run(
        [str(shell), "-NoProfile", "-NonInteractive", "-Command", script],
        creationflags=subprocess.CREATE_NO_WINDOW,
        timeout=15,
        check=True,
        capture_output=True,
        encoding="utf-8-sig",
    )
    data = json.loads(result.stdout)
    data["equipment_type"] = "Ноутбук" if data.pop("portable") else "Сисблок"
    return dict(data, date=today())
