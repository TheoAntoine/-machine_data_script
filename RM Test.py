#!/usr/bin/env python3
"""
power_logger.py — Log computer power usage (Watts) to an Excel file.

- Windows: uses WMI (MSAcpi_BatteryStatus) when available (requires: wmi, pywin32).
- Linux: reads /sys/class/power_supply/BAT*/power_now|energy_rate or computes volts*amps.
- macOS: parses `ioreg -rn AppleSmartBattery -a` (Voltage/Amperage) to compute Watts.

Outputs an Excel (.xlsx) file with columns:
timestamp, watts, battery_percent, plugged, source, notes

Usage:
    python power_logger.py --interval 60 --file power_log.xlsx
"""

import argparse
import datetime as dt
import os
import sys
import time
import platform
import subprocess
import json
import glob

import pandas as pd
import psutil

# ---------------------- Utilities ----------------------

def now_iso():
    return dt.datetime.now().astimezone().isoformat(timespec="seconds")

def safe_read_int(path):
    try:
        with open(path, "r") as f:
            return int(f.read().strip())
    except Exception:
        return None

def safe_read_float(path):
    try:
        with open(path, "r") as f:
            return float(f.read().strip())
    except Exception:
        return None

def get_battery_percent_and_plugged():
    """Cross-platform: use psutil for % and plugged status, if available."""
    try:
        sb = psutil.sensors_battery()
        if sb is not None:
            return float(sb.percent), bool(sb.power_plugged)
    except Exception:
        pass
    return None, None

# ---------------------- Windows ------------------------

def get_power_windows():
    """
    Try to read battery discharge/charge rate via WMI (MSAcpi_BatteryStatus).
    Returns (watts, source, notes)
    """
    try:
        import wmi  # Requires: pip install wmi pywin32
    except ImportError:
        return None, "windows", "wmi module not installed; cannot read discharge rate"

    try:
        c = wmi.WMI(namespace="root\\wmi")
        # Common classes: BatteryStatus or MSAcpi_BatteryStatus
        # Try both in case OEM exposes one of them.
        watts = None
        notes = []
        for cls in ("MSAcpi_BatteryStatus", "BatteryStatus"):
            try:
                for b in getattr(c, cls)():
                    # Many implementations expose mW for DischargeRate or ChargeRate.
                    # If discharging, DischargeRate > 0 (mW). If charging, ChargeRate > 0 (mW).
                    # Not all OEMs populate both; we prioritize DischargeRate if available.
                    dr = getattr(b, "DischargeRate", None)
                    cr = getattr(b, "ChargeRate", None)
                    if dr is not None and dr > 0:
                        watts = float(dr) / 1000.0
                        notes.append(f"{cls}.DischargeRate={dr}mW")
                        break
                    if cr is not None and cr > 0:
                        watts = float(cr) / 1000.0
                        notes.append(f"{cls}.ChargeRate={cr}mW")
                        break
                if watts is not None:
                    break
            except Exception as e_cls:
                notes.append(f"{cls} query failed: {e_cls}")

        if watts is not None:
            return watts, "windows_wmi", "; ".join(notes) if notes else ""
        else:
            return None, "windows_wmi", "No discharge/charge rate exposed by OEM"
    except Exception as e:
        return None, "windows_wmi", f"Error: {e}"

# ---------------------- Linux --------------------------

def get_power_linux():
    """
    Reads from /sys/class/power_supply/BAT*/ to estimate power in Watts.
    Priority:
      - power_now or energy_rate (µW)
      - else current_now (µA) * voltage_now (µV)
    Returns (watts, source, notes)
    """
    bat_dirs = sorted(glob.glob("/sys/class/power_supply/BAT*"))
    if not bat_dirs:
        return None, "linux_sysfs", "No /sys/class/power_supply/BAT* found"

    notes = []
    for bdir in bat_dirs:
        # Direct µW fields
        for field in ("power_now", "energy_rate"):
            p_uw = safe_read_int(os.path.join(bdir, field))
            if p_uw is not None and p_uw > 0:
                watts = p_uw / 1_000_000.0  # µW → W
                notes.append(f"{os.path.basename(bdir)}.{field}={p_uw}µW")
                return watts, "linux_sysfs_uW", "; ".join(notes)

        # Compute from current (µA) and voltage (µV)
        i_ua = safe_read_int(os.path.join(bdir, "current_now"))
        v_uv = safe_read_int(os.path.join(bdir, "voltage_now"))
        if i_ua is not None and v_uv is not None and i_ua != 0 and v_uv != 0:
            # Power (W) = (µA * µV) / 1e12
            watts = (i_ua * v_uv) / 1_000_000_000_000.0
            notes.append(f"{os.path.basename(bdir)} current_now={i_ua}µA, voltage_now={v_uv}µV")
            return watts, "linux_sysfs_IV", "; ".join(notes)

    return None, "linux_sysfs", "No usable power/current/voltage fields found"

# ---------------------- macOS --------------------------

def get_power_macos():
    """
    Uses `ioreg -rn AppleSmartBattery -a` to fetch Voltage (mV) and Amperage (mA).
    Power (W) = |Amperage| * Voltage / 1e6
    Returns (watts, source, notes)
    """
    try:
        proc = subprocess.run(
            ["ioreg", "-rn", "AppleSmartBattery", "-a"],
            capture_output=True, text=True, check=True
        )
        # Output is a plist array; parse as JSON via plutil or eval via plistlib
        # Use plistlib to be robust
        import plistlib
        data = plistlib.loads(proc.stdout.encode())
        if isinstance(data, list) and data:
            batt = data[0]
        elif isinstance(data, dict):
            batt = data
        else:
            return None, "macos_ioreg", "Unexpected ioreg plist structure"

        voltage_mv = batt.get("Voltage")          # mV
        amperage_ma = batt.get("Amperage")        # mA (negative when discharging)
        notes = []
        if voltage_mv is not None:
            notes.append(f"Voltage={voltage_mv}mV")
        if amperage_ma is not None:
            notes.append(f"Amperage={amperage_ma}mA")

        if voltage_mv is not None and amperage_ma is not None:
            watts = abs(amperage_ma) * voltage_mv / 1_000_000.0
            return watts, "macos_ioreg", "; ".join(notes) if notes else ""
        else:
            return None, "macos_ioreg", "Missing Voltage/Amperage in ioreg"
    except Exception as e:
        return None, "macos_ioreg", f"Error: {e}"

# ---------------------- Dispatcher ---------------------

def get_power_info():
    """
    Returns dict:
    {
      'timestamp': str,
      'watts': float|None,
      'battery_percent': float|None,
      'plugged': bool|None,
      'source': str,
      'notes': str
    }
    """
    os_name = platform.system().lower()
    watts, source, notes = None, "unknown", ""

    if os_name.startswith("win"):
        watts, source, notes = get_power_windows()
    elif os_name == "linux":
        watts, source, notes = get_power_linux()
    elif os_name == "darwin":
        watts, source, notes = get_power_macos()

    pct, plugged = get_battery_percent_and_plugged()

    return {
        "timestamp": now_iso(),
        "watts": round(watts, 3) if isinstance(watts, (int, float)) else None,
        "battery_percent": round(pct, 1) if isinstance(pct, (int, float)) else None,
        "plugged": plugged if isinstance(plugged, bool) else None,
        "source": source,
        "notes": notes
    }

# ---------------------- Excel I/O ----------------------

def append_to_excel(path, record, sheet_name="power_log"):
    """
    Append a single record (dict) to an Excel file using pandas.
    If the file exists, read, append, and write back. For long-term logging,
    consider CSV for speed, then export to Excel periodically.
    """
    df_new = pd.DataFrame([record])

    if os.path.exists(path):
        try:
            df_old = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")
            df_out = pd.concat([df_old, df_new], ignore_index=True)
        except Exception:
            # If sheet missing or unreadable, just start fresh sheet
            df_out = df_new
    else:
        df_out = df_new

    with pd.ExcelWriter(path, engine="openpyxl", mode="w") as writer:
        df_out.to_excel(writer, index=False, sheet_name=sheet_name)

# ---------------------- Main Loop ----------------------

def main():
    parser = argparse.ArgumentParser(description="Log power usage (Watts) to Excel periodically.")
    parser.add_argument("--interval", type=int, default=60, help="Sampling interval in seconds (default: 60)")
    parser.add_argument("--file", type=str, default="power_log.xlsx", help="Output Excel file path")
    parser.add_argument("--sheet", type=str, default="power_log", help="Excel sheet name")
    parser.add_argument("--print", dest="do_print", action="store_true", help="Print each sample to console")
    args = parser.parse_args()

    print(f"[power_logger] Starting. Interval={args.interval}s, File={args.file}, Sheet={args.sheet}")
    print("Press Ctrl+C to stop.")

    try:
        while True:
            rec = get_power_info()
            append_to_excel(args.file, rec, sheet_name=args.sheet)
            if args.do_print:
                print(json.dumps(rec, ensure_ascii=False))
            time.sleep(args.interval)
    except KeyboardInterrupt:
        print("\n[power_logger] Stopped by user.")
    except Exception as e:
        print(f"[power_logger] Fatal error: {e}", file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    main()
