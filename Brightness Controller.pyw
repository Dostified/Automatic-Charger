import sys
import os
import ctypes

# ==============================================================================
# LINE 1 SINGLE-INSTANCE MUTEX GUARD (EXITS BEFORE QT/COM/TRAY INITIALIZATION)
# ==============================================================================
user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
gdi32 = ctypes.WinDLL("gdi32", use_last_error=True)
winmm = ctypes.WinDLL("winmm", use_last_error=True)

WM_SHOW_APP_INSTANCE = user32.RegisterWindowMessageW("BrightnessController_ShowAppInstance_WM")
ERROR_ALREADY_EXISTS = 183

single_instance_mutex = kernel32.CreateMutexW(None, True, "Global\\BrightnessController_Unique_SingleInstance_Mutex_v3")
if kernel32.GetLastError() == ERROR_ALREADY_EXISTS:
    try:
        HWND_BROADCAST = 0xFFFF
        user32.PostMessageW(HWND_BROADCAST, WM_SHOW_APP_INSTANCE, 0, 0)

        hwnd = user32.FindWindowW(None, "Brightness Controller")
        if hwnd:
            user32.ShowWindow(hwnd, 9) # SW_RESTORE
            user32.SetForegroundWindow(hwnd)
    except Exception:
        pass
    # Exit IMMEDIATELY before importing PySide6, Qt, COM, or creating any tray icons!
    sys.exit(0)

import re
import json
import time
import winreg
import pythoncom
import win32com.client
import threading
import webbrowser
from ctypes import wintypes
from dataclasses import dataclass
from typing import List, Dict, Optional, Tuple, Set

from PySide6.QtCore import Qt, QTimer, QThread, Signal, Slot, QPoint, QEvent
from PySide6.QtGui import QAction, QIcon, QPainter, QPixmap, QColor, QFont, QCursor
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QSlider,
    QPushButton, QFrame, QCheckBox, QSystemTrayIcon, QMenu, QScrollArea,
    QGraphicsDropShadowEffect, QDialog, QTabWidget
)

dxva2 = ctypes.WinDLL("dxva2", use_last_error=True)

# Set Windows AppUserModelID so Taskbar uses our custom icon instead of Python's generic icon
try:
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("BrightnessController.App")
except Exception:
    pass

WM_DISPLAYCHANGE = 0x007E
SC_MONITORPOWER = 0xF170
HWND_BROADCAST = 0xFFFF
WM_SYSCOMMAND = 0x0112

# ==============================================================================
# 1. WIN32 MULTI-MONITOR DDC/CI & GAMMA RAMP HARDWARE DISPLAY ENGINE
# ==============================================================================
HMONITOR = wintypes.HANDLE

class PHYSICAL_MONITOR(ctypes.Structure):
    _fields_ = [
        ("hPhysicalMonitor", wintypes.HANDLE),
        ("szPhysicalMonitorDescription", wintypes.WCHAR * 128),
    ]

class MONITORINFOEX(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("rcMonitor", wintypes.RECT),
        ("rcWork", wintypes.RECT),
        ("dwFlags", wintypes.DWORD),
        ("szDevice", wintypes.WCHAR * 32),
    ]

class DISPLAY_DEVICE(ctypes.Structure):
    _fields_ = [
        ("cb", wintypes.DWORD),
        ("DeviceName", ctypes.c_wchar * 32),
        ("DeviceString", ctypes.c_wchar * 128),
        ("StateFlags", wintypes.DWORD),
        ("DeviceID", ctypes.c_wchar * 128),
        ("DeviceKey", ctypes.c_wchar * 128),
    ]

MONITORENUMPROC = ctypes.WINFUNCTYPE(
    wintypes.BOOL, HMONITOR, wintypes.HDC, ctypes.POINTER(wintypes.RECT), wintypes.LPARAM
)

GetNumberOfPhysicalMonitorsFromHMONITOR = dxva2.GetNumberOfPhysicalMonitorsFromHMONITOR
GetNumberOfPhysicalMonitorsFromHMONITOR.argtypes = [HMONITOR, ctypes.POINTER(wintypes.DWORD)]
GetNumberOfPhysicalMonitorsFromHMONITOR.restype = wintypes.BOOL

GetPhysicalMonitorsFromHMONITOR = dxva2.GetPhysicalMonitorsFromHMONITOR
GetPhysicalMonitorsFromHMONITOR.argtypes = [HMONITOR, wintypes.DWORD, ctypes.POINTER(PHYSICAL_MONITOR)]
GetPhysicalMonitorsFromHMONITOR.restype = wintypes.BOOL

DestroyPhysicalMonitors = dxva2.DestroyPhysicalMonitors
DestroyPhysicalMonitors.argtypes = [wintypes.DWORD, ctypes.POINTER(PHYSICAL_MONITOR)]
DestroyPhysicalMonitors.restype = wintypes.BOOL

GetVCPFeatureAndVCPFeatureReply = dxva2.GetVCPFeatureAndVCPFeatureReply
GetVCPFeatureAndVCPFeatureReply.argtypes = [
    wintypes.HANDLE, wintypes.BYTE, ctypes.POINTER(wintypes.DWORD),
    ctypes.POINTER(wintypes.DWORD), ctypes.POINTER(wintypes.DWORD)
]
GetVCPFeatureAndVCPFeatureReply.restype = wintypes.BOOL

SetVCPFeature = dxva2.SetVCPFeature
SetVCPFeature.argtypes = [wintypes.HANDLE, wintypes.BYTE, wintypes.DWORD]
SetVCPFeature.restype = wintypes.BOOL

VCP_BRIGHTNESS = 0x10
VCP_CONTRAST = 0x12
VCP_POWER_MODE = 0xD6 # 0x01 = Power ON, 0x04 = Standby / OFF

@dataclass
class ExternalMonitorInfo:
    id: str
    name: str
    index: int
    device_path: str
    physical_index: int = 0
    control_type: str = "ddc" # "ddc" or "gamma"
    current_brightness: int = 50
    max_brightness: int = 100
    current_contrast: int = 50
    max_contrast: int = 100
    has_contrast: bool = False
    is_power_on: bool = True
    supports_audio: bool = False

def get_wmi_monitor_names() -> List[Tuple[str, str]]:
    """Returns list of tuples: (InstanceNameUpper, FriendlyModelName)"""
    results = []
    try:
        pythoncom.CoInitialize()
        wmi = win32com.client.GetObject('winmgmts:\\\\.\\root\\wmi')
        for m in wmi.ExecQuery("SELECT * FROM WmiMonitorID"):
            m_name = ''.join([chr(c) for c in m.UserFriendlyName if c != 0]).strip() if m.UserFriendlyName else ''
            m_mfg = ''.join([chr(c) for c in m.ManufacturerName if c != 0]).strip() if m.ManufacturerName else ''
            full_name = f"{m_mfg} {m_name}".strip() if (m_mfg or m_name) else "External Monitor"
            results.append((str(m.InstanceName).upper(), full_name))
    except Exception as e:
        print("WMI Monitor ID query error:", e)
    finally:
        try: pythoncom.CoUninitialize()
        except Exception: pass
    return results

def get_internal_laptop_instances() -> List[str]:
    results = []
    try:
        pythoncom.CoInitialize()
        wmi = win32com.client.GetObject('winmgmts:\\\\.\\root\\wmi')
        for m in wmi.ExecQuery("SELECT InstanceName FROM WmiMonitorBrightness WHERE Active = True"):
            results.append(str(m.InstanceName).upper())
    except Exception as e:
        print("WMI Laptop Instances error:", e)
    finally:
        try: pythoncom.CoUninitialize()
        except Exception: pass
    return results

def set_gamma_ramp_brightness(device_path: str, brightness_level: int, power_on: bool = True) -> bool:
    """Applies hardware-accelerated GDI Gamma Ramp software brightness/power adjustment."""
    try:
        hdc = gdi32.CreateDCW("DISPLAY", device_path, None, None)
        if not hdc:
            return False

        factor = max(0.0, min(1.0, brightness_level / 100.0)) if power_on else 0.0
        ramp = (wintypes.WORD * 768)()

        for i in range(256):
            val = int(i * 256 * factor)
            val = max(0, min(65535, val))
            ramp[i] = val        # Red
            ramp[i + 256] = val  # Green
            ramp[i + 512] = val  # Blue

        ok = bool(gdi32.SetDeviceGammaRamp(hdc, ctypes.byref(ramp)))
        gdi32.DeleteDC(hdc)
        return ok
    except Exception as e:
        print("Gamma ramp set error:", e)
        return False

def enumerate_external_monitors() -> List[ExternalMonitorInfo]:
    """Universal Multi-Monitor Detection Engine supporting 1 to 64+ Monitors (DDC/CI Hardware & Gamma Fallback)."""
    wmi_monitors = get_wmi_monitor_names()
    internal_instances = get_internal_laptop_instances()
    
    found = []
    seen_physical_keys = set()
    seen_device_paths = set()

    # --- Phase 1: DDC/CI Physical Monitor Enumeration ---
    @MONITORENUMPROC
    def cb(hmon, hdc, rect, data):
        info = MONITORINFOEX()
        info.cbSize = ctypes.sizeof(MONITORINFOEX)
        user32.GetMonitorInfoW(hmon, ctypes.byref(info))
        dev_name = info.szDevice # e.g. \\.\DISPLAY5
        
        count = wintypes.DWORD()
        if not GetNumberOfPhysicalMonitorsFromHMONITOR(hmon, ctypes.byref(count)) or count.value == 0:
            return True

        arr = (PHYSICAL_MONITOR * count.value)()
        if not GetPhysicalMonitorsFromHMONITOR(hmon, count.value, arr):
            return True

        try:
            for i in range(count.value):
                handle = arr[i].hPhysicalMonitor
                key = f"{dev_name.upper()}_{i}"
                if key in seen_physical_keys:
                    continue

                # Query VCP Brightness (0x10)
                vcp_type = wintypes.DWORD()
                cur_b = wintypes.DWORD()
                max_b = wintypes.DWORD()
                b_ok = GetVCPFeatureAndVCPFeatureReply(handle, VCP_BRIGHTNESS, ctypes.byref(vcp_type), ctypes.byref(cur_b), ctypes.byref(max_b))
                
                if not b_ok:
                    continue

                seen_physical_keys.add(key)
                seen_device_paths.add(dev_name.upper())
                desc = arr[i].szPhysicalMonitorDescription or "External Monitor"
                
                # Query VCP Contrast (0x12)
                cur_c = wintypes.DWORD()
                max_c = wintypes.DWORD()
                c_ok = GetVCPFeatureAndVCPFeatureReply(handle, VCP_CONTRAST, ctypes.byref(vcp_type), ctypes.byref(cur_c), ctypes.byref(max_c))

                # Query VCP Power Mode (0xD6)
                cur_p = wintypes.DWORD()
                max_p = wintypes.DWORD()
                p_ok = GetVCPFeatureAndVCPFeatureReply(handle, VCP_POWER_MODE, ctypes.byref(vcp_type), ctypes.byref(cur_p), ctypes.byref(max_p))
                is_pwr_on = (cur_p.value == 0x01) if p_ok else True

                # Match real model name from WMI monitors list
                friendly_name = ""
                for inst, model_name in wmi_monitors:
                    if model_name and model_name != "External Monitor":
                        if not any(int_inst in inst for int_inst in internal_instances):
                            existing_names = [m.name for m in found]
                            if model_name not in existing_names:
                                friendly_name = model_name
                                break

                if not friendly_name:
                    friendly_name = desc if desc != "Generic PnP Monitor" else "External Display"

                idx = len(found)
                clean_dev = dev_name.replace("\\", "").replace(".", "")
                mon_id = f"ddc_{clean_dev}_{i}"
                
                found.append(ExternalMonitorInfo(
                    id=mon_id,
                    name=friendly_name,
                    index=idx,
                    device_path=dev_name,
                    physical_index=i,
                    control_type="ddc",
                    current_brightness=int(cur_b.value),
                    max_brightness=int(max_b.value) if max_b.value > 0 else 100,
                    current_contrast=int(cur_c.value) if c_ok else 50,
                    max_contrast=int(max_c.value) if (c_ok and max_c.value > 0) else 100,
                    has_contrast=bool(c_ok),
                    is_power_on=is_pwr_on,
                    supports_audio=True
                ))
        finally:
            DestroyPhysicalMonitors(count.value, arr)
        return True

    user32.EnumDisplayMonitors(0, 0, cb, 0)

    # --- Phase 2: EnumDisplayDevicesW Fallback for Non-DDC Connected Displays ---
    dd = DISPLAY_DEVICE()
    dd.cb = ctypes.sizeof(dd)
    i = 0
    while user32.EnumDisplayDevicesW(None, i, ctypes.byref(dd), 0):
        if (dd.StateFlags & 0x1) and not (dd.StateFlags & 0x8):
            dev_name = dd.DeviceName

            if dev_name.upper() not in seen_device_paths:
                is_laptop_path = False
                if dev_name.upper() == r"\\.\DISPLAY1":
                    if get_laptop_brightness() is not None:
                        is_laptop_path = True

                if not is_laptop_path:
                    seen_device_paths.add(dev_name.upper())

                    friendly_name = ""
                    for inst, model_name in wmi_monitors:
                        if model_name and model_name != "External Monitor":
                            if not any(int_inst in inst for int_inst in internal_instances):
                                existing_names = [m.name for m in found]
                                if model_name not in existing_names:
                                    friendly_name = model_name
                                    break

                    if not friendly_name:
                        clean_num = dev_name.replace("\\", "").replace(".", "")
                        friendly_name = f"Display Screen ({clean_num})"

                    idx = len(found)
                    clean_dev = dev_name.replace("\\", "").replace(".", "")
                    mon_id = f"sw_{clean_dev}"

                    found.append(ExternalMonitorInfo(
                        id=mon_id,
                        name=friendly_name,
                        index=idx,
                        device_path=dev_name,
                        physical_index=0,
                        control_type="gamma",
                        current_brightness=80,
                        max_brightness=100,
                        current_contrast=50,
                        max_contrast=100,
                        has_contrast=False,
                        is_power_on=True,
                        supports_audio=True
                    ))
        i += 1

    # Deduplicate display names by appending Screen # suffix if needed
    name_counts = {}
    for mon in found:
        name_counts[mon.name] = name_counts.get(mon.name, 0) + 1

    if any(c > 1 for c in name_counts.values()):
        name_indices = {}
        for mon in found:
            if name_counts[mon.name] > 1:
                name_indices[mon.name] = name_indices.get(mon.name, 0) + 1
                mon.name = f"{mon.name} (Screen {name_indices[mon.name]})"

    return found

def set_ddc_vcp_feature_by_device_and_index(device_path: str, physical_index: int, vcp_code: int, value: int) -> bool:
    """Directly updates physical monitor hardware using device path and physical index targeting."""
    success = False

    @MONITORENUMPROC
    def cb(hmon, hdc, rect, data):
        nonlocal success
        info = MONITORINFOEX()
        info.cbSize = ctypes.sizeof(MONITORINFOEX)
        user32.GetMonitorInfoW(hmon, ctypes.byref(info))
        
        if info.szDevice.upper() == device_path.upper():
            count = wintypes.DWORD()
            if GetNumberOfPhysicalMonitorsFromHMONITOR(hmon, ctypes.byref(count)) and count.value > physical_index:
                arr = (PHYSICAL_MONITOR * count.value)()
                if GetPhysicalMonitorsFromHMONITOR(hmon, count.value, arr):
                    handle = arr[physical_index].hPhysicalMonitor
                    if SetVCPFeature(handle, vcp_code, int(value)):
                        success = True
                    DestroyPhysicalMonitors(count.value, arr)
            return False # Stop enum on match
        return True

    user32.EnumDisplayMonitors(0, 0, cb, 0)
    return success

def set_monitor_power_state(device_path: str, physical_index: int, control_type: str, power_on: bool, current_brightness: int = 50) -> bool:
    """Sets monitor power state directly (VCP 0xD6 for DDC, Gamma Ramp for software displays, Win32 for system)."""
    if control_type == "ddc":
        pwr_val = 0x01 if power_on else 0x04 # 0x01 = ON, 0x04 = Standby/OFF
        return set_ddc_vcp_feature_by_device_and_index(device_path, physical_index, VCP_POWER_MODE, pwr_val)
    elif control_type == "gamma":
        return set_gamma_ramp_brightness(device_path, current_brightness if power_on else 0, power_on=power_on)
    elif control_type == "laptop":
        pwr_code = -1 if power_on else 2
        try:
            user32.PostMessageW(HWND_BROADCAST, WM_SYSCOMMAND, SC_MONITORPOWER, pwr_code)
            return True
        except Exception:
            return False
    return False

# ==============================================================================
# 1.5 WIN32 MULTI-DISPLAY & BLUETOOTH AUDIO ROUTER ENGINE
# ==============================================================================
class WAVEOUTCAPSW(ctypes.Structure):
    _fields_ = [
        ('wMid', wintypes.WORD),
        ('wPid', wintypes.WORD),
        ('vDriverVersion', wintypes.DWORD),
        ('szPname', wintypes.WCHAR * 32),
        ('dwFormats', wintypes.DWORD),
        ('wChannels', wintypes.WORD),
        ('wBitsPerSample', wintypes.WORD),
        ('dwSupport', wintypes.DWORD)
    ]

@dataclass
class AudioDeviceInfo:
    device_id: int
    name: str
    channels: int
    is_bluetooth: bool = False
    is_display_audio: bool = False
    is_enabled: bool = True
    volume: int = 100

def enumerate_win32_audio_devices() -> List[AudioDeviceInfo]:
    """Enumerate all active audio playback devices (Speakers, HDMI/DP Monitors, Bluetooth Speakers)."""
    devices = []
    try:
        num_devs = winmm.waveOutGetNumDevs()
        caps = WAVEOUTCAPSW()
        for i in range(num_devs):
            res = winmm.waveOutGetDevCapsW(i, ctypes.byref(caps), ctypes.sizeof(caps))
            if res == 0:
                name_str = str(caps.szPname).strip()
                if name_str:
                    is_bt = any(k in name_str.lower() for k in ['bluetooth', 'bt', 'hands-free', 'wireless', 'airpods', 'buds', 'jbl', 'sony'])
                    is_disp = any(k in name_str.lower() for k in ['nvidia', 'intel', 'amd', 'hdmi', 'displayport', '16t20', 'asus', 'dell', 'lg', 'samsung'])
                    devices.append(AudioDeviceInfo(
                        device_id=i,
                        name=name_str,
                        channels=int(caps.wChannels),
                        is_bluetooth=is_bt,
                        is_display_audio=is_disp,
                        is_enabled=True,
                        volume=100
                    ))
    except Exception as e:
        print("WaveOut audio enumeration error:", e)
    return devices

def set_win32_audio_device_volume(device_id: int, volume_percent: int) -> bool:
    """Sets volume for specific Win32 waveOut audio device (0 to 100%)."""
    try:
        vol = max(0, min(100, int(volume_percent)))
        wave_vol = int((vol / 100.0) * 0xFFFF)
        packed_vol = (wave_vol & 0xFFFF) | ((wave_vol & 0xFFFF) << 16)
        res = winmm.waveOutSetVolume(ctypes.c_uint(device_id), ctypes.c_ulong(packed_vol))
        return (res == 0)
    except Exception as e:
        print("Set waveOut volume error:", e)
        return False

# ==============================================================================
# 1.6 WASAPI REAL-TIME MULTI-DEVICE AUDIO MIRRORING ENGINE
# ==============================================================================
class WasapiAudioMirrorEngine(QThread):
    """Real-time background thread capturing default system audio loopback and mirroring PCM buffers to all selected WASAPI render streams in parallel."""
    def __init__(self, parent=None):
        super().__init__(parent)
        self._running = False
        self._lock = threading.Lock()
        self.enabled_device_ids: Set[int] = set()
        self.device_volumes: Dict[int, float] = {}
        self.active_streams: Dict[int, object] = {}

    def set_device_enabled(self, dev_id: int, enabled: bool):
        with self._lock:
            if enabled:
                self.enabled_device_ids.add(dev_id)
            else:
                self.enabled_device_ids.discard(dev_id)

    def set_device_volume(self, dev_id: int, vol_percent: int):
        with self._lock:
            vol_float = max(0.0, min(1.0, vol_percent / 100.0))
            self.device_volumes[dev_id] = vol_float

    def run(self):
        try:
            import sounddevice as sd
            import numpy as np

            devs = sd.query_devices()
            wasapi_api_idx = None
            for idx, api in enumerate(sd.query_hostapis()):
                if 'WASAPI' in api['name']:
                    wasapi_api_idx = idx
                    break

            default_loopback_idx = None
            for idx, d in enumerate(devs):
                if d['hostapi'] == wasapi_api_idx and d['max_input_channels'] > 0 and 'loopback' in d['name'].lower():
                    default_loopback_idx = idx
                    break

            def audio_loopback_callback(indata, frames, time_info, status):
                if not self._running:
                    return

                with self._lock:
                    target_ids = list(self.enabled_device_ids)

                for dev_id in target_ids:
                    try:
                        if dev_id not in self.active_streams:
                            out_stream = sd.OutputStream(
                                device=dev_id,
                                samplerate=48000,
                                channels=2,
                                dtype='float32'
                            )
                            out_stream.start()
                            self.active_streams[dev_id] = out_stream

                        stream = self.active_streams[dev_id]
                        vol = self.device_volumes.get(dev_id, 1.0)
                        scaled_pcm = indata * vol
                        stream.write(scaled_pcm.astype(np.float32))
                    except Exception as e:
                        print(f"Audio mirror error for dev {dev_id}: {e}")

            self._running = True
            if default_loopback_idx is not None:
                with sd.InputStream(device=default_loopback_idx, samplerate=48000, channels=2, callback=audio_loopback_callback):
                    while self._running:
                        time.sleep(0.05)
            else:
                print("No default WASAPI loopback device found.")
        except Exception as e:
            print("WASAPI audio mirror engine run error:", e)
        finally:
            for s in self.active_streams.values():
                try:
                    s.stop()
                    s.close()
                except Exception:
                    pass
            self.active_streams.clear()

    def stop(self):
        self._running = False
        self.wait(1000)

# ==============================================================================
# 2. WMI LAPTOP DISPLAY ENGINE (INTERNAL SCREEN)
# ==============================================================================
def get_laptop_brightness() -> Optional[int]:
    try:
        pythoncom.CoInitialize()
        wmi = win32com.client.GetObject('winmgmts:\\\\.\\root\\wmi')
        items = wmi.ExecQuery("SELECT CurrentBrightness FROM WmiMonitorBrightness WHERE Active = True")
        for item in items:
            return int(item.CurrentBrightness)
    except Exception:
        pass
    finally:
        try: pythoncom.CoUninitialize()
        except Exception: pass
    return None

def set_laptop_brightness(level: int) -> bool:
    level = max(0, min(100, int(level)))
    try:
        pythoncom.CoInitialize()
        wmi = win32com.client.GetObject('winmgmts:\\\\.\\root\\wmi')
        methods = wmi.ExecQuery("SELECT * FROM WmiMonitorBrightnessMethods WHERE Active = True")
        for m in methods:
            in_params = m.Methods_('WmiSetBrightness').inParameters.SpawnInstance_()
            in_params.Timeout = 0
            in_params.Brightness = level
            m.ExecMethod_('WmiSetBrightness', in_params)
            return True
    except Exception as e:
        print("Set laptop brightness error:", e)
    finally:
        try: pythoncom.CoUninitialize()
        except Exception: pass
    return False

# ==============================================================================
# 3. NON-BLOCKING HARDWARE QUEUE WORKER WITH TRUE TRAILING-EDGE DEBOUNCE
# ==============================================================================
class HardwareQueueWorker(QThread):
    """Background worker thread executing DDC/CI, WMI, Power, and Gamma hardware writes with true trailing-edge debounce."""
    def __init__(self, debounce_ms: float = 120.0, parent=None):
        super().__init__(parent)
        self.debounce_sec = debounce_ms / 1000.0
        self._lock = threading.Lock()
        self._cond = threading.Condition(self._lock)
        self._running = True

        self._pending: Dict[Tuple[str, int], dict] = {}
        self._active_laptop_write: Optional[int] = None
        self._expected_laptop_wmi_value: Optional[int] = None

    def enqueue(self, mon_id: str, device_path: str, vcp_code: int, value: int, physical_index: int = 0, control_type: str = "ddc", is_power_cmd: bool = False, power_on: bool = True):
        now = time.time()
        with self._lock:
            self._pending[(mon_id, vcp_code)] = {
                'device_path': device_path,
                'value': value,
                'physical_index': physical_index,
                'control_type': control_type,
                'is_power_cmd': is_power_cmd,
                'power_on': power_on,
                'timestamp': now
            }
            if mon_id == "laptop_internal" and vcp_code == VCP_BRIGHTNESS:
                self._expected_laptop_wmi_value = value
            print(f"[QUEUED] monitor_id={mon_id}, value={value}, type={control_type}, power={power_on}", flush=True)
            self._cond.notify_all()

    def clear_pending_laptop_write(self):
        with self._lock:
            key = ("laptop_internal", VCP_BRIGHTNESS)
            if key in self._pending:
                del self._pending[key]
                print(f"[WORKER] Cleared pending app laptop write due to Windows override", flush=True)

    def get_laptop_write_state(self) -> dict:
        with self._lock:
            key = ("laptop_internal", VCP_BRIGHTNESS)
            pending_val = self._pending[key]['value'] if key in self._pending else None
            return {
                'has_pending': key in self._pending,
                'pending_value': pending_val,
                'active_value': self._active_laptop_write,
                'is_writing': self._active_laptop_write is not None,
                'expected_value': self._expected_laptop_wmi_value
            }

    def run(self):
        pythoncom.CoInitialize()
        try:
            while self._running:
                target_key = None
                target_item = None

                with self._lock:
                    while self._running:
                        if not self._pending:
                            self._cond.wait(timeout=0.1)
                            continue

                        now = time.time()
                        ready_key = None
                        min_wait = 0.1

                        for key, item in self._pending.items():
                            elapsed = now - item['timestamp']
                            if elapsed >= self.debounce_sec:
                                ready_key = key
                                target_item = item
                                break
                            else:
                                remaining = self.debounce_sec - elapsed
                                if remaining < min_wait:
                                    min_wait = remaining

                        if ready_key is not None:
                            target_key = ready_key
                            del self._pending[ready_key]
                            break
                        else:
                            self._cond.wait(timeout=max(0.01, min_wait))

                    if not self._running:
                        break

                if target_key and target_item:
                    (mon_id, vcp_code) = target_key
                    dev_path = target_item['device_path']
                    val = target_item['value']
                    phys_idx = target_item.get('physical_index', 0)
                    ctrl_type = target_item.get('control_type', 'ddc')
                    is_pwr = target_item.get('is_power_cmd', False)
                    pwr_on = target_item.get('power_on', True)

                    print(f"[EXECUTING] monitor_id={mon_id}, type={ctrl_type}, value={val}, is_pwr={is_pwr}", flush=True)
                    success = False
                    try:
                        if is_pwr:
                            success = set_monitor_power_state(dev_path, phys_idx, ctrl_type, pwr_on, current_brightness=val)
                        elif mon_id == "laptop_internal":
                            with self._lock:
                                self._active_laptop_write = val
                            success = set_laptop_brightness(val)
                        elif ctrl_type == "gamma":
                            success = set_gamma_ramp_brightness(dev_path, val, power_on=pwr_on)
                        else:
                            success = set_ddc_vcp_feature_by_device_and_index(dev_path, phys_idx, vcp_code, val)
                    except Exception as e:
                        print(f"Hardware write error for {mon_id}: {e}", flush=True)
                        success = False
                    finally:
                        if mon_id == "laptop_internal":
                            with self._lock:
                                self._active_laptop_write = None

                    print(f"[RESULT] monitor_id={mon_id}, value={val}, success={success}", flush=True)
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def stop(self):
        with self._lock:
            self._running = False
            self._cond.notify_all()
        self.wait()

# ==============================================================================
# 4. CONFIG PERSISTENCE & AUTO-START REGISTRY / STARTUP ENGINE
# ==============================================================================
def get_resource_dir() -> str:
    if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))

def get_config_dir() -> str:
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(get_config_dir(), "config.json")
REG_KEY_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"
REG_APP_NAME = "BrightnessController"

def get_executable_path() -> str:
    if getattr(sys, 'frozen', False) or hasattr(sys, '_MEIPASS'):
        return os.path.abspath(sys.executable)
    
    script_dir = os.path.dirname(os.path.abspath(__file__))
    exe_in_script_dir = os.path.join(script_dir, "BrightnessController.exe")
    if os.path.exists(exe_in_script_dir):
        return exe_in_script_dir
    
    cwd_exe = os.path.join(os.getcwd(), "BrightnessController.exe")
    if os.path.exists(cwd_exe):
        return cwd_exe

    pyw = sys.executable.replace("python.exe", "pythonw.exe")
    return f'"{pyw}" "{os.path.abspath(__file__)}"'

def get_startup_shortcut_path() -> str:
    startup_dir = os.path.join(os.environ.get("APPDATA", ""), r"Microsoft\Windows\Start Menu\Programs\Startup")
    return os.path.join(startup_dir, "Brightness Controller.lnk")

def register_windows_start_menu_shortcut():
    try:
        pythoncom.CoInitialize()
        shell = win32com.client.Dispatch("WScript.Shell")
        start_menu = os.path.join(os.environ.get("APPDATA", ""), r"Microsoft\Windows\Start Menu\Programs")
        shortcut_path = os.path.join(start_menu, "Brightness Controller.lnk")
        exe_path = get_executable_path()
        icon_ico = os.path.join(get_resource_dir(), "EMBC.ico")
        icon_png = os.path.join(get_resource_dir(), "EMBC.PNG")

        shortcut = shell.CreateShortCut(shortcut_path)
        shortcut.TargetPath = exe_path.strip('"')
        shortcut.WorkingDirectory = os.path.dirname(os.path.abspath(exe_path.strip('"')))
        if os.path.exists(icon_ico):
            shortcut.IconLocation = icon_ico
        elif os.path.exists(icon_png):
            shortcut.IconLocation = icon_png
        shortcut.Description = "Brightness Controller"
        shortcut.Save()
    except Exception as e:
        print("Register Start Menu shortcut error:", e)

def is_autostart_enabled() -> bool:
    reg_exists = False
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, REG_KEY_PATH, 0, winreg.KEY_READ)
        val, _ = winreg.QueryValueEx(key, REG_APP_NAME)
        winreg.CloseKey(key)
        reg_exists = bool(val)
    except Exception:
        reg_exists = False

    shortcut_exists = os.path.exists(get_startup_shortcut_path())
    return reg_exists or shortcut_exists

def set_autostart_enabled(enable: bool) -> bool:
    exe_target = get_executable_path()
    startup_shortcut = get_startup_shortcut_path()
    icon_ico = os.path.join(get_resource_dir(), "EMBC.ico")
    icon_png = os.path.join(get_resource_dir(), "EMBC.PNG")

    success = False

    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, REG_KEY_PATH, 0, winreg.KEY_SET_VALUE)
        if enable:
            if exe_target.startswith('"'):
                cmd = f'{exe_target} --autostart'
            else:
                cmd = f'"{exe_target}" --autostart'
            winreg.SetValueEx(key, REG_APP_NAME, 0, winreg.REG_SZ, cmd)
        else:
            try:
                winreg.DeleteValue(key, REG_APP_NAME)
            except Exception:
                pass
        winreg.CloseKey(key)
        success = True
    except Exception as e:
        print("Autostart reg error:", e)

    try:
        pythoncom.CoInitialize()
        shell = win32com.client.Dispatch("WScript.Shell")
        if enable:
            shortcut = shell.CreateShortCut(startup_shortcut)
            shortcut.TargetPath = exe_target.strip('"')
            shortcut.Arguments = "--autostart"
            shortcut.WorkingDirectory = os.path.dirname(os.path.abspath(exe_target.strip('"')))
            if os.path.exists(icon_ico):
                shortcut.IconLocation = icon_ico
            elif os.path.exists(icon_png):
                shortcut.IconLocation = icon_png
            shortcut.Description = "Brightness Controller Auto-Start"
            shortcut.Save()
        else:
            if os.path.exists(startup_shortcut):
                try:
                    os.remove(startup_shortcut)
                except Exception:
                    pass
        success = True
    except Exception as e:
        print("Autostart shortcut error:", e)

    return success

def load_config() -> dict:
    cfg = {
        "taskbar_icon_enabled": True,
        "synced_monitors": [],
        "autostart": is_autostart_enabled(),
        "saved_brightness": {},
        "saved_contrast": {},
        "saved_power": {},
        "saved_audio_vol": {},
        "saved_audio_enable": {}
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if isinstance(loaded, dict):
                    cfg.update(loaded)
        except Exception:
            pass

    if "saved_brightness" not in cfg or not isinstance(cfg["saved_brightness"], dict):
        cfg["saved_brightness"] = {}
    if "saved_contrast" not in cfg or not isinstance(cfg["saved_contrast"], dict):
        cfg["saved_contrast"] = {}
    if "saved_power" not in cfg or not isinstance(cfg["saved_power"], dict):
        cfg["saved_power"] = {}
    if "saved_audio_vol" not in cfg or not isinstance(cfg["saved_audio_vol"], dict):
        cfg["saved_audio_vol"] = {}
    if "saved_audio_enable" not in cfg or not isinstance(cfg["saved_audio_enable"], dict):
        cfg["saved_audio_enable"] = {}
    return cfg

def save_config(cfg: dict):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
    except Exception as e:
        print("Save config error:", e)

# ==============================================================================
# 5. ICON FACTORY (EMBC.ICO & EMBC.PNG LOADER)
# ==============================================================================
ICON_PATH_ICO = os.path.join(get_resource_dir(), "EMBC.ico")
ICON_PATH_PNG_UPPER = os.path.join(get_resource_dir(), "EMBC.PNG")
ICON_PATH_PNG_LOWER = os.path.join(get_resource_dir(), "embc.png")

def get_app_icon() -> QIcon:
    for path in [ICON_PATH_ICO, ICON_PATH_PNG_UPPER, ICON_PATH_PNG_LOWER]:
        if os.path.exists(path):
            pix = QPixmap(path)
            if not pix.isNull():
                return QIcon(pix)
    
    pix = QPixmap(64, 64)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor("#a855f7"))
    p.drawEllipse(4, 4, 56, 56)
    p.setBrush(QColor("#ffffff"))
    p.drawEllipse(18, 18, 28, 28)
    p.setBrush(QColor("#f59e0b"))
    p.drawEllipse(24, 24, 16, 16)
    p.end()
    return QIcon(pix)

# ==============================================================================
# 5.5 DEVELOPER SOCIAL CONTACT DIALOGUE BOX (DOSTIFIED)
# ==============================================================================
class SocialChannelRowWidget(QFrame):
    def __init__(self, name: str, url: str, icon_path: str, brand_color: str, parent=None):
        super().__init__(parent)
        self.url = url
        self.brand_color = brand_color
        self.setCursor(Qt.PointingHandCursor)
        self.setObjectName("SocialRow")
        
        self.setStyleSheet(f"""
            QFrame#SocialRow {{
                background-color: #27272a;
                border: 1px solid #3f3f46;
                border-radius: 12px;
            }}
            QFrame#SocialRow:hover {{
                background-color: #3f3f46;
                border-color: {brand_color};
            }}
            QLabel {{
                background: transparent;
                border: none;
            }}
        """)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(14, 10, 14, 10)
        layout.setSpacing(12)

        lbl_ico = QLabel()
        if os.path.exists(icon_path):
            pix = QPixmap(icon_path).scaled(24, 24, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            lbl_ico.setPixmap(pix)
        else:
            lbl_ico.setText("🌐")
            lbl_ico.setStyleSheet("font-size: 16px; color: #f4f4f5;")
        layout.addWidget(lbl_ico)

        lbl_name = QLabel(name)
        lbl_name.setStyleSheet("font-size: 13px; font-weight: 700; color: #f4f4f5;")
        layout.addWidget(lbl_name)
        layout.addStretch()

        lbl_badge = QLabel("Open ➔")
        lbl_badge.setStyleSheet(f"""
            font-size: 11px;
            font-weight: 800;
            color: {brand_color};
            background-color: rgba(255, 255, 255, 0.06);
            border-radius: 6px;
            padding: 4px 10px;
        """)
        layout.addWidget(lbl_badge)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            webbrowser.open(self.url)

class DeveloperSocialDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent, Qt.WindowCloseButtonHint | Qt.WindowTitleHint)
        self.setWindowTitle("Developer Contact - Dostified")
        self.setWindowIcon(get_app_icon())
        self.setFixedSize(400, 460)
        self.setStyleSheet("""
            QDialog {
                background-color: #121215;
                color: #f4f4f5;
                font-family: 'Segoe UI Variable Text', 'Segoe UI', sans-serif;
            }
        """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 22, 22, 22)
        layout.setSpacing(12)

        hdr_card = QFrame()
        hdr_card.setStyleSheet("""
            QFrame {
                background-color: #18181b;
                border: 1px solid #27272a;
                border-radius: 14px;
            }
        """)
        hdr_layout = QVBoxLayout(hdr_card)
        hdr_layout.setContentsMargins(12, 12, 12, 12)
        hdr_layout.setSpacing(4)
        
        lbl_title = QLabel("🌐 Connect with Dostified Developer")
        lbl_title.setStyleSheet("font-size: 15px; font-weight: 800; color: #f4f4f5; background: transparent;")
        lbl_title.setAlignment(Qt.AlignCenter)
        hdr_layout.addWidget(lbl_title)

        lbl_sub = QLabel("Select an official channel below to reach out directly:")
        lbl_sub.setStyleSheet("font-size: 11px; color: #a1a1aa; background: transparent;")
        lbl_sub.setAlignment(Qt.AlignCenter)
        hdr_layout.addWidget(lbl_sub)

        layout.addWidget(hdr_card)

        socials = [
            ("WhatsApp Channel", "https://whatsapp.com/channel/0029Va8zuwILCoX7PJQRD71K", "whatsapp.png", "#25d366"),
            ("Telegram Channel", "https://t.me/Dostified", "telegram.png", "#0088cc"),
            ("Instagram Profile", "https://ig.me/m/Dostified", "instagram.png", "#e1306c"),
            ("Facebook Page", "https://www.facebook.com/Dostified", "facebook.png", "#1877f2"),
            ("YouTube Channel", "https://youtube.com/@Dostified", "youtube.png", "#ff0000")
        ]

        app_dir = get_resource_dir()

        for name, url, icon_filename, brand_color in socials:
            icon_p = os.path.join(app_dir, icon_filename)
            row_widget = SocialChannelRowWidget(name, url, icon_p, brand_color)
            layout.addWidget(row_widget)

        layout.addStretch()

        btn_close = QPushButton("✕ Close")
        btn_close.setCursor(Qt.PointingHandCursor)
        btn_close.setStyleSheet("""
            QPushButton {
                background-color: #27272a;
                color: #e4e4e7;
                font-weight: bold;
                border: 1px solid #3f3f46;
                border-radius: 8px;
                padding: 8px 16px;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #3f3f46;
                color: #ffffff;
            }
        """)
        btn_close.clicked.connect(self.accept)
        layout.addWidget(btn_close)

# ==============================================================================
# 5.6 SINGLE UNIFIED DEVELOPER FOOTER BAR
# ==============================================================================
class UnifiedFooterBar(QFrame):
    def __init__(self, callback, parent=None):
        super().__init__(parent)
        self.callback = callback
        self.setCursor(Qt.PointingHandCursor)
        self.setObjectName("UnifiedFooter")
        
        self.setStyleSheet("""
            QFrame#UnifiedFooter {
                background-color: #18181b;
                border: 1px solid #27272a;
                border-radius: 10px;
            }
            QFrame#UnifiedFooter:hover {
                background-color: #27272a;
                border-color: #a855f7;
            }
            QLabel {
                background: transparent;
                border: none;
            }
        """)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(14, 8, 14, 8)
        layout.setSpacing(10)
        layout.setAlignment(Qt.AlignCenter)

        dev_img_p = os.path.join(get_resource_dir(), "Developer.jpg")
        self.lbl_avatar = QLabel()
        if os.path.exists(dev_img_p):
            pix = QPixmap(dev_img_p).scaled(24, 24, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self.lbl_avatar.setPixmap(pix)
        else:
            self.lbl_avatar.setText("👤")
            self.lbl_avatar.setStyleSheet("font-size: 14px; color: #a855f7;")
        layout.addWidget(self.lbl_avatar)

        self.lbl_text = QLabel("Developed by Mukesh Saw")
        self.lbl_text.setStyleSheet("font-size: 12px; font-weight: 700; color: #f4f4f5;")
        layout.addWidget(self.lbl_text)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.callback()

# ==============================================================================
# 6. WIN11 FLUENT STYLE TOGGLE SWITCH WIDGET
# ==============================================================================
class Win11ToggleSwitch(QWidget):
    toggled = Signal(bool)

    def __init__(self, checked=False, parent=None):
        super().__init__(parent)
        self._checked = checked
        self.setFixedSize(38, 20)
        self.setCursor(Qt.PointingHandCursor)

    def isChecked(self) -> bool:
        return self._checked

    def setChecked(self, checked: bool, silent: bool = False):
        if self._checked != checked:
            self._checked = checked
            self.update()
            if not silent:
                self.toggled.emit(self._checked)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.setChecked(not self._checked)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        
        bg_col = QColor("#a855f7") if self._checked else QColor("#3f3f46")
        p.setPen(Qt.NoPen)
        p.setBrush(bg_col)
        p.drawRoundedRect(0, 0, 38, 20, 10, 10)

        p.setBrush(QColor("#ffffff"))
        circle_x = 20 if self._checked else 2
        p.drawEllipse(circle_x, 2, 16, 16)
        p.end()

# ==============================================================================
# 6.5 AUDIO CONTROL CARD WIDGET
# ==============================================================================
class AudioControlCard(QFrame):
    volume_changed = Signal(int, int) # device_id, volume
    enable_toggled = Signal(int, bool) # device_id, is_enabled

    def __init__(self, adev: AudioDeviceInfo, initial_vol: int = 100, is_enabled: bool = True, parent=None):
        super().__init__(parent)
        self.device_id = adev.device_id
        self.title_text = adev.name
        self.is_enabled = is_enabled
        self.setObjectName("AudioCard")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        hdr = QHBoxLayout()
        icon_str = "🎧" if adev.is_bluetooth else ("📺" if adev.is_display_audio else "🔊")
        icon_lbl = QLabel(icon_str)
        icon_lbl.setStyleSheet("font-size: 20px; background: transparent;")
        hdr.addWidget(icon_lbl)

        title_box = QVBoxLayout()
        name_lbl = QLabel(adev.name)
        name_lbl.setStyleSheet("font-size: 13px; font-weight: 700; color: #f4f4f5; background: transparent;")

        if adev.is_bluetooth:
            sub_type = "Bluetooth Wireless Audio Output"
        elif adev.is_display_audio:
            sub_type = "HDMI / DisplayPort Monitor Audio Output"
        else:
            sub_type = "System / PC Speaker Output"

        type_lbl = QLabel(sub_type)
        type_lbl.setStyleSheet("font-size: 10px; color: #38bdf8; background: transparent;")
        title_box.addWidget(name_lbl)
        title_box.addWidget(type_lbl)
        hdr.addLayout(title_box)
        hdr.addStretch()

        self.enable_toggle = Win11ToggleSwitch(checked=is_enabled)
        self.enable_toggle.toggled.connect(lambda chk: self.enable_toggled.emit(self.device_id, chk))
        hdr.addWidget(self.enable_toggle)

        layout.addLayout(hdr)

        # Volume Slider
        v_hdr = QHBoxLayout()
        v_lbl = QLabel("Device Volume")
        v_lbl.setStyleSheet("color: #a1a1aa; font-size: 11px; font-weight: 600; background: transparent;")
        v_hdr.addWidget(v_lbl)
        v_hdr.addStretch()
        self.v_val_lbl = QLabel(f"{initial_vol}%")
        self.v_val_lbl.setStyleSheet("color: #38bdf8; font-weight: 700; font-size: 12px; background: transparent;")
        v_hdr.addWidget(self.v_val_lbl)
        layout.addLayout(v_hdr)

        self.v_slider = QSlider(Qt.Horizontal)
        self.v_slider.setFocusPolicy(Qt.NoFocus)
        self.v_slider.setRange(0, 100)
        self.v_slider.setValue(initial_vol)
        self.v_slider.setStyleSheet("""
            QSlider { outline: none; background: transparent; }
            QSlider::groove:horizontal { height: 6px; background: #27272a; border-radius: 3px; border: none; }
            QSlider::sub-page:horizontal { background: #38bdf8; border-radius: 3px; border: none; }
            QSlider::handle:horizontal { width: 16px; height: 16px; margin: -5px 0; border-radius: 8px; background: #ffffff; border: none; }
            QSlider::handle:horizontal:hover { background: #f4f4f5; }
        """)
        self.v_slider.valueChanged.connect(self._on_vol_changed)
        layout.addWidget(self.v_slider)

        self.setStyleSheet("""
            QFrame#AudioCard {
                background-color: #18181b;
                border: 1px solid #27272a;
                border-radius: 12px;
            }
        """)

    def _on_vol_changed(self, val: int):
        self.v_val_lbl.setText(f"{val}%")
        self.volume_changed.emit(self.device_id, val)

# ==============================================================================
# 7. UI DISPLAY CONTROL CARD WIDGET
# ==============================================================================
class DisplayControlCard(QFrame):
    brightness_changed = Signal(str, int) # mon_id, level
    contrast_changed = Signal(str, int)
    sync_toggled = Signal(str, bool)
    power_toggled = Signal(str, bool) # mon_id, is_on
    audio_toggled = Signal(str, bool) # mon_id, is_audio_on

    def __init__(self, mon_id: str, title: str, is_internal: bool = False, control_type: str = "ddc", is_power_on: bool = True, is_synced: bool = False, supports_audio: bool = False, is_audio_on: bool = True, parent=None):
        super().__init__(parent)
        self.mon_id = mon_id
        self.title_text = title
        self.is_internal = is_internal
        self.control_type = control_type
        self.is_power_on = is_power_on
        self.supports_audio = supports_audio
        self.setObjectName("DisplayCard")
        
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        # Header Row
        hdr = QHBoxLayout()
        icon_lbl = QLabel("💻" if is_internal else ("📺" if control_type == "gamma" else "🖥️"))
        icon_lbl.setStyleSheet("font-size: 20px; background: transparent;")
        hdr.addWidget(icon_lbl)

        title_box = QVBoxLayout()
        self.name_lbl = QLabel(title)
        self.name_lbl.setStyleSheet("font-size: 14px; font-weight: 700; color: #f4f4f5; background: transparent;")

        if is_internal:
            sub_type = "Internal Panel (WMI)"
        elif control_type == "gamma":
            sub_type = "Software Extended Display (Gamma Ramp)"
        else:
            sub_type = "External Hardware Monitor (DDC/CI)"

        type_lbl = QLabel(sub_type)
        type_lbl.setStyleSheet("font-size: 10px; color: #a1a1aa; background: transparent;")
        title_box.addWidget(self.name_lbl)
        title_box.addWidget(type_lbl)
        hdr.addLayout(title_box)
        hdr.addStretch()

        # Display Audio Toggle (if monitor supports audio!)
        if supports_audio:
            aud_box = QHBoxLayout()
            aud_lbl = QLabel("🔊 Audio")
            aud_lbl.setStyleSheet("color: #38bdf8; font-weight: 600; font-size: 11px; background: transparent;")
            self.aud_toggle = Win11ToggleSwitch(checked=is_audio_on)
            self.aud_toggle.toggled.connect(lambda chk: self.audio_toggled.emit(self.mon_id, chk))
            aud_box.addWidget(aud_lbl)
            aud_box.addWidget(self.aud_toggle)
            hdr.addLayout(aud_box)

        # Display Power Toggle Switch ON / OFF
        pwr_box = QHBoxLayout()
        self.pwr_lbl = QLabel("Power: ON" if is_power_on else "Power: OFF")
        self.pwr_lbl.setStyleSheet(f"color: {'#22c55e' if is_power_on else '#ef4444'}; font-weight: 700; font-size: 11px; background: transparent;")
        self.pwr_toggle = Win11ToggleSwitch(checked=is_power_on)
        self.pwr_toggle.toggled.connect(self._on_pwr_toggled)
        pwr_box.addWidget(self.pwr_lbl)
        pwr_box.addWidget(self.pwr_toggle)
        hdr.addLayout(pwr_box)

        if not is_internal:
            sync_box = QHBoxLayout()
            sync_lbl = QLabel("Sync")
            sync_lbl.setStyleSheet("color: #c084fc; font-weight: 600; font-size: 11px; background: transparent;")
            self.sync_toggle = Win11ToggleSwitch(checked=is_synced)
            self.sync_toggle.toggled.connect(lambda chk: self.sync_toggled.emit(self.mon_id, chk))
            sync_box.addWidget(sync_lbl)
            sync_box.addWidget(self.sync_toggle)
            hdr.addLayout(sync_box)

        layout.addLayout(hdr)

        # Brightness Slider Row
        b_hdr = QHBoxLayout()
        b_lbl = QLabel("Brightness")
        b_lbl.setStyleSheet("color: #a1a1aa; font-size: 11px; font-weight: 600; background: transparent;")
        b_hdr.addWidget(b_lbl)
        b_hdr.addStretch()
        self.b_val_lbl = QLabel("50%")
        self.b_val_lbl.setStyleSheet("color: #c084fc; font-weight: 700; font-size: 12px; background: transparent;")
        b_hdr.addWidget(self.b_val_lbl)
        layout.addLayout(b_hdr)

        self.b_slider = QSlider(Qt.Horizontal)
        self.b_slider.setFocusPolicy(Qt.NoFocus)
        self.b_slider.setRange(0, 100)
        self.b_slider.setValue(50)
        self.b_slider.setStyleSheet("""
            QSlider { outline: none; background: transparent; }
            QSlider::groove:horizontal { height: 6px; background: #27272a; border-radius: 3px; border: none; }
            QSlider::sub-page:horizontal { background: #a855f7; border-radius: 3px; border: none; }
            QSlider::handle:horizontal { width: 16px; height: 16px; margin: -5px 0; border-radius: 8px; background: #ffffff; border: none; }
            QSlider::handle:horizontal:hover { background: #f4f4f5; }
        """)
        self.b_slider.valueChanged.connect(self._on_b_changed)
        layout.addWidget(self.b_slider)

        # Contrast Slider Row (External DDC Monitors Only)
        if not is_internal and control_type == "ddc":
            c_hdr = QHBoxLayout()
            c_lbl = QLabel("Contrast")
            c_lbl.setStyleSheet("color: #a1a1aa; font-size: 11px; font-weight: 600; background: transparent;")
            c_hdr.addWidget(c_lbl)
            c_hdr.addStretch()
            self.c_val_lbl = QLabel("50%")
            self.c_val_lbl.setStyleSheet("color: #38bdf8; font-weight: 700; font-size: 12px; background: transparent;")
            c_hdr.addWidget(self.c_val_lbl)
            layout.addLayout(c_hdr)

            self.c_slider = QSlider(Qt.Horizontal)
            self.c_slider.setFocusPolicy(Qt.NoFocus)
            self.c_slider.setRange(0, 100)
            self.c_slider.setValue(50)
            self.c_slider.setStyleSheet("""
                QSlider { outline: none; background: transparent; }
                QSlider::groove:horizontal { height: 6px; background: #27272a; border-radius: 3px; border: none; }
                QSlider::sub-page:horizontal { background: #38bdf8; border-radius: 3px; border: none; }
                QSlider::handle:horizontal { width: 16px; height: 16px; margin: -5px 0; border-radius: 8px; background: #ffffff; border: none; }
                QSlider::handle:horizontal:hover { background: #f4f4f5; }
            """)
            self.c_slider.valueChanged.connect(self._on_c_changed)
            layout.addWidget(self.c_slider)

        self.setStyleSheet("""
            QFrame#DisplayCard {
                background-color: #18181b;
                border: 1px solid #27272a;
                border-radius: 12px;
            }
        """)

        self._update_power_ui_state(is_power_on)

    def _on_pwr_toggled(self, is_on: bool):
        self.is_power_on = is_on
        self._update_power_ui_state(is_on)
        self.power_toggled.emit(self.mon_id, is_on)

    def _update_power_ui_state(self, is_on: bool):
        self.pwr_lbl.setText("Power: ON" if is_on else "Power: OFF")
        self.pwr_lbl.setStyleSheet(f"color: {'#22c55e' if is_on else '#ef4444'}; font-weight: 700; font-size: 11px; background: transparent;")
        self.b_slider.setEnabled(is_on)
        if hasattr(self, 'c_slider'):
            self.c_slider.setEnabled(is_on)

    def set_power_silent(self, is_on: bool):
        self.pwr_toggle.setChecked(is_on, silent=True)
        self._update_power_ui_state(is_on)

    def _on_b_changed(self, val: int):
        self.b_val_lbl.setText(f"{val}%")
        self.brightness_changed.emit(self.mon_id, val)

    def _on_c_changed(self, val: int):
        if hasattr(self, 'c_val_lbl'):
            self.c_val_lbl.setText(f"{val}%")
            self.contrast_changed.emit(self.mon_id, val)

    def set_brightness_silent(self, val: int):
        self.b_slider.blockSignals(True)
        self.b_slider.setValue(val)
        self.b_slider.blockSignals(False)
        self.b_val_lbl.setText(f"{val}%")

    def set_contrast_silent(self, val: int):
        if hasattr(self, 'c_slider'):
            self.c_slider.blockSignals(True)
            self.c_slider.setValue(val)
            self.c_slider.blockSignals(False)
            self.c_val_lbl.setText(f"{val}%")

# ==============================================================================
# 8. WINDOWS 11 ACTION CENTER FLOATING OVERLAY FLYOUT
# ==============================================================================
class ActionCenterFlyout(QWidget):
    def __init__(self, main_win):
        super().__init__(None, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint)
        self.main_win = main_win
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setFixedWidth(420)
        self.setWindowIcon(get_app_icon())
        self.flyout_sliders: Dict[str, Tuple[QSlider, QLabel]] = {}
        self.flyout_pwr_toggles: Dict[str, Win11ToggleSwitch] = {}

        outer = QVBoxLayout(self)
        outer.setContentsMargins(8, 8, 8, 8)

        self.card = QFrame()
        self.card.setObjectName("FlyoutCard")
        outer.addWidget(self.card)

        layout = QVBoxLayout(self.card)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        hdr = QHBoxLayout()
        lbl_title = QLabel("Brightness & Audio Controller")
        lbl_title.setStyleSheet("font-size: 14px; font-weight: bold; color: #f4f4f5; background: transparent;")
        hdr.addWidget(lbl_title)
        hdr.addStretch()

        btn_app = QPushButton("⚙️ Open App")
        btn_app.setCursor(Qt.PointingHandCursor)
        btn_app.setStyleSheet("""
            QPushButton { background: #27272a; color: #e4e4e7; border-radius: 6px; padding: 4px 8px; font-size: 11px; }
            QPushButton:hover { background: #3f3f46; }
        """)
        btn_app.clicked.connect(self._open_main_app)
        hdr.addWidget(btn_app)
        layout.addLayout(hdr)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setStyleSheet("QScrollArea { border: none; background: transparent; }")

        self.scroll_widget = QWidget()
        self.sliders_layout = QVBoxLayout(self.scroll_widget)
        self.sliders_layout.setContentsMargins(0, 0, 0, 0)
        self.sliders_layout.setSpacing(10)
        self.scroll_area.setWidget(self.scroll_widget)

        layout.addWidget(self.scroll_area)

        self.card.setStyleSheet("""
            QFrame#FlyoutCard {
                background-color: #18181b;
                border: 1px solid #3f3f46;
                border-radius: 16px;
            }
        """)

    def _open_main_app(self):
        self.hide()
        self.main_win.show()
        self.main_win.raise_()
        self.main_win.activateWindow()

    def set_brightness_silent(self, mon_id: str, val: int):
        if mon_id in self.flyout_sliders:
            slider, val_lbl = self.flyout_sliders[mon_id]
            slider.blockSignals(True)
            slider.setValue(val)
            slider.blockSignals(False)
            val_lbl.setText(f"{val}%")

    def set_power_silent(self, mon_id: str, is_on: bool):
        if mon_id in self.flyout_pwr_toggles:
            self.flyout_pwr_toggles[mon_id].setChecked(is_on, silent=True)
            if mon_id in self.flyout_sliders:
                slider, _ = self.flyout_sliders[mon_id]
                slider.setEnabled(is_on)

    def _clear_layout(self, layout):
        if layout is not None:
            while layout.count():
                item = layout.takeAt(0)
                if item.widget():
                    item.widget().deleteLater()
                elif item.layout():
                    self._clear_layout(item.layout())

    def rebuild_flyout_sliders(self):
        self._clear_layout(self.sliders_layout)
        self.flyout_sliders.clear()
        self.flyout_pwr_toggles.clear()

        # Section 1: Displays Brightness
        lbl_disp_sec = QLabel("🖥️ Display Brightness Controls")
        lbl_disp_sec.setStyleSheet("font-size: 11px; font-weight: bold; color: #a855f7; background: transparent;")
        self.sliders_layout.addWidget(lbl_disp_sec)

        laptop_b = self.main_win.display_brightness_state.get("laptop_internal", get_laptop_brightness())
        if laptop_b is not None:
            laptop_pwr = self.main_win.display_power_state.get("laptop_internal", True)
            l_container = QWidget()
            l_box = QVBoxLayout(l_container)
            l_box.setContentsMargins(0, 0, 0, 0)
            l_box.setSpacing(6)

            l_hdr = QHBoxLayout()
            l_name = QLabel("💻 Laptop Display")
            l_name.setStyleSheet("font-size: 12px; font-weight: bold; color: #e4e4e7; background: transparent;")
            l_hdr.addWidget(l_name)
            l_hdr.addStretch()

            l_val = QLabel(f"{laptop_b}%")
            l_val.setStyleSheet("font-size: 12px; font-weight: bold; color: #a855f7; background: transparent;")
            l_hdr.addWidget(l_val)

            l_pwr = Win11ToggleSwitch(checked=laptop_pwr)
            l_pwr.toggled.connect(lambda is_on: self.main_win.request_power_change("laptop_internal", is_on))
            l_hdr.addWidget(l_pwr)
            self.flyout_pwr_toggles["laptop_internal"] = l_pwr

            l_box.addLayout(l_hdr)

            l_slider = QSlider(Qt.Horizontal)
            l_slider.setFocusPolicy(Qt.NoFocus)
            l_slider.setRange(0, 100)
            l_slider.setValue(laptop_b)
            l_slider.setEnabled(laptop_pwr)
            l_slider.setStyleSheet("""
                QSlider { outline: none; background: transparent; }
                QSlider::groove:horizontal { height: 6px; background: #27272a; border-radius: 3px; border: none; }
                QSlider::sub-page:horizontal { background: #a855f7; border-radius: 3px; border: none; }
                QSlider::handle:horizontal { width: 16px; height: 16px; margin: -5px 0; border-radius: 8px; background: #ffffff; border: none; }
                QSlider::handle:horizontal:hover { background: #f4f4f5; }
            """)
            def _l_changed(v):
                self.main_win.request_brightness_change("laptop_internal", v, source="flyout")

            l_slider.valueChanged.connect(_l_changed)
            l_box.addWidget(l_slider)
            self.sliders_layout.addWidget(l_container)
            self.flyout_sliders["laptop_internal"] = (l_slider, l_val)

        for mon in self.main_win.external_monitors:
            b_val = self.main_win.display_brightness_state.get(mon.id, mon.current_brightness)
            mon_pwr = self.main_win.display_power_state.get(mon.id, mon.is_power_on)
            e_container = QWidget()
            e_box = QVBoxLayout(e_container)
            e_box.setContentsMargins(0, 0, 0, 0)
            e_box.setSpacing(6)

            e_hdr = QHBoxLayout()
            icon_str = "📺" if mon.control_type == "gamma" else "🖥️"
            e_name = QLabel(f"{icon_str} {mon.name}")
            e_name.setStyleSheet("font-size: 12px; font-weight: bold; color: #e4e4e7; background: transparent;")
            e_hdr.addWidget(e_name)
            e_hdr.addStretch()

            e_val = QLabel(f"{b_val}%")
            e_val.setStyleSheet("font-size: 12px; font-weight: bold; color: #38bdf8; background: transparent;")
            e_hdr.addWidget(e_val)

            e_pwr = Win11ToggleSwitch(checked=mon_pwr)
            e_pwr.toggled.connect(lambda is_on, m_id=mon.id: self.main_win.request_power_change(m_id, is_on))
            e_hdr.addWidget(e_pwr)
            self.flyout_pwr_toggles[mon.id] = e_pwr

            e_box.addLayout(e_hdr)

            e_slider = QSlider(Qt.Horizontal)
            e_slider.setFocusPolicy(Qt.NoFocus)
            e_slider.setRange(0, 100)
            e_slider.setValue(b_val)
            e_slider.setEnabled(mon_pwr)
            e_slider.setStyleSheet("""
                QSlider { outline: none; background: transparent; }
                QSlider::groove:horizontal { height: 6px; background: #27272a; border-radius: 3px; border: none; }
                QSlider::sub-page:horizontal { background: #38bdf8; border-radius: 3px; border: none; }
                QSlider::handle:horizontal { width: 16px; height: 16px; margin: -5px 0; border-radius: 8px; background: #ffffff; border: none; }
                QSlider::handle:horizontal:hover { background: #f4f4f5; }
            """)
            def _e_changed(v, m_id=mon.id):
                self.main_win.request_brightness_change(m_id, v, source="flyout")

            e_slider.valueChanged.connect(_e_changed)
            e_box.addWidget(e_slider)
            self.sliders_layout.addWidget(e_container)
            self.flyout_sliders[mon.id] = (e_slider, e_val)

        # Section 2: Audio Router Controls
        if self.main_win.audio_devices:
            lbl_aud_sec = QLabel("🔊 Multi-Audio Device Controls")
            lbl_aud_sec.setStyleSheet("font-size: 11px; font-weight: bold; color: #38bdf8; background: transparent; margin-top: 10px;")
            self.sliders_layout.addWidget(lbl_aud_sec)

            for adev in self.main_win.audio_devices:
                vol_val = self.main_win.cfg.get("saved_audio_vol", {}).get(str(adev.device_id), 100)
                is_en = self.main_win.cfg.get("saved_audio_enable", {}).get(str(adev.device_id), True)

                a_container = QWidget()
                a_box = QVBoxLayout(a_container)
                a_box.setContentsMargins(0, 0, 0, 0)
                a_box.setSpacing(6)

                a_hdr = QHBoxLayout()
                a_icon = "🎧" if adev.is_bluetooth else ("📺" if adev.is_display_audio else "🔊")
                a_name = QLabel(f"{a_icon} {adev.name}")
                a_name.setStyleSheet("font-size: 11px; font-weight: bold; color: #e4e4e7; background: transparent;")
                a_hdr.addWidget(a_name)
                a_hdr.addStretch()

                a_val = QLabel(f"{vol_val}%")
                a_val.setStyleSheet("font-size: 11px; font-weight: bold; color: #38bdf8; background: transparent;")
                a_hdr.addWidget(a_val)

                a_toggle = Win11ToggleSwitch(checked=is_en)
                a_toggle.toggled.connect(lambda chk, d_id=adev.device_id: self.main_win._on_audio_enable_toggled(d_id, chk))
                a_hdr.addWidget(a_toggle)
                a_box.addLayout(a_hdr)

                a_slider = QSlider(Qt.Horizontal)
                a_slider.setFocusPolicy(Qt.NoFocus)
                a_slider.setRange(0, 100)
                a_slider.setValue(vol_val)
                a_slider.setEnabled(is_en)
                a_slider.setStyleSheet("""
                    QSlider { outline: none; background: transparent; }
                    QSlider::groove:horizontal { height: 6px; background: #27272a; border-radius: 3px; border: none; }
                    QSlider::sub-page:horizontal { background: #38bdf8; border-radius: 3px; border: none; }
                    QSlider::handle:horizontal { width: 16px; height: 16px; margin: -5px 0; border-radius: 8px; background: #ffffff; border: none; }
                    QSlider::handle:horizontal:hover { background: #f4f4f5; }
                """)
                def _a_changed(v, d_id=adev.device_id):
                    self.main_win._on_audio_volume_changed(d_id, v)

                a_slider.valueChanged.connect(_a_changed)
                a_box.addWidget(a_slider)
                self.sliders_layout.addWidget(a_container)

    def show_above_taskbar(self):
        self.rebuild_flyout_sliders()
        self.adjustSize()
        
        cursor_pos = QCursor.pos()
        screen = QApplication.screenAt(cursor_pos) or QApplication.primaryScreen()
        geo = screen.availableGeometry()
        
        w = self.width()
        h = min(self.height(), 440)
        x = max(geo.left() + 10, min(cursor_pos.x() - w + 20, geo.right() - w - 12))
        y = geo.bottom() - h - 10
        self.move(x, y)
        self.show()
        self.raise_()
        self.activateWindow()

    def changeEvent(self, event):
        if event.type() == QEvent.ActivationChange and not self.isActiveWindow():
            self.hide()
        super().changeEvent(event)

# ==============================================================================
# 9. MAIN APPLICATION WINDOW & CENTRAL SYNC ENGINE
# ==============================================================================
class MainWindow(QWidget):
    def __init__(self, cfg: dict):
        super().__init__()
        self.cfg = cfg
        self.tray_ref: Optional[QSystemTrayIcon] = None
        self.external_monitors: List[ExternalMonitorInfo] = []
        self.audio_devices: List[AudioDeviceInfo] = []
        self.card_widgets: Dict[str, DisplayControlCard] = {}
        self.audio_cards: Dict[int, AudioControlCard] = {}

        if "synced_monitors" in self.cfg and self.cfg["synced_monitors"] is not None:
            self.synced_mon_ids: set = set(self.cfg["synced_monitors"])
            self.has_saved_sync_pref = True
        else:
            self.synced_mon_ids: set = set()
            self.has_saved_sync_pref = False

        self.display_brightness_state: Dict[str, int] = {}
        self.display_power_state: Dict[str, bool] = self.cfg.get("saved_power", {})
        self.last_confirmed_wmi_laptop_brightness: Optional[int] = None
        self.is_scanning = False
        self.flyout: Optional[ActionCenterFlyout] = None
        self.known_monitor_ids: set = set()

        self.hardware_worker = HardwareQueueWorker(debounce_ms=120.0)
        self.hardware_worker.start()

        # Start WASAPI Audio Mirror Engine
        self.audio_mirror_engine = WasapiAudioMirrorEngine(self)
        self.audio_mirror_engine.start()

        self.save_config_timer = QTimer(self)
        self.save_config_timer.setSingleShot(True)
        self.save_config_timer.timeout.connect(lambda: save_config(self.cfg))

        self.setWindowTitle("Brightness Controller & Audio Router")
        self.setWindowIcon(get_app_icon())
        self.resize(680, 800)
        self.setStyleSheet("background-color: #09090b; font-family: 'Segoe UI Variable Text', 'Segoe UI', sans-serif;")
        
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(14)

        # Header Bar
        hdr = QHBoxLayout()
        title_box = QVBoxLayout()
        title = QLabel("Brightness & Audio Controller")
        title.setStyleSheet("font-size: 22px; font-weight: 800; color: #f4f4f5;")
        subtitle = QLabel("Real-time Multi-Display & Bluetooth Audio Synchronization Center")
        subtitle.setStyleSheet("font-size: 11px; color: #a1a1aa;")
        title_box.addWidget(title)
        title_box.addWidget(subtitle)
        hdr.addLayout(title_box)
        hdr.addStretch()

        self.btn_flyout = QPushButton("⚡ Quick")
        self.btn_flyout.setCursor(Qt.PointingHandCursor)
        self.btn_flyout.setStyleSheet("""
            QPushButton {
                background-color: #27272a; color: #f4f4f5; font-weight: bold;
                border-radius: 8px; padding: 8px 12px; font-size: 11px; border: 1px solid #3f3f46;
            }
            QPushButton:hover { background-color: #3f3f46; }
        """)
        self.btn_flyout.clicked.connect(self.show_quick_flyout)
        hdr.addWidget(self.btn_flyout)

        self.btn_refresh = QPushButton("↻ Refresh")
        self.btn_refresh.setCursor(Qt.PointingHandCursor)
        self.btn_refresh.setStyleSheet("""
            QPushButton {
                background-color: #a855f7; color: #ffffff; font-weight: bold;
                border-radius: 8px; padding: 8px 14px; font-size: 12px;
            }
            QPushButton:hover { background-color: #9333ea; }
        """)
        self.btn_refresh.clicked.connect(self.scan_and_rebuild)
        hdr.addWidget(self.btn_refresh)

        self.btn_exit = QPushButton("✕ Exit")
        self.btn_exit.setCursor(Qt.PointingHandCursor)
        self.btn_exit.setStyleSheet("""
            QPushButton {
                background-color: #ef4444; color: #ffffff; font-weight: bold;
                border-radius: 8px; padding: 8px 14px; font-size: 12px;
            }
            QPushButton:hover { background-color: #dc2626; }
        """)
        self.btn_exit.clicked.connect(self.exit_app)
        hdr.addWidget(self.btn_exit)

        main_layout.addLayout(hdr)

        # Options Card
        opts_card = QFrame()
        opts_card.setStyleSheet("background-color: #18181b; border: 1px solid #27272a; border-radius: 12px;")
        opts_layout = QVBoxLayout(opts_card)
        opts_layout.setContentsMargins(16, 14, 16, 14)
        opts_layout.setSpacing(12)

        r1 = QHBoxLayout()
        r1_lbl = QLabel("System Tray Icon")
        r1_lbl.setStyleSheet("color: #f4f4f5; font-weight: bold; font-size: 12px; background: transparent;")
        self.chk_taskbar_icon = Win11ToggleSwitch(checked=self.cfg.get("taskbar_icon_enabled", True))
        self.chk_taskbar_icon.toggled.connect(self._on_taskbar_icon_toggled)
        r1.addWidget(r1_lbl)
        r1.addStretch()
        r1.addWidget(self.chk_taskbar_icon)
        opts_layout.addLayout(r1)

        r2 = QHBoxLayout()
        r2_lbl = QLabel("Auto-Start on Boot")
        r2_lbl.setStyleSheet("color: #38bdf8; font-weight: bold; font-size: 12px; background: transparent;")
        self.chk_autostart = Win11ToggleSwitch(checked=is_autostart_enabled())
        self.chk_autostart.toggled.connect(self._on_autostart_toggled)
        r2.addWidget(r2_lbl)
        r2.addStretch()
        r2.addWidget(self.chk_autostart)
        opts_layout.addLayout(r2)

        main_layout.addWidget(opts_card)

        # TABBED NAVIGATION CONTAINER: Tab 1: Displays, Tab 2: Audio Router
        self.tabs = QTabWidget()
        self.tabs.setStyleSheet("""
            QTabWidget::pane { border: none; background: transparent; }
            QTabBar::tab {
                background: #18181b; color: #a1a1aa; font-weight: 700; font-size: 12px;
                padding: 10px 20px; border-radius: 8px; margin-right: 6px; border: 1px solid #27272a;
            }
            QTabBar::tab:selected {
                background: #a855f7; color: #ffffff; border-color: #a855f7;
            }
        """)

        # Tab 1: Displays
        self.disp_tab_widget = QWidget()
        disp_tab_layout = QVBoxLayout(self.disp_tab_widget)
        disp_tab_layout.setContentsMargins(0, 10, 0, 0)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setStyleSheet("QScrollArea { border: none; background: transparent; }")
        
        self.scroll_widget = QWidget()
        self.cards_layout = QVBoxLayout(self.scroll_widget)
        self.cards_layout.setContentsMargins(0, 0, 0, 0)
        self.cards_layout.setSpacing(12)
        self.scroll_area.setWidget(self.scroll_widget)
        disp_tab_layout.addWidget(self.scroll_area)

        self.tabs.addTab(self.disp_tab_widget, "🖥️ Displays")

        # Tab 2: Multi-Audio Router
        self.audio_tab_widget = QWidget()
        audio_tab_layout = QVBoxLayout(self.audio_tab_widget)
        audio_tab_layout.setContentsMargins(0, 10, 0, 0)

        self.audio_scroll_area = QScrollArea()
        self.audio_scroll_area.setWidgetResizable(True)
        self.audio_scroll_area.setStyleSheet("QScrollArea { border: none; background: transparent; }")

        self.audio_scroll_widget = QWidget()
        self.audio_cards_layout = QVBoxLayout(self.audio_scroll_widget)
        self.audio_cards_layout.setContentsMargins(0, 0, 0, 0)
        self.audio_cards_layout.setSpacing(12)
        self.audio_scroll_area.setWidget(self.audio_scroll_widget)
        audio_tab_layout.addWidget(self.audio_scroll_area)

        self.tabs.addTab(self.audio_tab_widget, "🔊 Multi-Audio Router")

        main_layout.addWidget(self.tabs, stretch=1)

        # Footer Status Label
        self.lbl_status = QLabel("Ready.")
        self.lbl_status.setStyleSheet("color: #71717a; font-size: 11px;")
        main_layout.addWidget(self.lbl_status)

        # Single Unified Developer Contact Footer Bar
        self.footer_bar = UnifiedFooterBar(callback=self.open_developer_social_dialog)
        main_layout.addWidget(self.footer_bar)

        self.sync_timer = QTimer(self)
        self.sync_timer.setInterval(250)
        self.sync_timer.timeout.connect(self._poll_windows_action_center_brightness)
        self.sync_timer.start()

        self.hotplug_timer = QTimer(self)
        self.hotplug_timer.setInterval(4000)
        self.hotplug_timer.timeout.connect(self._check_hotplug_monitors)
        self.hotplug_timer.start()

        QTimer.singleShot(100, self.scan_and_rebuild)

    def open_developer_social_dialog(self):
        dlg = DeveloperSocialDialog(self)
        if self.isVisible():
            geo = self.geometry()
            global_pos = self.mapToGlobal(QPoint(0, 0))
            center_x = global_pos.x() + geo.width() // 2 - dlg.width() // 2
            center_y = global_pos.y() + geo.height() // 2 - dlg.height() // 2
            dlg.move(center_x, center_y)
        else:
            screen_geo = QApplication.primaryScreen().geometry()
            center_x = screen_geo.center().x() - dlg.width() // 2
            center_y = screen_geo.center().y() - dlg.height() // 2
            dlg.move(center_x, center_y)
        dlg.exec()

    def nativeEvent(self, eventType, message):
        if eventType == "windows_generic_MSG":
            try:
                msg = ctypes.wintypes.MSG.from_address(int(message))
                if msg.message == WM_SHOW_APP_INSTANCE:
                    self.show()
                    self.setWindowState(self.windowState() & ~Qt.WindowMinimized | Qt.WindowActive)
                    self.raise_()
                    self.activateWindow()
                    return True, 0
                elif msg.message == WM_DISPLAYCHANGE:
                    QTimer.singleShot(800, self.scan_and_rebuild)
            except Exception:
                pass
        return super().nativeEvent(eventType, message)

    def exit_app(self):
        self.hardware_worker.stop()
        self.audio_mirror_engine.stop()
        QApplication.quit()

    def _defer_save_config(self):
        self.save_config_timer.start(1000)

    def _check_hotplug_monitors(self):
        try:
            curr_monitors = enumerate_external_monitors()
            curr_ids = set(m.id for m in curr_monitors)
            if curr_ids != self.known_monitor_ids:
                self.scan_and_rebuild()
        except Exception:
            pass

    def show_quick_flyout(self):
        if not self.flyout:
            self.flyout = ActionCenterFlyout(self)
        self.flyout.show_above_taskbar()

    @Slot(str, bool)
    def request_power_change(self, mon_id: str, is_on: bool):
        print(f"[POWER REQUEST] monitor_id={mon_id}, power_on={is_on}", flush=True)
        self.display_power_state[mon_id] = is_on
        self.cfg.setdefault("saved_power", {})[mon_id] = is_on

        if mon_id in self.card_widgets:
            self.card_widgets[mon_id].set_power_silent(is_on)

        if self.flyout:
            self.flyout.set_power_silent(mon_id, is_on)

        cur_b = self.display_brightness_state.get(mon_id, 50)
        if mon_id == "laptop_internal":
            self.hardware_worker.enqueue("laptop_internal", "", VCP_POWER_MODE, cur_b, 0, "laptop", is_power_cmd=True, power_on=is_on)
        else:
            for mon in self.external_monitors:
                if mon.id == mon_id:
                    mon.is_power_on = is_on
                    self.hardware_worker.enqueue(mon.id, mon.device_path, VCP_POWER_MODE, cur_b, mon.physical_index, mon.control_type, is_power_cmd=True, power_on=is_on)
                    break

        self.lbl_status.setText(f"Display '{mon_id}' Power set to {'ON' if is_on else 'OFF'}.")
        self._defer_save_config()

    @Slot(str, int)
    def _on_card_brightness_changed(self, mon_id: str, val: int):
        source = "laptop_ui" if mon_id == "laptop_internal" else "monitor_ui"
        self.request_brightness_change(mon_id, val, source=source)

    @Slot(str, int)
    def _on_card_contrast_changed(self, mon_id: str, val: int):
        self.cfg.setdefault("saved_contrast", {})[mon_id] = val
        self._defer_save_config()
        for mon in self.external_monitors:
            if mon.id == mon_id:
                mon.current_contrast = val
                self.hardware_worker.enqueue(mon.id, mon.device_path, VCP_CONTRAST, val, mon.physical_index, mon.control_type)
                break

    @Slot(int, int)
    def _on_audio_volume_changed(self, device_id: int, vol: int):
        self.cfg.setdefault("saved_audio_vol", {})[str(device_id)] = vol
        self._defer_save_config()
        set_win32_audio_device_volume(device_id, vol)
        self.audio_mirror_engine.set_device_volume(device_id, vol)

    @Slot(int, bool)
    def _on_audio_enable_toggled(self, device_id: int, is_enabled: bool):
        self.cfg.setdefault("saved_audio_enable", {})[str(device_id)] = is_enabled
        self._defer_save_config()
        vol = self.cfg.get("saved_audio_vol", {}).get(str(device_id), 100) if is_enabled else 0
        set_win32_audio_device_volume(device_id, vol)
        self.audio_mirror_engine.set_device_enabled(device_id, is_enabled)
        self.audio_mirror_engine.set_device_volume(device_id, vol if is_enabled else 0)

    def resolve_brightness_targets(self, source_mon_id: str, value: int, source: str) -> Dict[str, int]:
        targets = {}

        is_laptop = (source_mon_id == "laptop_internal")

        # Master Sync Logic to Internal Laptop Display
        if is_laptop:
            targets["laptop_internal"] = value
            for mon_id in self.synced_mon_ids:
                targets[mon_id] = value
        elif source_mon_id in self.synced_mon_ids:
            targets["laptop_internal"] = value
            for mon_id in self.synced_mon_ids:
                targets[mon_id] = value
        else:
            targets[source_mon_id] = value

        return targets

    def request_brightness_change(self, source_mon_id: str, value: int, source: str = "ui"):
        value = max(0, min(100, int(value)))
        print(f"[REQUEST] monitor_id={source_mon_id}, value={value}, source={source}", flush=True)

        targets = self.resolve_brightness_targets(source_mon_id, value, source)

        for target_id, target_val in targets.items():
            self.display_brightness_state[target_id] = target_val
            self.cfg.setdefault("saved_brightness", {})[target_id] = target_val

            if target_id in self.card_widgets:
                self.card_widgets[target_id].set_brightness_silent(target_val)

            if self.flyout:
                self.flyout.set_brightness_silent(target_id, target_val)

            is_pwr = self.display_power_state.get(target_id, True)

            if target_id == "laptop_internal":
                self.hardware_worker.enqueue("laptop_internal", "", VCP_BRIGHTNESS, target_val, 0, "laptop", power_on=is_pwr)
            else:
                for mon in self.external_monitors:
                    if mon.id == target_id:
                        mon.current_brightness = target_val
                        self.hardware_worker.enqueue(mon.id, mon.device_path, VCP_BRIGHTNESS, target_val, mon.physical_index, mon.control_type, power_on=is_pwr)
                        break

        self._defer_save_config()

    def scan_and_rebuild(self):
        if self.is_scanning: return
        self.is_scanning = True
        self.lbl_status.setText("Scanning all displays & audio devices...")
        QApplication.processEvents()

        while self.cards_layout.count():
            item = self.cards_layout.takeAt(0)
            w = item.widget()
            if w: w.deleteLater()

        while self.audio_cards_layout.count():
            item = self.audio_cards_layout.takeAt(0)
            w = item.widget()
            if w: w.deleteLater()

        self.card_widgets.clear()
        self.audio_cards.clear()

        saved_b = self.cfg.get("saved_brightness", {})
        saved_c = self.cfg.get("saved_contrast", {})
        saved_p = self.cfg.get("saved_power", {})
        saved_av = self.cfg.get("saved_audio_vol", {})
        saved_ae = self.cfg.get("saved_audio_enable", {})

        # 1. Internal Laptop Screen
        laptop_b = get_laptop_brightness()
        if laptop_b is not None:
            laptop_pwr = saved_p.get("laptop_internal", True)
            if "laptop_internal" in saved_b:
                target_b = saved_b["laptop_internal"]
                if target_b != laptop_b:
                    laptop_b = target_b
                    self.hardware_worker.enqueue("laptop_internal", "", VCP_BRIGHTNESS, target_b, 0, "laptop", power_on=laptop_pwr)
            
            self.display_brightness_state["laptop_internal"] = laptop_b
            self.display_power_state["laptop_internal"] = laptop_pwr
            self.last_confirmed_wmi_laptop_brightness = laptop_b

            card = DisplayControlCard("laptop_internal", "Internal Laptop Display", is_internal=True, control_type="wmi", is_power_on=laptop_pwr, is_synced=False, supports_audio=False)
            card.set_brightness_silent(laptop_b)
            card.brightness_changed.connect(self._on_card_brightness_changed)
            card.power_toggled.connect(self.request_power_change)
            self.cards_layout.addWidget(card)
            self.card_widgets["laptop_internal"] = card

        # 2. External Monitors (DDC/CI Hardware + Software Gamma Fallback)
        try:
            self.external_monitors = enumerate_external_monitors()
        except Exception as e:
            self.external_monitors = []
            print("Monitor Enum error:", e)

        self.known_monitor_ids = set(m.id for m in self.external_monitors)

        for mon in self.external_monitors:
            mon_pwr = saved_p.get(mon.id, mon.is_power_on)
            self.display_power_state[mon.id] = mon_pwr

            if self.has_saved_sync_pref:
                is_synced = mon.id in self.synced_mon_ids
            else:
                is_synced = False

            card = DisplayControlCard(mon.id, mon.name, is_internal=False, control_type=mon.control_type, is_power_on=mon_pwr, is_synced=is_synced, supports_audio=mon.supports_audio)
            
            if mon.id in saved_b:
                target_b = saved_b[mon.id]
                mon.current_brightness = target_b
                self.hardware_worker.enqueue(mon.id, mon.device_path, VCP_BRIGHTNESS, target_b, mon.physical_index, mon.control_type, power_on=mon_pwr)

            if mon.id in saved_c and mon.has_contrast:
                target_c = saved_c[mon.id]
                mon.current_contrast = target_c
                self.hardware_worker.enqueue(mon.id, mon.device_path, VCP_CONTRAST, target_c, mon.physical_index, mon.control_type, power_on=mon_pwr)

            self.display_brightness_state[mon.id] = mon.current_brightness
            card.set_brightness_silent(mon.current_brightness)
            if mon.has_contrast:
                card.set_contrast_silent(mon.current_contrast)

            card.sync_toggle.setChecked(is_synced, silent=True)

            card.brightness_changed.connect(self._on_card_brightness_changed)
            card.contrast_changed.connect(self._on_card_contrast_changed)
            card.sync_toggled.connect(self._on_card_sync_toggled)
            card.power_toggled.connect(self.request_power_change)
            self.cards_layout.addWidget(card)
            self.card_widgets[mon.id] = card

        self.cards_layout.addStretch()

        # 3. Multi-Display & Bluetooth Audio Router Section
        self.audio_devices = enumerate_win32_audio_devices()
        if self.audio_devices:
            for adev in self.audio_devices:
                init_vol = saved_av.get(str(adev.device_id), 100)
                init_enable = saved_ae.get(str(adev.device_id), True)

                if init_enable:
                    self.audio_mirror_engine.set_device_enabled(adev.device_id, True)
                    self.audio_mirror_engine.set_device_volume(adev.device_id, init_vol)

                acard = AudioControlCard(adev, initial_vol=init_vol, is_enabled=init_enable)
                acard.volume_changed.connect(self._on_audio_volume_changed)
                acard.enable_toggled.connect(self._on_audio_enable_toggled)
                self.audio_cards_layout.addWidget(acard)
                self.audio_cards[adev.device_id] = acard

        self.audio_cards_layout.addStretch()

        count_str = f"Detected 1 Internal + {len(self.external_monitors)} External Display(s) + {len(self.audio_devices)} Audio Endpoint(s)" if laptop_b is not None else f"Detected {len(self.external_monitors)} External Display(s) + {len(self.audio_devices)} Audio Endpoint(s)"
        self.lbl_status.setText(f"{count_str}. WASAPI Real-time Audio Mirroring active.")
        self.is_scanning = False

    def _poll_windows_action_center_brightness(self):
        current_b = get_laptop_brightness()
        if current_b is None:
            return

        if current_b == self.last_confirmed_wmi_laptop_brightness:
            return

        print(f"[WINDOWS-ACTION-CENTER] New brightness from Windows: {current_b}%", flush=True)

        # 1. Clear any pending app laptop hardware write to prevent fighting back
        self.hardware_worker.clear_pending_laptop_write()

        # 2. Update confirmed laptop brightness
        self.last_confirmed_wmi_laptop_brightness = current_b
        self.display_brightness_state["laptop_internal"] = current_b
        self.cfg.setdefault("saved_brightness", {})["laptop_internal"] = current_b

        # 3. Update internal laptop card UI silently without re-triggering a write
        if "laptop_internal" in self.card_widgets:
            self.card_widgets["laptop_internal"].set_brightness_silent(current_b)

        if self.flyout:
            self.flyout.set_brightness_silent("laptop_internal", current_b)

        # 4. Mirror brightness to all external monitors that have Sync ON!
        for mon_id in self.synced_mon_ids:
            if mon_id in self.display_brightness_state:
                self.display_brightness_state[mon_id] = current_b
                self.cfg.setdefault("saved_brightness", {})[mon_id] = current_b
                if mon_id in self.card_widgets:
                    self.card_widgets[mon_id].set_brightness_silent(current_b)
                if self.flyout:
                    self.flyout.set_brightness_silent(mon_id, current_b)
                for mon in self.external_monitors:
                    if mon.id == mon_id:
                        mon.current_brightness = current_b
                        self.hardware_worker.enqueue(mon.id, mon.device_path, VCP_BRIGHTNESS, current_b, mon.physical_index, mon.control_type, power_on=mon.is_power_on)
                        break

        self.lbl_status.setText(f"Synced with Windows Action Center: {current_b}%")
        self._defer_save_config()

    def _on_card_sync_toggled(self, mon_id: str, enabled: bool):
        self.has_saved_sync_pref = True
        if enabled:
            self.synced_mon_ids.add(mon_id)
            laptop_b = self.display_brightness_state.get("laptop_internal", get_laptop_brightness())
            if laptop_b is not None:
                self.request_brightness_change("laptop_internal", laptop_b, source="sync_engine")
        else:
            self.synced_mon_ids.discard(mon_id)

        self.cfg["synced_monitors"] = list(self.synced_mon_ids)
        self._defer_save_config()

    def _on_taskbar_icon_toggled(self, enabled: bool):
        self.cfg["taskbar_icon_enabled"] = enabled
        self._defer_save_config()
        if self.tray_ref:
            self.tray_ref.setVisible(enabled)
            if enabled:
                self.tray_ref.show()

    def _on_autostart_toggled(self, enabled: bool):
        ok = set_autostart_enabled(enabled)
        self.cfg["autostart"] = enabled
        self._defer_save_config()
        if ok:
            self.lbl_status.setText("Auto-Start setting updated in Windows Registry and Startup folder.")

    def closeEvent(self, event):
        event.ignore()
        self.hide()

# ==============================================================================
# 10. SYSTEM TRAY & APPLICATION ENTRY POINT
# ==============================================================================
def main():
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    app.setApplicationName("Brightness Controller")
    app.setWindowIcon(get_app_icon())

    cfg = load_config()
    win = MainWindow(cfg)

    register_windows_start_menu_shortcut()

    tray = QSystemTrayIcon(get_app_icon(), app)
    tray.setToolTip("Brightness & Audio Controller")
    win.tray_ref = tray

    menu = QMenu()
    act_open = QAction("☀️ Open Brightness Controller", app)
    act_open.triggered.connect(lambda: (win.show(), win.raise_(), win.activateWindow()))
    menu.addAction(act_open)

    act_flyout = QAction("⚡ Quick Control Flyout", app)
    act_flyout.triggered.connect(win.show_quick_flyout)
    menu.addAction(act_flyout)

    act_refresh = QAction("↻ Refresh Displays & Audio", app)
    act_refresh.triggered.connect(win.scan_and_rebuild)
    menu.addAction(act_refresh)

    menu.addSeparator()
    act_autostart = QAction("Auto-Start with Windows", app)
    act_autostart.setCheckable(True)
    act_autostart.setChecked(is_autostart_enabled())
    
    def toggle_tray_autostart(chk):
        set_autostart_enabled(chk)
        win.chk_autostart.setChecked(chk)

    act_autostart.triggered.connect(toggle_tray_autostart)
    menu.addAction(act_autostart)

    menu.addSeparator()
    act_quit = QAction("✕ Exit", app)
    
    def on_quit():
        win.hardware_worker.stop()
        win.audio_mirror_engine.stop()
        QApplication.quit()

    act_quit.triggered.connect(on_quit)
    menu.addAction(act_quit)

    tray.setContextMenu(menu)

    def _on_tray_activated(reason):
        if reason == QSystemTrayIcon.DoubleClick:
            win.show()
            win.raise_()
            win.activateWindow()
        elif reason == QSystemTrayIcon.Trigger:
            if win.flyout and win.flyout.isVisible():
                win.flyout.hide()
            else:
                win.show_quick_flyout()

    tray.activated.connect(_on_tray_activated)
    is_tray_enabled = cfg.get("taskbar_icon_enabled", True)
    tray.setVisible(is_tray_enabled)
    if is_tray_enabled:
        tray.show()

    if "--autostart" in sys.argv:
        win.hide()
    else:
        win.show()
        win.raise_()
        win.activateWindow()

    ret = app.exec()
    win.hardware_worker.stop()
    win.audio_mirror_engine.stop()
    sys.exit(ret)

if __name__ == "__main__":
    main()
