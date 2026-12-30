import tkinter as tk
from tkinter import ttk, messagebox
import threading
import time
import math
import os
import sys
import json
import gzip
import urllib.request
import urllib.parse
import pythoncom
import win32com.client
from skyfield.api import load, wgs84, EarthSatellite

# App Metadata & Constants
APP_NAME = "Satellite Doppler Tracker -> OmniRig"
APP_VERSION = "v1.2.7"
C_KM_S = 299792.458  # Speed of light in km/s
GROUP_CACHE_TTL_SEC = 7500  # Respect CelesTrak's 2-hour update cycle

# Resolve base directory safely for both .py scripts and PyInstaller .exe builds
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))

CACHE_DIR = os.path.join(APP_DIR, "tle_cache")
CONFIG_FILE = os.path.join(APP_DIR, "sat_doppler_config.json")

os.makedirs(CACHE_DIR, exist_ok=True)

# Satellite Presets: Display Name -> {norad, freqs}
SATELLITES = {
    "ISS (ZARYA) - NORAD 25544": {
        "norad": "25544",
        "freqs": {
            "145.800 MHz - ISS Voice / SSTV Downlink (FM)": 145_800_000,
            "145.825 MHz - ISS APRS / Packet Downlink (FM)": 145_825_000,
            "437.800 MHz - ISS Cross-Band Repeater Downlink (FM)": 437_800_000,
        },
    },
    "SO-50 (SaudiSat-1C) - NORAD 27607": {
        "norad": "27607",
        "freqs": {
            "436.795 MHz - SO-50 FM Voice Downlink": 436_795_000,
        },
    },
    "AO-91 (RadFxSat) - NORAD 43017": {
        "norad": "43017",
        "freqs": {
            "145.960 MHz - AO-91 FM Voice Downlink": 145_960_000,
        },
    },
    "PO-101 (Diwata-2B) - NORAD 43678": {
        "norad": "43678",
        "freqs": {
            "145.900 MHz - PO-101 FM Voice Downlink": 145_900_000,
        },
    },
    "LilacSat-2 (CAS-3H) - NORAD 40908": {
        "norad": "40908",
        "freqs": {
            "437.200 MHz - LilacSat-2 FM Voice Downlink": 437_200_000,
        },
    },
    "NOAA-19 (APT Weather) - NORAD 33591": {
        "norad": "33591",
        "freqs": {
            "137.100 MHz - NOAA-19 APT Downlink": 137_100_000,
        },
    },
    "Custom Satellite (Enter 5 or 6-digit NORAD ID)": {
        "norad": "100470",
        "freqs": {
            "Custom Frequency (MHz)": 435_175_000,
        },
    },
}

RADIO_PROFILES = [
    "Yaesu FT-991 / FT-991A",
    "Kenwood TS-890S / TS-2000",
    "Icom IC-9700 / IC-705",
    "Generic OmniRig Transceiver",
]

DEFAULT_CONFIG = {
    "lat": "36.1627",
    "lon": "-86.7816",
    "alt": "180",
    "radio": RADIO_PROFILES[0],
    "rig": "Rig 2",
    "satellite": list(SATELLITES.keys())[0],
    "custom_norad": "100478",
    "freq_label": "145.800 MHz - ISS Voice / SSTV Downlink (FM)",
    "custom_freq_mhz": "145.800000",
}

ALPHA5_MAP = "0123456789ABCDEFGHJKLMNPQRSTUVWXYZ"


def norad_to_alpha5(norad_int):
    """Convert a 5 or 6-digit integer NORAD ID (0..339999) to a 5-char TLE catalog string."""
    if 0 <= norad_int <= 99999:
        return f"{norad_int:05d}"
    if 100000 <= norad_int <= 339999:
        prefix = ALPHA5_MAP[norad_int // 10000]
        return f"{prefix}{norad_int % 10000:04d}"
    return str(norad_int)


def alpha5_to_norad_int(cat_str):
    """Convert a 5-char Alpha-5 or numeric TLE catalog string to integer NORAD ID."""
    s = cat_str.strip().upper()
    if not s:
        return None
    if s.isdigit():
        return int(s)
    if len(s) == 5 and s[0] in ALPHA5_MAP and s[1:].isdigit():
        return ALPHA5_MAP.index(s[0]) * 10000 + int(s[1:])
    return None


class MultiLinePasteDialog(tk.Toplevel):
    """Multi-line text dialog so Windows clipboard newlines are never truncated."""

    def __init__(self, parent, title, prompt):
        super().__init__(parent)
        self.title(title)
        self.geometry("560x320")
        self.resizable(True, True)
        self.transient(parent)
        self.grab_set()
        self.result = None

        ttk.Label(self, text=prompt, wraplength=530).pack(anchor="w", padx=10, pady=(10, 5))

        text_frame = ttk.Frame(self)
        text_frame.pack(fill="both", expand=True, padx=10, pady=5)

        scrollbar = ttk.Scrollbar(text_frame)
        scrollbar.pack(side="right", fill="y")

        self.text_box = tk.Text(
            text_frame,
            wrap="none",
            font=("Consolas", 9),
            yscrollcommand=scrollbar.set,
            height=12,
        )
        self.text_box.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.text_box.yview)

        # Pre-fill automatically if clipboard already contains valid TLE/JSON
        try:
            clip = parent.clipboard_get()
            if clip and any(tok in clip for tok in ("1 ", "2 ", "NORAD_CAT_ID", "norad_cat_id", "tle1")):
                self.text_box.insert("1.0", clip.strip())
        except tk.TclError:
            pass

        btn_row = ttk.Frame(self)
        btn_row.pack(fill="x", padx=10, pady=(5, 10))

        ttk.Button(btn_row, text="Paste from Clipboard", command=self.paste_clipboard).pack(side="left")
        ttk.Button(btn_row, text="Clear", command=lambda: self.text_box.delete("1.0", "end")).pack(side="left", padx=5)
        ttk.Button(btn_row, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(btn_row, text="Load Elements", command=self.submit).pack(side="right", padx=5)

        self.text_box.focus_set()
        self.wait_window(self)

    def paste_clipboard(self):
        try:
            clip = self.clipboard_get()
            self.text_box.delete("1.0", "end")
            self.text_box.insert("1.0", clip.strip())
        except tk.TclError:
            messagebox.showwarning("Clipboard Empty", "No text found on the clipboard.", parent=self)

    def submit(self):
        self.result = self.text_box.get("1.0", "end").strip()
        self.destroy()


class SatDopplerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME} ({APP_VERSION})")
        self.root.geometry("540x550")
        self.root.resizable(False, False)

        self.tracking = False
        self.satellite = None
        self.ts = load.timescale()
        self.last_sent_freq = 0
        self.fetch_token = 0

        self.config = self.load_config()
        self.build_ui()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.on_satellite_changed(initial=True)
        self.probe_omnirig_status()

    def load_config(self):
        cfg = DEFAULT_CONFIG.copy()
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                if isinstance(saved, dict):
                    cfg.update(saved)
            except Exception:
                pass
        if cfg.get("satellite") not in SATELLITES:
            cfg["satellite"] = DEFAULT_CONFIG["satellite"]
        if cfg.get("radio") not in RADIO_PROFILES:
            cfg["radio"] = DEFAULT_CONFIG["radio"]
        if cfg.get("rig") not in ("Rig 1", "Rig 2"):
            cfg["rig"] = DEFAULT_CONFIG["rig"]
        return cfg

    def save_config(self):
        data = {
            "lat": self.lat_var.get().strip(),
            "lon": self.lon_var.get().strip(),
            "alt": self.alt_var.get().strip(),
            "radio": self.radio_var.get(),
            "rig": self.rig_var.get(),
            "satellite": self.sat_choice.get(),
            "custom_norad": self.custom_norad_var.get().strip(),
            "freq_label": self.freq_choice.get(),
            "custom_freq_mhz": self.custom_freq_var.get().strip(),
        }
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=4)
        except Exception:
            pass

    def on_close(self):
        self.tracking = False
        self.save_config()
        self.root.destroy()

    def build_ui(self):
        pad = {"padx": 10, "pady": 5}

        # 1. Ground Station Coordinates
        loc_frame = ttk.LabelFrame(self.root, text="Ground Station Coordinates")
        loc_frame.pack(fill="x", **pad)

        ttk.Label(loc_frame, text="Latitude (°N):").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.lat_var = tk.StringVar(value=self.config["lat"])
        ttk.Entry(loc_frame, textvariable=self.lat_var, width=12).grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(loc_frame, text="Longitude (°E, neg for W):").grid(row=0, column=2, padx=5, pady=5, sticky="e")
        self.lon_var = tk.StringVar(value=self.config["lon"])
        ttk.Entry(loc_frame, textvariable=self.lon_var, width=12).grid(row=0, column=3, padx=5, pady=5)

        ttk.Label(loc_frame, text="Elevation (m):").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.alt_var = tk.StringVar(value=self.config["alt"])
        ttk.Entry(loc_frame, textvariable=self.alt_var, width=12).grid(row=1, column=1, padx=5, pady=5)

        # 2. Radio & OmniRig Selection
        radio_frame = ttk.LabelFrame(self.root, text="Radio & OmniRig Configuration")
        radio_frame.pack(fill="x", **pad)

        ttk.Label(radio_frame, text="Radio Profile:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.radio_var = tk.StringVar(value=self.config["radio"])
        radio_cb = ttk.Combobox(radio_frame, textvariable=self.radio_var, values=RADIO_PROFILES, state="readonly", width=26)
        radio_cb.grid(row=0, column=1, padx=5, pady=5, sticky="w")
        radio_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_radio_changed())

        ttk.Label(radio_frame, text="OmniRig Slot:").grid(row=0, column=2, padx=5, pady=5, sticky="e")
        self.rig_var = tk.StringVar(value=self.config["rig"])
        rig_cb = ttk.Combobox(radio_frame, textvariable=self.rig_var, values=["Rig 1", "Rig 2"], state="readonly", width=8)
        rig_cb.grid(row=0, column=3, padx=5, pady=5, sticky="w")
        rig_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_radio_changed())

        self.omnirig_info_var = tk.StringVar(value="OmniRig Detected Rig: Checking...")
        ttk.Label(radio_frame, textvariable=self.omnirig_info_var, foreground="#444444").grid(
            row=1, column=0, columnspan=4, padx=6, pady=(0, 5), sticky="w"
        )

        # 3. Satellite & Frequency Selection
        sat_frame = ttk.LabelFrame(self.root, text="Satellite & Downlink Frequency")
        sat_frame.pack(fill="x", **pad)

        ttk.Label(sat_frame, text="Satellite:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.sat_choice = tk.StringVar(value=self.config["satellite"])
        sat_cb = ttk.Combobox(sat_frame, textvariable=self.sat_choice, values=list(SATELLITES.keys()), state="readonly", width=38)
        sat_cb.grid(row=0, column=1, padx=5, pady=5, sticky="w")
        sat_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_satellite_changed())

        ttk.Label(sat_frame, text="NORAD:").grid(row=0, column=2, padx=3, pady=5, sticky="e")
        self.custom_norad_var = tk.StringVar(value=self.config["custom_norad"])
        self.norad_entry = ttk.Entry(sat_frame, textvariable=self.custom_norad_var, width=9)
        self.norad_entry.grid(row=0, column=3, padx=5, pady=5, sticky="w")
        self.norad_entry.bind("<Return>", lambda _e: self.fetch_tle_async(force_refresh=True))

        ttk.Label(sat_frame, text="Downlink:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.freq_choice = tk.StringVar(value=self.config["freq_label"])
        self.freq_cb = ttk.Combobox(sat_frame, textvariable=self.freq_choice, state="readonly", width=52)
        self.freq_cb.grid(row=1, column=1, columnspan=3, padx=5, pady=5, sticky="w")
        self.freq_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_freq_changed())

        ttk.Label(sat_frame, text="Custom (MHz):").grid(row=2, column=0, padx=5, pady=5, sticky="e")
        self.custom_freq_var = tk.StringVar(value=self.config["custom_freq_mhz"])
        self.custom_freq_entry = ttk.Entry(sat_frame, textvariable=self.custom_freq_var, width=16)
        self.custom_freq_entry.grid(row=2, column=1, padx=5, pady=5, sticky="w")

        # 4. Telemetry & Doppler Display Frame
        data_frame = ttk.LabelFrame(self.root, text="Live Orbital & Doppler Telemetry")
        data_frame.pack(fill="x", **pad)

        self.tle_status_var = tk.StringVar(value="Orbital Data Status: Initializing...")
        ttk.Label(data_frame, textvariable=self.tle_status_var, foreground="blue", wraplength=500).pack(anchor="w", padx=8, pady=2)

        self.az_el_var = tk.StringVar(value="Azimuth: ---°   |   Elevation: ---°")
        ttk.Label(data_frame, textvariable=self.az_el_var, font=("Consolas", 10)).pack(anchor="w", padx=8, pady=2)

        self.range_rate_var = tk.StringVar(value="Range: ---- km  |   Range Rate: --- km/s")
        ttk.Label(data_frame, textvariable=self.range_rate_var, font=("Consolas", 10)).pack(anchor="w", padx=8, pady=2)

        self.doppler_var = tk.StringVar(value="Doppler Shift: 0 Hz")
        ttk.Label(data_frame, textvariable=self.doppler_var, font=("Consolas", 11, "bold")).pack(anchor="w", padx=8, pady=4)

        self.rig_freq_var = tk.StringVar(value="VFO-A Target: ---.---.--- Hz")
        ttk.Label(data_frame, textvariable=self.rig_freq_var, font=("Consolas", 11, "bold"), foreground="darkgreen").pack(anchor="w", padx=8, pady=4)

        # 5. Controls & Version Footer
        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(fill="x", **pad)

        self.toggle_btn = ttk.Button(btn_frame, text="Start OmniRig Tracking", command=self.toggle_tracking)
        self.toggle_btn.pack(side="left", expand=True, fill="x", padx=5)

        ttk.Button(btn_frame, text="Refresh Elements", command=lambda: self.fetch_tle_async(force_refresh=True)).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Paste TLE / OMM", command=self.manual_tle_dialog).pack(side="right", padx=5)

        footer = ttk.Label(self.root, text=f"{APP_NAME}  |  Version {APP_VERSION}", foreground="gray")
        footer.pack(side="bottom", pady=(0, 6))

    def get_active_norad(self):
        sat_key = self.sat_choice.get()
        if sat_key.startswith("Custom Satellite"):
            return self.custom_norad_var.get().strip().lstrip("0") or "0"
        return SATELLITES[sat_key]["norad"]

    def get_base_freq_hz(self):
        sat_key = self.sat_choice.get()
        freqs = SATELLITES[sat_key]["freqs"]
        selected = self.freq_choice.get()
        if selected == "Custom Frequency (MHz)":
            return int(round(float(self.custom_freq_var.get()) * 1_000_000))
        return freqs[selected]

    def on_radio_changed(self):
        self.save_config()
        self.probe_omnirig_status()

    def probe_omnirig_status(self):
        def worker():
            pythoncom.CoInitialize()
            try:
                omnirig = win32com.client.Dispatch("Omnirig.OmnirigX")
                rig = omnirig.Rig1 if self.rig_var.get() == "Rig 1" else omnirig.Rig2
                rig_type = getattr(rig, "RigType", "Unknown") or "None Configured"
                status = getattr(rig, "StatusStr", "Ready")
                self.root.after(
                    0,
                    lambda: self.omnirig_info_var.set(
                        f"OmniRig {self.rig_var.get()} Active Type: {rig_type} ({status})"
                    ),
                )
            except Exception:
                self.root.after(
                    0,
                    lambda: self.omnirig_info_var.set(
                        f"OmniRig {self.rig_var.get()}: Not connected yet (will connect on Start)"
                    ),
                )
            finally:
                pythoncom.CoUninitialize()

        threading.Thread(target=worker, daemon=True).start()

    def on_satellite_changed(self, initial=False):
        sat_key = self.sat_choice.get()
        is_custom_sat = sat_key.startswith("Custom Satellite")

        if is_custom_sat:
            self.norad_entry.config(state="normal")
            if not initial:
                self.custom_norad_var.set(self.config.get("custom_norad", "100478"))
        else:
            self.custom_norad_var.set(SATELLITES[sat_key]["norad"])
            self.norad_entry.config(state="disabled")

        freq_options = list(SATELLITES[sat_key]["freqs"].keys())
        if "Custom Frequency (MHz)" not in freq_options:
            freq_options.append("Custom Frequency (MHz)")

        self.freq_cb["values"] = freq_options
        if not initial or self.freq_choice.get() not in freq_options:
            self.freq_choice.set(freq_options[0])

        self.on_freq_changed(save=False)
        self.save_config()
        self.fetch_tle_async(force_refresh=False)

    def on_freq_changed(self, save=True):
        if self.freq_choice.get() == "Custom Frequency (MHz)":
            self.custom_freq_entry.config(state="normal")
        else:
            sat_key = self.sat_choice.get()
            hz = SATELLITES[sat_key]["freqs"].get(self.freq_choice.get(), 145_800_000)
            self.custom_freq_var.set(f"{hz / 1_000_000:.6f}")
            self.custom_freq_entry.config(state="disabled")
        if save:
            self.save_config()

    def parse_tle_for_norad(self, text, norad_id=None):
        """Parse 2-line or 3-line TLE text (supports 5-digit, Alpha-5, and 6-digit IDs)."""
        target_int = int(norad_id) if (norad_id and str(norad_id).isdigit()) else None
        lines = [line.strip() for line in text.strip().splitlines() if line.strip()]

        for i in range(len(lines) - 1):
            l1, l2 = lines[i], lines[i + 1]
            if not (l1.startswith("1 ") and l2.startswith("2 ")):
                continue

            parts1 = l1.split()
            parts2 = l2.split()
            if len(parts1) < 2 or len(parts2) < 2:
                continue

            raw_cat1 = parts1[1][:-1] if parts1[1][-1].isalpha() else parts1[1]
            raw_cat2 = parts2[1]
            parsed_id = alpha5_to_norad_int(raw_cat2) or alpha5_to_norad_int(raw_cat1)
            if parsed_id is None:
                continue

            if target_int is not None and parsed_id != target_int:
                continue

            # Normalize 6-digit raw TLE lines to Alpha-5 if needed so Skyfield parses cleanly
            if parsed_id >= 100000 and raw_cat2.isdigit() and len(raw_cat2) == 6:
                a5 = norad_to_alpha5(parsed_id)
                l1 = l1.replace(f"1 {raw_cat2}", f"1 {a5}", 1)
                l2 = l2.replace(f"2 {raw_cat2}", f"2 {a5}", 1)

            name = lines[i - 1] if i > 0 and not lines[i - 1].startswith(("1 ", "2 ")) else f"NORAD {parsed_id}"
            try:
                sat = EarthSatellite(l1, l2, name, self.ts)
                if not math.isnan(sat.epoch.tt):
                    return sat, name, f"{name}\n{l1}\n{l2}", str(parsed_id)
            except Exception:
                continue

        return None, None, None, None

    def parse_omm_for_norad(self, text, norad_id=None):
        """Parse CelesTrak OMM JSON or SatNOGS TLE JSON (supports 5 & 6-digit NORAD IDs)."""
        try:
            payload = json.loads(text.strip())
        except Exception:
            return None, None, None, None

        if isinstance(payload, list):
            records = payload
        elif isinstance(payload, dict):
            if isinstance(payload.get("results"), list):
                records = payload["results"]
            elif isinstance(payload.get("data"), list):
                records = payload["data"]
            else:
                records = [payload]
        else:
            records = []

        target_id = int(norad_id) if (norad_id and str(norad_id).isdigit()) else None

        for rec in records:
            if not isinstance(rec, dict):
                continue
            raw_id = rec.get("NORAD_CAT_ID", rec.get("norad_cat_id", -1))
            try:
                rec_id = int(raw_id)
            except (ValueError, TypeError):
                continue

            if target_id is not None and rec_id != target_id:
                continue

            try:
                if "tle1" in rec and "tle2" in rec:
                    name = rec.get("tle0") or f"NORAD {rec_id}"
                    sat = EarthSatellite(rec["tle1"], rec["tle2"], name, self.ts)
                else:
                    sat = EarthSatellite.from_omm(self.ts, rec)
                    name = rec.get("OBJECT_NAME") or f"NORAD {rec_id}"

                if not math.isnan(sat.epoch.tt):
                    return sat, name, json.dumps([rec], indent=2), str(rec_id)
            except Exception:
                continue

        return None, None, None, None

    def get_cache_files(self, norad_id):
        return (
            os.path.join(CACHE_DIR, f"omm_{norad_id}.json"),
            os.path.join(CACHE_DIR, f"tle_{norad_id}.txt"),
        )

    def download_text(self, url, group_cache_name=None, force_refresh=False, timeout=15):
        cache_path = os.path.join(CACHE_DIR, group_cache_name) if group_cache_name else None
        if cache_path and not force_refresh and os.path.exists(cache_path):
            age = time.time() - os.path.getmtime(cache_path)
            if age < GROUP_CACHE_TTL_SEC:
                with open(cache_path, "r", encoding="utf-8", errors="ignore") as f:
                    return f.read(), True

        req = urllib.request.Request(
            url,
            headers={
                "User-Agent": "SatDopplerTracker/1.2.7 (Amateur Radio)",
                "Accept": "application/json, text/plain, */*",
                "Accept-Encoding": "gzip",
            },
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read()
            if resp.headers.get("Content-Encoding", "").lower() == "gzip" or raw[:2] == b"\x1f\x8b":
                raw = gzip.decompress(raw)
            text = raw.decode("utf-8", errors="ignore")

        if cache_path and text.strip().startswith("["):
            try:
                with open(cache_path, "w", encoding="utf-8") as f:
                    f.write(text)
            except Exception:
                pass

        return text, False

    def manual_tle_dialog(self):
        norad_id = self.get_active_norad()
        is_custom_sat = self.sat_choice.get().startswith("Custom Satellite")

        dlg = MultiLinePasteDialog(
            self.root,
            "Paste TLE or OMM JSON",
            f"Paste 2/3-line TLE or CelesTrak/SatNOGS JSON (target NORAD {norad_id}):",
        )
        raw = dlg.result
        if not raw:
            return

        # 1. Try matching the active NORAD ID first
        sat, name, clean_omm, matched_id = self.parse_omm_for_norad(raw, norad_id if norad_id.isdigit() else None)
        if sat is not None:
            omm_cache, _ = self.get_cache_files(matched_id)
            self.satellite = sat
            with open(omm_cache, "w", encoding="utf-8") as f:
                f.write(clean_omm)
            self.tle_status_var.set(f"OMM Loaded (Manual): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})")
            return

        sat, name, clean_tle, matched_id = self.parse_tle_for_norad(raw, norad_id if norad_id.isdigit() else None)
        if sat is not None:
            _, tle_cache = self.get_cache_files(matched_id)
            self.satellite = sat
            with open(tle_cache, "w", encoding="utf-8") as f:
                f.write(clean_tle)
            self.tle_status_var.set(f"TLE Loaded (Manual): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})")
            return

        # 2. If Custom Satellite is selected and pasted text has a different valid satellite, auto-adopt its NORAD ID
        if is_custom_sat:
            sat, name, clean_omm, matched_id = self.parse_omm_for_norad(raw, None)
            if sat is not None:
                self.custom_norad_var.set(matched_id)
                self.save_config()
                omm_cache, _ = self.get_cache_files(matched_id)
                self.satellite = sat
                with open(omm_cache, "w", encoding="utf-8") as f:
                    f.write(clean_omm)
                self.tle_status_var.set(
                    f"OMM Loaded (NORAD {matched_id}): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                )
                return

            sat, name, clean_tle, matched_id = self.parse_tle_for_norad(raw, None)
            if sat is not None:
                self.custom_norad_var.set(matched_id)
                self.save_config()
                _, tle_cache = self.get_cache_files(matched_id)
                self.satellite = sat
                with open(tle_cache, "w", encoding="utf-8") as f:
                    f.write(clean_tle)
                self.tle_status_var.set(
                    f"TLE Loaded (NORAD {matched_id}): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                )
                return

        messagebox.showerror(
            "Invalid Orbital Data",
            f"Could not parse valid TLE or OMM JSON for NORAD {norad_id}.\n\n"
            "Make sure you pasted either:\n"
            "• A complete 2-line or 3-line TLE (lines starting with '1 ' and '2 ')\n"
            "• Complete CelesTrak OMM JSON or SatNOGS TLE JSON.",
        )

    def fetch_tle_async(self, force_refresh=False):
        norad_id = self.get_active_norad()
        if not norad_id.isdigit() or int(norad_id) <= 0:
            self.tle_status_var.set("Orbital Data Error: NORAD ID must be numeric.")
            return

        self.save_config()
        self.satellite = None
        self.fetch_token += 1
        token = self.fetch_token
        self.tle_status_var.set(f"Orbital Data: Fetching NORAD {norad_id}...")

        is_six_digit = int(norad_id) >= 100000

        base_gp = "https://" + "celestrak.org" + "/NORAD/elements/gp.php?"
        amateur_url = base_gp + urllib.parse.urlencode({"GROUP": "amateur", "FORMAT": "json"})
        stations_url = base_gp + urllib.parse.urlencode({"GROUP": "stations", "FORMAT": "json"})
        last30_url = base_gp + urllib.parse.urlencode({"GROUP": "last-30-days", "FORMAT": "json"})
        active_url = base_gp + urllib.parse.urlencode({"GROUP": "active", "FORMAT": "json"})
        satnogs_url = "https://" + "db.satnogs.org" + "/api/tle/?" + urllib.parse.urlencode({"norad_cat_id": norad_id, "format": "json"})
        ariss_url = "https://" + "ariss.org" + "/iss.txt"
        amsat_url = "https://" + "amsat.org" + "/tle/dailytle.txt"

        sources = [
            ("CelesTrak Amateur JSON", "json", amateur_url, "group_amateur.json"),
        ]
        if norad_id == "25544":
            sources.insert(0, ("CelesTrak Stations JSON", "json", stations_url, "group_stations.json"))
            sources.append(("ARISS Live TLE", "tle", ariss_url, None))
            sources.append(("AMSAT Daily TLE", "tle", amsat_url, None))
        elif is_six_digit:
            sources.append(("CelesTrak Last-30d JSON", "json", last30_url, "group_last30.json"))
            sources.append(("CelesTrak Active JSON", "json", active_url, "group_active.json"))
            sources.append(("SatNOGS DB API", "json", satnogs_url, None))
        else:
            sources.append(("AMSAT Daily TLE", "tle", amsat_url, None))
            sources.append(("SatNOGS DB API", "json", satnogs_url, None))

        def worker():
            errors = []
            celestrak_timed_out = False
            omm_cache, tle_cache = self.get_cache_files(norad_id)

            for label, fmt, url, grp_cache in sources:
                if token != self.fetch_token:
                    return
                if celestrak_timed_out and "celestrak.org" in url:
                    continue
                try:
                    self.root.after(0, lambda l=label: self.tle_status_var.set(f"Checking {l} for NORAD {norad_id}..."))
                    safe_force = False if grp_cache else force_refresh
                    text, from_grp_cache = self.download_text(url, grp_cache, force_refresh=safe_force, timeout=15)

                    if fmt == "json":
                        sat, name, clean_data, _ = self.parse_omm_for_norad(text, norad_id)
                        cache_target = omm_cache
                    else:
                        sat, name, clean_data, _ = self.parse_tle_for_norad(text, norad_id)
                        cache_target = tle_cache

                    if sat is not None and token == self.fetch_token:
                        self.satellite = sat
                        with open(cache_target, "w", encoding="utf-8") as f:
                            f.write(clean_data)
                        tag = f"{label} - Cached" if from_grp_cache else label
                        self.root.after(
                            0,
                            lambda n=name, t=tag, s=sat: self.tle_status_var.set(
                                f"Loaded ({t}): {n} (Epoch: {s.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                            ),
                        )
                        return
                    else:
                        errors.append(f"{label}: NORAD {norad_id} not in feed")
                except Exception as e:
                    err_str = str(e)
                    if "celestrak.org" in url and "timed out" in err_str.lower():
                        celestrak_timed_out = True
                        errors.append("CelesTrak: IP rate-limited/timed out (wait 2h or switch IP)")
                    else:
                        errors.append(f"{label}: {err_str}")
                    continue

            # Fallback to local single-satellite OMM JSON or TLE cache
            for cache_path, parser in ((omm_cache, self.parse_omm_for_norad), (tle_cache, self.parse_tle_for_norad)):
                if os.path.exists(cache_path) and token == self.fetch_token:
                    try:
                        with open(cache_path, "r", encoding="utf-8") as f:
                            sat, name, _, _ = parser(f.read(), norad_id)
                        if sat is not None:
                            self.satellite = sat
                            self.root.after(
                                0,
                                lambda n=name, s=sat: self.tle_status_var.set(
                                    f"Loaded (Local Cache): {n} (Epoch: {s.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                                ),
                            )
                            return
                    except Exception:
                        pass

            if token == self.fetch_token:
                summary = " | ".join(errors[-2:])
                self.root.after(0, lambda err=summary: self.tle_status_var.set(f"Fetch Error -> {err}"))

        threading.Thread(target=worker, daemon=True).start()

    def toggle_tracking(self):
        if not self.tracking:
            if self.satellite is None:
                messagebox.showwarning("No Orbital Data", "Wait for orbital elements to load or click 'Paste TLE / OMM'.")
                return
            try:
                float(self.lat_var.get())
                float(self.lon_var.get())
                float(self.alt_var.get())
                base_hz = self.get_base_freq_hz()
                if base_hz <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("Invalid Input", "Check that Latitude, Longitude, Elevation, and Frequency are valid numbers.")
                return

            self.save_config()
            self.tracking = True
            self.last_sent_freq = 0
            self.toggle_btn.config(text="Stop OmniRig Tracking")
            threading.Thread(target=self.tracking_loop, daemon=True).start()
        else:
            self.tracking = False
            self.toggle_btn.config(text="Start OmniRig Tracking")

    def tracking_loop(self):
        pythoncom.CoInitialize()
        try:
            omnirig = win32com.client.Dispatch("Omnirig.OmnirigX")
            rig = omnirig.Rig1 if self.rig_var.get() == "Rig 1" else omnirig.Rig2

            rig_type = getattr(rig, "RigType", "Unknown") or "Unknown"
            radio_label = self.radio_var.get().split()[0]
            self.root.after(
                0,
                lambda: self.omnirig_info_var.set(
                    f"Connected: {self.radio_var.get()} via {self.rig_var.get()} ({rig_type})"
                ),
            )

            lat = float(self.lat_var.get())
            lon = float(self.lon_var.get())
            alt = float(self.alt_var.get())
            observer = wgs84.latlon(lat, lon, elevation_m=alt)

            while self.tracking:
                t = self.ts.now()
                difference = self.satellite - observer
                topocentric = difference.at(t)

                alt_deg, az_deg, distance = topocentric.altaz()
                _, _, _, _, _, range_rate = topocentric.frame_latlon_and_rates(observer)

                rr_km_s = range_rate.km_per_s
                if math.isnan(rr_km_s) or math.isnan(alt_deg.degrees):
                    raise ValueError("Orbital propagation returned NaN. Refresh or paste valid elements.")

                base_freq = self.get_base_freq_hz()
                doppler_hz = -base_freq * (rr_km_s / C_KM_S)
                corrected_freq = int(round((base_freq + doppler_hz) / 10.0) * 10)

                self.root.after(
                    0,
                    lambda az=az_deg.degrees, el=alt_deg.degrees, dist=distance.km, rr=rr_km_s, dop=doppler_hz, cf=corrected_freq: (
                        self.az_el_var.set(f"Azimuth: {az:6.1f}°  |   Elevation: {el:5.1f}°"),
                        self.range_rate_var.set(f"Range: {dist:6.1f} km |   Range Rate: {rr:+5.2f} km/s"),
                        self.doppler_var.set(f"Doppler Shift: {dop:+.0f} Hz"),
                        self.rig_freq_var.set(f"{radio_label} VFO-A Target: {cf:,} Hz"),
                    ),
                )

                if corrected_freq != self.last_sent_freq:
                    rig.FreqA = corrected_freq
                    self.last_sent_freq = corrected_freq

                pythoncom.PumpWaitingMessages()
                time.sleep(0.5)

        except Exception as e:
            self.root.after(0, lambda err=e: messagebox.showerror("Tracking Error", f"Stopped tracking:\n{err}"))
            self.tracking = False
            self.root.after(0, lambda: self.toggle_btn.config(text="Start OmniRig Tracking"))
        finally:
            pythoncom.CoUninitialize()


if __name__ == "__main__":
    root = tk.Tk()
    app = SatDopplerApp(root)
    root.mainloop()
