import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import threading
import time
import math
import os
import sys
import json
import urllib.request
import pythoncom
import win32com.client
from skyfield.api import load, wgs84, EarthSatellite

# App Metadata & Constants
APP_NAME = "Satellite Doppler Tracker -> OmniRig"
APP_VERSION = "v1.1.0"
C_KM_S = 299792.458  # Speed of light in km/s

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
    "Custom Satellite (Enter NORAD ID)": {
        "norad": "25544",
        "freqs": {
            "Custom Frequency (MHz)": 145_800_000,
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
    "custom_norad": "25544",
    "freq_label": "145.800 MHz - ISS Voice / SSTV Downlink (FM)",
    "custom_freq_mhz": "145.800000",
}


class SatDopplerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME} ({APP_VERSION})")
        self.root.geometry("510x540")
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
        sat_cb = ttk.Combobox(sat_frame, textvariable=self.sat_choice, values=list(SATELLITES.keys()), state="readonly", width=36)
        sat_cb.grid(row=0, column=1, padx=5, pady=5, sticky="w")
        sat_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_satellite_changed())

        ttk.Label(sat_frame, text="NORAD:").grid(row=0, column=2, padx=3, pady=5, sticky="e")
        self.custom_norad_var = tk.StringVar(value=self.config["custom_norad"])
        self.norad_entry = ttk.Entry(sat_frame, textvariable=self.custom_norad_var, width=8)
        self.norad_entry.grid(row=0, column=3, padx=5, pady=5, sticky="w")

        ttk.Label(sat_frame, text="Downlink:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
        self.freq_choice = tk.StringVar(value=self.config["freq_label"])
        self.freq_cb = ttk.Combobox(sat_frame, textvariable=self.freq_choice, state="readonly", width=48)
        self.freq_cb.grid(row=1, column=1, columnspan=3, padx=5, pady=5, sticky="w")
        self.freq_cb.bind("<<ComboboxSelected>>", lambda _e: self.on_freq_changed())

        ttk.Label(sat_frame, text="Custom (MHz):").grid(row=2, column=0, padx=5, pady=5, sticky="e")
        self.custom_freq_var = tk.StringVar(value=self.config["custom_freq_mhz"])
        self.custom_freq_entry = ttk.Entry(sat_frame, textvariable=self.custom_freq_var, width=16)
        self.custom_freq_entry.grid(row=2, column=1, padx=5, pady=5, sticky="w")

        # 4. Telemetry & Doppler Display Frame
        data_frame = ttk.LabelFrame(self.root, text="Live Orbital & Doppler Telemetry")
        data_frame.pack(fill="x", **pad)

        self.tle_status_var = tk.StringVar(value="TLE Status: Initializing...")
        ttk.Label(data_frame, textvariable=self.tle_status_var, foreground="blue").pack(anchor="w", padx=8, pady=2)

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

        ttk.Button(btn_frame, text="Refresh TLE", command=self.fetch_tle_async).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Paste TLE", command=self.manual_tle_dialog).pack(side="right", padx=5)

        footer = ttk.Label(self.root, text=f"{APP_NAME}  |  Version {APP_VERSION}", foreground="gray")
        footer.pack(side="bottom", pady=(0, 6))

    def get_active_norad(self):
        sat_key = self.sat_choice.get()
        if sat_key == "Custom Satellite (Enter NORAD ID)":
            return self.custom_norad_var.get().strip()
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
        is_custom_sat = sat_key == "Custom Satellite (Enter NORAD ID)"

        if is_custom_sat:
            self.norad_entry.config(state="normal")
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
        self.fetch_tle_async()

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

    def parse_tle_for_norad(self, text, norad_id):
        target_l1 = f"1 {norad_id.zfill(5)}"
        target_l2 = f"2 {norad_id.zfill(5)}"
        lines = [line.strip() for line in text.strip().splitlines() if line.strip()]
        for i in range(len(lines) - 1):
            if lines[i].startswith(target_l1) and lines[i + 1].startswith(target_l2):
                name = lines[i - 1] if i > 0 and not lines[i - 1].startswith(("1 ", "2 ")) else f"NORAD {norad_id}"
                sat = EarthSatellite(lines[i], lines[i + 1], name, self.ts)
                if not math.isnan(sat.epoch.tt):
                    return sat, name, f"{name}\n{lines[i]}\n{lines[i + 1]}"
        return None, None, None

    def get_cache_file(self, norad_id):
        return os.path.join(CACHE_DIR, f"tle_{norad_id}.txt")

    def manual_tle_dialog(self):
        norad_id = self.get_active_norad()
        if not norad_id.isdigit():
            messagebox.showerror("Invalid NORAD ID", "Enter a numeric NORAD ID first.")
            return
        raw = simpledialog.askstring(
            "Paste TLE",
            f"Paste the 2 or 3 lines of TLE data for NORAD {norad_id}:",
            parent=self.root,
        )
        if not raw:
            return
        sat, name, clean_tle = self.parse_tle_for_norad(raw, norad_id)
        if sat is not None:
            self.satellite = sat
            with open(self.get_cache_file(norad_id), "w", encoding="utf-8") as f:
                f.write(clean_tle)
            self.tle_status_var.set(f"TLE Loaded (Manual): {name} (Epoch: {sat.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})")
        else:
            messagebox.showerror("Invalid TLE", f"Could not find valid NORAD {norad_id} lines ('1 {norad_id.zfill(5)}' and '2 {norad_id.zfill(5)}').")

    def fetch_tle_async(self):
        norad_id = self.get_active_norad()
        if not norad_id.isdigit():
            self.tle_status_var.set("TLE Error: NORAD ID must be numeric.")
            return

        self.save_config()
        self.satellite = None
        self.fetch_token += 1
        token = self.fetch_token
        self.tle_status_var.set(f"TLE Status: Fetching NORAD {norad_id}...")

        sources = [
            ("AMSAT Daily TLE", "https://amsat.org" + "/tle/dailytle.txt"),
            ("AMSAT NASA Bare", "https://amsat.org" + "/amsat/ftp/keps/current/nasabare.txt"),
            ("CelesTrak GP", f"https://celestrak.org{norad_id}&FORMAT=TLE"),
        ]
        if norad_id == "25544":
            sources.insert(2, ("ARISS Live TLE", "https://ariss.org" + "/iss.txt"))

        def worker():
            last_err = "Unknown error"
            for label, url in sources:
                if token != self.fetch_token:
                    return
                try:
                    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
                    with urllib.request.urlopen(req, timeout=10) as resp:
                        text = resp.read().decode("utf-8", errors="ignore")
                    sat, name, clean_tle = self.parse_tle_for_norad(text, norad_id)
                    if sat is not None and token == self.fetch_token:
                        self.satellite = sat
                        with open(self.get_cache_file(norad_id), "w", encoding="utf-8") as f:
                            f.write(clean_tle)
                        self.root.after(
                            0,
                            lambda n=name, l=label, s=sat: self.tle_status_var.set(
                                f"TLE Loaded ({l}): {n} (Epoch: {s.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                            ),
                        )
                        return
                    else:
                        last_err = f"{label} did not contain NORAD {norad_id}"
                except Exception as e:
                    last_err = f"{label}: {e}"
                    continue

            cache_path = self.get_cache_file(norad_id)
            if os.path.exists(cache_path) and token == self.fetch_token:
                try:
                    with open(cache_path, "r", encoding="utf-8") as f:
                        sat, name, _ = self.parse_tle_for_norad(f.read(), norad_id)
                    if sat is not None:
                        self.satellite = sat
                        self.root.after(
                            0,
                            lambda n=name, s=sat: self.tle_status_var.set(
                                f"TLE Loaded (Cached): {n} (Epoch: {s.epoch.utc_strftime('%Y-%m-%d %H:%M UTC')})"
                            ),
                        )
                        return
                except Exception:
                    pass

            if token == self.fetch_token:
                self.root.after(0, lambda err=last_err: self.tle_status_var.set(f"TLE Error: {err}"))

        threading.Thread(target=worker, daemon=True).start()

    def toggle_tracking(self):
        if not self.tracking:
            if self.satellite is None:
                messagebox.showwarning("No TLE", "Wait for a valid TLE to load or click 'Paste TLE'.")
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
                    raise ValueError("Orbital propagation returned NaN. Refresh or paste a valid TLE.")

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
