# spectrometer_ph_do2_hr6.py
# Acquires spectra from an Ocean Optics HR6 high-resolution spectrometer.
# Lets the user choose pH or DO2 mode, enter a measurement value,
# and accumulates spectra into a single CSV file:
#   - Each acquisition adds two columns: wavelength | intensity
#   - The column header is the pH or DO2 value entered by the user
#
# CSV structure:
#   pH 7.40 | pH 7.40 | pH 6.10 | pH 6.10 | ...
#   wl[0]   | int[0]  | wl[0]   | int[0]  | ...
#   wl[1]   | int[1]  | ...
#
# HR6-specific notes:
#   - Integration-time bounds below are conservative generic defaults
#     (1 ms – 10 s), NOT confirmed HR6 datasheet values — if the device
#     rejects a value outside its real range, set_integration_ms() will
#     catch the error and report it in the status bar rather than crash.
#     Tighten MIN_INTEGRATION_US / MAX_INTEGRATION_US once you know the
#     actual bounds for this unit.
#   - If more than one Ocean Optics device is connected, the worker
#     preferentially selects the one identifying as an HR6.
#
# Auto-acquire (v3):
#   - Each auto-acquire run saves every spectrum to its own CSV inside
#     <save folder>/<YYYY-MM-DD of run start>/
#   - Each CSV starts with '# key,value' metadata lines (acquisition time,
#     integration time, averages, dark subtraction, mode, value), then
#     'wavelength_nm,intensity' columns. Read with pandas:
#       pd.read_csv(path, comment="#")
#   - index.csv in the same folder lists every file with its metadata.
#
# Reuses from spectrometer_interface_v2.py:
#   - SpectrumWorker  (threaded streaming, dark subtraction, averaging)
#   - MplCanvas       (blitted live plot with snapshot overlay)

######################

import os
import sys
import time
import threading
import traceback
from datetime import datetime

import numpy as np
from PyQt5 import QtCore, QtWidgets
from PyQt5.QtCore import Qt
from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure

import seabreeze
seabreeze.use('pyseabreeze')
import seabreeze.spectrometers as sb


# ──────────────────────────────────────────────────────────────────────────────
# HR6 device registration patch
# ──────────────────────────────────────────────────────────────────────────────
# HR6 support (VID 0x0999 / PID 0x1006) landed in python-seabreeze very
# recently (upstream PR #267). If the installed `seabreeze` package predates
# that, pyseabreeze's USB transport will silently skip the device in
# list_devices() — it isn't in its model registry, so it isn't "detected",
# no matter how correct the Windows driver is.
#
# Rather than depend on a specific installed version, we register the device
# ourselves at import time, mirroring the sibling OBP2-family spectrometers
# (ST/SR2/SR4/SR6/HR2/HR4) that share the same protocol and USB vendor ID.
# There's no official datasheet for the HR6 (see upstream issue #224), so
# the integration-time/pixel-count values below are inherited from HR4 as
# the closest same-family sibling — confirm/adjust once you have real specs.
#
# If your installed seabreeze version already ships native HR6 support,
# this block detects that and does nothing.
def _ensure_hr6_registered():
    try:
        from seabreeze.pyseabreeze.devices import HR6  # noqa: F401
        return  # native support already present — nothing to do
    except ImportError:
        pass

    try:
        from seabreeze.pyseabreeze.devices import (
            SeaBreezeDevice, EndPointMap, DarkPixelIndices, TriggerMode,
        )
        from seabreeze.pyseabreeze.protocol import OBP2Protocol
        from seabreeze.pyseabreeze.transport import USBTransport
        from seabreeze.pyseabreeze import features as sbf

        class HR6(SeaBreezeDevice):
            model_name = "HR6"

            # communication config
            transport = (USBTransport,)
            usb_vendor_id = 0x0999
            usb_product_id = 0x1006
            usb_endpoint_map = EndPointMap(ep_out=0x01, highspeed_in=0x81)
            usb_protocol = OBP2Protocol

            # spectrometer config — copied from HR4 (same family, no HR6
            # datasheet available); adjust if you learn the real values
            dark_pixel_indices = DarkPixelIndices.from_ranges()
            integration_time_min = 3800       # 3.8 ms
            integration_time_max = 10_000_000  # 10 s
            integration_time_base = 1
            spectrum_num_pixel = 3648
            spectrum_raw_length = (3648 * 2) + 32
            spectrum_max_value = 65535
            trigger_modes = TriggerMode.supported("OBP_NORMAL")

            # features — reuse HR4's feature implementation since it's the
            # closest sibling on the same protocol
            feature_classes = (sbf.spectrometer.SeaBreezeSpectrometerFeatureHR4,)

        # class registration happens automatically via pyseabreeze's metaclass
    except Exception as e:
        # Don't crash the app if the internal API shape has changed —
        # surface it clearly instead so it's obvious detection will fail.
        print(f"[HR6 patch] Could not register HR6 device class: {e}")


_ensure_hr6_registered()


# ──────────────────────────────────────────────────────────────────────────────
# SpectrumWorker  (adapted for HR6: integration-time bounds and device
# selection)
# ──────────────────────────────────────────────────────────────────────────────
class SpectrumWorker(QtCore.QObject):
    spectrumReady       = QtCore.pyqtSignal(np.ndarray, np.ndarray, float, dict)
    deviceStatus        = QtCore.pyqtSignal(str)

    # Conservative generic integration-time bounds (microseconds) — NOT
    # confirmed HR6 datasheet values, just safe defaults. Update these once
    # you've confirmed the actual min/max for this unit.
    MIN_INTEGRATION_US = 1_000        # 1 ms
    MAX_INTEGRATION_US = 10_000_000   # 10 s

    def __init__(self, parent=None):
        super().__init__(parent)
        self._device               = None
        self._running              = False
        self._lock                 = threading.Lock()
        self._io_lock              = threading.RLock()
        self._integration_time_us  = 200_000
        self._apply_dark_sub       = True
        self._dark                 = None
        self._avg_window           = 1
        self._pause_once           = False
        self._max_emission_rate    = 50.0
        self._last_emit_time       = 0.0

    # ── device ────────────────────────────────────────────────────────────────
    @QtCore.pyqtSlot()
    def connect_device(self):
        try:
            with self._io_lock:
                devs = sb.list_devices()
                if not devs:
                    self.deviceStatus.emit("No devices found")
                    return False
                if self._device is None:
                    # Prefer a unit that identifies as an HR6 if several
                    # Ocean Optics devices are connected at once.
                    hr6_devs = [d for d in devs if "HR6" in getattr(d, "model", "")]
                    chosen = hr6_devs[0] if hr6_devs else devs[0]
                    self._device = sb.Spectrometer(chosen)

                    if not hr6_devs:
                        self.deviceStatus.emit(
                            f"Warning: no HR6 detected — using {getattr(chosen, 'model', 'unknown')}"
                        )
                    elif len(devs) > 1:
                        self.deviceStatus.emit(
                            f"Multiple devices found — selected HR6 (SN {getattr(chosen, 'serial_number', '?')})"
                        )

                    # Clamp any previously configured integration time to
                    # what this device can actually accept.
                    self._integration_time_us = max(
                        self.MIN_INTEGRATION_US,
                        min(self._integration_time_us, self.MAX_INTEGRATION_US),
                    )
                    self._device.integration_time_micros(self._integration_time_us)

                model  = getattr(self._device, "model", "unknown")
                serial = getattr(self._device, "serial_number", "?")
                self.deviceStatus.emit(
                    f"Connected — {model} (SN {serial}) — IT: {self._integration_time_us // 1000} ms"
                )
                return True
        except Exception as e:
            self._device = None
            self.deviceStatus.emit(f"Connect error: {e}")
            return False

    @QtCore.pyqtSlot()
    def disconnect_device(self):
        try:
            with self._io_lock:
                if self._device is not None:
                    self._device.close()
        except Exception:
            pass
        finally:
            self._device = None
            self.deviceStatus.emit("Disconnected")

    # ── setters ───────────────────────────────────────────────────────────────
    @QtCore.pyqtSlot(int)
    def set_integration_ms(self, ms: int):
        # Enforce the configured HR6 bounds rather than the generic 10 us floor.
        us = max(self.MIN_INTEGRATION_US, min(int(ms) * 1000, self.MAX_INTEGRATION_US))
        with self._lock:
            self._integration_time_us = us
        try:
            with self._io_lock:
                if self._device is not None:
                    self._device.integration_time_micros(us)
        except Exception as e:
            self.deviceStatus.emit(f"Set IT error: {e}")

    @QtCore.pyqtSlot(bool)
    def set_apply_dark_sub(self, enabled: bool):
        with self._lock: self._apply_dark_sub = bool(enabled)

    @QtCore.pyqtSlot(int)
    def set_avg_window(self, n: int):
        with self._lock: self._avg_window = max(1, int(n))

    @QtCore.pyqtSlot()
    def capture_dark(self):
        if self._device is None:
            self.deviceStatus.emit("No device for dark capture")
            return
        try:
            self._pause_once = True
            with self._io_lock:
                intens = self._device.intensities()
            with self._lock:
                self._dark = intens.copy()
            self.deviceStatus.emit("Dark captured")
        except Exception as e:
            self.deviceStatus.emit(f"Dark capture error: {e}")

    @QtCore.pyqtSlot()
    def clear_dark(self):
        with self._lock:
            self._dark = None
        self.deviceStatus.emit("Dark cleared")

    # ── streaming ─────────────────────────────────────────────────────────────
    @QtCore.pyqtSlot()
    def start(self):
        if self._running:
            return
        self._running = True
        if self._device is None:
            self.connect_device()
        threading.Thread(target=self._loop, daemon=True).start()
        self.deviceStatus.emit("Streaming started")

    @QtCore.pyqtSlot()
    def stop(self):
        self._running = False
        self.deviceStatus.emit("Streaming stopped")

    def _loop(self):
        wl = None
        while self._running:
            try:
                if self._device is None:
                    if not self.connect_device():
                        time.sleep(0.25)
                        continue
                if self._pause_once:
                    self._pause_once = False
                    time.sleep(0.01)

                with self._lock:
                    apply_dark = self._apply_dark_sub
                    dark       = None if self._dark is None else self._dark.copy()
                    avgN       = self._avg_window
                    it_us      = self._integration_time_us

                with self._io_lock:
                    if wl is None:
                        wl = self._device.wavelengths()
                    if avgN <= 1:
                        intens = self._device.intensities()
                    else:
                        acc = None
                        for _ in range(avgN):
                            arr = self._device.intensities()
                            acc = arr.astype(np.float64) if acc is None else acc + arr
                        intens = (acc / float(avgN)).astype(np.float64)

                dark_applied = bool(apply_dark and dark is not None and dark.shape == intens.shape)
                if dark_applied:
                    intens = intens - dark
                    intens[intens < 0] = 0

                ts = time.time()
                min_interval = 1.0 / self._max_emission_rate
                elapsed = ts - self._last_emit_time
                if elapsed < min_interval:
                    time.sleep(min_interval - elapsed)
                    ts = time.time()

                meta = {
                    "integration_us":       it_us,
                    "apply_dark_sub":       apply_dark,
                    "dark_applied":         dark_applied,
                    "averages":             avgN,
                }
                self.spectrumReady.emit(wl, intens, ts, meta)
                self._last_emit_time = ts

            except Exception as e:
                self.deviceStatus.emit(f"I/O error, retrying: {e}")
                self.disconnect_device()
                time.sleep(0.1)

        self.disconnect_device()


# ──────────────────────────────────────────────────────────────────────────────
# MplCanvas  (blitting fixed so snapshots follow y-scale changes)
# ──────────────────────────────────────────────────────────────────────────────
class MplCanvas(FigureCanvas):
    """
    Live spectrum plot with snapshot overlays.

    When snapshots are shown, the live line is drawn with blitting: the
    axes (snapshots, grid, labels) are rendered once into a cached
    background and only the live line is redrawn on top each frame.
    The cached background is refreshed on every full draw (via
    'draw_event') and invalidated whenever the axis limits change, so
    snapshots always follow the current scale.
    """

    def __init__(self, parent=None, max_fps=20):
        self.fig = Figure(figsize=(6, 4), dpi=100)
        self.ax  = self.fig.add_subplot(111)
        super().__init__(self.fig)
        self.setParent(parent)

        self.ax.set_xlabel("Wavelength (nm)")
        self.ax.set_ylabel("Intensity (a.u.)")
        self._live_line      = None
        self._x_fixed        = False
        self._last_draw_t    = 0.0
        self._frame_interval = 1.0 / float(max_fps)
        self._autoscale_y    = True
        self._manual_y       = False
        self._ymin           = None
        self._ymax           = None
        self._snap_lines     = []
        self._use_blitting   = False
        self._background     = None
        self._base_fps       = max_fps
        self._ymax_callback  = None

        self.mpl_connect('scroll_event', self.on_scroll)
        self.mpl_connect('draw_event', self._on_draw)

    # ── redraw helpers ────────────────────────────────────────────────────────
    def _on_draw(self, event):
        """After every full draw, cache the background for blitting."""
        if self._use_blitting and self._live_line is not None:
            self._background = self.copy_from_bbox(self.ax.bbox)
            self.ax.draw_artist(self._live_line)
        else:
            self._background = None

    def _full_redraw(self):
        """Redraw everything (snapshots included) at the current limits."""
        self._background = None
        self.draw_idle()

    def _set_blitting(self, enabled: bool):
        if enabled == self._use_blitting:
            return
        self._use_blitting = enabled
        if self._live_line is not None:
            self._live_line.set_animated(enabled)
        self._full_redraw()

    # ── y-axis control ────────────────────────────────────────────────────────
    def set_autoscale_y(self, enabled: bool):
        self._autoscale_y = bool(enabled)
        if enabled:
            self._manual_y = False
        self._full_redraw()

    def set_manual_y(self, enabled: bool, ymin=None, ymax=None):
        self._manual_y = bool(enabled)
        if enabled and ymin is not None and ymax is not None:
            if ymax <= ymin:
                ymax = ymin + 1.0
            self._ymin, self._ymax = float(ymin), float(ymax)
            self.ax.set_ylim(self._ymin, self._ymax)
        self._full_redraw()

    def reset_y(self):
        self._manual_y    = False
        self._autoscale_y = True
        self._full_redraw()

    # ── live data ─────────────────────────────────────────────────────────────
    def plot_live(self, wl, inten):
        if not self._x_fixed:
            self.ax.set_xlim(float(wl[0]), float(wl[-1]))
            self._x_fixed = True

        num_snaps = len(self._snap_lines)
        if num_snaps > 0:
            effective_fps = max(5.0, self._base_fps - num_snaps * 2.5)
            self._frame_interval = 1.0 / effective_fps
        else:
            self._frame_interval = 1.0 / float(self._base_fps)

        if self._live_line is None:
            (self._live_line,) = self.ax.plot(wl, inten, lw=1, label="Live")
            self._live_line.set_animated(self._use_blitting)
        else:
            self._live_line.set_ydata(inten)
        self._set_blitting(num_snaps > 0)

        old_ylim = self.ax.get_ylim()
        if self._manual_y:
            self.ax.set_ylim(self._ymin, self._ymax)
        elif self._autoscale_y:
            ymin  = 0.0 if np.amin(inten) >= 0 else float(np.amin(inten))
            ymax  = float(np.amax(inten))
            if ymax <= ymin: ymax = ymin + 1.0
            margin = 0.05 * (ymax - ymin)
            self.ax.set_ylim(ymin - margin, ymax + margin)
        if old_ylim != self.ax.get_ylim():
            self._background = None   # scale changed → snapshots must be re-rendered

        now = time.time()
        if now - self._last_draw_t >= self._frame_interval:
            if self._use_blitting and self._background is not None:
                self.restore_region(self._background)
                self.ax.draw_artist(self._live_line)
                self.blit(self.ax.bbox)
            else:
                self.draw_idle()      # full draw; _on_draw re-caches the background
            self._last_draw_t = now

    # ── snapshots ─────────────────────────────────────────────────────────────
    def add_snapshot(self, wl, inten, label: str):
        (line,) = self.ax.plot(wl, inten, lw=1, alpha=0.9, label=label)
        self._snap_lines.append(line)
        self._refresh_legend()
        self._set_blitting(True)
        self._full_redraw()

    def clear_snapshots(self):
        for ln in self._snap_lines:
            try: ln.remove()
            except Exception: pass
        self._snap_lines.clear()
        self._refresh_legend()
        self._frame_interval = 1.0 / float(self._base_fps)
        self._set_blitting(False)
        self._full_redraw()

    def _refresh_legend(self):
        handles, labels = self.ax.get_legend_handles_labels()
        if len(labels) > 1:
            self.ax.legend(loc="best", frameon=False)
        else:
            leg = self.ax.get_legend()
            if leg: leg.remove()

    def set_ymax_callback(self, cb):
        self._ymax_callback = cb

    def on_scroll(self, event):
        if event.inaxes != self.ax:
            return
        ymin, ymax = self.ax.get_ylim()
        step = (ymax - ymin) * 0.05
        if event.button == 'up':
            ymax += step
        else:
            ymax = max(ymin + 0.01, ymax - step)
        self._ymax, self._ymin = ymax, ymin
        self._manual_y    = True
        self._autoscale_y = False
        self.ax.set_ylim(ymin, ymax)
        self._full_redraw()
        if self._ymax_callback:
            self._ymax_callback(ymin, ymax)


# ──────────────────────────────────────────────────────────────────────────────
# Main window
# ──────────────────────────────────────────────────────────────────────────────
class SpectrometerApp(QtWidgets.QMainWindow):
    """
    Main application window.

    Left side  → live spectrum plot (MplCanvas)
    Right side → three-tab control panel
        Tab 1: Acquisition  (mode, value, acquire, save)
        Tab 2: Analysis     (calibration curve, prediction)
        Tab 3: Device       (integration time, averaging, dark)
    """

    def __init__(self):
        super().__init__()
        self.setWindowTitle("HR6 Spectrometer — pH / DO₂ Acquisition")
        self.resize(1100, 650)

        # ── internal state ────────────────────────────────────────────────────
        self._wl_static  = None   # wavelength array (fixed after first frame)
        self._last_int   = None   # most recent intensity array
        self._last_meta  = None
        self._last_time  = None
        self._last_status_update = 0.0

        # accumulated spectra: list of dict {header, wl, inten}
        self._acquisitions: list[dict] = []

        # ── auto-acquire state ────────────────────────────────────────────────
        self._auto_timer          = QtCore.QTimer(self)
        self._auto_countdown_timer = QtCore.QTimer(self)
        self._auto_timer.setSingleShot(False)
        self._auto_countdown_timer.setSingleShot(False)
        self._auto_countdown_timer.setInterval(1000)   # 1 s ticks
        self._auto_remaining_s    = 0
        self._auto_run_dir        = None   # folder of the current auto-acquire run
        self._auto_count          = 0      # spectra saved in the current run
        self._auto_timer.timeout.connect(self._auto_acquire_tick)
        self._auto_countdown_timer.timeout.connect(self._auto_countdown_tick)

        # ── worker thread (must exist before _build_ui connects buttons) ──────
        self.thread = QtCore.QThread(self)
        self.worker = SpectrumWorker()
        self.worker.moveToThread(self.thread)
        self.thread.start()

        self.worker.spectrumReady.connect(self.on_spectrum)
        self.worker.deviceStatus.connect(self.on_device_status)

        # ── build UI ──────────────────────────────────────────────────────────
        self._build_ui()

        # auto-connect on startup
        QtCore.QTimer.singleShot(300, self.worker.connect_device)

    # ── UI construction ───────────────────────────────────────────────────────
    def _build_ui(self):
        central = QtWidgets.QWidget()
        self.setCentralWidget(central)
        root = QtWidgets.QHBoxLayout(central)
        root.setContentsMargins(8, 8, 8, 8)
        root.setSpacing(10)

        # ── left: live plot ───────────────────────────────────────────────────
        self.canvas = MplCanvas(self)
        root.addWidget(self.canvas, stretch=5)

        # ── right: tabs ───────────────────────────────────────────────────────
        tabs = QtWidgets.QTabWidget()
        tabs.setFixedWidth(300)
        root.addWidget(tabs, stretch=0)

        tabs.addTab(self._build_acquisition_tab(), "Acquisition")
        tabs.addTab(self._build_analysis_tab(),   "Analysis")
        tabs.addTab(self._build_device_tab(),      "Device")

    # ── Acquisition tab ───────────────────────────────────────────────────────
    def _build_acquisition_tab(self):
        w    = QtWidgets.QWidget()
        form = QtWidgets.QFormLayout(w)
        form.setContentsMargins(10, 10, 10, 10)
        form.setSpacing(8)

        # Status label
        self.lbl_status = QtWidgets.QLabel("Status: —")
        self.lbl_status.setWordWrap(True)
        form.addRow(self.lbl_status)

        form.addRow(_sep())

        # ── mode selector ─────────────────────────────────────────────────────
        mode_row = QtWidgets.QHBoxLayout()
        self.rb_ph  = QtWidgets.QRadioButton("pH")
        self.rb_do2 = QtWidgets.QRadioButton("DO₂")
        self.rb_ph.setChecked(True)
        mode_row.addWidget(self.rb_ph)
        mode_row.addWidget(self.rb_do2)
        mode_row.addStretch()
        form.addRow("Mode:", mode_row)

        # ── value input ───────────────────────────────────────────────────────
        self.spin_value = QtWidgets.QDoubleSpinBox()
        self.spin_value.setDecimals(3)
        self.spin_value.setRange(0.0, 1000.0)
        self.spin_value.setValue(7.0)
        self.spin_value.setSingleStep(0.1)
        form.addRow("Value:", self.spin_value)

        # update label when mode changes
        self.rb_ph.toggled.connect(self._update_value_label)
        self._update_value_label()

        form.addRow(_sep())

        # ── acquire button ────────────────────────────────────────────────────
        self.btn_acquire = QtWidgets.QPushButton("⚡  Acquire spectrum")
        self.btn_acquire.setMinimumHeight(36)
        self.btn_acquire.clicked.connect(self.acquire_spectrum)
        form.addRow(self.btn_acquire)

        # acquisition counter
        self.lbl_count = QtWidgets.QLabel("Spectra acquired: 0")
        self.lbl_count.setStyleSheet("color: gray; font-size: 11px;")
        form.addRow(self.lbl_count)

        # snapshot overlay toggle
        self.chk_overlay = QtWidgets.QCheckBox("Show acquired spectra on plot")
        self.chk_overlay.setChecked(True)
        form.addRow(self.chk_overlay)

        form.addRow(_sep())

        # ── auto-acquire ──────────────────────────────────────────────────────
        interval_row = QtWidgets.QHBoxLayout()
        self.spin_interval = QtWidgets.QSpinBox()
        self.spin_interval.setRange(1, 86400)
        self.spin_interval.setValue(300)
        self.spin_interval.setSuffix(" s")
        self.spin_interval.setToolTip("Interval between automatic acquisitions (seconds)")
        interval_row.addWidget(QtWidgets.QLabel("Every"))
        interval_row.addWidget(self.spin_interval)
        form.addRow("Auto-acquire:", interval_row)

        auto_btn_row = QtWidgets.QHBoxLayout()
        self.btn_auto_start = QtWidgets.QPushButton("▶  Start auto")
        self.btn_auto_stop  = QtWidgets.QPushButton("■  Stop auto")
        self.btn_auto_stop.setEnabled(False)
        auto_btn_row.addWidget(self.btn_auto_start)
        auto_btn_row.addWidget(self.btn_auto_stop)
        form.addRow(auto_btn_row)

        self.lbl_auto_status = QtWidgets.QLabel("Auto-acquire: off")
        self.lbl_auto_status.setStyleSheet("color: gray; font-size: 11px;")
        form.addRow(self.lbl_auto_status)

        folder_row = QtWidgets.QHBoxLayout()
        self.le_auto_dir = QtWidgets.QLineEdit(_default_auto_dir())
        self.le_auto_dir.setToolTip(
            "Auto-acquired spectra are saved in a sub-folder of this folder,\n"
            "named by the date the run started (YYYY-MM-DD)."
        )
        btn_browse = QtWidgets.QPushButton("…")
        btn_browse.setFixedWidth(28)
        btn_browse.clicked.connect(self._browse_auto_dir)
        folder_row.addWidget(self.le_auto_dir)
        folder_row.addWidget(btn_browse)
        form.addRow("Save to:", folder_row)

        self.btn_auto_start.clicked.connect(self.start_auto_acquire)
        self.btn_auto_stop.clicked.connect(self.stop_auto_acquire)

        form.addRow(_sep())

        # ── file name ─────────────────────────────────────────────────────────
        self.le_filename = QtWidgets.QLineEdit("spectra")
        self.le_filename.setPlaceholderText("base filename")
        form.addRow("Filename:", self.le_filename)

        # ── save / clear ──────────────────────────────────────────────────────
        save_row = QtWidgets.QHBoxLayout()
        self.btn_save  = QtWidgets.QPushButton("💾  Save CSV")
        self.btn_clear = QtWidgets.QPushButton("🗑  Clear all")
        save_row.addWidget(self.btn_save)
        save_row.addWidget(self.btn_clear)
        form.addRow(save_row)

        self.btn_save.clicked.connect(self.save_csv)
        self.btn_clear.clicked.connect(self.clear_acquisitions)

        form.addRow(_sep())

        # ── Y-axis controls ───────────────────────────────────────────────────
        self.chk_autoscale = QtWidgets.QCheckBox("Auto-scale Y")
        self.chk_autoscale.setChecked(True)
        self.chk_autoscale.toggled.connect(self.canvas.set_autoscale_y)
        form.addRow(self.chk_autoscale)

        y_row = QtWidgets.QHBoxLayout()
        self.spin_ymin = QtWidgets.QDoubleSpinBox()
        self.spin_ymax = QtWidgets.QDoubleSpinBox()
        for sp in (self.spin_ymin, self.spin_ymax):
            sp.setDecimals(1); sp.setRange(-1e9, 1e9); sp.setSingleStep(100)
        self.spin_ymin.setPrefix("Min ")
        self.spin_ymax.setPrefix("Max ")
        y_row.addWidget(self.spin_ymin); y_row.addWidget(self.spin_ymax)
        form.addRow(y_row)

        y_btn_row = QtWidgets.QHBoxLayout()
        btn_apply_y = QtWidgets.QPushButton("Apply Y"); btn_apply_y.clicked.connect(self._apply_y)
        btn_reset_y = QtWidgets.QPushButton("Reset Y");  btn_reset_y.clicked.connect(self._reset_y)
        y_btn_row.addWidget(btn_apply_y); y_btn_row.addWidget(btn_reset_y)
        form.addRow(y_btn_row)

        self.canvas.set_ymax_callback(self._sync_y_spinboxes)

        return w

    # ── Device tab ────────────────────────────────────────────────────────────
    def _build_device_tab(self):
        w    = QtWidgets.QWidget()
        form = QtWidgets.QFormLayout(w)
        form.setContentsMargins(10, 10, 10, 10)
        form.setSpacing(8)

        # connect / start / stop
        btn_row = QtWidgets.QHBoxLayout()
        btn_connect = QtWidgets.QPushButton("Connect")
        btn_start   = QtWidgets.QPushButton("Start")
        btn_stop    = QtWidgets.QPushButton("Stop")
        btn_row.addWidget(btn_connect)
        btn_row.addWidget(btn_start)
        btn_row.addWidget(btn_stop)
        form.addRow(btn_row)

        btn_connect.clicked.connect(self.worker.connect_device)
        btn_start.clicked.connect(self.worker.start)
        btn_stop.clicked.connect(self.worker.stop)

        # integration time — generic conservative range; tighten once the
        # HR6's actual datasheet bounds are confirmed
        self.spin_it = QtWidgets.QSpinBox()
        self.spin_it.setRange(1, 10_000)
        self.spin_it.setValue(200)
        self.spin_it.setSuffix(" ms")
        self.spin_it.setToolTip("HR6 integration time — device will reject values outside its real range")
        self.spin_it.valueChanged.connect(self.worker.set_integration_ms)
        form.addRow("Integration time:", self.spin_it)

        # averages
        self.spin_avg = QtWidgets.QSpinBox()
        self.spin_avg.setRange(1, 100); self.spin_avg.setValue(1)
        self.spin_avg.valueChanged.connect(self.worker.set_avg_window)
        form.addRow("Averages:", self.spin_avg)

        form.addRow(_sep())

        # dark capture
        dark_row = QtWidgets.QHBoxLayout()
        btn_cap_dark = QtWidgets.QPushButton("Capture dark")
        btn_clr_dark = QtWidgets.QPushButton("Clear dark")
        dark_row.addWidget(btn_cap_dark); dark_row.addWidget(btn_clr_dark)
        form.addRow(dark_row)

        btn_cap_dark.clicked.connect(self.worker.capture_dark)
        btn_clr_dark.clicked.connect(self.worker.clear_dark)

        self.chk_apply_dark = QtWidgets.QCheckBox("Apply dark subtraction")
        self.chk_apply_dark.setChecked(True)
        self.chk_apply_dark.toggled.connect(self.worker.set_apply_dark_sub)
        form.addRow(self.chk_apply_dark)

        form.addRow(_sep())

        lbl = QtWidgets.QLabel(
            "Tips: capture dark with shutter closed, then tick "
            "'Apply dark subtraction'. All device I/O is serialised."
        )
        lbl.setWordWrap(True)
        lbl.setStyleSheet("color: gray; font-size: 10px;")
        form.addRow(lbl)

        return w

    # ── Slots ─────────────────────────────────────────────────────────────────
    @QtCore.pyqtSlot(np.ndarray, np.ndarray, float, dict)
    def on_spectrum(self, wl, inten, ts, meta):
        if self._wl_static is None:
            self._wl_static = wl
        self._last_int  = inten
        self._last_meta = meta
        self._last_time = ts
        self.canvas.plot_live(self._wl_static, inten)

        now = time.time()
        if now - self._last_status_update >= 0.1:
            t = datetime.fromtimestamp(ts).strftime('%H:%M:%S')
            self.statusBar().showMessage(
                f"{t}  IT={meta['integration_us']//1000} ms  "
                f"avg={meta['averages']}  "
                f"dark={'on' if meta['apply_dark_sub'] else 'off'}"
            )
            self._last_status_update = now

    @QtCore.pyqtSlot(str)
    def on_device_status(self, text: str):
        self.lbl_status.setText(f"Status: {text}")

    # ── Acquisition logic ─────────────────────────────────────────────────────
    def _update_value_label(self):
        mode = "pH" if self.rb_ph.isChecked() else "DO₂"
        if mode == "pH":
            self.spin_value.setRange(0.0, 14.0)
            self.spin_value.setSuffix("")
        else:
            self.spin_value.setRange(0.0, 100.0)
            self.spin_value.setSuffix(" %")

    def acquire_spectrum(self):
        """Capture the current live spectrum and store it with its label."""
        if self._wl_static is None or self._last_int is None:
            QtWidgets.QMessageBox.information(self, "Acquire", "No spectrum available yet.")
            return None

        mode  = "pH"  if self.rb_ph.isChecked() else "DO2"
        value = self.spin_value.value()
        label = f"{mode} {value:.3f}"

        wl    = self._wl_static.copy()
        inten = self._last_int.copy()

        rec = {
            "header": label, "wl": wl, "inten": inten,
            "mode": mode, "value": value,
            "time": self._last_time if self._last_time is not None else time.time(),
            "meta": dict(self._last_meta or {}),
        }
        self._acquisitions.append(rec)

        # overlay on plot if requested
        if self.chk_overlay.isChecked():
            ts_str = datetime.now().strftime("%H:%M:%S")
            self.canvas.add_snapshot(wl, inten, f"{label} ({ts_str})")

        n = len(self._acquisitions)
        self.lbl_count.setText(f"Spectra acquired: {n}")
        self.statusBar().showMessage(f"Acquired spectrum #{n}: {label}", 3000)
        return rec

    def start_auto_acquire(self):
        """Start periodic automatic acquisition at the configured interval."""
        base = self.le_auto_dir.text().strip() or _default_auto_dir()
        run_dir = os.path.join(base, datetime.now().strftime("%Y-%m-%d"))
        try:
            os.makedirs(run_dir, exist_ok=True)
        except OSError as e:
            QtWidgets.QMessageBox.critical(
                self, "Auto-acquire", f"Cannot create save folder:\n{run_dir}\n\n{e}"
            )
            return
        self._auto_run_dir = run_dir
        self._auto_count   = 0
        self.le_auto_dir.setEnabled(False)
        self.statusBar().showMessage(f"Auto-acquire saving to {run_dir}", 6000)

        interval_s = self.spin_interval.value()
        self._auto_remaining_s = interval_s
        self._auto_timer.setInterval(interval_s * 1000)
        self._auto_timer.start()
        self._auto_countdown_timer.start()
        self.btn_auto_start.setEnabled(False)
        self.btn_auto_stop.setEnabled(True)
        self.spin_interval.setEnabled(False)
        self._update_auto_label()

    def stop_auto_acquire(self):
        """Stop periodic automatic acquisition."""
        self._auto_timer.stop()
        self._auto_countdown_timer.stop()
        self.btn_auto_start.setEnabled(True)
        self.btn_auto_stop.setEnabled(False)
        self.spin_interval.setEnabled(True)
        self.le_auto_dir.setEnabled(True)
        if self._auto_run_dir:
            self.statusBar().showMessage(
                f"Auto-acquire stopped — {self._auto_count} spectra saved in {self._auto_run_dir}", 8000
            )
        self.lbl_auto_status.setText("Auto-acquire: off")
        self.lbl_auto_status.setStyleSheet("color: gray; font-size: 11px;")

    def _auto_acquire_tick(self):
        """Called by _auto_timer on each interval — acquire, save, reset countdown."""
        self._auto_remaining_s = self.spin_interval.value()
        if self._spectrum_is_stale():
            # Streaming stopped or device lost: don't save an old spectrum
            # again (and don't pop up a blocking dialog every interval).
            self.on_device_status("Auto-acquire skipped — no fresh spectrum (is streaming started?)")
        else:
            rec = self.acquire_spectrum()
            if rec is not None:
                self._save_auto_spectrum(rec)
        self._update_auto_label()

    def _spectrum_is_stale(self) -> bool:
        """True if there is no live spectrum newer than a few acquisition times."""
        if self._last_time is None or self._last_int is None:
            return True
        meta  = self._last_meta or {}
        cycle = meta.get("integration_us", 0) / 1e6 * max(1, meta.get("averages", 1))
        return (time.time() - self._last_time) > max(5.0, 3.0 * cycle + 2.0)

    def _save_auto_spectrum(self, rec: dict):
        """Write one auto-acquired spectrum (with metadata) to the run folder."""
        if not self._auto_run_dir:
            return
        t     = datetime.fromtimestamp(rec["time"])
        meta  = rec["meta"]
        it_ms = meta.get("integration_us", float("nan")) / 1000.0
        fname = f"{rec['mode']}_{rec['value']:.3f}_{t:%Y-%m-%d_%H-%M-%S}.csv"
        path  = os.path.join(self._auto_run_dir, fname)
        info = [
            ("acquisition_time",            t.isoformat(sep=" ", timespec="milliseconds")),
            ("integration_time_ms",         f"{it_ms:g}"),
            ("averages",                    meta.get("averages", "")),
            ("dark_subtracted",             "yes" if meta.get("dark_applied") else "no"),
            ("mode",                        rec["mode"]),
            ("value",                       f"{rec['value']:.3f}"),
        ]
        try:
            with open(path, "w", encoding="utf-8", newline="") as f:
                for k, v in info:
                    f.write(f"# {k},{v}\n")
                f.write("wavelength_nm,intensity\n")
                for w_, i_ in zip(rec["wl"], rec["inten"]):
                    f.write(f"{w_:.6f},{i_:.6f}\n")

            index = os.path.join(self._auto_run_dir, "index.csv")
            new   = not os.path.exists(index)
            with open(index, "a", encoding="utf-8", newline="") as f:
                if new:
                    f.write("file," + ",".join(k for k, _ in info) + "\n")
                f.write(fname + "," + ",".join(str(v) for _, v in info) + "\n")

            self._auto_count += 1
            self.statusBar().showMessage(f"Auto-saved #{self._auto_count}: {fname}", 5000)
        except Exception as e:
            traceback.print_exc()
            self.on_device_status(f"Auto-save failed: {e}")

    def _browse_auto_dir(self):
        d = QtWidgets.QFileDialog.getExistingDirectory(
            self, "Folder for auto-acquired spectra", self.le_auto_dir.text()
        )
        if d:
            self.le_auto_dir.setText(d)

    def _auto_countdown_tick(self):
        """Called every second to update the countdown label."""
        self._auto_remaining_s = max(0, self._auto_remaining_s - 1)
        self._update_auto_label()

    def _update_auto_label(self):
        remaining = self._auto_remaining_s
        h, rem = divmod(remaining, 3600)
        m, s   = divmod(rem, 60)
        if h:
            time_str = f"{h}h {m:02d}m {s:02d}s"
        elif m:
            time_str = f"{m}m {s:02d}s"
        else:
            time_str = f"{s}s"
        self.lbl_auto_status.setText(f"Next acquisition in: {time_str}")
        self.lbl_auto_status.setStyleSheet("color: steelblue; font-size: 11px;")

    def clear_acquisitions(self):
        if not self._acquisitions:
            return
        reply = QtWidgets.QMessageBox.question(
            self, "Clear all",
            "This will remove all acquired spectra. Continue?",
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
        )
        if reply == QtWidgets.QMessageBox.Yes:
            self._acquisitions.clear()
            self.canvas.clear_snapshots()
            self.lbl_count.setText("Spectra acquired: 0")
            self.statusBar().showMessage("All spectra cleared.", 3000)

    # ── CSV save ──────────────────────────────────────────────────────────────
    def save_csv(self):
        """
        Save all acquired spectra to a single CSV file.

        Layout (one acquisition = 2 columns):
          row 0 : header  header  header  header  ...
          row 1+: wl      inten   wl      inten   ...

        The header cell for each pair of columns is the pH / DO₂ label;
        the second cell of the pair is left empty so imports stay clean.
        """
        if not self._acquisitions:
            QtWidgets.QMessageBox.information(self, "Save CSV", "No spectra to save yet.")
            return

        base = (self.le_filename.text() or "spectra").strip()
        ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = f"{base}_{ts}.csv"

        path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self, "Save spectra CSV", default_name, "CSV Files (*.csv)"
        )
        if not path:
            return

        try:
            # Build rows
            # Each acquisition contributes 2 columns: wavelength | intensity
            # All acquisitions may have slightly different wl arrays (unlikely
            # with one device, but we handle it gracefully by writing each pair
            # independently in the same row block up to the longest spectrum).
            # Note: a high-resolution unit like the HR6 will have more
            # points/column than a lower-resolution "mini" spectrometer,
            # so files will be proportionally larger — no code change
            # needed here, just larger n_rows.

            n_acq  = len(self._acquisitions)
            n_rows = max(len(a["wl"]) for a in self._acquisitions)

            with open(path, "w", encoding="utf-8", newline="") as f:
                # header row
                header_parts = []
                for a in self._acquisitions:
                    header_parts.append(a["header"])  # e.g. "pH 7.400"
                    header_parts.append("")            # empty for intensity column
                f.write(",".join(header_parts) + "\n")

                # data rows
                for row_idx in range(n_rows):
                    cells = []
                    for a in self._acquisitions:
                        if row_idx < len(a["wl"]):
                            cells.append(f"{a['wl'][row_idx]:.6f}")
                            cells.append(f"{a['inten'][row_idx]:.6f}")
                        else:
                            cells.append("")
                            cells.append("")
                    f.write(",".join(cells) + "\n")

            self.statusBar().showMessage(f"Saved {n_acq} spectra → {path}", 6000)
            QtWidgets.QMessageBox.information(
                self, "Saved",
                f"Saved {n_acq} spectrum/spectra to:\n{path}"
            )

        except Exception:
            traceback.print_exc()
            QtWidgets.QMessageBox.critical(self, "Save error", "Failed to save CSV.\nSee console for details.")

    # ── Analysis tab ──────────────────────────────────────────────────────────
    def _build_analysis_tab(self):
        """
        Analysis tab layout
        ┌─────────────────────────────────────────┐
        │  Calibration plot (max I vs pH/DO₂)     │
        │  with fitted curve + R² annotation      │
        ├─────────────────────────────────────────┤
        │  Wavelength window  [wl_min] – [wl_max] │
        │  Fit model          [Auto ▾]             │
        │  [Build calibration curve]               │
        │  Fit info label                          │
        │  ─────────────────────────────────────  │
        │  [Predict from live spectrum]            │
        │  Predicted value label                   │
        └─────────────────────────────────────────┘
        """
        w = QtWidgets.QWidget()
        vbox = QtWidgets.QVBoxLayout(w)
        vbox.setContentsMargins(8, 8, 8, 8)
        vbox.setSpacing(6)

        # ── calibration plot ──────────────────────────────────────────────────
        self.cal_canvas = _MiniCanvas()
        vbox.addWidget(self.cal_canvas, stretch=1)

        # ── controls ──────────────────────────────────────────────────────────
        form = QtWidgets.QFormLayout()
        form.setSpacing(6)

        # wavelength window
        wl_row = QtWidgets.QHBoxLayout()
        self.spin_wl_min = QtWidgets.QDoubleSpinBox()
        self.spin_wl_max = QtWidgets.QDoubleSpinBox()
        for sp in (self.spin_wl_min, self.spin_wl_max):
            sp.setDecimals(1); sp.setRange(0, 2000); sp.setSingleStep(10)
        self.spin_wl_min.setValue(400)
        self.spin_wl_max.setValue(900)
        wl_row.addWidget(self.spin_wl_min)
        wl_row.addWidget(QtWidgets.QLabel("–"))
        wl_row.addWidget(self.spin_wl_max)
        wl_row.addWidget(QtWidgets.QLabel("nm"))
        form.addRow("λ window:", wl_row)

        # Savitzky-Golay smoothing — high-resolution spectrometers like the
        # HR6 tend to have denser pixel arrays than "mini" units, so a
        # slightly wider default window is used to get comparable
        # smoothing per nm. Adjust the range/default if your unit's pixel
        # count differs.
        sg_row = QtWidgets.QHBoxLayout()
        self.chk_sg = QtWidgets.QCheckBox("SG smooth")
        self.chk_sg.setChecked(True)
        self.spin_sg_win = QtWidgets.QSpinBox()
        self.spin_sg_win.setRange(5, 301); self.spin_sg_win.setSingleStep(2); self.spin_sg_win.setValue(21)
        self.spin_sg_win.setToolTip("Window length (must be odd); higher pixel density favors a wider default")
        self.spin_sg_poly = QtWidgets.QSpinBox()
        self.spin_sg_poly.setRange(1, 5); self.spin_sg_poly.setValue(2)
        self.spin_sg_poly.setToolTip("Polynomial order")
        sg_row.addWidget(self.chk_sg)
        sg_row.addWidget(QtWidgets.QLabel("win"))
        sg_row.addWidget(self.spin_sg_win)
        sg_row.addWidget(QtWidgets.QLabel("poly"))
        sg_row.addWidget(self.spin_sg_poly)
        form.addRow("Smoothing:", sg_row)

        # fit model selector
        self.cmb_fit = QtWidgets.QComboBox()
        self.cmb_fit.addItems(["Auto (linear if R²\u22650.99, else poly)", "Linear", "Poly deg 2", "Poly deg 3", "Spline"])
        form.addRow("Fit model:", self.cmb_fit)

        vbox.addLayout(form)

        # build curve button
        self.btn_build_cal = QtWidgets.QPushButton("📈  Build calibration curve")
        self.btn_build_cal.clicked.connect(self.build_calibration)
        vbox.addWidget(self.btn_build_cal)

        # fit info
        self.lbl_fit_info = QtWidgets.QLabel("No calibration yet.")
        self.lbl_fit_info.setWordWrap(True)
        self.lbl_fit_info.setStyleSheet("font-size: 11px; color: gray;")
        vbox.addWidget(self.lbl_fit_info)

        vbox.addWidget(_sep())

        # predict button
        self.btn_predict = QtWidgets.QPushButton("🔬  Predict from live spectrum")
        self.btn_predict.setEnabled(False)
        self.btn_predict.clicked.connect(self.predict_from_live)
        vbox.addWidget(self.btn_predict)

        # prediction result
        self.lbl_prediction = QtWidgets.QLabel("")
        self.lbl_prediction.setAlignment(Qt.AlignCenter)
        self.lbl_prediction.setStyleSheet(
            "font-size: 18px; font-weight: bold; color: palette(text);"
        )
        vbox.addWidget(self.lbl_prediction)

        # internal calibration state
        self._cal_fit_fn  = None   # callable: intensity → predicted value
        self._cal_inv_fn  = None   # callable: value → intensity  (for x-axis marker)
        self._cal_mode    = None   # "pH" or "DO2"
        self._cal_values  = None   # np.array of x (pH/DO2)
        self._cal_maxints = None   # np.array of y (max intensities)

        return w

    def _get_max_intensity(self, wl: np.ndarray, inten: np.ndarray) -> float:
        """
        Return max intensity within the user-defined wavelength window,
        optionally after Savitzky-Golay smoothing.
        """
        from scipy.signal import savgol_filter

        # 1. wavelength window
        lo   = self.spin_wl_min.value()
        hi   = self.spin_wl_max.value()
        mask = (wl >= lo) & (wl <= hi)
        y    = inten[mask] if np.any(mask) else inten.copy()

        # 2. optional SG smoothing
        if self.chk_sg.isChecked() and len(y) >= 5:
            win  = self.spin_sg_win.value()
            poly = self.spin_sg_poly.value()
            # enforce odd window, large enough for poly, not larger than data
            if win % 2 == 0:
                win += 1
            win = min(win, len(y) if len(y) % 2 == 1 else len(y) - 1)
            min_win = poly + 1 if (poly + 1) % 2 == 1 else poly + 2
            win = max(win, min_win)
            try:
                y = savgol_filter(y, win, poly)
            except Exception:
                pass  # fall back to raw if filter fails

        return float(np.max(y))

    def build_calibration(self):
        """Fit a calibration curve from the currently acquired spectra."""
        if len(self._acquisitions) < 2:
            QtWidgets.QMessageBox.information(
                self, "Calibration",
                "Need at least 2 acquired spectra to build a calibration curve."
            )
            return

        # Check all acquisitions share the same mode
        modes = set(a["header"].split()[0] for a in self._acquisitions)
        if len(modes) > 1:
            QtWidgets.QMessageBox.warning(
                self, "Calibration",
                "Mixed pH and DO₂ acquisitions detected.\n"
                "Please use a single mode per calibration."
            )
            return

        mode = modes.pop()  # "pH" or "DO2"
        values  = np.array([float(a["header"].split()[1]) for a in self._acquisitions])
        maxints = np.array([
            self._get_max_intensity(a["wl"], a["inten"])
            for a in self._acquisitions
        ])

        # sort by value for clean plotting
        order   = np.argsort(values)
        values  = values[order]
        maxints = maxints[order]

        self._cal_mode    = mode
        self._cal_values  = values
        self._cal_maxints = maxints

        # ── fit ───────────────────────────────────────────────────────────────
        fit_choice = self.cmb_fit.currentIndex()
        fit_label, fit_fn, inv_fn, r2 = self._fit_curve(values, maxints, fit_choice)

        self._cal_fit_fn = fit_fn
        self._cal_inv_fn = inv_fn

        # ── plot ──────────────────────────────────────────────────────────────
        ax = self.cal_canvas.ax
        ax.cla()

        x_dense = np.linspace(values.min(), values.max(), 300)
        y_dense = fit_fn(x_dense)

        xlabel = "pH" if mode == "pH" else "DO₂ (%)"
        ax.scatter(values, maxints, color="steelblue", zorder=5, label="Calibration points")
        ax.plot(x_dense, y_dense, color="tomato", lw=1.5, label=f"Fit ({fit_label})")
        ax.set_xlabel(xlabel)
        ax.set_ylabel("Max intensity (a.u.)")
        ax.legend(frameon=False, fontsize=8)
        ax.annotate(f"R² = {r2:.4f}", xy=(0.97, 0.05),
                    xycoords="axes fraction", ha="right", fontsize=8, color="gray")
        self.cal_canvas.fig.tight_layout()
        self.cal_canvas.draw()

        self.lbl_fit_info.setText(
            f"Model: {fit_label}  |  R² = {r2:.4f}  |  "
            f"Mode: {mode}  |  n = {len(values)} points"
        )
        self.lbl_fit_info.setStyleSheet("font-size: 11px; color: palette(text);")
        self.btn_predict.setEnabled(True)
        self.lbl_prediction.setText("")

    def _fit_curve(self, x: np.ndarray, y: np.ndarray, choice: int):
        """
        Fit y = f(x) and return (label, forward_fn, inverse_fn, R²).
        forward_fn : value  → max_intensity  (for plotting the curve)
        inverse_fn : max_intensity → value   (for prediction)
        """
        from scipy.interpolate import CubicSpline
        from scipy.optimize import brentq
        import numpy.polynomial.polynomial as P

        def r_squared(y_true, y_pred):
            ss_res = np.sum((y_true - y_pred) ** 2)
            ss_tot = np.sum((y_true - np.mean(y_true)) ** 2)
            return 1 - ss_res / ss_tot if ss_tot > 0 else 1.0

        def poly_fit(deg):
            coeffs = np.polyfit(x, y, deg)   # highest-degree first
            p      = np.poly1d(coeffs)
            r2     = r_squared(y, p(x))
            label  = f"poly deg {deg}"

            def fwd(xv): return p(xv)

            # invert numerically over the calibration range
            def inv(yv):
                try:
                    return brentq(lambda xv: p(xv) - yv, x.min(), x.max(), maxiter=200)
                except Exception:
                    return float("nan")

            return label, fwd, inv, r2

        def linear_fit():
            coeffs = np.polyfit(x, y, 1)
            p      = np.poly1d(coeffs)
            r2     = r_squared(y, p(x))
            a, b   = coeffs

            def fwd(xv): return p(xv)
            def inv(yv): return (yv - b) / a if abs(a) > 1e-12 else float("nan")

            return "linear", fwd, inv, r2

        def spline_fit():
            cs  = CubicSpline(x, y)
            r2  = r_squared(y, cs(x))

            def fwd(xv): return cs(xv)

            def inv(yv):
                try:
                    return brentq(lambda xv: cs(xv) - yv, x.min(), x.max(), maxiter=200)
                except Exception:
                    return float("nan")

            return "spline", fwd, inv, r2

        if choice == 1:   # Linear
            return linear_fit()
        elif choice == 2: # Poly deg 2
            return poly_fit(2)
        elif choice == 3: # Poly deg 3
            return poly_fit(3)
        elif choice == 4: # Spline
            return spline_fit()
        else:             # Auto
            label, fwd, inv, r2 = linear_fit()
            if r2 >= 0.99:
                return label, fwd, inv, r2
            # try poly deg 2 then 3, pick best
            best = (label, fwd, inv, r2)
            for deg in (2, 3):
                l2, f2, i2, r2b = poly_fit(deg)
                if r2b > best[3]:
                    best = (l2, f2, i2, r2b)
            return best

    def predict_from_live(self):
        """Take the current live spectrum, extract max intensity, invert the calibration curve."""
        if self._cal_fit_fn is None:
            QtWidgets.QMessageBox.information(self, "Predict", "Build a calibration curve first.")
            return
        if self._last_int is None or self._wl_static is None:
            QtWidgets.QMessageBox.information(self, "Predict", "No live spectrum available.")
            return

        max_i     = self._get_max_intensity(self._wl_static, self._last_int)
        predicted = self._cal_inv_fn(max_i)
        mode      = self._cal_mode
        unit      = "" if mode == "pH" else " %"

        if np.isnan(predicted):
            self.lbl_prediction.setText("⚠ Out of calibration range")
            self.lbl_prediction.setStyleSheet("font-size: 15px; color: orange;")
            return

        # clamp to calibration range for the marker
        x_min, x_max = self._cal_values.min(), self._cal_values.max()
        predicted_clamped = float(np.clip(predicted, x_min, x_max))

        # update plot: redraw calibration + add prediction marker
        ax = self.cal_canvas.ax
        ax.cla()

        x_dense = np.linspace(x_min, x_max, 300)
        y_dense = self._cal_fit_fn(x_dense)

        xlabel = "pH" if mode == "pH" else "DO₂ (%)"
        ax.scatter(self._cal_values, self._cal_maxints,
                   color="steelblue", zorder=5, label="Calibration points")
        ax.plot(x_dense, y_dense, color="tomato", lw=1.5, label="Fit")

        # crosshair lines showing the prediction
        ax.axhline(max_i, color="green", lw=0.8, ls="--", alpha=0.7)
        ax.axvline(predicted_clamped, color="green", lw=0.8, ls="--", alpha=0.7)
        ax.scatter([predicted_clamped], [max_i],
                   color="green", zorder=6, s=80, marker="*", label="Prediction")

        ax.set_xlabel(xlabel)
        ax.set_ylabel("Max intensity (a.u.)")
        ax.legend(frameon=False, fontsize=8)
        self.cal_canvas.fig.tight_layout()
        self.cal_canvas.draw()

        label_text = f"{mode} = {predicted:.3f}{unit}"
        self.lbl_prediction.setText(label_text)
        self.lbl_prediction.setStyleSheet(
            "font-size: 18px; font-weight: bold; color: palette(text);"
        )
        self.statusBar().showMessage(f"Prediction: {label_text}  (max I = {max_i:.1f})", 6000)

    # ── Y helpers ─────────────────────────────────────────────────────────────
    def _apply_y(self):
        self.chk_autoscale.setChecked(False)
        self.canvas.set_manual_y(True, self.spin_ymin.value(), self.spin_ymax.value())

    def _reset_y(self):
        self.canvas.reset_y()
        self.chk_autoscale.setChecked(True)

    def _sync_y_spinboxes(self, ymin, ymax):
        self.spin_ymin.blockSignals(True); self.spin_ymax.blockSignals(True)
        self.spin_ymin.setValue(ymin);     self.spin_ymax.setValue(ymax)
        self.spin_ymin.blockSignals(False); self.spin_ymax.blockSignals(False)
        self.chk_autoscale.setChecked(False)

    # ── close ─────────────────────────────────────────────────────────────────
    def closeEvent(self, event):
        try:
            self._auto_timer.stop()
            self._auto_countdown_timer.stop()
            self.worker.stop()
            self.thread.quit()
            self.thread.wait(1500)
        except Exception:
            pass
        super().closeEvent(event)


# ──────────────────────────────────────────────────────────────────────────────
# _MiniCanvas  — lightweight matplotlib canvas for the calibration plot
# ──────────────────────────────────────────────────────────────────────────────
class _MiniCanvas(FigureCanvas):
    def __init__(self):
        self.fig = Figure(figsize=(4, 3), dpi=90, tight_layout=True)
        self.ax  = self.fig.add_subplot(111)
        super().__init__(self.fig)
        self.setMinimumHeight(200)


# ──────────────────────────────────────────────────────────────────────────────
# Helper
# ──────────────────────────────────────────────────────────────────────────────
def _default_auto_dir() -> str:
    """Default parent folder for auto-acquire runs."""
    return os.path.join(os.path.expanduser("~"), "Documents", "spectrometer_auto_acquire")


def _sep() -> QtWidgets.QFrame:
    """Thin horizontal separator line."""
    line = QtWidgets.QFrame()
    line.setFrameShape(QtWidgets.QFrame.HLine)
    line.setFrameShadow(QtWidgets.QFrame.Sunken)
    return line


# ──────────────────────────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────────────────────────
def main():
    app = QtWidgets.QApplication(sys.argv)
    win = SpectrometerApp()
    win.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()