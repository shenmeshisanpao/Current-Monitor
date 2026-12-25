"""Offline acquisition tests. Run with python -m pytest -q test_regressions.py."""

import os
import socket
import struct
import time
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
import pytest
import cur_raw as cm


def frame(value):
    data = struct.pack(">BBBf", 1, 3, 4, value)
    return data + struct.pack("<H", cm.calculate_crc(data))


class Meter:
    def __init__(self):
        self.is_open = False
        self.value = 1.0
        self.extra = b""

    def open(self):
        self.is_open = True

    def close(self):
        self.is_open = False

    def reset_input_buffer(self):
        self.extra = b""

    def write(self, data):
        return len(data)

    def read(self, n):
        return self.extra or (frame(self.value) if self.value is not None else b"")


def rows(path):
    return [
        [float(v) for v in line.split(",")]
        for line in Path(path).read_text().splitlines()
        if line and not line.startswith(("#", "UTC"))
    ]


@pytest.fixture(scope="session")
def app():
    return cm.QApplication.instance() or cm.QApplication([])


@pytest.fixture
def env(app, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = SimpleNamespace(t=100.0, wall=1780000000.0, app=app, raw=tmp_path / "raw")
    e.raw.mkdir()
    e.run = e.raw / "0001"
    e.run.mkdir()
    e.master = tmp_path / "daq_status.txt"
    e.log = e.run / "run.log"
    clock = SimpleNamespace(**vars(time))
    clock.monotonic, clock.time = lambda: e.t, lambda: e.wall
    monkeypatch.setattr(cm, "time", clock)
    for name in ("question", "warning", "critical", "information", "exec_"):
        monkeypatch.setattr(cm.QMessageBox, name, Mock(return_value=cm.QMessageBox.Yes))
    monkeypatch.setattr(cm.QApplication, "beep", Mock())
    w = e.w = cm.RealTimePlotApp()
    w.disconnect_tone = Mock(spec=cm.DisconnectTone)
    w.log_bus._entries.clear()
    w.timer.stop()
    e.ports = w.serialport1, w.serialport2
    w.serialport1 = e.a = Meter()
    w.serialport2 = e.b = Meter()
    w.daq_status_file = str(e.master)
    w.gddaq_search_dir = str(e.raw)
    monkeypatch.setattr(w, "is_gddaq_running", lambda: True)

    def advance(dt=1.0):
        e.t += dt
        e.wall += dt

    def sample(dt=1.0):
        advance(dt)
        w.update_data()
        assert not w._update_err_logged

    def start():
        w.start_button.click()
        w.timer.stop()
        assert w.run_stat

    def write(path, content):
        path.write_text(content)
        os.utime(path, (e.wall, e.wall))

    def status(run):
        return f"STATUS: RUNNING\nrun\n{run}\n{e.raw}/r.root\n"

    def daq(run):
        write(e.master, status(run) if run is not None else "STATUS: STOPPED\n")
        w.check_daq_status()
        w.timer.stop()

    def log(content):
        write(e.log, content)
        w.check_gddaq_status()
        w.timer.stop()

    def link(master=False):
        if master:
            w.daq_connect_action.trigger()
            w.daq_timer.stop()
        else:
            w.gddaq_connect_action.trigger()
            w.gddaq_timer.stop()

    e.advance, e.sample, e.start = advance, sample, start
    e.write, e.status, e.daq, e.log_run, e.link = write, status, daq, log, link
    yield e
    w.close()
    w.log_bus.log_updated.disconnect(w.on_log_updated)
    w.deleteLater()
    app.sendPostedEvents(None, cm.QtCore.QEvent.DeferredDelete)


def test_protocol_and_normal_integration(env):
    assert cm.build_request(1, 3, 42, 2).hex() == "0103002a0002e5c3"
    w = env.w
    w.unit_ch2 = "μA"
    env.b.value = 500.0
    env.start()
    env.sample()
    env.a.value = 3.0
    env.sample(2)
    assert [r[2:] for r in rows(w.filename)] == [[1, 0.5, 1, 0.5], [3, 0.5, 5, 1.5]]


@pytest.mark.parametrize("bad", [None, float("nan"), float("inf"), -5000])
def test_gap_baseline(env, bad):
    env.start()
    env.sample(0.1)
    env.a.value = bad
    env.sample(0.1)
    env.a.value = 2
    env.sample(10)
    env.sample(1)
    assert [r[4:] for r in rows(env.w.filename)] == [[0.1, 0.1], [0.1, 0.1], [2.1, 1.1]]


@pytest.mark.parametrize(
    "unit,limit,value,ok",
    [
        ("μA", 0.009, 9, True),
        ("μA", 0.009, 10, False),
        ("μA", 0.009, 8, True),
        ("mA", 0.1, 0.1, True),
        ("mA", 0.1, -0.1, True),
        ("mA", 0.1, 0.10000001, False),
    ],
)
def test_exact_limit(env, unit, limit, value, ok):
    w = env.w
    w.unit_ch1 = unit
    w.limit_ch1_ma = limit
    env.a.value = value
    env.start()
    env.sample()
    assert bool(rows(w.filename)) == ok


@pytest.mark.parametrize("value", [99, 100, 101])
def test_zero_boundary(env, value):
    env.w.unit_ch1 = "nA"
    env.a.value = value
    env.start()
    env.sample()
    assert env.w.alarm_active == (value < 100)


@pytest.mark.parametrize(
    "send", [Mock(side_effect=OSError("test")), Mock(return_value=3)]
)
def test_bad_send_discards_pair(env, send):
    env.start()
    env.a.write = send
    env.sample()
    assert not rows(env.w.filename)


@pytest.mark.skipif(os.name != "posix", reason="PTY")
def test_late_serial_frame(env):
    import pty
    import select

    w = env.w
    master, slave = pty.openpty()
    try:
        w.single_mode_action.trigger()
        w.port1_input.setText(os.ttyname(slave))
        w.serialport1 = env.ports[0]
        env.start()
        env.sample()
        assert os.read(master, 8) == cm.build_request(1, 3, 42, 2)
        os.write(master, frame(12.5))
        assert select.select([w.serialport1.fileno()], [], [], 0.5)[0]
        env.sample()
        assert not rows(w.filename)
        assert w.serialport1.write_timeout is not None
    finally:
        w.stop_monitoring(source="shutdown")
        os.close(master)
        os.close(slave)


@pytest.mark.skipif(os.name != "posix", reason="PTY")
def test_serial_unplug_during_buffer_reset(env):
    import pty

    w = env.w
    master, slave = pty.openpty()
    try:
        w.single_mode_action.trigger()
        w.serialport1 = env.ports[0]
        w.port1_input.setText(os.ttyname(slave))
        env.start()
        os.close(master)
        master = None
        env.sample(0.1)
        assert w.status_label1.text() == "LOST"
        w.disconnect_tone.play.assert_called_once()
        w.stop_button.click()
        assert w.filename == "Run_0000.csv"
    finally:
        w.stop_monitoring(source="shutdown")
        if master is not None:
            os.close(master)
        os.close(slave)


def test_tcp_deadline(env):
    w = env.w
    w.connection_mode = "network"
    w.socket1 = Mock()
    stream = iter(frame(12.5))

    def fragment(n):
        env.advance(0.06)
        return bytes([next(stream)])

    w.socket1.recv.side_effect = fragment
    assert w.recv_data(1) is None
    assert w.socket1.recv.call_count <= 2


def test_short_serial_interval(env, monkeypatch):
    w = env.w
    monkeypatch.setattr(cm.QInputDialog, "getInt", lambda *a: (1, True))
    w.set_update_interval()
    assert w.serialport1.timeout >= 170 / w.baud_rate
    env.start()
    env.a.value = env.b.value = None
    for _ in range(100):
        env.sample(0.06)
    assert w.recv_warned_1 and w.recv_warned_2


def test_invalid_does_not_report_recovered(env):
    env.start()
    env.a.value = None
    for _ in range(6):
        env.sample()
    env.a.value = float("nan")
    for _ in range(6):
        env.sample()
    assert not rows(env.w.filename)
    assert env.w.log_bus.get_latest_level() == "WARNING"
    env.a.value = 1
    env.sample()
    assert "resumed" in env.w.log_bus.get_latest_text()


def test_nan_warning(env):
    env.start()
    env.a.value = float("nan")
    for _ in range(10):
        env.sample()
    assert sum(level == "WARNING" for _, level, _ in env.w.log_bus._entries) == 1


def test_serial_alias(env):
    w = env.w
    path = env.raw / "device"
    path.touch()
    alias = env.raw / "alias"
    alias.symlink_to(path)
    w.port1_input.setText(str(path))
    w.port2_input.setText(str(alias))
    w.start_button.click()
    assert not w.run_stat


def test_tcp_alias(env):
    w = env.w
    w.mode_network_action.trigger()
    with socket.socket() as server:
        server.bind(("127.0.0.1", 0))
        server.listen(2)
        port = server.getsockname()[1]
        w.port1_input.setText(f"127.0.0.1:{port}")
        w.port2_input.setText(f"127.0.0.1:0{port}")
        w.start_button.click()
        assert not w.run_stat


def test_edit_dialog_cannot_change_live_units(env):
    w = env.w
    env.link(master=True)

    def edit():
        dialog = env.app.activeModalWidget()
        dialog.findChildren(cm.QComboBox)[0].setCurrentText("μA")
        env.daq(1)
        env.sample()
        dialog.accept()

    cm.QTimer.singleShot(0, edit)
    w.set_channel_units()
    env.sample()
    assert [r[2] for r in rows(w.filename)] == [1.0, 1.0]


def test_running_display_cleared(env):
    w = env.w
    env.start()
    env.a.value = 123
    env.sample()
    w.stop_button.click()
    env.start()
    env.a.value = None
    env.sample()
    assert "123" not in w.current1_label.text()
    assert w.line1.get_ydata()[-1] != 123


def test_pulse_peak_follows_elapsed_time_and_channel_units(env):
    w = env.w
    w.monitor1.pulse_mode = True
    w.monitor2.enabled = False
    w.unit_ch2 = "μA"
    env.start()
    assert w.peak1_label.isHidden() and w.peak2_label.isHidden()
    env.a.value, env.b.value = 0.15, -8
    env.sample(0.125)
    env.a.value, env.b.value = 0, -2
    env.sample(0.375)

    # Turning on the display after a pulse should still catch it.
    w.peak_action.trigger()
    assert "0.0000 mA" in w.current1_label.text()
    assert w.peak1_label.text() == "Peak (last 1 s): 0.1500 mA"
    assert w.peak2_label.text().endswith("-2.0000 μA")
    env.wall += 3600
    env.a.value, env.b.value = 0.1, -6
    env.sample(0.5)
    assert w.peak1_label.text().endswith("0.1500 mA")
    env.a.value = 0
    env.sample(0.125)
    assert w.peak1_label.text().endswith("0.1000 mA")
    assert w.peak2_label.text().endswith("-2.0000 μA")
    assert w.status_label1.text() == "RUN" and w.status_label2.text() == "OFF"
    assert not w.pulse_reminder_enabled
    assert [r[2] for r in rows(w.filename)] == pytest.approx([0.15, 0, 0.1, 0])


def test_peak_window_changes_live_and_cancel_keeps_selection(env, monkeypatch):
    w = env.w
    env.start()
    env.a.value = 6
    env.sample(0.25)
    env.a.value = 1
    env.sample(1.25)
    presets = {action.data(): action for action in w.peak_windows.actions()}
    assert presets[1].isChecked()
    presets[2].trigger()
    assert w.peak_action.isChecked() and "6.0000 mA" in w.peak1_label.text()
    assert "0.250 s" in w.peak1_label.toolTip()
    monkeypatch.setattr(cm.QInputDialog, "getDouble", lambda *args: (0.75, False))
    w.custom_peak_action.trigger()
    assert presets[2].isChecked() and w.peak_window_seconds == 2

    monkeypatch.setattr(cm.QInputDialog, "getDouble", lambda *args: (0.75, True))
    w.custom_peak_action.trigger()
    assert w.peak1_label.text() == "Peak (last 0.75 s): 1.0000 mA"
    assert not any(action.isChecked() for action in presets.values())
    w.peak_action.trigger()
    assert w.peak1_label.isHidden() and not w._peak_timer.isActive()
    w.peak_action.trigger()
    assert w.peak_window_seconds == 0.75 and w.run_stat
    assert len(rows(w.filename)) == 2


def test_peak_expires_without_valid_pairs(env):
    w = env.w
    w.peak_action.trigger()
    env.start()
    env.a.value = 3
    env.sample(0.25)
    env.a.value, env.b.value = 9, 5000  # reject both channels
    env.sample(0.5)
    assert w.peak1_label.text().endswith("3.0000 mA")
    assert w.peak2_label.text().endswith("1.0000 mA")
    assert w._peak_timer.isActive()
    env.advance(0.5)
    w._peak_timer.timeout.emit()
    assert "---" in w.peak1_label.text() and "---" in w.peak2_label.text()
    assert not w._peak_timer.isActive()
    env.a.value, env.b.value = 2, 1
    env.sample(0.125)
    assert w.peak1_label.text().endswith("2.0000 mA")
    env.a.value = None
    env.sample(1.5)
    assert "---" in w.peak1_label.text() and "---" in w.peak2_label.text()


def test_peak_single_channel_uses_existing_row(env):
    w = env.w
    w.single_mode_action.trigger()
    w.resize(890, 590)
    w.show()
    env.start()
    env.sample(0.1)
    env.app.processEvents()
    before = w.size(), w.canvas.geometry(), w.integral1_label.geometry()
    w.peak_action.trigger()
    env.app.processEvents()
    assert w.peak1_label.isVisible() and w.peak2_label.isHidden()
    assert w.current1_label.geometry().bottom() < w.peak1_label.y()
    assert w.peak1_label.geometry().bottom() <= w.status_label1.geometry().bottom()
    assert before == (w.size(), w.canvas.geometry(), w.integral1_label.geometry())
    w.stop_button.click()
    env.advance(10)
    assert not w._peak_timer.isActive() and "1.0000" in w.peak1_label.text()
    env.start()
    assert "---" in w.peak1_label.text()


def test_peak_does_not_cross_daq_runs(env):
    w = env.w
    w.peak_action.trigger()
    env.link(master=True)
    env.daq(1)
    env.a.value = 30
    env.sample(0.1)
    env.daq(2)
    assert "---" in w.peak1_label.text()
    env.a.value = 1
    env.sample(0.1)
    assert w.peak1_label.text().endswith("1.0000 mA")


def test_unit_change_clears_stale_curve(env):
    w = env.w
    w.peak_action.trigger()
    env.start()
    env.sample()
    w.stop_button.click()

    def edit():
        dlg = env.app.activeModalWidget()
        dlg.findChildren(cm.QComboBox)[0].setCurrentText("μA")
        dlg.accept()

    cm.QTimer.singleShot(0, edit)
    w.set_channel_units()
    assert w.unit_ch1 == "μA" and w.line1.get_ydata()[-1] != 1
    assert w.peak1_label.text().endswith("--- μA")


@pytest.mark.parametrize("disable", [True, False])
def test_alarm_clears_without_new_reads(env, disable):
    w = env.w
    env.start()
    env.a.value = 0
    env.sample()
    assert w.alarm_active
    if disable:

        def change():
            dlg = env.app.activeModalWidget()
            dlg.tab_widget.widget(0).inputs["enable"].setChecked(False)
            dlg.accept()

        cm.QTimer.singleShot(0, change)
        w.open_monitor_settings()
    else:
        w.status_label1.clicked.emit()
    assert not w.alarm_timer.isActive() and w.status_label1.text() != "ZERO"


@pytest.mark.parametrize("gap", [True, False])
def test_pulse_new_baseline(env, gap):
    w = env.w
    w.monitor1.pulse_mode = gap
    env.start()
    env.sample(10)
    if gap:
        env.a.value = None
        env.sample(5)
    else:

        def change():
            dlg = env.app.activeModalWidget()
            dlg.tab_widget.widget(0).inputs["pulse_mode"].setChecked(True)
            dlg.accept()

        cm.QTimer.singleShot(0, change)
        w.open_monitor_settings()
    env.a.value = 0
    env.sample(0.1)
    assert not w.alarm_active
    env.sample(3.1)
    assert w.alarm_active


def test_stale_history(env):
    w = env.w
    env.start()
    for _ in range(3):
        env.sample(0.1)
    env.a.value = None
    env.sample(12)
    env.a.value = 2.0
    env.sample(1.0)
    assert w.status_label1.text() != "PEAK"


@pytest.mark.parametrize("blank", ["", "   ", "raw/", "raw"])
def test_no_hidden_csv(env, blank):
    w = env.w
    w.filename_input.setText(blank)
    w.start_button.click()
    assert not w.run_stat


@pytest.mark.parametrize(
    "current, expected",
    [
        ("Run_001.csv", "Run_002.csv"),
        ("Run_099.csv", "Run_100.csv"),
        ("Run_999.csv", "Run_000.csv"),
        ("Run_0099.csv", "Run_0100.csv"),
        ("Run_00099.csv", "Run_00100.csv"),
        ("Run_09999.csv", "Run_10000.csv"),
        ("Run_12345", "Run_12346.csv"),
        ("Run_12.csv", "Run_12.csv"),
        ("Run_123456.csv", "Run_123456.csv"),
        ("Run12345.csv", "Run12345.csv"),
    ],
)
def test_manual_filename_on_stop(env, current, expected):
    folder = Path("data.csv")
    folder.mkdir()
    w = env.w
    w.filename_input.setText(str(folder / current))
    env.start()
    env.sample()
    original = Path(w.filename)
    w.stop_button.click()
    assert original.is_file()
    assert w.filename_input.text() == w.filename == str(folder / expected)
    w.stop_monitoring()
    assert w.filename == str(folder / expected)


@pytest.mark.parametrize("width", [3, 4, 5])
def test_manual_filename_wrap_skips_existing_only_on_wrap(env, width):
    for i in (0, 1):
        Path(f"Test_{i:0{width}d}.csv").touch()
    next_name = env.w.generate_next_filename
    assert next_name(f"Test_{0:0{width}d}.csv") == f"Test_{1:0{width}d}.csv"
    assert next_name(f"Test_{'9' * width}.csv") == f"Test_{2:0{width}d}.csv"


def test_utc_subsecond(env):
    env.start()
    for _ in range(6):
        env.sample(0.02)
    assert len({r[0] for r in rows(env.w.filename)}) == 6


def test_save_status_wraps_long_path_without_widening_window(env):
    w = env.w
    w.show()
    env.app.processEvents()
    label = w.save_status_label
    width, height = w.width(), label.height()
    path = env.raw / ("W" * 200 + ".csv")
    w.filename_input.setText(str(path))
    assert w.open_data_file()
    env.app.processEvents()
    assert w.width() == width and label.width() <= 520
    assert label.height() > height
    assert len(label.text().splitlines()) == 3 and label.text().endswith("…")
    assert str(path) in label.toolTip().replace("\n", "")
    w.close_data_file()
    env.app.processEvents()
    assert path.is_file() and w.width() == width
    assert label.text().startswith("Save Status: Saved to ")

    w._set_save_status("Save Status: Not Saved", "black")
    env.app.processEvents()
    assert label.height() == height and not label.toolTip()


def test_save_status_reflows_and_keeps_write_warning_visible(env):
    w = env.w
    w.show()
    env.app.processEvents()
    label = w.save_status_label
    message = "Save Status: Saving to /实验/" + "W" * 50 + ".csv"
    w._set_save_status(message, "green")
    env.app.processEvents()
    assert label.text().replace("\n", "") == message
    w.resize(w.minimumWidth(), w.height())
    env.app.processEvents()
    width = w.width()
    assert label.sizeHint().width() <= label.width()
    w._write_error = "W" * 300 + ".csv: disk full"
    w.log_bus.log("ERROR", w._write_error)
    w._set_save_status(message, "green")
    env.app.processEvents()
    assert w.width() == width
    assert label.text().startswith("Write Failed:") and "red" in label.styleSheet()
    assert "disk full" in label.toolTip().replace("\n", "")


def test_snapshot_file_identity(env):
    w = env.w
    env.start()
    env.sample()
    path = Path(w.filename)
    path.rename(path.with_suffix(".old"))
    path.write_text("another file\n")
    assert not w.create_snapshot()
    assert not list(path.parent.glob("*_snapshot_*.csv"))


def test_snapshot_fsync(env, monkeypatch):
    w = env.w
    env.start()
    env.sample()
    monkeypatch.setattr(cm.os, "fsync", Mock(side_effect=OSError("disk error")))
    assert not w.create_snapshot()
    assert "red" in w.save_status_label.styleSheet()
    assert not list(Path().glob("*_snapshot_*.csv"))


def test_snapshot_metadata_failure(env, monkeypatch):
    w = env.w
    env.start()
    env.sample()
    monkeypatch.setattr(
        cm.time, "gmtime", Mock(side_effect=ValueError("metadata error"))
    )
    assert not w.create_snapshot()
    assert not list(Path().glob("*_snapshot_*.csv"))


def test_good_snapshots(env):
    env.start()
    env.sample()
    assert env.w.create_snapshot() and env.w.create_snapshot()
    files = list(Path().glob("*_snapshot_*.csv"))
    assert len(files) == 2
    assert all(rows(f) == rows(env.w.filename) for f in files)


START = "Start: 2026-12-12 12:00:00\n"
STOP = "Stop : 2026-12-12 12:01:00\n"
NEXT = "Start: 2026-12-12 12:01:01\n"


@pytest.mark.parametrize("master", [True, False])
@pytest.mark.parametrize(
    "run, expected",
    [
        ("00048", "run_0048.csv"),
        ("1234", "run_1234.csv"),
        ("10001", "run_10001.csv"),
        ("123456", "run_123456.csv"),
    ],
)
def test_linked_filename_follows_external_number(env, master, run, expected):
    w = env.w
    env.link(master)
    if master:
        env.daq(run)
    else:
        env.log = env.raw / run / "run.log"
        env.log.parent.mkdir()
        env.log_run(START)
    assert w.run_stat and Path(w.file_handle.name).name == expected
    assert expected in w.save_status_label.text()
    name = w.filename
    env.sample()
    if master:
        env.daq(None)
    else:
        env.log_run(START + STOP)
    assert not w.run_stat and w.filename_input.text() == w.filename == name
    if master:
        env.daq(run)
    else:
        env.log_run(START + STOP + NEXT)
    env.sample()
    assert w.filename == name and len(rows(name)) == 2


@pytest.mark.parametrize("master", [True, False])
def test_manual_stop_of_linked_session_retains_external_number(env, master):
    env.link(master)
    if master:
        env.daq(1)
    else:
        env.log_run(START)
    w = env.w
    name = w.filename
    w.stop_button.click()
    assert w.active_daq_mode is None and w.filename_input.text() == name
    env.start()
    w.stop_button.click()
    assert Path(w.filename_input.text()).name == "run_0002.csv"


@pytest.mark.parametrize("master", [True, False])
def test_linked_csv_keeps_legacy_file_separate(env, master):
    directory = env.raw / "current_data" if master else env.raw.parent / "CurrentData"
    directory.mkdir()
    legacy = directory / "run_00048.csv"
    legacy.write_text("previous recording\n")
    env.link(master)
    if master:
        env.daq(48)
    else:
        env.log = env.raw / "0048" / "run.log"
        env.log.parent.mkdir()
        env.log_run(START)
    env.sample()
    assert legacy.read_text() == "previous recording\n"
    assert len(rows(directory / "run_0048.csv")) == 1


def test_master_at_enable(env):
    env.write(env.master, env.status(2))
    env.link(master=True)
    env.w.check_daq_status()
    assert env.w.run_stat and env.w.filename.endswith("run_0002.csv")


@pytest.mark.parametrize("master", [True, False])
def test_replaced_status_same_timestamp(env, master):
    w = env.w
    env.link(master)
    if master:
        env.daq(1)
        path, stop = env.master, "STATUS: STOPPED\n"
    else:
        env.log_run(START)
        path, stop = env.log, START + STOP
    assert w.run_stat
    temp = path.with_suffix(".new")
    env.write(temp, stop)
    assert temp.stat().st_mtime_ns == path.stat().st_mtime_ns
    temp.replace(path)
    (w.check_daq_status if master else w.check_gddaq_status)()
    assert not w.run_stat


@pytest.mark.parametrize("master", [True, False])
def test_missing_status_warning_and_recovery(env, master):
    w = env.w
    env.link(master)
    if master:
        env.daq(1)
        path, check = env.master, w.check_daq_status
    else:
        env.log_run(START)
        path, check = env.log, w.check_gddaq_status
    data = path.read_text()
    path.unlink()
    for _ in range(6):
        env.advance()
        check()
    assert "green" not in w.save_status_label.styleSheet()
    assert any(level == "WARNING" for _, level, _ in w.log_bus._entries)
    env.write(path, data)
    check()
    assert w.run_stat and "green" in w.save_status_label.styleSheet()


def test_invalid_master_run_does_not_pollute_old_csv(env):
    env.link(master=True)
    env.daq(1)
    env.sample()
    path = env.w.filename
    env.daq("unknown")
    env.sample()
    assert len(rows(path)) == 1
    env.daq(2)
    assert env.w.run_stat and env.w.filename.endswith("run_0002.csv")


def test_confirmation_belongs_to_one_run(env, monkeypatch):
    w = env.w
    env.link(master=True)
    env.daq(1)

    def answer(*args):
        env.advance()
        env.daq(2)
        return cm.QMessageBox.Yes

    monkeypatch.setattr(cm.QMessageBox, "question", answer)
    w.stop_button.click()
    assert (
        w.run_stat
        and w.active_daq_mode == "daq_master"
        and w.filename.endswith("run_0002.csv")
    )


def test_master_retry_and_new_identity(env):
    w = env.w
    env.link(master=True)
    orig = env.a.open
    env.a.open = Mock(side_effect=OSError("busy"))
    env.daq(1)
    assert not w.run_stat
    env.a.open = orig
    w.check_daq_status()
    assert w.run_stat
    env.sample()
    env.daq(2)
    assert w.run_stat and w.column_int1 == 0 and w.filename.endswith("run_0002.csv")


def test_log_quick_restart(env):
    w = env.w
    env.link()
    env.log_run(START)
    env.sample()
    first = w.file_handle
    env.log_run(START + STOP + NEXT)
    assert first.closed and w.run_stat and w.column_int1 == 0
    assert Path(w.filename).read_text().count("session started") == 2
    handle = w.file_handle
    w.check_gddaq_status()
    assert w.file_handle is handle


def test_log_multiple_unseen_stops(env):
    env.link()
    env.log_run(START)
    env.advance()
    env.log_run(START + STOP + "Stop : 2026-12-12 12:01:02\n")
    assert not env.w.run_stat
    assert any(
        level == "WARNING" and "missed" in msg
        for _, level, msg in env.w.log_bus._entries
    )


def finish_log(env):
    env.link()
    env.log_run(START)
    env.sample()
    env.log_run(START + STOP)
    assert not env.w.run_stat


@pytest.mark.parametrize(
    "name,valid",
    [
        ("notes.txt", False),
        ("data_R0002_M00.bin", False),
        ("data_R0001_M00.bin", True),
        ("custom_R0001_M03.bin", True),
    ],
)
def test_log_activity(env, name, valid):
    finish_log(env)
    env.advance(12)
    env.write(env.run / name, "data")
    env.w.check_gddaq_status()
    assert env.w.run_stat == valid


def test_tail_flush_needs_further_activity(env):
    finish_log(env)
    file = env.run / "data_R0001_M00.bin"
    env.advance(4)
    env.write(file, "data")
    env.w.check_gddaq_status()
    env.advance(8)
    env.w.check_gddaq_status()
    assert not env.w.run_stat
    env.write(file, "data continued")
    env.w.check_gddaq_status()
    assert env.w.run_stat


def test_log_clock_rollback(env, monkeypatch):
    class Clock(cm.datetime):
        @classmethod
        def now(cls):
            return cls.fromtimestamp(env.wall)

    monkeypatch.setattr(cm, "datetime", Clock)
    finish_log(env)
    env.advance(15)
    env.write(env.run / "data_R0001_M00.bin", "data")
    env.wall -= 3600
    env.w.check_gddaq_status()
    assert env.w.run_stat


def test_restarted_idle_process(env, monkeypatch):
    w = env.w
    env.link()
    env.log_run(START)
    env.sample()
    monkeypatch.setattr(w, "is_gddaq_running", lambda: False)
    w.check_gddaq_status()
    assert not w.run_stat
    monkeypatch.setattr(w, "is_gddaq_running", lambda: True)
    for _ in range(3):
        env.advance()
        w.check_gddaq_status()
    assert not w.run_stat
    env.log_run(START + NEXT)
    assert w.run_stat


def test_linked_settings_atomic(env):
    w = env.w
    env.link()

    def change():
        dlg = env.app.activeModalWidget()
        dlg.method_combo.setCurrentIndex(1)
        dlg.search_dir_input.clear()
        dlg.on_apply()
        if dlg.isVisible():
            dlg.reject()

    cm.QTimer.singleShot(0, change)
    w.open_gddaq_settings()
    assert w.gddaq_detect_method == "log" and w.gddaq_search_dir == str(env.raw)


def mock_helper(env, monkeypatch):
    env.w.gddaq_detect_method = "memory"
    monkeypatch.setenv("XDG_RUNTIME_DIR", str(env.raw))
    monkeypatch.setattr(cm.shutil, "which", lambda name: "mock")
    monkeypatch.setattr(cm.QInputDialog, "getText", lambda *a: ("mock", True))
    monkeypatch.setattr(cm.time, "sleep", lambda *_: None)
    proc = Mock(pid=123)
    proc.poll.return_value = None

    def launch(argv, **kwargs):
        Path(argv[argv.index("-o") + 1]).write_text("{}")
        env.stop = Path(argv[argv.index("--stop-file") + 1])
        cm.QTimer.singleShot(0, env.callback)
        return proc

    monkeypatch.setattr(cm.subprocess, "Popen", launch)


def test_bad_runtime_directory(env, monkeypatch):
    mock_helper(env, monkeypatch)
    invalid = env.raw / "file"
    invalid.touch()
    monkeypatch.setenv("XDG_RUNTIME_DIR", str(invalid))
    w = env.w
    w.gddaq_connect_action.setChecked(True)
    w.toggle_gddaq_connection()
    assert not w.gddaq_connect_action.isChecked() and not w.gddaq_timer.isActive()


@pytest.mark.parametrize("close", [True, False])
def test_helper_reentrant_start(env, monkeypatch, close):
    w = env.w
    mock_helper(env, monkeypatch)
    w.show()
    env.callback = w.close if close else w.daq_connect_action.trigger
    w.gddaq_connect_action.trigger()
    if close:
        assert (
            not env.stop.exists()
            and w.gddaq_mem_proc is None
            and not w.gddaq_timer.isActive()
        )
    else:
        assert w.gddaq_timer.isActive() and not w.daq_timer.isActive()
        assert not w.daq_connect_action.isChecked()


def test_readout_replacement(monkeypatch):
    # Synthetic values only, no external processes.
    off = cm.GDDAQ_DEF_OFF
    mw, old, current = 100, 2500, 3500
    state = {
        "pid": 20,
        "mw": mw,
        "rt": old,
        "ctx": {"base": 1, "vptr_rt": 1, "regions": [(1, 5000)]},
    }
    words = {
        mw + off["readout"]: current,
        old: 2,
        current: 2,
        old + 16: mw,
        current + 16: mw,
    }
    state["mem"] = SimpleNamespace(regions=lambda: [(1, 5000)])
    monkeypatch.setattr(
        cm,
        "_gddaq_read_qstring",
        lambda m, a: "/raw" if a == mw + off["folder"] else None,
    )
    monkeypatch.setattr(cm, "_gddaq_read_u64", lambda m, a: words.get(a))
    monkeypatch.setattr(
        cm, "_gddaq_read_u8", lambda m, a: int(a == current + off["m_running"])
    )
    monkeypatch.setattr(
        cm, "_gddaq_read_i32", lambda m, a: 12 if a == current + off["rt_runno"] else 11
    )
    result = cm._gddaq_mem_snapshot(20, off, 0, 0, state)
    assert (result["running"], result["rt_runno"]) == (True, 12)


def test_one_sample_window_tolerates_timer_jitter(env):
    meter = env.w.monitor1
    meter.window_seconds = 1.0
    meter.update_params(5000)
    meter.start()
    assert meter.process(1.0) == "INIT"
    env.advance(5.01)
    assert meter.process(3.0) == "PEAK"


def test_log_touch_is_not_a_restart(env):
    path = env.run / "data_R0001_M00.bin"
    env.write(path, "original")
    finish_log(env)
    env.advance(12)
    os.utime(path, (env.wall, env.wall))
    env.w.check_gddaq_status()
    assert not env.w.run_stat


def test_short_communication_gap_recovers(env):
    env.start()
    env.sample()
    env.a.value = None
    env.sample(0.05)
    env.a.value = 2
    env.sample(0.01)
    assert len(rows(env.w.filename)) == 1
    env.sample(0.11)
    assert [r[4] for r in rows(env.w.filename)] == [1, 1]
    env.sample(0.1)
    assert rows(env.w.filename)[-1][4] == 1.2


def test_snapshot_copy_failure_removes_temp(env, monkeypatch):
    env.start()
    env.sample()
    files = set(Path().iterdir())

    def broken(src, dst):
        dst.write(src.read(10))
        raise OSError("partial copy")

    monkeypatch.setattr(cm.shutil, "copyfileobj", broken)
    assert not env.w.create_snapshot()
    assert set(Path().iterdir()) == files


def test_snapshot_without_hardlinks(env, monkeypatch):
    import errno

    env.start()
    env.sample()
    monkeypatch.setattr(
        cm.os, "link", Mock(side_effect=OSError(errno.EOPNOTSUPP, "unsupported"))
    )
    assert env.w.create_snapshot()
    assert rows(next(Path().glob("*_snapshot_*.csv"))) == rows(env.w.filename)


def test_log_unreadable_after_crash(env, monkeypatch):
    w = env.w
    env.link()
    env.log_run(START)
    env.sample()
    env.log.unlink()
    monkeypatch.setattr(w, "is_gddaq_running", lambda: False)
    w.check_gddaq_status()
    assert not w.run_stat
    assert "red" in w.save_status_label.styleSheet()


def test_real_tcp_frame_pair(env):
    import threading

    w = env.w
    w.mode_network_action.trigger()
    with socket.socket() as server1, socket.socket() as server2:
        for server, entry in ((server1, w.port1_input), (server2, w.port2_input)):
            server.bind(("127.0.0.1", 0))
            server.listen()
            entry.setText("127.0.0.1:" + str(server.getsockname()[1]))
        env.start()

        def reply(server, value):
            conn, _ = server.accept()
            with conn:
                conn.settimeout(1.0)
                if conn.recv(8) == cm.build_request(1, 3, 42, 2):
                    conn.sendall(frame(value)[:4])
                    conn.sendall(frame(value)[4:])

        threads = [
            threading.Thread(target=reply, args=(s, n))
            for n, s in enumerate((server1, server2), 1)
        ]
        for thread in threads:
            thread.start()
        env.sample()
        for thread in threads:
            thread.join(2)
    assert rows(w.filename)[0][2:] == [1.0, 2.0, 1.0, 2.0]
    # Both peers have closed cleanly. EOF must not wait for the no-data timeout.
    env.sample(0.1)
    assert w.status_label1.text() == w.status_label2.text() == "LOST"
    w.disconnect_tone.play.assert_called_once()
    assert len(rows(w.filename)) == 1
    w.stop_button.click()
    assert w.filename == "Run_0000.csv"


def test_helper_cancel_cleans_flag(env, monkeypatch):
    mock_helper(env, monkeypatch)
    monkeypatch.setattr(cm.QInputDialog, "getText", lambda *a: ("", False))
    env.w.gddaq_connect_action.trigger()
    assert not list(env.raw.glob("current_monitor_gddaq_*"))
    assert env.w.start_button.isEnabled() and env.w.daq_connect_action.isEnabled()


def test_second_alarm_survives_clear(env):
    env.a.value = env.b.value = 0
    env.start()
    env.sample()
    env.w.status_label1.clicked.emit()
    assert env.w.alarm_active and env.w.status_label2.text() == "ZERO"


@pytest.mark.parametrize("failure", ["read", "write"])
def test_disconnect_preempts_zero_and_keeps_filename(env, failure):
    w = env.w
    env.a.value = 0
    w.filename_input.setText("Run_0099.csv")
    env.start()
    env.sample()
    assert w.alarm_timer.interval() == 3000
    cm.QApplication.beep.assert_called_once()
    before = Path(w.filename).read_bytes()
    original = getattr(env.a, failure)
    setattr(env.a, failure, Mock(side_effect=cm.serial.SerialException("unplugged")))
    env.sample(0.1)
    assert w.status_label1.text() == "LOST" and w.status_label1.blink_timer.isActive()
    assert "---" in w.current1_label.text()
    assert w.monitor1.warning_state != "ZERO"
    assert w.alarm_active and w.alarm_timer.interval() < 3000
    assert w.disconnect_tone.play.call_count == 1
    w.status_label1.clicked.emit()
    env.sample()
    assert w.status_label1.text() == "LOST"
    assert w.disconnect_tone.play.call_count == 1
    w.alarm_timer.timeout.emit()
    assert w.disconnect_tone.play.call_count == 2
    cm.QApplication.beep.assert_called_once()
    w.stop_button.click()
    assert not w.alarm_active and not w.alarm_timer.isActive()
    w.disconnect_tone.stop.assert_called_once()
    assert w.filename == w.filename_input.text() == "Run_0099.csv"
    assert Path(w.filename).read_bytes() == before and w.file_handle is None
    setattr(env.a, failure, original)
    env.start()
    env.sample()
    w.stop_button.click()
    assert w.filename == "Run_0100.csv"


def test_missing_pair_silences_zero_until_disconnect_or_recovery(env):
    w = env.w
    env.a.value = 0
    env.start()
    env.sample()
    env.b.value = None
    env.sample(0.25)
    assert not w.alarm_active and not w.alarm_timer.isActive()
    assert w.status_label1.text() == "WAIT"
    env.sample(0.75)
    assert w.status_label2.text() == "LOST"
    w.disconnect_tone.play.assert_called_once()
    env.a.value = None
    env.sample(1)
    env.b.value = 0
    env.sample()
    assert w.status_label1.text() == "LOST" and w.status_label2.text() == "WAIT"
    w.disconnect_tone.stop.assert_not_called()
    cm.QApplication.beep.assert_called_once()
    env.a.value = 1
    env.sample()
    assert w.status_label2.text() == "ZERO"
    w.disconnect_tone.stop.assert_called_once()
    assert w.alarm_timer.interval() == 3000 and cm.QApplication.beep.call_count == 2
    assert len(rows(w.filename)) == 2 and w.column_int1 == 0
    w.stop_button.click()
    assert w.filename == "Run_0001.csv"


def test_lost_channel_independent_of_threshold_monitor_and_sound_switch(env):
    w = env.w
    w.single_mode_action.trigger()
    w.monitor1.enabled = False
    w.alarm_enabled = False
    env.start()
    env.a.value = None
    env.sample(5)
    assert w.status_label1.text() == "LOST" and w.status_label2.text() == "OFF"
    assert not w.alarm_active
    for enabled in (True, False):
        def change():
            dialog = env.app.activeModalWidget()
            dialog.alarm_cb.setChecked(enabled)
            dialog.accept()

        cm.QTimer.singleShot(0, change)
        w.open_monitor_settings()
        assert w.alarm_active == enabled and w.status_label1.text() == "LOST"
    w.disconnect_tone.play.assert_called_once()
    w.disconnect_tone.stop.assert_called_once()
    w.stop_button.click()
    assert w.filename == "Run_0000.csv"


def test_invalid_reading_is_not_a_disconnect(env):
    w = env.w
    env.start()
    env.a.value = 5000
    env.sample(6)
    env.a.value = None
    env.sample(0.25)
    assert not w.alarm_active and w.status_label1.text() != "LOST"
    env.a.value = 1
    env.sample()
    w.stop_button.click()
    assert w.filename == "Run_0001.csv"


def test_disconnect_falls_back_to_fast_beeps_and_stops_on_daq_change(env):
    w = env.w
    env.link(master=True)
    env.daq(3)
    w.disconnect_tone.play.return_value = False
    env.a.value = None
    env.sample(5)
    assert 0 < w.alarm_timer.interval() < 1000
    cm.QApplication.beep.assert_called_once()
    env.daq(4)
    assert not w.alarm_active and not w.alarm_timer.isActive()
    assert w.filename.endswith("run_0004.csv")
    assert w.status_label1.text() == "INIT"


def test_disconnect_tone_has_three_distinct_pulses():
    tone = cm.DisconnectTone
    samples = cm.np.frombuffer(tone.samples(), dtype="<i2")
    assert len(samples) == tone.RATE * 460 // 1000
    for start, expected in [(0, 1600), (170, 950), (340, 1600)]:
        offset = tone.RATE * start // 1000
        pulse = samples[offset:offset + tone.RATE * 120 // 1000]
        spectrum = abs(cm.np.fft.rfft(pulse))
        assert spectrum.argmax() * tone.RATE / len(pulse) == pytest.approx(expected)
        assert not samples[offset + len(pulse):offset + tone.RATE * 170 // 1000].any()


def test_crc_warning_elapsed(env):
    env.start()
    env.a.read = lambda n: b"\x01\x03\x04" + b"\x00" * 6
    for _ in range(7):
        env.sample()
    assert env.w.crc_err_warned[1]
    assert not env.w.crc_err_warned[2]
    assert env.w.status_label1.text() == "LOST"
    env.a.read = lambda n: frame(1)
    env.sample()
    assert not env.w.crc_err_warned[1]
    assert not env.w.alarm_active


@pytest.mark.skipif(os.name != "posix", reason="PTY")
def test_serial_backpressure_has_a_deadline(env):
    import pty
    import termios
    import threading

    w = env.w
    master, slave = pty.openpty()
    thread = None
    try:
        w.single_mode_action.trigger()
        w.serialport1 = env.ports[0]
        w.port1_input.setText(os.ttyname(slave))
        env.start()
        # Stop the PTY output explicitly. Buffer fullness alone is racy.
        termios.tcflow(slave, termios.TCOOFF)
        result = []
        thread = threading.Thread(
            target=lambda: result.append(w.send_data(1)), daemon=True
        )
        thread.start()
        thread.join(0.6)
        assert not thread.is_alive() and result == [False]
    finally:
        termios.tcflow(slave, termios.TCOON)
        if thread and thread.is_alive():
            w.serialport1.cancel_write()
            thread.join(1)
        w.stop_monitoring(source="shutdown")
        os.close(master)
        os.close(slave)


def test_logging_changes_during_failed_snapshot(env, monkeypatch):
    w = env.w
    env.link(master=True)
    env.daq(1)
    env.sample()
    monkeypatch.setattr(cm.os, "fsync", Mock(side_effect=OSError("flush error")))
    monkeypatch.setattr(cm.QMessageBox, "critical", lambda *a: env.daq(2))
    assert not w.create_snapshot()
    assert w.filename.endswith("run_0002.csv") and not list(env.raw.rglob("*snapshot*"))
    assert w._write_error is None


def test_gddaq_retry_after_unreadable_log(env, monkeypatch):
    w = env.w
    env.link()
    env.log_run(START)
    old_parse = w.parse_gddaq_run_log
    monkeypatch.setattr(
        w, "parse_gddaq_run_log", Mock(side_effect=OSError("temporary"))
    )
    env.log_run(START + STOP)
    assert w.run_stat
    monkeypatch.setattr(w, "parse_gddaq_run_log", old_parse)
    w.check_gddaq_status()
    assert not w.run_stat


def test_gddaq_status_failure_then_activity(env, monkeypatch):
    w = env.w
    env.link()
    env.log_run(START)
    monkeypatch.setattr(w, "is_gddaq_running", lambda: False)
    w.check_gddaq_status()
    monkeypatch.setattr(w, "is_gddaq_running", lambda: True)
    w.check_gddaq_status()
    assert not w.run_stat
    env.write(env.run / "data_R0001_M00.bin", "more")
    w.check_gddaq_status()
    assert w.run_stat


@pytest.mark.skipif(os.name != "posix", reason="PTY")
def test_serial_after_timeout_gets_new_response(env):
    import pty
    import select
    import threading

    w = env.w
    master, slave = pty.openpty()
    try:
        w.single_mode_action.trigger()
        w.port1_input.setText(os.ttyname(slave))
        w.serialport1 = env.ports[0]
        env.start()
        env.sample()
        assert select.select([master], [], [], 0.5)[0]
        assert os.read(master, 8) == cm.build_request(1, 3, 42, 2)
        os.write(master, frame(12.5))

        def device():
            for value in (2.0, 4.0):
                if not select.select([master], [], [], 1)[0]:
                    return
                if os.read(master, 8) == cm.build_request(1, 3, 42, 2):
                    os.write(master, frame(value))

        worker = threading.Thread(target=device, daemon=True)
        worker.start()
        env.sample(0.2)
        env.sample(1)
        worker.join(2)
        assert [r[2:] for r in rows(w.filename)] == [[2, 0, 0, 0], [4, 0, 3, 0]]
    finally:
        w.stop_monitoring(source="shutdown")
        os.close(master)
        os.close(slave)


@pytest.mark.parametrize("reply", [b"", b"\x01\x03\x04" + b"\x00" * 6])
def test_meter_loss_after_one_second_without_a_valid_response(env, reply):
    w = env.w
    env.start()
    env.sample(2)
    env.a.read = lambda n: reply
    env.sample(0.99)
    assert w.status_label1.text() == "WAIT" and not w.alarm_active
    env.sample(0.01)
    assert w.status_label1.text() == "LOST" and w.alarm_active
    assert "no valid response for ~1s" in w.log_bus.get_latest_text()
    w.disconnect_tone.play.assert_called_once()
    w.stop_button.click()
    assert w.filename == "Run_0000.csv"


def test_slow_sampling_warns_at_first_failed_poll_past_deadline(env):
    env.w.update_interval = 5000
    env.start()
    env.a.value = None
    env.sample(5.1)
    assert env.w.recv_warned_1 and not env.w.recv_warned_2


def test_rapid_run_changes_and_shutdown(env):
    env.link(master=True)
    for i in range(1, 11):
        env.daq(i)
        env.sample()
        assert len(rows(env.w.filename)) == 1 and env.w.column_int1 == 1
    w = env.w
    handle = w.file_handle
    w.close()
    assert handle.closed and not w.timer.isActive() and not w.daq_timer.isActive()


def test_directory_removed_while_logging(env):
    env.link()
    env.log_run(START)
    env.log.unlink()
    env.run.rmdir()
    env.w.check_gddaq_status()
    assert not env.w.run_stat
