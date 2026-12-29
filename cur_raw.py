#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# Real-time Current Monitor
# Author: ZhiCheng Zhang <zhangzhicheng@cnncmail.cn>
#
# This program is free software: you can redistribute it and/or modify
# it under the terms of the GNU General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.
#
# This program is distributed in the hope that it will be useful,
# but WITHOUT ANY WARRANTY; without even the implied warranty of
# MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
# GNU General Public License for more details.
#
# You should have received a copy of the GNU General Public License
# along with this program.  If not, see <https://www.gnu.org/licenses/>.

import sys
import os
import re
import struct
import time
import json

# ======================================================================
# GDDAQ 内存读取核心 (GDDAQ memory-read core, stdlib only)
#
# 本段是 "Process Memory (root)" 联动方式的全部底层实现: 定位 gddaq 进程,
# 在其内存中找到 MainWindow/ReadoutThread 实例并读出运行状态。偏移的推导
# 过程与反汇编证据见同目录的 gddaq_memread.py —— 该文件保留为**独立的
# 诊断工具** (--dump/--check), 运行时不被本程序依赖。
#
# 关键设计: 这段代码位于所有 GUI/科学库 import **之前**, 以
# `--gddaq-mem-helper` 命令行标志触发守护模式 —— GUI 通过
# `sudo <本程序> --gddaq-mem-helper ...` 拉起自身的一个 root 副本, 该副本
# 只执行下面的纯标准库循环并退出, 不加载 PyQt5/numpy 等。好处:
#   1. root 下运行的代码面最小 (最小提权原则);
#   2. 打包后无需目标机器安装 python3 (可执行文件自带解释器);
#   3. 无需 --add-data 附带任何外部脚本文件。
# (This stdlib-only core runs as the root helper: the GUI spawns
#  `sudo <this program> --gddaq-mem-helper ...`; the root copy never
#  imports the GUI/scientific stack. No system python3, no external
#  script files needed in packaged builds.)
# ======================================================================

# 已验证的适配目标; 同版本重新编译后仍可能需要重新验证布局。
# Validated target; a rebuilt binary of the same version may need revalidation.
GDDAQ_DEFAULT_VERSION = "caen_20260709"
GDDAQ_VERSIONS = {GDDAQ_DEFAULT_VERSION: "GDDAQ-CAEN (20260709)"}

# CAEN 默认偏移 (已验证二进制的实证值; 可用 --off-xxx 覆盖)
# (Validated CAEN offsets; overridable)
GDDAQ_DEF_OFF = dict(
    folder=0x158, prefix=0x160, run=0x168,
    lefolder=0x170, lerun=0x180,
    readout=0x110,
    m_running=0x23, rt_runno=0x38,
)
GDDAQ_DEF_VT = dict(mainwindow=0x140fb8, readoutthread=0x141a18)  # 相对 PIE 基址
GDDAQ_TARGET_SYMS = dict(
    mainwindow="_ZTV10MainWindow",
    readoutthread="_ZTV13ReadoutThread",
)


class ElfFile:
    """只读 ELF 解析 (PT_LOAD / PT_DYNAMIC / .symtab), 供 vtable 符号定位"""

    def __init__(self, path):
        with open(path, "rb") as f:
            self.d = f.read()
        if self.d[:4] != b"\x7fELF":
            raise ValueError("not ELF: %s" % path)
        if self.d[4] != 2:
            raise ValueError("only ELF64 supported")
        self.e_phoff = struct.unpack_from("<Q", self.d, 0x20)[0]
        self.e_phentsize = struct.unpack_from("<H", self.d, 0x36)[0]
        self.e_phnum = struct.unpack_from("<H", self.d, 0x38)[0]
        self.loads = []
        self.dyn_phdr = None
        for i in range(self.e_phnum):
            o = self.e_phoff + i * self.e_phentsize
            p_type, p_flags, p_offset, p_vaddr, p_paddr, p_filesz, p_memsz, p_align = \
                struct.unpack_from("<IIQQQQQQ", self.d, o)
            if p_type == 1:      # PT_LOAD
                self.loads.append((p_vaddr, p_offset, p_filesz, p_memsz))
            elif p_type == 2:    # PT_DYNAMIC
                self.dyn_phdr = (p_vaddr, p_offset, p_filesz)
        self._dyn = None

    def v2o(self, va):
        for vaddr, off, _fsz, msz in self.loads:
            if vaddr <= va < vaddr + msz:
                return off + (va - vaddr)
        return None

    def dynamic(self):
        if self._dyn is not None:
            return self._dyn
        tags = {}
        if self.dyn_phdr:
            va, off, size = self.dyn_phdr
            for i in range(size // 16):
                t, v = struct.unpack_from("<QQ", self.d, off + i * 16)
                if t == 0:
                    break
                tags[t] = v
        self._dyn = tags
        return tags

    def symtab(self):
        """从 section header 读 .symtab (vtable 这类局部符号只在这里)"""
        try:
            e_shoff = struct.unpack_from("<Q", self.d, 0x28)[0]
            e_shentsize = struct.unpack_from("<H", self.d, 0x3A)[0]
            e_shnum = struct.unpack_from("<H", self.d, 0x3C)[0]
        except struct.error:
            return {}
        if not e_shoff or not e_shnum:
            return {}
        out = {}
        for i in range(e_shnum):
            o = e_shoff + i * e_shentsize
            try:
                nm, typ, flags, addr, off, sz, link = struct.unpack_from("<IIQQQQI", self.d, o)
            except struct.error:
                break
            if typ != 2:      # SHT_SYMTAB
                continue
            so = e_shoff + link * e_shentsize
            str_off = struct.unpack_from("<Q", self.d, so + 0x18)[0]
            for k in range(sz // 24):
                p = off + k * 24
                if p + 24 > len(self.d):
                    break
                n, info, other, shx, val, size = struct.unpack_from("<IBBHQQ", self.d, p)
                if not n:
                    continue
                e = self.d.find(b"\0", str_off + n)
                name = self.d[str_off + n:e].decode(errors="replace")
                if val:
                    out[name] = val
        return out


_GDDAQ_MAPS_RE = re.compile(r"^([0-9a-f]+)-([0-9a-f]+)\s+(\S{4})\s+([0-9a-f]+)\s+\S+\s+\d+\s*(.*)$")


def _gddaq_parse_maps(text):
    """解析 /proc/<pid>/maps (设备号第 4 格、inode 第 5 格、路径才是第 6 格)"""
    out = []
    for ln in text.splitlines():
        m = _GDDAQ_MAPS_RE.match(ln)
        if not m:
            continue
        lo, hi, perms, off, path = m.groups()
        path = path.strip()
        if path.endswith("(deleted)"):
            path = path[: -len("(deleted)")].rstrip()
        out.append(dict(lo=int(lo, 16), hi=int(hi, 16), perms=perms,
                        off=int(off, 16), path=path))
    return out


class ProcMem:
    """只读 /proc/<pid>/mem, 不 ptrace attach, 不会暂停目标进程"""

    def __init__(self, pid):
        self.pid = pid
        self.fd = os.open("/proc/%d/mem" % pid, os.O_RDONLY)
        self.maps = self._read_maps()

    def _read_maps(self):
        try:
            with open("/proc/%d/maps" % self.pid) as f:
                return _gddaq_parse_maps(f.read())
        except OSError:
            return []

    def read(self, addr, n):
        try:
            return os.pread(self.fd, n, addr)
        except OSError:
            return b""

    def regions(self, writable_only=True):
        rs = []
        for m in self.maps:
            if writable_only and "w" not in m["perms"]:
                continue
            rs.append((m["lo"], m["hi"]))
        return rs

    def close(self):
        try:
            os.close(self.fd)
        except OSError:
            pass


def _gddaq_read_qstring(mem, addr, maxlen=1024):
    """addr 处是 QString 对象 (8 字节指向 QStringData)。返回 str 或 None"""
    raw = mem.read(addr, 8)
    if len(raw) != 8:
        return None
    d = struct.unpack("<Q", raw)[0]
    if not d:
        return None
    hdr = mem.read(d, 24)
    if len(hdr) != 24:
        return None
    size = struct.unpack_from("<i", hdr, 4)[0]
    offset = struct.unpack_from("<q", hdr, 16)[0]
    if size < 0 or size > maxlen:
        return None
    if offset < 0 or offset > (1 << 24):
        return None
    data = mem.read(d + offset, size * 2)
    if len(data) < size * 2:
        return None
    return data.decode("utf-16-le", errors="replace")


def _gddaq_read_u64(mem, addr):
    b = mem.read(addr, 8)
    return struct.unpack("<Q", b)[0] if len(b) == 8 else None


def _gddaq_read_u8(mem, addr):
    b = mem.read(addr, 1)
    return b[0] if len(b) == 1 else None


def _gddaq_read_i32(mem, addr):
    b = mem.read(addr, 4)
    return struct.unpack("<i", b)[0] if len(b) == 4 else None


def _gddaq_in_regions(addr, regions):
    for lo, hi in regions:
        if lo <= addr < hi:
            return True
    return False


def _gddaq_scan_groups(mem, deep=False):
    """可写区域分组并排序: 栈/小段 → heap → 匿名可写 (文件映射默认跳过)"""
    rw = [m for m in mem.maps if "w" in m["perms"]]
    stacks = [m for m in rw if m["path"] == "[stack]"]
    heap = [m for m in rw if m["path"] == "[heap]"]
    small = [m for m in rw if (m["hi"] - m["lo"]) < (4 << 20)
             and m not in stacks and m not in heap]
    rest = [m for m in rw if m not in stacks and m not in heap and m not in small]
    anon = [m for m in rest if not m["path"]]
    fileb = [m for m in rest if m["path"]]
    g = [("[stack]+小段", stacks + small), ("[heap]", heap), ("匿名可写", anon)]
    if deep:
        g.append(("文件映射可写", fileb))
    return [(lab, [(m["lo"], m["hi"]) for m in rs]) for lab, rs in g if rs]


def _gddaq_find_by_vptr(mem, vptr, groups, budget=30.0):
    """在给定区域里找对象头 (第 0 个字 == vptr), 一组命中即停"""
    pat = struct.pack("<Q", vptr)
    found = []
    t0 = time.monotonic()
    over = False
    hit_group = None
    CH = 8 << 20
    for label, regions in groups:
        if time.monotonic() - t0 >= budget:
            over = True
            break
        for lo, hi in regions:
            a = lo
            prev = b""
            while a < hi:
                if time.monotonic() - t0 >= budget:
                    over = True
                    break
                n = min(CH, hi - a)
                buf = mem.read(a, n)
                if time.monotonic() - t0 >= budget:
                    over = True
                    break
                if not buf:
                    a += n
                    prev = b""
                    continue
                i = 0
                while True:
                    if time.monotonic() - t0 >= budget:
                        over = True
                        break
                    j = buf.find(pat, i)
                    if j < 0:
                        break
                    found.append(a + j)
                    i = j + 1
                if over:
                    break
                if prev:                      # 跨块边界的匹配
                    j = (prev + buf).find(pat)
                    if j >= 0:
                        found.append(a - len(prev) + j)
                prev = buf[-16:]
                a += len(buf)
            if over:
                break
        if found:
            hit_group = label
        if found or over:
            break
    return sorted(set(found)), dict(seconds=time.monotonic() - t0, budget_hit=over,
                                    group=hit_group)


def _gddaq_classify_candidate(mem, mw, off, regions):
    """给一个候选 MainWindow 地址打分并抽出字段"""
    res = dict(addr=mw, score=0)
    folder = _gddaq_read_qstring(mem, mw + off["folder"])
    prefix = _gddaq_read_qstring(mem, mw + off["prefix"])
    run = _gddaq_read_qstring(mem, mw + off["run"])
    lerun = _gddaq_read_u64(mem, mw + off["lerun"])
    lefolder = _gddaq_read_u64(mem, mw + off["lefolder"])
    rt = _gddaq_read_u64(mem, mw + off["readout"])

    if folder and ("/" in folder):
        res["score"] += 3
        res["file_folder"] = folder
    if prefix and 0 < len(prefix) <= 64 and re.fullmatch(r"[\w\-.]+", prefix):
        res["score"] += 1
        res["file_prefix"] = prefix
    if run is not None and re.fullmatch(r"\d{0,6}", run):
        res["score"] += 2
        res["run_number"] = run
    if lerun and _gddaq_in_regions(lerun, regions):
        res["score"] += 1
    if lefolder and _gddaq_in_regions(lefolder, regions):
        res["score"] += 1
    if rt and _gddaq_in_regions(rt, regions):
        res["score"] += 1
        res["mReadoutThread"] = rt
    return res


def _gddaq_heuristic_fields(mem, mw, regions, lo=0x100, hi=0x220):
    """偏移漂移兜底: 在 MainWindow 内部一段范围找像 QString 的成员"""
    out = {}
    for o in range(lo, hi, 8):
        s = _gddaq_read_qstring(mem, mw + o)
        if not s:
            continue
        if "/" in s and s.startswith("/"):
            out.setdefault("file_folder", (o, s))
        elif re.fullmatch(r"\d{1,6}", s):
            out.setdefault("run_number", (o, s))
        elif re.fullmatch(r"[\w\-.]+", s):
            out.setdefault("file_prefix", (o, s))
    return out


def _gddaq_find_gui_pid():
    """按进程名 (comm/cmdline) 找 gddaq 进程"""
    try:
        entries = os.listdir("/proc")
    except OSError:
        entries = []
    for e in entries:
        if not e.isdigit():
            continue
        try:
            with open("/proc/%s/comm" % e) as f:
                comm = f.read().strip()
        except OSError:
            continue
        if not comm.startswith("gddaq"):
            continue
        try:
            with open("/proc/%s/cmdline" % e, "rb") as f:
                cmd = f.read().replace(b"\0", b" ").decode(errors="replace")
        except OSError:
            cmd = ""
        if "gddaq" in cmd:
            return int(e)
    return None


def _gddaq_exe_base(mem, pid, notes=None):
    """PIE 载入基址 = exe 第一个 offset=0 映射的起始地址 (多级兜底)"""
    if notes is None:
        notes = []
    exe = ""
    try:
        exe = os.readlink("/proc/%d/exe" % pid)
        if exe.endswith(" (deleted)"):
            exe = exe[: -len(" (deleted)")]
    except OSError as e:
        notes.append("读 /proc/%d/exe 失败: %s" % (pid, e))

    base = None
    cands = [m for m in mem.maps if exe and m["path"] == exe and m["off"] == 0]
    if cands:
        base = min(c["lo"] for c in cands)
    else:
        want = os.path.basename(exe) if exe else "gddaq"
        cands = [m for m in mem.maps if os.path.basename(m["path"]) == want and m["off"] == 0]
        if cands:
            base = min(c["lo"] for c in cands)
    if base is None:
        # 不依赖路径的强校验: exe 文件头与映射内容比对
        try:
            with open("/proc/%d/exe" % pid, "rb") as f:
                head = f.read(16)
            for m in sorted(mem.maps, key=lambda x: x["lo"]):
                if m["off"] != 0 or "r" not in m["perms"]:
                    continue
                if head and mem.read(m["lo"], len(head)) == head:
                    base = m["lo"]
                    break
        except OSError:
            pass
    if base is None:
        for m in sorted(mem.maps, key=lambda x: x["lo"]):
            if "r" not in m["perms"] or m["off"] != 0:
                continue
            if mem.read(m["lo"], 4) == b"\x7fELF":
                base = m["lo"]
                break
    if base is None:
        raise RuntimeError("无法定位 gddaq 的载入基址")
    return base, exe


def _gddaq_resolve(pid, off, vptr_mw, vptr_rt, mem=None, scan_budget=30.0):
    """定位 MainWindow 实例, 返回 (best, ctx)"""
    close = False
    if mem is None:
        mem = ProcMem(pid)
        close = True
    try:
        notes = []
        base, exe = _gddaq_exe_base(mem, pid, notes)

        # 优先从目标进程自己的 ELF 里取 vtable 符号地址 (二进制升级自适应)
        try:
            elf = ElfFile("/proc/%d/exe" % pid)
            syms = elf.symtab()
            for key in ("mainwindow", "readoutthread"):
                v = syms.get(GDDAQ_TARGET_SYMS[key])
                if v:
                    # vptr 指向 vtable 第 3 格 (前两格是 offset-to-top 与 typeinfo)
                    if key == "mainwindow":
                        vptr_mw = v + 16
                    else:
                        vptr_rt = v + 16
                else:
                    notes.append("%s 不在符号表里，用默认值" % GDDAQ_TARGET_SYMS[key])
        except Exception as e:
            notes.append("读 exe 符号失败(%s)，用默认值" % type(e).__name__)

        groups = _gddaq_scan_groups(mem)
        cands, stats = _gddaq_find_by_vptr(mem, base + vptr_mw, groups,
                                           budget=scan_budget)
        regions = [r for _lab, rs in groups for r in rs]
        if not cands:
            return None, dict(base=base, exe=exe, vptr_mw=vptr_mw, vptr_rt=vptr_rt,
                              regions=regions, notes=notes, scan=stats)
        scored = [_gddaq_classify_candidate(mem, c, off, regions) for c in cands]
        scored.sort(key=lambda x: -x["score"])
        ctx = dict(base=base, exe=exe, vptr_mw=vptr_mw, vptr_rt=vptr_rt,
                   regions=regions, notes=notes, scan=stats)
        return scored[0], ctx
    finally:
        if close:
            mem.close()


def _gddaq_mem_snapshot(pid, off, vptr_mw, vptr_rt, state, scan_budget=30.0):
    """读一次 gddaq 状态, 返回 dict (供守护循环写入状态文件)"""
    st = dict(pid=pid, running=None, run_number=None, file_folder=None,
              file_prefix=None, ts=time.time())
    deadline = time.monotonic() + scan_budget

    mem = state.get("mem")
    if mem is None or state.get("pid") != pid:
        if mem:
            mem.close()
        mem = ProcMem(pid)          # 需要 root
        state["mem"] = mem
        state["pid"] = pid
        state["mw"] = None

    mw = state.get("mw")
    if mw is None:
        best, ctx = _gddaq_resolve(pid, off, vptr_mw, vptr_rt, mem=mem,
                                 scan_budget=max(0.0, deadline - time.monotonic()))
        state["ctx"] = ctx
        if best is None:
            st["note"] = "没定位到 MainWindow 实例 (gddaq 版本可能已变化)"
            return st
        mw = best["addr"]
        state["mw"] = mw
        state["rt"] = best.get("mReadoutThread")

    f = _gddaq_read_qstring(mem, mw + off["folder"])
    p = _gddaq_read_qstring(mem, mw + off["prefix"])
    r = _gddaq_read_qstring(mem, mw + off["run"])
    if not (f and "/" in f):
        # 固定偏移读不到 → 就近启发式兜底 (偏移漂移)
        g = _gddaq_heuristic_fields(mem, mw, state.get("ctx", {}).get(
            "regions", mem.regions()))
        if "file_folder" in g:
            f = g["file_folder"][1]
        if "run_number" in g:
            r = g["run_number"][1]
        if "file_prefix" in g and not p:
            p = g["file_prefix"][1]
    st["file_folder"] = f
    st["file_prefix"] = p
    st["run_number"] = int(r) if (r and r.isdigit()) else None

    # The GUI may replace its readout object while the previous one is still alive.
    current_rt = _gddaq_read_u64(mem, mw + off["readout"])
    rt = state.get("rt") if current_rt is None else current_rt
    ctx = state.get("ctx", {})
    regs = ctx.get("regions") or mem.regions()
    base = ctx.get("base")
    vptr_rt_real = (base + ctx["vptr_rt"]) if (base and ctx.get("vptr_rt")) else None

    # ReadoutThread 自校验: 指针在映射内 且 vptr 匹配
    if not (rt and _gddaq_in_regions(rt, regs) and vptr_rt_real
            and _gddaq_read_u64(mem, rt) == vptr_rt_real):
        hit = None
        if vptr_rt_real:
            groups = _gddaq_scan_groups(mem)
            found, _st = _gddaq_find_by_vptr(
                mem, vptr_rt_real, groups,
                budget=max(0.0, min(10.0, deadline - time.monotonic())))
            if found:
                hit = next((addr for addr in found
                            if _gddaq_read_u64(mem, addr + 0x10) == mw), None)
        if hit:
            st["note"] = "mReadoutThread 偏移已失效, 已按 vtable 重新定位"
            rt = hit
        else:
            rt = None
            st["note"] = "找不到合法的 ReadoutThread 实例 (偏移可能已失效)"
    state["rt"] = rt

    if rt:
        running = _gddaq_read_u8(mem, rt + off["m_running"])
        back = _gddaq_read_u64(mem, rt + 0x10)   # mMainWindow 应回指 MainWindow
        if (running in (0, 1)) and (back == mw):
            st["running"] = (running == 1)
            st["rt_verified"] = True
        else:
            st["rt_verified"] = False
            st["note"] = (st.get("note") or "") + "; ReadoutThread 自校验失败"
        st["rt_runno"] = _gddaq_read_i32(mem, rt + off["rt_runno"])
    return st


def _gddaq_pid_alive(pid):
    """进程是否仍存活 (信号 0 探测; EPERM 也算存活)"""
    if pid is None:
        return False
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False


def _gddaq_hprint(msg):
    """helper 模式安全打印 (windowed 打包下 stdout 可能为 None)"""
    try:
        if sys.stdout is not None:
            print(msg, flush=True)
    except Exception:
        pass


def gddaq_mem_helper_main(argv):
    """GDDAQ 内存读取守护进程入口 (root 下由本程序自身调用)

    用法: <本程序> --gddaq-mem-helper -o <状态文件> --stop-file <停止标志>
    循环: 每轮读一次 gddaq 内存状态 → 原子写 JSON (chmod 0644);
    gddaq 缺席/重启时自动跟随; 停止标志被删除即干净退出。
    """
    import argparse
    ap = argparse.ArgumentParser(prog="gddaq-mem-helper", add_help=True)
    ap.add_argument("-i", "--interval", type=float, default=1.0)
    ap.add_argument("-o", "--out", required=True,
                    help="状态 JSON 输出路径 (原子替换)")
    ap.add_argument("--stop-file", required=True,
                    help="停止标志: 该文件被删除即退出")
    ap.add_argument("--pid", type=int, default=None)
    ap.add_argument("--gddaq-version", choices=tuple(GDDAQ_VERSIONS),
                    default=GDDAQ_DEFAULT_VERSION,
                    help="内存布局适配版本 (默认: %(default)s)")
    ap.add_argument("--scan-budget", type=float, default=30.0)
    ap.add_argument("--vptr-mw", type=lambda x: int(x, 0), default=GDDAQ_DEF_VT["mainwindow"])
    ap.add_argument("--vptr-rt", type=lambda x: int(x, 0), default=GDDAQ_DEF_VT["readoutthread"])
    for k, v in GDDAQ_DEF_OFF.items():
        ap.add_argument("--off-" + k.replace("_", "-"), type=lambda x: int(x, 0), default=v)
    args = ap.parse_args(argv)
    if not 0 <= args.scan_budget < float("inf"):
        ap.error("--scan-budget must be finite and non-negative")

    off = dict(GDDAQ_DEF_OFF)
    for k in list(GDDAQ_DEF_OFF):
        off[k] = getattr(args, "off_" + k)

    out_path = os.path.abspath(args.out)
    stop_path = os.path.abspath(args.stop_file)
    pid = args.pid or _gddaq_find_gui_pid()

    def write_status(st):
        # 每轮发布心跳; 时间戳标识本次发布, 不依赖状态是否变化。
        # Publish every poll, including idle/error states; logs alone are deduplicated.
        st["ts"] = time.time()
        tmp = out_path + ".tmp"
        with open(tmp, "w") as f:
            f.write(json.dumps(st, ensure_ascii=False) + "\n")
        os.replace(tmp, out_path)
        # root 写出的文件须放宽读权限, 普通用户的 GUI 才能读
        try:
            os.chmod(out_path, 0o644)
        except OSError:
            pass

    def null_status(note="gddaq process not found", status="process_missing", pid=None):
        return dict(pid=pid, status=status, running=None, run_number=None,
                    file_folder=None, file_prefix=None, ts=time.time(), note=note)

    state = {}
    lastkey = None
    last_err = None
    _gddaq_hprint("gddaq-mem-helper started (pid=%d, version=%s)"
                  % (os.getpid(), args.gddaq_version))
    while True:
        # 停止标志被删除 → 干净退出
        if not os.path.exists(stop_path):
            if state.get("mem") is not None:
                state["mem"].close()
            _gddaq_hprint("stop-file 已删除，退出守护循环")
            break

        # gddaq 缺席/死亡时自动 (重) 找 pid
        if pid is None or not _gddaq_pid_alive(pid):
            newpid = _gddaq_find_gui_pid()
            if newpid is None:
                if pid is not None:
                    _gddaq_hprint("gddaq (pid=%d) 已退出，等待其重新启动..." % pid)
                    lastkey = None
                pid = None
                if state.get("mem") is not None:
                    try:
                        state["mem"].close()
                    except Exception:
                        pass
                state = {}
                nkey = (None, None, None)
                write_status(null_status())
                lastkey = nkey
                time.sleep(max(0.05, args.interval))
                continue
            if newpid != pid:
                _gddaq_hprint("gddaq pid = %d（重新定位）" % newpid)
                pid = newpid
                lastkey = None
                last_err = None
                if state.get("mem") is not None:
                    try:
                        state["mem"].close()
                    except Exception:
                        pass
                state = {}

        try:
            st = _gddaq_mem_snapshot(pid, off, args.vptr_mw, args.vptr_rt,
                                     state, args.scan_budget)
        except Exception as e:
            msg = "%s: %s" % (type(e).__name__, e)
            if msg != last_err:   # 同一错误去重, 避免每轮刷屏
                _gddaq_hprint("[warn] %s" % msg)
                last_err = msg
            if state.get("mem") is not None:
                state["mem"].close()
            state = {}
            # 只清扫描缓存, pid 保留: 进程死亡由循环顶部的存活检查统一处理
            nkey = (None, None, None)
            write_status(null_status("snapshot failed: %s" % e,
                                     status="read_error", pid=pid))
            lastkey = nkey
            time.sleep(max(0.2, args.interval))
            continue
        last_err = None
        st["status"] = "ok" if type(st.get("running")) is bool else "read_error"
        active_run = st.get("rt_runno") if st.get("running") else st.get("run_number")
        key = (st["status"], st.get("running"), active_run, st.get("file_folder"))
        if key != lastkey:
            _gddaq_hprint("state: running=%s run=%s folder=%s"
                          % (st.get("running"), active_run,
                             st.get("file_folder")))
            lastkey = key
        write_status(st)
        time.sleep(max(0.05, args.interval))


# ---- root helper 模式入口: 必须位于所有 GUI/科学库 import 之前 ----
# (Entry point for the root helper copy; must stay BEFORE all GUI imports)
if "--gddaq-mem-helper" in sys.argv[1:]:
    _rest = [a for a in sys.argv[1:] if a != "--gddaq-mem-helper"]
    gddaq_mem_helper_main(_rest)
    sys.exit(0)
# ===================== GDDAQ 内存读取核心结束 =====================

import math
import getpass
import tempfile
import atexit
import glob
import serial
from serial.tools import list_ports
import numpy as np
import shutil
import errno
import socket
import subprocess
from datetime import datetime
from decimal import Decimal, getcontext
from PyQt5 import QtWidgets, QtCore, QtGui
from PyQt5.QtWidgets import (QApplication, QMainWindow, QVBoxLayout, QWidget, QLabel, 
                             QPushButton, QHBoxLayout, QGridLayout, QLineEdit, QFileDialog,
                             QMessageBox, QComboBox, QDialog, QTextBrowser, QInputDialog, QScrollArea,
                             QCompleter, QFileSystemModel)
from PyQt5.QtCore import (QTimer, QUrl)
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
from matplotlib import rcParams
from bisect import bisect_right
from collections import deque

# 文件锁及平台相关的串口异常
if os.name == 'nt':  # Windows
    import msvcrt
    METER_IO_ERRORS = (OSError,)
else:  # Linux/Unix
    import fcntl
    import termios
    # On unplug, reset_input_buffer() can raise termios.error before write().
    METER_IO_ERRORS = (OSError, termios.error)

# 设置高精度计算
getcontext().prec = 15  # 设置Decimal精度为15位小数

# 设置Matplotlib参数
rcParams['font.size'] = 8
rcParams['axes.grid'] = True
rcParams['grid.linestyle'] = 'dotted'
rcParams['grid.alpha'] = 0.7

# 应用版本号 (与 about.html 中显示的版本保持一致)
# Application version (kept in sync with the version shown in about.html)
VERSION = "v1.1.6"
METER_RESPONSE_TIMEOUT = 1.0  # Seconds since the last complete, validated frame.

# 单位到 mA 的转换系数 (模块级常量, 供主窗口与设置对话框共用)
# (Unit-to-mA conversion factors, shared by the main window and settings dialogs)
UNIT_FACTORS = {
    "mA": 1.0,
    "μA": 0.001,
    "nA": 0.000001
}


def linked_csv_filename(run_name, run_number):
    """联动模式采用外部轮号，不足四位时补零。"""
    return f"{run_name}_{run_number:04d}.csv"


def above_threshold(value, limit):
    """Compare a meter reading to a physical threshold at the meter's float32 precision."""
    return value > limit and not math.isclose(value, limit, rel_tol=2 ** -24)


class CurrentSpinBox(QtWidgets.QDoubleSpinBox):
    """Current input with a fixed physical resolution of 0.0001 nA."""

    def __init__(self, value_ma, unit="mA", maximum_ma=99999.0):
        super().__init__()
        self.unit = "mA"
        self.maximum_ma = max(maximum_ma, value_ma)
        self.setDecimals(10)
        self.setRange(0.0, self.maximum_ma)
        self.setValue(value_ma)
        self.set_unit(unit)

    def value_ma(self):
        return self.value() * UNIT_FACTORS[self.unit]

    def set_unit(self, unit):
        value_ma = self.value_ma()
        self.unit = unit
        factor = UNIT_FACTORS[unit]
        self.setDecimals(10 + round(math.log10(factor)))
        self.setRange(0.0, self.maximum_ma / factor)
        self.setValue(value_ma / factor)

# CRC calculation function
def calculate_crc(data):
    crc = 0xFFFF
    for byte in data:
        crc ^= byte
        for _ in range(8):
            if crc & 0x0001:
                crc >>= 1
                crc ^= 0xA001
            else:
                crc >>= 1
    return crc

# Build request function
def build_request(slave_address, function_code, start_address, quantity):
    request = struct.pack('>B B H H', slave_address, function_code, start_address, quantity)
    crc = calculate_crc(request)
    request += struct.pack('<H', crc)  # CRC 的低字节在前，高字节在后
    return request

# Parse response function
def parse_response(response):
    # 解析帧内容
    slave_address = response[0]
    function_code = response[1]
    byte_count = response[2]
    data = response[3:3 + byte_count]

    # 提取寄存器数据
    registers = []
    for i in range(0, len(data), 2):
        register_value = int.from_bytes(data[i:i+2], byteorder='big')
        registers.append(register_value)

    return slave_address, function_code, registers

# 校验 Modbus RTU 响应帧 (Validate Modbus RTU response frame)
def validate_response(response, slave_address=1, function_code=3):
    """校验响应帧: 从站地址 / 功能码(含异常位) / 字节数 / CRC。
    防止串口噪声或错位帧被当作有效数据解析。
    Validate a response frame: slave address, function code (including the
    exception bit), byte count and CRC. Guards against noise and misaligned
    frames being parsed as valid data."""
    if len(response) != 9:
        return False
    if response[0] != slave_address:
        return False
    func = response[1]
    if func == (function_code | 0x80):
        # Modbus 异常响应帧, 无寄存器数据 (exception frame: no register data)
        return False
    if func != function_code:
        return False
    if response[2] != 4:  # 2 个寄存器 = 4 字节 (2 registers = 4 bytes)
        return False
    # CRC 校验, 低字节在前 (CRC check, low byte first)
    received_crc = int.from_bytes(response[-2:], byteorder='little')
    return calculate_crc(response[:-2]) == received_crc

# 格式转换
def hex2float(h):
    # 将32位整数位模式重解释为 IEEE754 单精度浮点
    # (Reinterpret a 32-bit pattern as an IEEE754 float; replaces the old
    #  ctypes pointer cast which relied on undocumented overflow behaviour)
    return struct.unpack('>f', struct.pack('>I', int(h, 16)))[0]

# 获取资源的绝对路径，用于 PyInstaller 打包
def resource_path(relative_path):
    try:
        # PyInstaller 创建临时文件夹，将路径存储在 _MEIPASS 中
        base_path = sys._MEIPASS
    except Exception:
        # 回退到脚本所在目录而非工作目录: 从任意目录启动脚本时仍能定位资源
        # (Fall back to the script's directory, not the CWD, so resources are
        #  found regardless of where the interpreter was launched)
        base_path = os.path.dirname(os.path.abspath(__file__))

    return os.path.join(base_path, relative_path)

class SingleInstanceLock:
    """跨平台单实例锁管理器"""
    def __init__(self, lock_file_name=None):
        # 锁文件名默认包含用户名: /tmp 是全局共享目录, 不同用户不应互相阻塞
        # (Default lock name includes the username: /tmp is shared between
        #  users, different users should not block each other)
        if lock_file_name is None:
            try:
                user = getpass.getuser()
            except Exception:
                user = str(os.getuid()) if os.name != 'nt' else "user"
            lock_file_name = f"current_monitor_{user}.lock"
        self.lock_file_name = lock_file_name
        self.lock_file_path = os.path.join(tempfile.gettempdir(), lock_file_name)
        self.lock_file = None
        
    def acquire_lock(self):
        """获取锁"""
        try:
            # 以 'a+' 打开而非 'w': 抢锁失败的进程不会截断正在运行实例写入的 PID
            # ('a+' instead of 'w': a losing process won't truncate the PID
            #  written by the instance holding the lock)
            self.lock_file = open(self.lock_file_path, 'a+')
            
            if os.name == 'nt': # Windows 系统
                # 锁定文件的前10个字节，LK_NBLCK 表示非阻塞锁
                # ('a+' 模式下先回到文件头, 确保锁定的是前10个字节)
                self.lock_file.seek(0)
                msvcrt.locking(self.lock_file.fileno(), msvcrt.LK_NBLCK, 10)
            else: # Linux/Unix 系统
                fcntl.flock(self.lock_file.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                
            # 获取锁成功后才清空旧内容并写入进程ID
            # (Lock acquired: clear stale content, then write our PID)
            self.lock_file.seek(0)
            self.lock_file.truncate()
            self.lock_file.write(str(os.getpid()))
            self.lock_file.flush()
            # 注册退出时释放锁
            atexit.register(self.release_lock)
            return True
        except (IOError, OSError):
            if self.lock_file:
                try:
                    self.lock_file.close()
                except Exception:
                    pass
                self.lock_file = None
            return False
    
    def release_lock(self):
        """释放锁"""
        if self.lock_file:
            try:
                if os.name == 'nt': # Windows 解锁
                    self.lock_file.seek(0)
                    msvcrt.locking(self.lock_file.fileno(), msvcrt.LK_UNLCK, 10)
                else: # Linux 解锁
                    fcntl.flock(self.lock_file.fileno(), fcntl.LOCK_UN)
                
            except Exception:
                pass
            finally:
                # Keep the inode: unlinking after unlock lets concurrent
                # instances acquire locks on two different files at this path.
                try:
                    self.lock_file.close()
                finally:
                    self.lock_file = None

class LogBus(QtCore.QObject):   # 类: 日志总线 (单例, 发布-订阅)
    """日志总线：单例，收集最近 100 条日志并通过信号广播更新。
    Log bus singleton: collects up to 100 most-recent log entries and
    broadcasts updates via a Qt signal (publish-subscribe)."""
    log_updated = QtCore.pyqtSignal()
    _instance = None

    # 颜色映射: INFO=蓝灰, WARNING=橙, ERROR=红
    # Color mapping: INFO=blue-gray, WARNING=orange, ERROR=red
    LEVEL_COLORS = {
        "INFO":    "#555555",
        "WARNING": "#FF8C00",
        "ERROR":   "#D32F2F",
    }

    def __init__(self, parent=None):
        super().__init__(parent)
        # deque(maxlen=100) 满员后追加自动丢弃最左侧 (FIFO 删首)
        # deque(maxlen=100) auto-drops oldest entry when full (FIFO)
        self._entries = deque(maxlen=100)  # (timestamp_str, level, message)

    @classmethod
    def get_instance(cls):
        """获取单例 (Get the singleton instance)"""
        if cls._instance is None:
            cls._instance = LogBus()
        return cls._instance

    def log(self, level, message):
        """记录一条日志 (Record one log entry)
        level: 'INFO' / 'WARNING' / 'ERROR'
        message: 日志正文"""
        ts = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime())
        self._entries.append((ts, level, message))
        self.log_updated.emit()

    def get_latest_text(self):
        """返回最近一条的格式化文本 (供底部日志栏显示)
        Return formatted text of the latest entry (for the bottom log bar)."""
        if not self._entries:
            return "Event Log: (no events yet)"
        ts, level, msg = self._entries[-1]
        return f"[{ts}] {msg}"

    def get_latest_level(self):
        """返回最近一条的级别 (供着色)
        Return level of the latest entry (for coloring)."""
        if not self._entries:
            return "INFO"
        return self._entries[-1][1]

    def get_all_html(self):
        """生成带颜色 span 的 HTML, 最新在底部 (供日志窗口显示)
        Generate colored HTML, newest at bottom (for the log window)."""
        import html as html_mod  # 局部导入, 避免与变量名冲突 (local import)
        lines = []
        for ts, level, msg in self._entries:
            color = self.LEVEL_COLORS.get(level, "#555555")
            safe_msg = html_mod.escape(msg)
            lines.append(
                f'<div style="color:{color};white-space:pre-wrap;">'
                f'<span style="color:#888;">[{ts}]</span> '
                f'<b>[{level}]</b> {safe_msg}'
                f'</div>'
            )
        return "".join(lines)


class LogWindow(QDialog):   # 类: 非模态日志窗口
    """非模态日志窗口：只读 QTextBrowser, 按颜色区分级别, 最新在底部。
    Non-modal log window: read-only text browser, color-coded, newest at bottom.
    复用策略: closeEvent 仅 hide 不销毁, 由主窗口持有引用。
    Reuse strategy: closeEvent hides instead of destroying; main window keeps the ref."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Event Log")
        self.resize(700, 400)
        self.log_bus = LogBus.get_instance()

        layout = QVBoxLayout(self)
        self.text_edit = QTextBrowser()
        self.text_edit.setReadOnly(True)
        self.text_edit.setOpenExternalLinks(False)
        layout.addWidget(self.text_edit)

        # 订阅更新信号 (Subscribe to update signal)
        self.log_bus.log_updated.connect(self.refresh)

    def refresh(self):
        """刷新日志内容并滚动到底部 (Refresh and scroll to bottom)"""
        self.text_edit.setHtml(self.log_bus.get_all_html())
        sb = self.text_edit.verticalScrollBar()
        sb.setValue(sb.maximum())

    def showEvent(self, event):
        """打开时全量刷新 (Full refresh on show)"""
        self.refresh()
        super().showEvent(event)

    def closeEvent(self, event):
        """隐藏而非销毁, 支持复用 (Hide instead of destroy, for reuse)"""
        event.ignore()
        self.hide()

class SaveStatusLabel(QLabel):
    """Wrap paths even without spaces, without widening the status grid."""

    MAX_LINES = 3
    STYLE = "font-size: 14px; font-weight: bold;"

    def __init__(self):
        super().__init__("Save Status: Not Saved")
        self.setTextFormat(QtCore.Qt.PlainText)
        self.setMaximumWidth(520)
        self.setSizePolicy(QtWidgets.QSizePolicy.Ignored, QtWidgets.QSizePolicy.Preferred)
        self.setStyleSheet(self.STYLE)
        self._full_text = self.text()

    def set_status(self, text, color):
        self.setStyleSheet(self.STYLE + f" color: {color};")
        self._full_text = text
        self._wrap_text()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if event.size().width() != event.oldSize().width():
            self._wrap_text()

    def _wrap_text(self):
        width = self.contentsRect().width()
        if width <= 0:
            return
        text = self._full_text.replace("\n", "\u2028")
        layout = QtGui.QTextLayout(text, self.font())
        option = QtGui.QTextOption()
        option.setWrapMode(QtGui.QTextOption.WrapAnywhere)
        layout.setTextOption(option)

        # QTextLine offsets count UTF-16 units, including surrogate pairs.
        raw = text.encode("utf-16-le")
        lines = []
        layout.beginLayout()
        while True:
            line = layout.createLine()
            if not line.isValid():
                break
            line.setLineWidth(width)
            start = 2 * line.textStart()
            end = start + 2 * line.textLength()
            lines.append(raw[start:end].decode("utf-16-le").rstrip("\u2028"))
        layout.endLayout()

        # Wrap the tooltip too so a single long filename fits on screen.
        self.setToolTip("\n".join(lines) if len(lines) > 1 else "")
        if len(lines) > self.MAX_LINES:
            lines = lines[:self.MAX_LINES]
            lines[-1] = self.fontMetrics().elidedText(
                lines[-1] + "…", QtCore.Qt.ElideRight, width)
        self.setText("\n".join(lines))


class ClickableLabel(QLabel):   # 类: 可点击的标签 (带闪烁功能)
    clicked = QtCore.pyqtSignal()

    def __init__(self, text="", parent=None):
        super().__init__(text, parent)
        self.setAlignment(QtCore.Qt.AlignCenter)
        
        # 基础样式
        self.base_style = "border: 1px solid #555; border-radius: 4px; font-weight: bold; qproperty-alignment: AlignCenter;"
        # 默认（灭灯/背景）样式
        self.default_css = "background-color: #E0E0E0; color: #555;" 
        
        self.setStyleSheet(self.base_style + self.default_css)
        
        # 闪烁定时器
        self.blink_timer = QTimer(self)
        self.blink_timer.timeout.connect(self.toggle_color)
        self.blink_timer.setInterval(200) # 闪烁间隔 200ms
        
        self.blink_state = False # True=亮色, False=暗色
        self.current_css = ""    # 当前应该显示的警告颜色
        self.last_status = ""    # 记录上一次的状态，防止重复重置定时器

    def mousePressEvent(self, event):
        self.clicked.emit()
        super().mousePressEvent(event)

    def set_status(self, status, text=None):
        """根据状态改变颜色和文字，处理闪烁逻辑"""
        if text is None:
            text = status
        self.setText(text)
        
        # 如果状态没有变，且处于闪烁模式中，就不要打断定时器，直接返回
        if status == self.last_status:
            return
        
        self.last_status = status
        
        # 颜色定义
        style_map = {
            "STOP": "background-color: #9E9E9E; color: #FFFFFF;", # 灰色
            "RUN":  "background-color: #4CAF50; color: #FFFFFF;", # 绿色
            "PEAK": "background-color: #F44336; color: #FFFFFF;", # 红色
            "DROP": "background-color: #FF9800; color: #FFFFFF;", # 橙色
            "ZERO": "background-color: #D32F2F; color: #FFFFFF; border: 2px solid red;", # 深红
            "LOST": "background-color: #A00030; color: #FFFFFF; border: 2px solid red;",
            "WAIT": "background-color: #FFE082; color: #333333;",
            "INIT": "background-color: #B0BEC5; color: #FFFFFF;"  # 浅灰
        }
        
        # 定义哪些状态需要闪烁
        blinking_states = ["PEAK", "DROP", "ZERO", "LOST"]
        
        target_css = style_map.get(status, style_map["STOP"])
        
        if status in blinking_states:
            # 启动闪烁
            self.current_css = target_css
            if not self.blink_timer.isActive():
                self.blink_state = True
                self.setStyleSheet(self.base_style + self.current_css) # 立即亮起
                self.blink_timer.start()
        else:
            # 停止闪烁，显示常亮颜色
            self.blink_timer.stop()
            self.setStyleSheet(self.base_style + target_css)

    def toggle_color(self):
        """定时器回调：切换颜色"""
        self.blink_state = not self.blink_state
        if self.blink_state:
            # 亮状态：显示警告色
            self.setStyleSheet(self.base_style + self.current_css)
        else:
            # 灭状态：显示灰色背景 (模拟灯灭)
            self.setStyleSheet(self.base_style + self.default_css)

class PeakHistory:
    """Keep possible maxima for any selectable window in the current run."""

    MAX_SECONDS = 60

    def __init__(self):
        self._candidates = deque()

    def add(self, timestamp, value):
        # A newer equal or higher reading outlives the smaller ones in every window.
        points = self._candidates
        while points and points[0][0] <= timestamp - self.MAX_SECONDS:
            points.popleft()
        while points and points[-1][1] <= value:
            points.pop()
        points.append((timestamp, value))

    def peak(self, now, seconds):
        # Times increase and values decrease. The first point in (now - seconds, now]
        # is the peak. Keep older candidates so a wider window works immediately.
        points = self._candidates
        index = bisect_right(points, (now - seconds, math.inf))
        return points[index] if index < len(points) else None


class StatusMonitor:    # 类: 监控逻辑核心
    def __init__(self):
        self.enabled = True
        # 预设 maxlen 兜底, update_params() 会按采样间隔重算
        # (Default maxlen as a fallback; update_params() recomputes it)
        self.history = deque(maxlen=100)
        self._history_times = deque(maxlen=100)
        self.window_seconds = 10.0  # 窗口时间长度
        self.sample_interval = 0.1  # 采样间隔(s)，会在运行时更新
        
        # 阈值设置 (内部统一以 mA 为基准存储; process() 接收 mA 值,
        # 与通道显示单位无关, 切换单位不会改变阈值语义)
        # (Thresholds stored internally in mA; process() receives mA values,
        #  independent of the per-channel display unit)
        self.zero_threshold = 0.0001 # 0.0001 mA = 0.1 uA
        
        self.spike_mode = "percent" # "value" or "percent"
        self.spike_threshold = 0.5 # 0.5 mA
        self.spike_percent = 50.0
        
        self.hold_time = 10.0      # 警告保持时间
        
        # 脉冲模式设置
        self.pulse_mode = False     # 脉冲模式开关，默认关闭(直流模式)
        self.zero_timeout = 3.0     # 脉冲模式下零值持续超时时间(秒)
        self.last_nonzero_time = None

        # 内部状态
        self.warning_state = "RUN" # RUN, PEAK, DROP, ZERO
        self.warning_end_time = 0
        self.is_running = False

    def reset(self):
        self.history.clear()
        self._history_times.clear()
        self.clear_warning()
        self.is_running = False
        self.last_nonzero_time = None

    def start(self):
        self.reset()
        self.is_running = True
        self.last_nonzero_time = time.monotonic()

    def missing_sample(self):
        # An unobserved interval is not evidence of continuous low current.
        self.last_nonzero_time = None
        if self.warning_state == "ZERO":
            self.clear_warning()

    def stop(self):
        self.is_running = False
        self.warning_state = "STOP"

    def clear_warning(self):
        """手动清除警告"""
        self.warning_state = "RUN"
        self.warning_end_time = 0

    def update_params(self, interval_ms):
        """更新采样率相关的参数"""
        self.sample_interval = interval_ms / 1000.0
        # 重新计算队列最大长度
        new_maxlen = int(self.window_seconds / self.sample_interval)
        if new_maxlen < 1: new_maxlen = 1
        
        # 如果长度变化，调整deque
        if self.history.maxlen != new_maxlen:
            # 创建一个新的deque，保留旧数据
            self.history = deque(self.history, maxlen=new_maxlen)
            self._history_times = deque(self._history_times, maxlen=new_maxlen)

    def process(self, current_val):
        if not self.enabled:
            return "OFF"
        if not self.is_running:
            return "STOP"

        now = time.monotonic()
        abs_val = abs(current_val)

        is_zero = above_threshold(self.zero_threshold, abs_val)
        if self.pulse_mode:
            if not is_zero or self.last_nonzero_time is None:
                self.last_nonzero_time = now
            self.warning_state = ("ZERO" if is_zero and
                                  now - self.last_nonzero_time > self.zero_timeout else "RUN")
            return self.warning_state

        # Limit by elapsed time as well as count. Keep one preceding sample
        # for the one-sample window when the interval is longer than the window.
        horizon = max(self.window_seconds, self.sample_interval * 1.1)
        while self._history_times and now - self._history_times[0] > horizon:
            self._history_times.popleft()
            self.history.popleft()

        # 以下为直流模式逻辑

        # 1. 检查警告是否过期 (如果当前是警告状态)
        if self.warning_state in ["PEAK", "DROP"]:
            if now > self.warning_end_time:
                self.warning_state = "RUN"

        # 2. 零值检测 (优先级最高)
        if is_zero:
            self.warning_state = "ZERO"
            # ZERO 期间也更新历史, 保持窗口反映真实信号;
            # 否则恢复后与过时的历史均值比较会误触发 PEAK
            # (Keep history updated during ZERO so the window tracks reality;
            #  otherwise a stale average would falsely trigger PEAK on recovery)
            self.history.append(abs_val)
            self._history_times.append(now)
            # ZERO 状态：电流恢复后自动变 RUN (由下面的恢复逻辑处理)
            return "ZERO"

        # 2.5 ZERO 自动恢复 (直流模式)
        # 电流已恢复到 >= zero_threshold，若之前是 ZERO 则改回 RUN
        if self.warning_state == "ZERO":
            self.warning_state = "RUN"

        # 3. 填充历史数据
        # 如果历史数据太少，处于初始化阶段，不报警
        if len(self.history) < min(2, self.history.maxlen):
            self.history.append(abs_val)
            self._history_times.append(now)
            return self.warning_state if self.warning_state != "RUN" else "INIT"

        # 计算平均值 (基准线)
        avg_val = sum(self.history) / len(self.history)
        diff = abs_val - avg_val
        
        triggered = False
        trigger_type = "RUN"

        # 4. 突变检测
        if self.spike_mode == "value":
            if above_threshold(diff, self.spike_threshold):
                trigger_type = "PEAK"
                triggered = True
            elif above_threshold(-diff, self.spike_threshold):
                trigger_type = "DROP"
                triggered = True
        else: # percent mode
            if avg_val > 1e-9: # 防止分母为0
                pct = (diff / avg_val) * 100.0
                if above_threshold(pct, self.spike_percent):
                    trigger_type = "PEAK"
                    triggered = True
                elif above_threshold(-pct, self.spike_percent):
                    trigger_type = "DROP"
                    triggered = True

        # 5. 状态更新逻辑
        if triggered:
            # 只有当 新警告优先级更高 或 当前没有警告 时才覆盖
            # 这里简单处理：只要触发就刷新警告状态和计时器
            self.warning_state = trigger_type
            self.warning_end_time = now + self.hold_time
        
        # 6. 更新历史 (放在判断之后，这样突变点本身在下一帧才会进入平均值，
        # 从而保证当前帧能检测到差异。如果先append再算平均，突变会被平均值稀释)
        self.history.append(abs_val)
        self._history_times.append(now)

        return self.warning_state

class MonitorSettingsDialog(QDialog):       #类: 设置对话框
    def __init__(self, monitor1, monitor2, unit1, unit2, alarm_enabled=True, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Status Monitor Settings")
        self.monitor1 = monitor1
        self.monitor2 = monitor2
        self.unit1 = unit1
        self.unit2 = unit2
        self.alarm_enabled = alarm_enabled
        self.resize(400, 500)
        self.init_ui()

    def init_ui(self):
        layout = QVBoxLayout()
        
        # 报警音开关 (全局)
        self.alarm_cb = QtWidgets.QCheckBox("Alarm Sound (ZERO and meter disconnect)")
        self.alarm_cb.setChecked(self.alarm_enabled)
        self.alarm_cb.setToolTip("ZERO beeps every 3 seconds. A lost meter takes priority and repeats three quick system beeps.")
        layout.addWidget(self.alarm_cb)

        # 创建两个标签页分别设置两个通道
        # 保存引用: accept() 直接访问, 不再依赖布局索引 (Keep a ref so
        # accept() doesn't depend on fragile layout indices)
        self.tab_widget = QtWidgets.QTabWidget()
        self.tab_widget.addTab(self.create_channel_tab(self.monitor1, self.unit1), "Channel 1")
        self.tab_widget.addTab(self.create_channel_tab(self.monitor2, self.unit2), "Channel 2")
        layout.addWidget(self.tab_widget)

        # 底部按钮
        btn_box = QHBoxLayout()
        ok_btn = QPushButton("Apply && Close")
        ok_btn.clicked.connect(self.accept)
        cancel_btn = QPushButton("Cancel")
        cancel_btn.clicked.connect(self.reject)
        btn_box.addWidget(ok_btn)
        btn_box.addWidget(cancel_btn)
        layout.addLayout(btn_box)

        self.setLayout(layout)

    def create_channel_tab(self, monitor, unit):
        widget = QWidget()
        form = QtWidgets.QFormLayout()
        # 阈值换算: StatusMonitor 内部以 mA 存储, 界面按显示单位输入/展示,
        # 避免切换单位后阈值语义漂移 (Thresholds stored in mA internally;
        # entered/shown in the display unit so unit switches don't shift semantics)
        # 1. 开关
        enable_cb = QtWidgets.QCheckBox("Enable Status Monitor")
        enable_cb.setChecked(monitor.enabled)
        form.addRow(enable_cb)

        # 2. 历史窗口时间
        window_spin = QtWidgets.QDoubleSpinBox()
        window_spin.setRange(1.0, 3600.0)
        window_spin.setValue(monitor.window_seconds)
        window_spin.setSuffix(" s")
        form.addRow("History Window:", window_spin)

        # 3. 零值阈值
        zero_spin = CurrentSpinBox(monitor.zero_threshold, unit)
        zero_spin.setSuffix(f" {unit}")
        form.addRow("Zero Threshold:", zero_spin)

        # 脉冲模式设置
        form.addRow(QtWidgets.QLabel("--- Pulse Mode ---"))

        pulse_cb = QtWidgets.QCheckBox("Pulse Mode (skip spike detection)")
        pulse_cb.setChecked(monitor.pulse_mode)
        pulse_cb.setToolTip("Enable for pulsed signals. Only detects signal loss (zero for extended period).")
        form.addRow(pulse_cb)

        zero_timeout_spin = QtWidgets.QDoubleSpinBox()
        zero_timeout_spin.setRange(0.1, 60.0)
        zero_timeout_spin.setDecimals(1)
        zero_timeout_spin.setValue(monitor.zero_timeout)
        zero_timeout_spin.setSuffix(" s")
        zero_timeout_spin.setToolTip("In pulse mode, alarm ZERO if current stays at zero for this duration.")
        form.addRow("Zero Timeout:", zero_timeout_spin)

        form.addRow(QtWidgets.QLabel("--- Warning Logic ---"))

        # 4. 突变阈值模式
        mode_group = QtWidgets.QButtonGroup(widget) # 需要parent防止垃圾回收
        radio_val = QtWidgets.QRadioButton(f"By Value ({unit})")
        radio_pct = QtWidgets.QRadioButton("By Percentage (%)")
        mode_group.addButton(radio_val)
        mode_group.addButton(radio_pct)
        
        if monitor.spike_mode == "value":
            radio_val.setChecked(True)
        else:
            radio_pct.setChecked(True)
            
        mode_layout = QHBoxLayout()
        mode_layout.addWidget(radio_val)
        mode_layout.addWidget(radio_pct)
        form.addRow("Threshold Mode:", mode_layout)

        # 5. 阈值数值
        val_spin = CurrentSpinBox(monitor.spike_threshold, unit)
        val_spin.setSuffix(f" {unit}")
        form.addRow("Value Threshold:", val_spin)

        pct_spin = QtWidgets.QDoubleSpinBox()
        pct_spin.setRange(0.1, 1000.0)
        pct_spin.setValue(monitor.spike_percent)
        pct_spin.setSuffix(" %")
        form.addRow("Percent Threshold:", pct_spin)

        # 6. 警告保持时间
        hold_spin = QtWidgets.QDoubleSpinBox()
        hold_spin.setRange(1.0, 300.0)
        hold_spin.setValue(monitor.hold_time)
        hold_spin.setSuffix(" s")
        form.addRow("Warning Hold Time:", hold_spin)

        # 保存引用以便 accept 时读取
        widget.inputs = {
            "enable": enable_cb,
            "window": window_spin,
            "zero": zero_spin,
            "pulse_mode": pulse_cb,
            "zero_timeout": zero_timeout_spin,
            "mode_val": radio_val,
            "thresh_val": val_spin,
            "thresh_pct": pct_spin,
            "hold": hold_spin
        }
        
        widget.setLayout(form)
        return widget

    def accept(self):
        # 应用设置到 monitor 对象 (直接使用保存的 tab_widget 引用)
        # (Apply settings to the monitors via the stored tab_widget ref)
        for i in range(2):
            tab = self.tab_widget.widget(i)
            monitor = self.monitor1 if i == 0 else self.monitor2
            inputs = tab.inputs
            
            # 阈值按显示单位输入, 乘以换算系数转为 mA 存储
            # (Thresholds entered in the display unit, converted to mA)
            factor = UNIT_FACTORS.get(self.unit1 if i == 0 else self.unit2, 1.0)
            before = (monitor.enabled, monitor.pulse_mode, monitor.zero_threshold)
            monitor.enabled = inputs["enable"].isChecked()
            monitor.window_seconds = inputs["window"].value()
            monitor.zero_threshold = inputs["zero"].value() * factor
            monitor.pulse_mode = inputs["pulse_mode"].isChecked()
            monitor.zero_timeout = inputs["zero_timeout"].value()
            monitor.spike_mode = "value" if inputs["mode_val"].isChecked() else "percent"
            monitor.spike_threshold = inputs["thresh_val"].value() * factor
            monitor.spike_percent = inputs["thresh_pct"].value()
            monitor.hold_time = inputs["hold"].value()
            if monitor.is_running and before != (monitor.enabled, monitor.pulse_mode,
                                                 monitor.zero_threshold):
                monitor.start()
            
        super().accept()

class GDDAQSettingsDialog(QDialog):      # 类: GDDAQ 设置对话框
    def __init__(self, search_dir, proc_name, method="log", parent=None,
                 version=GDDAQ_DEFAULT_VERSION):
        super().__init__(parent)
        self.setWindowTitle("GDDAQ Settings")
        self.resize(450, 220)
        self.init_ui(search_dir, proc_name, method, version)

    def init_ui(self, search_dir, proc_name, method, version):
        layout = QtWidgets.QFormLayout()

        # 0. 检测方式: run.log 解析 (默认) / 进程内存读取 (需 root)
        # (Detection method: run.log parsing (default) / process memory read (root))
        self.method_combo = QComboBox()
        self.method_combo.addItem("run.log (default)", userData="log")
        self.method_combo.addItem("Process Memory (root)", userData="memory")
        idx = self.method_combo.findData(method if method in ("log", "memory") else "log")
        self.method_combo.setCurrentIndex(max(0, idx))
        self.method_combo.setToolTip(
            "run.log: parse the DAQ run.log file (no extra privileges).\n"
            "Process Memory: read DAQ state directly from the gddaq process memory "
            "via a root helper (a sudo password prompt appears when the link starts). "
            "In this mode Data Directory is an optional folder fallback; "
            "Process Name is only used by run.log mode.")
        # 内存法运行时依赖 root helper, 切换时机受联动状态约束 (见 open_gddaq_settings)
        # (Memory mode relies on a root helper; switching is guarded while linked)
        self.method_combo.currentIndexChanged.connect(self._on_method_changed)
        layout.addRow("Detection Method:", self.method_combo)

        # 内存布局版本仅在断开联动时可选 (memory profile, locked while linked).
        self.version_combo = QComboBox()
        for version_id, label in GDDAQ_VERSIONS.items():
            self.version_combo.addItem(label, userData=version_id)
        self.version_combo.setCurrentIndex(max(0, self.version_combo.findData(version)))
        self.version_combo.setToolTip(
            "Memory mode only; disconnect the GDDAQ link before changing versions.\n"
            "This identifies the target GDDAQ version. Rebuilt binaries of the same "
            "version may require offset revalidation.")
        layout.addRow("GDDAQ Version:", self.version_combo)

        # 1. 数据根目录 (带 Browse 按钮)
        self.search_dir_input = QLineEdit(search_dir)
        # 路径自动补全 (Path auto-completion via QCompleter + QFileSystemModel)
        # 注1: QCompleter.setModel 不接管模型所有权, 必须保存引用防止被GC回收
        # 注2: QFileSystemModel 必须 setRootPath 后才会开始加载目录
        # (Keep a model ref to avoid GC; setRootPath is required for loading)
        _dir_completer = QCompleter(self)
        self._dir_model = QFileSystemModel()
        self._dir_model.setFilter(QtCore.QDir.Dirs | QtCore.QDir.NoDotAndDotDot)
        self._dir_model.setRootPath("")
        _dir_completer.setModel(self._dir_model)
        _dir_completer.setCompletionMode(QCompleter.PopupCompletion)
        _dir_completer.setCaseSensitivity(QtCore.Qt.CaseInsensitive)
        self.search_dir_input.setCompleter(_dir_completer)
        browse_btn = QPushButton("Browse...")
        browse_btn.clicked.connect(self.browse_dir)
        dir_layout = QHBoxLayout()
        dir_layout.addWidget(self.search_dir_input)
        dir_layout.addWidget(browse_btn)
        dir_widget = QWidget()
        dir_widget.setLayout(dir_layout)
        layout.addRow("Data Directory:", dir_widget)

        # 2. 进程名 (必填)
        self.proc_name_input = QLineEdit(proc_name)
        self.proc_name_input.setPlaceholderText("e.g. gddaq")
        self.proc_name_input.setToolTip("DAQ process name for pgrep -x detection (e.g. gddaq)")
        layout.addRow("Process Name:", self.proc_name_input)

        # 说明标签
        note = QLabel("Runs are selected automatically.\n"
                      "run.log: highest numbered folder; Process Memory: active DAQ run.\n"
                      "CSV files are saved in CurrentData beside the data directory.")
        note.setStyleSheet("color: gray; font-size: 10px;")
        note.setWordWrap(True)
        layout.addRow(note)

        # 校验状态提示标签 (红字显示错误原因)
        # Validation status label (shows error reason in red)
        self.status_label = QLabel("")
        self.status_label.setStyleSheet("color: red; font-size: 10px;")
        self.status_label.setWordWrap(True)
        layout.addRow(self.status_label)

        # 按钮
        btn_box = QHBoxLayout()
        self.ok_btn = QPushButton("Apply && Close")
        self.ok_btn.clicked.connect(self.on_apply)
        cancel_btn = QPushButton("Cancel")
        cancel_btn.clicked.connect(self.reject)
        btn_box.addWidget(self.ok_btn)
        btn_box.addWidget(cancel_btn)
        layout.addRow(btn_box)

        self.setLayout(layout)

        # 必填项校验: Data Directory / Process Name 为空时禁用 Apply 按钮 (只能 Cancel)
        # Required-field validation: disable Apply when Data Directory / Process Name is empty
        self.search_dir_input.textChanged.connect(self.validate_inputs)
        self.proc_name_input.textChanged.connect(self.validate_inputs)
        self.validate_inputs()

    def _on_method_changed(self):
        """检测方式切换后必填项约束变化, 重新校验
        (Required-field rules depend on the method; re-validate on switch)"""
        self.validate_inputs()

    def validate_inputs(self):
        """校验必填项与目录有效性，控制 Apply 按钮可用状态
        (Validate required fields and directory existence, toggle Apply button)

        内存法下目录可选 (仅作 file_folder 的回退), 进程名仅供 log 法使用。
        (Memory mode has an optional folder fallback; process name is log-only.)"""
        search_dir = self.search_dir_input.text().strip()
        proc_name = self.proc_name_input.text().strip()
        method = self.method_combo.currentData() if hasattr(self, "method_combo") else "log"
        self.proc_name_input.setEnabled(method == "log")
        linked = getattr(self.parent(), "active_daq_mode", None) == "gddaq"
        self.method_combo.setEnabled(not linked)
        self.version_combo.setEnabled(method == "memory" and not linked)

        if method == "log" and (not search_dir or not proc_name):
            reason = "Data Directory and Process Name are required."
        elif search_dir and not os.path.isdir(search_dir):
            reason = "Data Directory does not exist."
        else:
            reason = ""

        self.ok_btn.setEnabled(not reason)
        self.status_label.setText(reason)
        self.ok_btn.setToolTip(reason)

    def on_apply(self):
        """Apply 前最终校验，防止目录在输入后被外部删除
        (Final validation before applying, in case the directory was removed)"""
        self.validate_inputs()
        if not self.ok_btn.isEnabled():
            return
        self.accept()

    def browse_dir(self):
        """浏览选择数据根目录"""
        current = self.search_dir_input.text().strip()
        start_dir = current if current else os.path.expanduser("~")
        chosen = QFileDialog.getExistingDirectory(self, "Select GDDAQ Data Directory", start_dir)
        if chosen:
            self.search_dir_input.setText(chosen)

    def get_values(self):
        """获取设置值 (search_dir, proc_name, method, version)"""
        return (
            self.search_dir_input.text().strip(),
            self.proc_name_input.text().strip() or "gddaq",
            self.method_combo.currentData() or "log",
            self.version_combo.currentData()
        )


class UsbMeter:
    """Remember the USB adapter, independently of its current ttyUSB number."""

    def __init__(self, info):
        self.identity = {
            field: getattr(info, field)
            for field in ("vid", "pid", "serial_number", "location")
            if getattr(info, field) is not None
        }
        target = os.path.realpath(info.device)
        self.paths = [link for link in glob.glob("/dev/serial/by-path/*")
                      if os.path.realpath(link) == target]

    @staticmethod
    def ports():
        try:
            return [p for p in list_ports.comports()
                    if re.fullmatch(r"ttyUSB[0-9]+", os.path.basename(p.device))]
        except (OSError, TypeError, ValueError):
            # sysfs entries can disappear mid-scan, including numeric VID/PID files.
            return []

    @classmethod
    def capture(cls, path):
        target = os.path.realpath(path)
        ports = cls.ports()
        for info in ports:
            if os.path.realpath(info.device) == target:
                meter = cls(info)
                # A model number alone cannot identify a particular adapter.
                if (info.location or meter.paths or info.serial_number) and meter.find_port(ports):
                    return meter
        return None

    def find_port(self, ports=None):
        if ports is None:
            ports = self.ports()
        targets = {os.path.realpath(link) for link in self.paths}
        matches = []
        for port in ports:
            if any(getattr(port, field) != value for field, value in self.identity.items()):
                continue
            if targets and os.path.realpath(port.device) not in targets:
                continue
            matches.append(port.device)
        return matches[0] if len(matches) == 1 else None


class RealTimePlotApp(QMainWindow):     # 类: 主应用窗口
    def __init__(self):
        super().__init__()
        
        self.setWindowTitle(f"Real-Time Current Monitoring System {VERSION}")

        # 默认模式: "serial" 或 "network"
        self.connection_mode = "serial"
        self.socket1 = None
        self.socket2 = None

        # 设置窗口图标
        icon_path = resource_path("logo.png") 
        if os.path.exists(icon_path):
            icon = QtGui.QIcon(icon_path)
            self.setWindowIcon(icon)
            # 同时设置应用程序图标
            QApplication.instance().setWindowIcon(icon)
        
        # 定义默认波特率变量
        self.baud_rate = 9600 
        
        self.setGeometry(100, 100, 1200, 800)
        
        # 初始化两个串口
        self.serialport1 = serial.Serial()
        if sys.platform.startswith('win'):
            self.serialport1.port = 'COM3'
        else:
            self.serialport1.port = '/dev/ttyUSB0'
            
        self.serialport1.baudrate = self.baud_rate 
        self.serialport1.parity = 'N'
        self.serialport1.bytesize = 8
        self.serialport1.stopbits = 1
        self.serialport1.timeout = 0.1
        self.serialport1.write_timeout = 0.1
        
        self.serialport2 = serial.Serial()
        if sys.platform.startswith('win'):
            self.serialport2.port = 'COM4'
        else:
            self.serialport2.port = '/dev/ttyUSB1'
            
        self.serialport2.baudrate = self.baud_rate
        self.serialport2.parity = 'N'
        self.serialport2.bytesize = 8
        self.serialport2.stopbits = 1
        self.serialport2.timeout = 0.1
        self.serialport2.write_timeout = 0.1
        
        # 初始化变量
        self.run_stat = False
        self.run_source = None  # 当前运行的触发来源: None / "manual" / "daq_master" / "gddaq"
        self.column_int1 = Decimal('0.0')  # 通道1电荷量
        self.column_int2 = Decimal('0.0')  # 通道2电荷量
        self.start_time = None
        self.start_monotonic = None
        self.last_sample_monotonic = None
        self.last_current1 = None  # 通道1上次电流值
        self.last_current2 = None  # 通道2上次电流值
        self.data_points = 100  # 显示的数据点数
        self.x_data = np.linspace(0, self.data_points-1, self.data_points)
        self.y_data1 = np.zeros(self.data_points)  # 通道1数据
        self.y_data2 = np.zeros(self.data_points)  # 通道2数据
        self.time_data = np.zeros(self.data_points)
        self.file_handle = None  # 文件句柄
        self._write_error = None  # Latched until a new file/session opens successfully.
        self.filename = "Run_0000.csv"  # 默认文件名
        self.file_mode = "append"  # 默认文件模式：追加
        self.update_interval = 100  # 默认更新间隔100ms
        # TCP 接收超时: 随采样间隔动态调整 (见 set_update_interval), 避免小间隔
        # 时阻塞超过一帧周期 (TCP recv timeout scales with the update interval)
        self._tcp_rx_timeout = max(0.01, min(0.1, self.update_interval / 1000.0))
        self.single_channel_mode = False # 默认为双通道模式
        self.unit_ch1 = "mA"    # 初始化通道单位，默认为 mA
        self.unit_ch2 = "mA"   
        self.unit_factors = UNIT_FACTORS   # 单位到 mA 的转换系数 (见模块级定义)
        # 初始化电流过滤阈值 (默认为 1000 mA)
        self.limit_ch1_ma = 1000.0 
        self.limit_ch2_ma = 1000.0

        self.peak_window_seconds = 1.0
        self._peak_timer = QTimer(self)
        self._peak_timer.setSingleShot(True)
        self._peak_timer.setTimerType(QtCore.Qt.PreciseTimer)
        self._peak_timer.timeout.connect(self._refresh_peaks)

        # 脉冲提醒相关变量
        self.pulse_reminder_enabled = False  # 脉冲提醒开关，默认关闭
        self.pulse_reminder_timer = QTimer()  # 脉冲提醒定时器
        self.pulse_reminder_timer.timeout.connect(self.show_pulse_reminder)
        self.pulse_reminder_timer.setSingleShot(True)  # 单次触发
        self.reminder_suppressed = False  # 本轮是否已抑制提醒

        # A single timer owns both sounds. Only one alarm can be active.
        self.alarm_enabled = True
        self._alarm_kind = None
        self._alarm_step = 0
        self.alarm_timer = QTimer(self)
        self.alarm_timer.setSingleShot(True)
        self.alarm_timer.timeout.connect(self.on_alarm_tick)

        # 脉冲提醒对话框引用 (非模态对话框需持有引用防止被GC回收)
        # (Reminder dialog ref: modeless dialogs must be kept alive)
        self._reminder_dialog = None       

        # DAQ 监控初始化
        # 注: /tmp/daq_status.txt 为全局可写的共享位置 —— 有意保留的设计约束,
        # 该路径已写死在 DAQ_Master 采集软件中不可更改。缓解措施: 本程序仅按
        # 已知格式解析其内容, 且派生路径不再进入 shell (见 open_data_folder)
        # (/tmp/daq_status.txt is intentionally world-writable: the path is
        #  hard-coded in the DAQ_Master software and cannot be changed. It is
        #  only parsed in a known format, and derived paths never reach a shell)
        self.daq_status_file = "/tmp/daq_status.txt"
        self._status_error = None
        self.daq_master_running = False    # DAQ_Master 外部程序当前是否 RUNNING (由 check_daq_status 维护)
        self.daq_timer = QTimer()
        self.daq_timer.timeout.connect(self.check_daq_status)
        self.daq_timer.setInterval(200)  # 每200ms检查一次文件

        # GDDAQ 监控初始化
        self.gddaq_search_dir = ""          # 数据根目录 (如 /home/rnb/Data/202605ams/raw/)
        self.gddaq_proc_name = "gddaq"      # DAQ 进程名 (用于 pgrep -x)
        self.gddaq_recording_run = None    # (normalized raw directory, run number)
        self._gddaq_start_dir = None        # 本次启动实际使用的目录 (effective start folder)
        self._start_error_key = None        # 自动启动错误去重 (automatic start errors)
        self.gddaq_timer = QTimer()
        self.gddaq_timer.timeout.connect(self.check_gddaq_status)
        self.gddaq_timer.setInterval(1000)  # 每1秒检查一次
        self.gddaq_proc_alive_last = None
        self.gddaq_restart_grace = 10.0
        self._reset_log_tracking()

        # DAQ 模式互斥标记: None / "daq_master" / "gddaq"
        self.active_daq_mode = None

        # GDDAQ 检测方式: "log" (run.log 解析, 默认) / "memory" (gddaq 进程内存读取)
        # (GDDAQ detection method: "log" parses run.log (default); "memory" reads
        #  the gddaq process memory via a root helper started on link activation)
        self.gddaq_detect_method = "log"
        self.gddaq_version = GDDAQ_DEFAULT_VERSION  # 当前会话内保留 (session only)
        # 内存法 root helper (--gddaq-mem-helper, sudo 常驻子进程) 相关状态
        # (State for the memory-mode root helper subprocess)
        self.gddaq_mem_proc = None           # sudo 子进程句柄 (None = 未运行)
        self.gddaq_mem_status_path = None    # helper 原子写的 JSON 状态文件路径
        self.gddaq_mem_stop_path = None      # 停止标志文件路径 (删除即请求 helper 退出)
        self.gddaq_mem_last_note = None      # helper note 诊断信息去重
        self._reset_gddaq_mem_tracking()

        # 状态监控初始化
        self.monitor1 = StatusMonitor()
        self.monitor2 = StatusMonitor()
        # 初始化参数 (根据默认 update_interval)
        self.monitor1.update_params(self.update_interval)
        self.monitor2.update_params(self.update_interval)

        # 日志系统初始化 (Log system initialization)
        self.log_bus = LogBus.get_instance()
        self.log_window = None  # 延迟创建, 首次打开时实例化 (lazy-init)
        # About / Tutorial 对话框单实例引用 (非模态, 可同时操作主窗口)
        self._about_dialog = None
        self._tutorial_dialog = None
        self._usb_meter = None
        self.usb_retry_timer = QTimer(self)
        self.usb_retry_timer.setSingleShot(True)
        self.usb_retry_timer.timeout.connect(self._retry_usb)
        self._reset_communication()
        self._session_id = 0
        self._closing = False
        self._helper_starting = False

        # 然后创建UI和菜单栏
        self.init_ui()
        self.create_menu_bar()
        self._reset_peaks()
        # 订阅日志更新信号 (Subscribe to log update signal)
        self.log_bus.log_updated.connect(self.on_log_updated)

        # 创建定时器
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_data)
        self.timer.start(self.update_interval)

        # 记录启动日志 (Record startup log)
        self.log_bus.log("INFO", "Application started")
        
    def create_menu_bar(self):
        """创建菜单栏"""
        menu_bar = self.menuBar()
        
        ## 文件菜单
        file_menu = menu_bar.addMenu('File')
        
        # 添加创建快照菜单项
        self.snapshot_action = QtWidgets.QAction('Create Data Snapshot', self)
        self.snapshot_action.triggered.connect(self.create_snapshot)
        self.snapshot_action.setShortcut('Ctrl+S')
        self.snapshot_action.setToolTip("Create an Independent Copy of Current Data with Additional Metadata")
        file_menu.addAction(self.snapshot_action)
        
        # 打开数据文件夹菜单项
        open_folder_action = QtWidgets.QAction('Open Data Folder', self)
        open_folder_action.triggered.connect(self.open_data_folder)
        open_folder_action.setShortcut('Ctrl+O')
        file_menu.addAction(open_folder_action)
        
        # 退出菜单项
        exit_action = QtWidgets.QAction('Exit', self)
        exit_action.triggered.connect(self.close)
        exit_action.setShortcut('Ctrl+Q')
        file_menu.addAction(exit_action)
        

        ## 连接菜单
        conn_menu = menu_bar.addMenu('Connection')
        
        self.mode_serial_action = QtWidgets.QAction('Serial Port Mode', self)
        self.mode_serial_action.setCheckable(True)
        self.mode_serial_action.setChecked(True)
        self.mode_serial_action.triggered.connect(lambda: self.switch_connection_mode("serial"))
        conn_menu.addAction(self.mode_serial_action)
        
        self.mode_network_action = QtWidgets.QAction('TCP Network Mode', self)
        self.mode_network_action.setCheckable(True)
        self.mode_network_action.setChecked(False)
        self.mode_network_action.triggered.connect(lambda: self.switch_connection_mode("network"))
        conn_menu.addAction(self.mode_network_action)

        # 互斥组，确保只能选一个
        mode_group = QtWidgets.QActionGroup(self)
        mode_group.addAction(self.mode_serial_action)
        mode_group.addAction(self.mode_network_action)

        ## 运行菜单
        run_menu = menu_bar.addMenu('Run')
        
        # 开始监控菜单项
        self.start_action = QtWidgets.QAction('Start Monitoring', self)
        # 注意: triggered 信号会传 checked(bool) 给槽函数, 直接连接会污染 source 参数
        # (triggered carries a checked bool that would land on the source arg)
        self.start_action.triggered.connect(lambda: self.start_monitoring())
        self.start_action.setShortcut('Ctrl+R')
        run_menu.addAction(self.start_action)
        
        # 停止监控菜单项
        self.stop_action = QtWidgets.QAction('Stop Monitoring', self)
        # 同上: 拦截 triggered 的 checked 参数 (discard checked to protect source)
        self.stop_action.triggered.connect(lambda: self.stop_monitoring())
        self.stop_action.setShortcut('Ctrl+T')
        self.stop_action.setEnabled(False)
        run_menu.addAction(self.stop_action)

        run_menu.addSeparator()

        # 单通道模式开关菜单项
        self.single_mode_action = QtWidgets.QAction('Single Channel Mode (CH1 Only)', self)
        self.single_mode_action.setCheckable(True)
        self.single_mode_action.setChecked(False)
        self.single_mode_action.triggered.connect(self.toggle_single_mode)
        self.single_mode_action.setShortcut('Ctrl+Shift+S')
        self.single_mode_action.setToolTip("Enable to monitor only Channel 1. Cannot be changed while running.")
        run_menu.addAction(self.single_mode_action)

        self.usb_reconnect_action = QtWidgets.QAction("Auto Reconnect USB (Single Channel)", self)
        self.usb_reconnect_action.setCheckable(True)
        self.usb_reconnect_action.setChecked(True)
        self.usb_reconnect_action.toggled.connect(self._forget_usb_meter)
        self.port1_input.textEdited.connect(self._forget_usb_meter)
        self.usb_reconnect_action.setToolTip(
            "Linux only. Reconnect CH1 on the same physical USB port if its ttyUSB number changes.")
        run_menu.addAction(self.usb_reconnect_action)
        self._refresh_usb_option()

        peak_menu = run_menu.addMenu("Pulse Peak")
        self.peak_action = peak_menu.addAction("Show Peak Current")
        self.peak_action.setCheckable(True)
        self.peak_action.setShortcut("Ctrl+Shift+M")
        self.peak_action.toggled.connect(self._refresh_peaks)
        peak_menu.addSeparator()
        self.peak_windows = QtWidgets.QActionGroup(peak_menu)
        for seconds in (0.5, 1, 2, 5):
            action = peak_menu.addAction(f"Last {seconds} s")
            action.setCheckable(True)
            action.setData(seconds)
            self.peak_windows.addAction(action)
            action.setChecked(seconds == self.peak_window_seconds)
        self.peak_windows.triggered.connect(lambda action: self._set_peak_window(action.data()))
        self.custom_peak_action = peak_menu.addAction("Custom Window...")
        self.custom_peak_action.triggered.connect(self._custom_peak_window)

        # 脉冲提醒开关菜单项
        self.pulse_reminder_action = QtWidgets.QAction('Pulse Reminder', self)
        self.pulse_reminder_action.setCheckable(True)
        self.pulse_reminder_action.setChecked(False)  # 默认关闭
        self.pulse_reminder_action.triggered.connect(self.toggle_pulse_reminder)
        self.pulse_reminder_action.setShortcut('Ctrl+Shift+P')
        self.pulse_reminder_action.setToolTip("Enable/Disable Pulse Reminder")
        run_menu.addAction(self.pulse_reminder_action)

        # run_menu.addSeparator()

        # DAQ 连接二级菜单
        daq_submenu = run_menu.addMenu('Connect to DAQ')

        # DAQ_Master 选项 (原 Connect to DAQ (beta))
        self.daq_connect_action = QtWidgets.QAction('DAQ_Master', self)
        self.daq_connect_action.setCheckable(True)
        self.daq_connect_action.setChecked(False)
        self.daq_connect_action.triggered.connect(self.toggle_daq_connection)
        self.daq_connect_action.setToolTip("Sync Start/Stop and Filename with DAQ_Master System")
        daq_submenu.addAction(self.daq_connect_action)

        # GDDAQ 选项
        self.gddaq_connect_action = QtWidgets.QAction('GDDAQ', self)
        self.gddaq_connect_action.setCheckable(True)
        self.gddaq_connect_action.setChecked(False)
        self.gddaq_connect_action.triggered.connect(self.toggle_gddaq_connection)
        self.gddaq_connect_action.setToolTip("Sync Start/Stop with GDDAQ System (detection method configurable in GDDAQ Settings)")
        daq_submenu.addAction(self.gddaq_connect_action)

        # 注意：不使用 QActionGroup 的互斥功能 (exclusive 默认 True 会阻止取消勾选)。
        # 互斥逻辑由 toggle_daq_connection / toggle_gddaq_connection 内部处理：
        # 启用一方时主动取消另一方的勾选并调用其 toggle 方法。

        daq_submenu.addSeparator()

        # GDDAQ 设置入口
        self.gddaq_settings_action = QtWidgets.QAction('GDDAQ Settings...', self)
        self.gddaq_settings_action.triggered.connect(self.open_gddaq_settings)
        self.gddaq_settings_action.setToolTip("Configure GDDAQ data directory, process name and run number")
        daq_submenu.addAction(self.gddaq_settings_action)

        run_menu.addSeparator()

        # 设置通道单位菜单项
        self.set_units_action = QtWidgets.QAction('Set Channel Units', self)
        self.set_units_action.triggered.connect(self.set_channel_units)
        self.set_units_action.setToolTip("Configure measurement units (mA, μA, nA)")
        run_menu.addAction(self.set_units_action)

        # run_menu.addSeparator()

        # 更新间隔设置菜单项
        self.update_interval_action = QtWidgets.QAction('Set Update Interval', self)
        self.update_interval_action.triggered.connect(self.set_update_interval)
        self.update_interval_action.setToolTip("Set Data Update Interval")
        run_menu.addAction(self.update_interval_action)
        
        # 设置波特率的菜单项
        self.set_baudrate_action = QtWidgets.QAction('Set Baud Rate', self)
        self.set_baudrate_action.triggered.connect(self.set_baud_rate)
        self.set_baudrate_action.setToolTip("Set Serial Port Baud Rate (Default: 9600)")
        run_menu.addAction(self.set_baudrate_action)        

        # 状态监控设置菜单项
        self.monitor_settings_action = QtWidgets.QAction('Status Monitor Settings', self)
        self.monitor_settings_action.triggered.connect(self.open_monitor_settings)
        run_menu.addAction(self.monitor_settings_action)

        # 设置电流阈值菜单项
        self.set_limit_action = QtWidgets.QAction('Set Current Threshold', self)
        self.set_limit_action.triggered.connect(self.set_current_threshold)
        self.set_limit_action.setToolTip("Set the maximum current limit for filtering noise")
        run_menu.addAction(self.set_limit_action)

        ## 帮助菜单
        help_menu = menu_bar.addMenu('Help')
        
        # 教程菜单项
        tutorial_action = QtWidgets.QAction('Tutorial', self)
        tutorial_action.triggered.connect(self.show_tutorial)
        tutorial_action.setShortcut('Ctrl+H')
        help_menu.addAction(tutorial_action)

        # 关于菜单项
        about_action = QtWidgets.QAction('About', self)
        about_action.triggered.connect(self.show_about)
        about_action.setShortcut('Ctrl+A')
        help_menu.addAction(about_action)

    def _forget_usb_meter(self):
        self._usb_meter = None

    def _refresh_usb_option(self):
        self.usb_reconnect_action.setEnabled(
            sys.platform.startswith("linux") and self.single_channel_mode
            and self.connection_mode == "serial" and not self.run_stat)

    def toggle_single_mode(self):
        """切换单通道/双通道模式"""
        self.single_channel_mode = self.single_mode_action.isChecked()
        self._forget_usb_meter()
        self._refresh_usb_option()
        
        # 视觉反馈：禁用/启用通道2的输入框和测试按钮
        is_dual = not self.single_channel_mode
        self.port2_input.setEnabled(is_dual)
        self.test_serial2_button.setEnabled(is_dual)
        
        self._reset_peaks()

        # 更新标签提示
        if self.single_channel_mode:
            self.current2_label.setText("Channel 2 Current: --- (Disabled)")
            self.current2_label.setStyleSheet("font-size: 14px; font-weight: bold; color: gray;")
        else:
            self.current2_label.setText(f"Channel 2 Current: --- {self.unit_ch2}")
            self.current2_label.setStyleSheet("font-size: 14px; font-weight: bold; color: #ff7f0e;")
            
        print(f"Mode Switched: {'Single Channel' if self.single_channel_mode else 'Dual Channel'}")
        self.log_bus.log("INFO", f"Mode switched to {'Single' if self.single_channel_mode else 'Dual'} Channel")

    def toggle_daq_connection(self):    #  DAQ_Master 联动功能实现
        """切换 DAQ_Master 连接模式 (与 GDDAQ 互斥)"""
        is_connected = self.daq_connect_action.isChecked()
        if self._helper_starting or self._closing:
            self.daq_connect_action.setChecked(False)
            return
        
        if is_connected:
            # Windows 不支持 DAQ_Master 联动 (状态文件路径 /tmp/daq_status.txt
            # 为 Linux 专属, 写死在 DAQ_Master 采集软件中)
            # (DAQ_Master link is Linux-only: the status file path is
            #  hard-coded in the DAQ_Master software)
            if sys.platform.startswith('win'):
                QMessageBox.warning(self, "Warning",
                    "DAQ_Master mode is only available on Linux.\n"
                    "On Windows please start/stop monitoring manually.")
                self.daq_connect_action.setChecked(False)
                return

            # 互斥：如果 GDDAQ 正在运行，先关闭它
            if self.active_daq_mode == "gddaq":
                self.gddaq_connect_action.setChecked(False)
                self.toggle_gddaq_connection()

            self.active_daq_mode = "daq_master"
            self.gddaq_connect_action.setEnabled(False)  # 联动期间禁用对方入口

            # 开启模式：锁定文件名输入，启动定时器
            self.filename_input.setEnabled(False)
            self.browse_button.setEnabled(False)
            self.file_mode_combo.setEnabled(False)
            
            # The first poll also covers a run already in progress.
            self._status_error = None
            self.daq_master_running = False

            self.daq_timer.start()
            print("DAQ_Master Connection Enabled: Monitoring started.")
            self.log_bus.log("INFO", "DAQ_Master auto-link enabled")
            self._set_save_status("DAQ_Master Mode: Waiting for signal...", 'blue')
        else:
            self.active_daq_mode = None
            self._forget_usb_meter()
            self.gddaq_connect_action.setEnabled(True)   # 恢复对方入口

            # 关闭模式：停止定时器，恢复输入框
            self.daq_timer.stop()

            # 如果当前运行由 DAQ_Master 触发, 联动停止; 手动启动的运行不受影响
            # (Only stop a run triggered by DAQ_Master; manual runs continue)
            if self.run_stat and self.run_source == "daq_master":
                self.stop_monitoring(source="daq_disabled")

            self.filename_input.setEnabled(True)
            self.browse_button.setEnabled(True)
            self.file_mode_combo.setEnabled(True)
            print("DAQ_Master Connection Disabled.")
            self.log_bus.log("INFO", "DAQ_Master auto-link disabled")
            self._set_save_status("DAQ_Master Mode: Disabled", 'black')

    def _status_unavailable(self, message):
        """A missing source is not a STOP. Keep recording, but make uncertainty visible."""
        if message != self._status_error:
            self.log_bus.log("WARNING", message)
            self._status_error = message
        if self.active_daq_mode == "gddaq" and self.gddaq_proc_alive_last is False:
            self._set_save_status("GDDAQ: process not found! Waiting for restart.", "red")
        else:
            self._set_save_status(message, "orange")

    def _status_recovered(self, source):
        if self._status_error is not None:
            self._status_error = None
            self.log_bus.log("INFO", f"{source} status recovered")
            return True
        return False

    def check_daq_status(self):
        """Read the small status file every poll, even after a same-mtime replacement."""
        if self.active_daq_mode != "daq_master" or self._closing:
            return
        try:
            with open(self.daq_status_file, "r") as f:
                lines = [line.strip() for line in f]
        except (OSError, UnicodeError) as e:
            self._status_unavailable(f"DAQ_Master: status unavailable, retrying ({e})")
            return

        if lines and lines[0] == "STATUS: STOPPED":
            self.daq_master_running = False
            self._status_recovered("DAQ_Master")
            self._start_error_key = None
            if self.run_stat and self.run_source == "daq_master":
                self.log_bus.log("INFO", "DAQ_Master signal: STOP")
                self.stop_monitoring(source="daq_master")
            self._set_save_status("DAQ Linked: Stopped", "orange")
            return

        if (len(lines) < 4 or lines[0] != "STATUS: RUNNING"
                or not lines[1] or not lines[3]):
            self._status_unavailable("DAQ_Master: incomplete status, retrying")
            return
        self.daq_master_running = True
        try:
            if not re.fullmatch(r"[0-9]+", lines[2]):
                raise ValueError("Invalid DAQ run number")
            if os.path.basename(lines[1]) != lines[1]:
                raise ValueError("Invalid DAQ run name")
            filename = linked_csv_filename(lines[1], int(lines[2]))
            save_dir = os.path.join(os.path.dirname(lines[3]), "current_data")
            full_path = os.path.realpath(os.path.join(save_dir, filename))
        except (ValueError, OSError) as e:
            if self.run_stat and self.run_source == "daq_master":
                self.stop_monitoring(source="daq_master")
            self._report_start_error("daq_master", str(e))
            return

        recovered = self._status_recovered("DAQ_Master")
        if self.run_stat:
            if self.run_source != "daq_master":
                return
            if self.filename == full_path:
                if recovered:
                    self._set_save_status(f"DAQ Linked: Running {filename}", "green")
                return
            self.stop_monitoring(source="daq_master")
        try:
            os.makedirs(save_dir, exist_ok=True)
        except OSError as e:
            self._report_start_error("daq_master", "Cannot create save directory: " + str(e))
            return
        self.filename_input.setText(full_path)
        self.file_mode = "append"
        self.file_mode_combo.setCurrentIndex(0)
        self.start_monitoring(source="daq_master")
        if self.run_stat:
            self.log_bus.log("INFO", f"DAQ_Master signal: START (file={filename})")
            self._set_save_status(f"DAQ Linked: Running {filename}", "green")

    # ===================== GDDAQ 联动功能 =====================

    def open_gddaq_settings(self):
        """打开 GDDAQ 设置对话框"""
        dialog = GDDAQSettingsDialog(
            self.gddaq_search_dir,
            self.gddaq_proc_name,
            self.gddaq_detect_method,
            self,
            version=self.gddaq_version
        )
        if dialog.exec_() == QDialog.Accepted and not self.run_stat:
            search_dir, proc_name, method, version = dialog.get_values()

            # 检测方式不可在联动开启期间切换 (log/memory 的轮询循环与
            # helper 生命周期不同, 中途切换会造成状态混乱)
            # (The detection method cannot be switched while the link is
            #  active: the two modes have different poll loops & helper lifetime)
            if method != self.gddaq_detect_method and self.active_daq_mode == "gddaq":
                QMessageBox.warning(self, "Warning",
                    "Detection method cannot be changed while the GDDAQ link is active.\n"
                    "Disconnect the GDDAQ link first (the running method was kept).")
                return

            if version != self.gddaq_version and self.active_daq_mode == "gddaq":
                QMessageBox.warning(self, "Warning",
                    "GDDAQ version cannot be changed while the GDDAQ link is active.\n"
                    "Disconnect the GDDAQ link first (the current version was kept).")
                return

            if (method == "log" and not search_dir) or (search_dir and not os.path.isdir(search_dir)):
                QMessageBox.warning(self, "Warning", "Invalid GDDAQ data directory")
                return
            self.gddaq_search_dir = search_dir
            self.gddaq_proc_name = proc_name
            self.gddaq_detect_method = method
            self.gddaq_version = version
            print(f"GDDAQ Settings Updated: dir={self.gddaq_search_dir or '(none)'}, "
                  f"proc={self.gddaq_proc_name}, "
                  f"method={self.gddaq_detect_method}, version={self.gddaq_version}")
            self.log_bus.log("INFO",
                f"GDDAQ settings applied: dir={self.gddaq_search_dir}, "
                f"proc={self.gddaq_proc_name}, "
                f"method={self.gddaq_detect_method}, version={self.gddaq_version}")

    def _gddaq_mem_paths(self):
        """Use a private, per-launch directory so old helper files cannot be reused."""
        base = os.environ.get("XDG_RUNTIME_DIR") or tempfile.gettempdir()
        run_dir = tempfile.mkdtemp(prefix="current_monitor_gddaq_", dir=base)
        status_path = os.path.join(run_dir, "mem_status.json")
        stop_path = os.path.join(run_dir, "mem.stop")
        try:
            with open(stop_path, "x"):
                pass
        except OSError:
            os.rmdir(run_dir)
            raise
        return status_path, stop_path

    def _cleanup_helper_paths(self):
        status = self.gddaq_mem_status_path
        for path in (self.gddaq_mem_stop_path, status):
            if path:
                try:
                    os.remove(path)
                except FileNotFoundError:
                    pass
                except OSError as e:
                    self.log_bus.log("WARNING", f"Cannot remove GDDAQ file: {e}")
        if status:
            try:
                os.rmdir(os.path.dirname(status))
            except OSError:
                pass
        self.gddaq_mem_stop_path = self.gddaq_mem_status_path = None

    def _start_gddaq_mem_helper(self):
        """索取 root 密码并以 sudo 启动内存读取守护子进程 (Start the root helper)

        helper 就是本程序自身的一个 root 副本: `sudo <本程序> --gddaq-mem-helper
        ...`。该副本在导入任何 GUI/科学库之前即进入纯标准库守护循环 (见文件
        顶部 GDDAQ 内存读取核心), 因此打包后无需目标机器安装 python3, 也无需
        附带外部脚本。
        - 密码仅经 stdin 传给 sudo -S, 不写日志/不保存
        - sudo 认证失败 (子进程快速退出 rc!=0) 时允许重试, 最多 3 次
        - 返回 True 表示 helper 已在运行; False = 用户取消/启动失败
        (The helper is a root copy of this program itself: it runs the
        stdlib-only daemon loop before any GUI import. Password goes to
        sudo's stdin only; up to 3 attempts on auth failure.)
        """
        sudo_bin = shutil.which("sudo")
        if not sudo_bin:
            QMessageBox.critical(self, "Error",
                "sudo is required for GDDAQ memory-read mode but was not found\n"
                "in PATH.")
            return False

        # helper 载体: 打包后 sys.executable 即本可执行文件; 开发模式下是
        # python 解释器, 需附带本脚本路径
        # (Frozen: sys.executable is this program; dev: interpreter + script)
        if getattr(sys, "frozen", False):
            helper_cmd = [sys.executable, "--gddaq-mem-helper"]
        else:
            helper_cmd = [sys.executable, os.path.abspath(__file__),
                          "--gddaq-mem-helper"]

        try:
            status_path, stop_path = self._gddaq_mem_paths()
        except OSError as e:
            self.log_bus.log("ERROR", f"Cannot prepare GDDAQ runtime files: {e}")
            QMessageBox.critical(self, "GDDAQ", f"Cannot prepare runtime files: {e}")
            return False
        self.gddaq_mem_status_path, self.gddaq_mem_stop_path = status_path, stop_path

        for attempt in range(3):
            password, ok = QInputDialog.getText(
                self, "Root Privileges Required",
                "GDDAQ memory-read mode reads the gddaq process memory,\n"
                "which requires root privileges.\n\n"
                "Enter the sudo password to start the privileged helper:",
                QLineEdit.Password)
            if self._closing or not ok or not password:
                return False   # 用户取消 (user cancelled)

            cmd = [sudo_bin, "-S", "-p", ""] + helper_cmd + [
                "--gddaq-version", self.gddaq_version,
                "-i", "1",
                "-o", status_path,
                "--stop-file", stop_path]
            try:
                proc = subprocess.Popen(
                    cmd, stdin=subprocess.PIPE,
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            except OSError as e:
                QMessageBox.critical(self, "Error",
                    f"Failed to start the memory-read helper:\n{e}")
                return False
            # Register the process before any nested Qt event processing.
            self.gddaq_mem_proc = proc
            try:
                if proc.stdin is not None:
                    proc.stdin.write((password + "\n").encode())
                    proc.stdin.flush()
                    proc.stdin.close()
            except OSError:
                pass   # 子进程可能已退出, 下方用返回码判断 (rc decides)
            password = None   # 尽快释放密码引用 (drop the password reference)

            # sudo 密码错误/权限失败时子进程会立刻退出 (rc != 0)
            for _ in range(15):
                QApplication.processEvents()
                if self._closing:
                    return False
                time.sleep(0.1)
                if proc.poll() is not None:
                    break
            if proc.poll() is not None:
                self.gddaq_mem_proc = None
                QMessageBox.warning(self, "Authentication Failed",
                    "sudo authentication failed (wrong password?).\n"
                    f"Attempt {attempt + 1} of 3.")
                continue

            # 等状态文件出现: helper 首轮定位 MainWindow 约 0.1~2s (栈区优先);
            # gddaq 不在时也会立刻写出 running=null 的占位状态。打包 (onefile)
            # 模式下 root 副本启动还需先完成自解压 (约 2~5s), 故放宽到 8s。
            # (Wait for the status file: ~0.1-2s for the first MainWindow scan;
            #  packaged onefile builds add a 2-5s self-extraction under sudo.)
            waited = 0.0
            while waited < 8.0 and not os.path.exists(status_path):
                QApplication.processEvents()
                if self._closing:
                    return False
                time.sleep(0.1)
                waited += 0.1
                if proc.poll() is not None:
                    break
            if proc.poll() is not None:
                self.gddaq_mem_proc = None
                QMessageBox.warning(self, "Helper Failed",
                    "The memory-read helper exited unexpectedly during startup.\n"
                    "See the application log for details.")
                continue

            self._reset_gddaq_mem_tracking()
            print(f"GDDAQ memory helper started (pid={proc.pid})")
            self.log_bus.log("INFO", "GDDAQ memory-read helper started (sudo)")
            return True

        return False

    def _stop_gddaq_mem_helper(self):
        """停止内存法 root helper: 删停止标志 → 宽限等待 → terminate/kill 兜底

        停止标志是主要机制 (helper 每轮轮询都会检查, ≤1s 内自行退出);
        信号兜底仅在 helper 卡死时使用 (sudo 前台模式会向子进程转发信号)。
        (Stop-file removal is the primary mechanism; signals are the fallback.)
        """
        proc = self.gddaq_mem_proc
        if proc is None:
            return
        self.gddaq_mem_proc = None
        if self.gddaq_mem_stop_path:
            try:
                os.remove(self.gddaq_mem_stop_path)
            except FileNotFoundError:
                pass
            except OSError as e:
                self.log_bus.log("WARNING", f"Cannot request GDDAQ helper stop: {e}")
        # Do not dispatch new GUI commands during shutdown.
        for _ in range(20):
            if proc.poll() is not None:
                break
            time.sleep(0.1)
        # 3) 兜底信号: terminate (SIGTERM, sudo 转发) → kill
        if proc.poll() is None:
            for sig in ("terminate", "kill"):
                try:
                    getattr(proc, sig)()
                    proc.wait(timeout=2)
                    break
                except (OSError, subprocess.TimeoutExpired):
                    continue
        self._cleanup_helper_paths()
        print("GDDAQ memory helper stopped")
        self.log_bus.log("INFO", "GDDAQ memory-read helper stopped")
        self._reset_gddaq_mem_tracking()

    def toggle_gddaq_connection(self):
        """切换 GDDAQ 连接模式 (与 DAQ_Master 互斥)"""
        if self._helper_starting or self._closing:
            self.gddaq_connect_action.setChecked(self._helper_starting)
            return
        is_connected = self.gddaq_connect_action.isChecked()

        if is_connected:
            # Windows 不支持 GDDAQ (依赖 pgrep)
            if sys.platform.startswith('win'):
                QMessageBox.warning(self, "Warning",
                    "GDDAQ mode is only available on Linux (requires pgrep).\n"
                    "Please use DAQ_Master mode instead.")
                self.gddaq_connect_action.setChecked(False)
                return

            # 互斥：如果 DAQ_Master 正在运行，先关闭它
            if self.active_daq_mode == "daq_master":
                self.daq_connect_action.setChecked(False)
                self.toggle_daq_connection()

            # 检测方式分流: 内存法先启动 root helper (弹密码框), log 法走原必填校验
            # (Dispatch by method: memory mode starts the root helper first with a
            #  password prompt; log mode keeps the original required-field checks)
            if self.gddaq_detect_method == "memory":
                # 内存法下 search_dir 可选 (file_folder 从内存读取), 仅在填写时校验
                # (search_dir is optional in memory mode; validate only if filled)
                if self.gddaq_search_dir and not os.path.isdir(self.gddaq_search_dir):
                    QMessageBox.warning(self, "Warning",
                        f"GDDAQ data directory does not exist:\n{self.gddaq_search_dir}")
                    self.gddaq_connect_action.setChecked(False)
                    return
                # 索取 root 密码并启动 helper; 失败/取消则回退勾选
                # (Ask for the root password and start the helper; revert on failure)
                self._helper_starting = True
                controls = (self.daq_connect_action, self.gddaq_connect_action,
                            self.gddaq_settings_action, self.start_action, self.start_button)
                for control in controls:
                    control.setEnabled(False)
                try:
                    started = self._start_gddaq_mem_helper()
                finally:
                    self._helper_starting = False
                    for control in controls:
                        control.setEnabled(True)
                if not started or self._closing:
                    self._stop_gddaq_mem_helper()
                    self._cleanup_helper_paths()
                    self.gddaq_connect_action.setChecked(False)
                    return
            else:
                # 检查必填配置: 数据目录和进程名均不能为空
                # Required config check: both data directory and process name must be set
                if not self.gddaq_search_dir or not self.gddaq_proc_name:
                    QMessageBox.warning(self, "Warning",
                        "GDDAQ Data Directory and Process Name must be set!\n"
                        "Please configure them via 'Connect to DAQ' -> 'GDDAQ Settings...' first.")
                    self.gddaq_connect_action.setChecked(False)
                    return

                if not os.path.isdir(self.gddaq_search_dir):
                    QMessageBox.warning(self, "Warning",
                        f"GDDAQ data directory does not exist:\n{self.gddaq_search_dir}")
                    self.gddaq_connect_action.setChecked(False)
                    return

            self.active_daq_mode = "gddaq"
            self.daq_connect_action.setEnabled(False)  # 联动期间禁用对方入口

            # 锁定文件名输入 (与 DAQ_Master 行为一致)
            self.filename_input.setEnabled(False)
            self.browse_button.setEnabled(False)
            self.file_mode_combo.setEnabled(False)

            self.gddaq_recording_run = None
            self.gddaq_proc_alive_last = None
            self._reset_log_tracking()
            # 内存法状态基准 (_start_gddaq_mem_helper 已重置, 这里兜底确保干净)
            # (Memory-mode baselines; also reset by _start_gddaq_mem_helper)
            self._reset_gddaq_mem_tracking()

            self.gddaq_timer.start()
            print("GDDAQ Connection Enabled: Monitoring started.")
            self.log_bus.log("INFO", "GDDAQ auto-link enabled")
            if self.gddaq_detect_method == "memory":
                self._set_save_status("GDDAQ Mode: Waiting for memory-read signal...", "blue")
            else:
                self._set_save_status("GDDAQ Mode: Waiting for run.log signal...", "blue")
        else:
            # 关闭模式
            self.gddaq_timer.stop()
            self.active_daq_mode = None
            self._forget_usb_meter()
            self.gddaq_proc_alive_last = None     # 清除进程存活边沿检测基准 (clear liveness baseline)
            # 内存法: 先停 root helper (删停止标志 + 信号兜底), 再走共用恢复逻辑
            # (Memory mode: stop the root helper first, then the common restore path)
            if self.gddaq_detect_method == "memory":
                self._stop_gddaq_mem_helper()
            self.daq_connect_action.setEnabled(True)   # 恢复对方入口

            # 如果当前运行由 GDDAQ 触发, 联动停止; 手动启动的运行不受影响
            # (Only stop a run triggered by GDDAQ; manual runs continue)
            if self.run_stat and self.run_source == "gddaq":
                self.stop_monitoring(source="daq_disabled")

            # 恢复 UI
            self.filename_input.setEnabled(True)
            self.browse_button.setEnabled(True)
            self.file_mode_combo.setEnabled(True)
            print("GDDAQ Connection Disabled.")
            self.log_bus.log("INFO", "GDDAQ auto-link disabled")
            self._set_save_status("GDDAQ Mode: Disabled", 'black')

    def _exit_active_daq_link(self, reason):
        """手动干预导致退出联动模式 (Exit link mode due to manual intervention)

        单一所有权原则: 联动期间外部 DAQ 是运行的唯一所有者, 任何手动
        Start/Stop 干预都意味着收回所有权并退出联动模式。
        注意: 程序化 setChecked 不触发 triggered 信号, 须显式调用 toggle
        (遵循互斥逻辑 1247-1249 行的现有模式)。

        (Single-ownership principle: while a link is active the external DAQ
        is the sole owner of the run; any manual Start/Stop intervention takes
        ownership back and exits link mode. Programmatic setChecked does not
        emit 'triggered', so the toggle must be called explicitly, following
        the existing mutual-exclusion pattern.)
        """
        if self.active_daq_mode == "daq_master":
            self.log_bus.log("WARNING", f"DAQ_Master link exited: {reason}")
            self.daq_connect_action.setChecked(False)
            self.toggle_daq_connection()
        elif self.active_daq_mode == "gddaq":
            self.log_bus.log("WARNING", f"GDDAQ link exited: {reason}")
            self.gddaq_connect_action.setChecked(False)
            self.toggle_gddaq_connection()

    def _confirm_manual_override_stop(self):
        """联动运行中手动停止的确认 (Confirm a manual stop during a linked run)

        外部 DAQ 仍在 RUNNING 时弹确认框 (停止将截断本 run 电流数据);
        外部已停止/idle 则直接放行, 不打扰用户。

        (Ask for confirmation when the external DAQ is still RUNNING, since
        stopping truncates this run's current data; allow silently otherwise.)
        """
        if self.active_daq_mode == "daq_master":
            external_running = self.daq_master_running
            mode_name = "DAQ_Master"
        elif self.active_daq_mode == "gddaq":
            # FINISHED / CRASHED / IDLE 均视为外部已不在取数
            # (FINISHED / CRASHED / IDLE all count as not acquiring)
            external_running = (self.gddaq_last_state == "RUNNING")
            mode_name = "GDDAQ"
        else:
            return True

        if not external_running:
            return True

        reply = QMessageBox.question(self, "Confirm",
            f"{mode_name} is still RUNNING.\n"
            "Stopping will exit link mode and truncate this run's "
            "current data. Continue?")
        return reply == QMessageBox.Yes

    def is_gddaq_running(self):
        """通过 pgrep -x 检测 DAQ 进程是否存活 (参考 run_timer.py)"""
        try:
            result = subprocess.run(
                ["pgrep", "-x", self.gddaq_proc_name],
                stdout=subprocess.PIPE,
                stderr=subprocess.DEVNULL,
                timeout=2,  # 防止极端情况下阻塞UI线程 (avoid blocking the UI thread)
            )
            return result.returncode == 0
        except Exception:
            # pgrep 不存在 (如 Windows) 或其他错误，视为未运行
            return False

    def get_gddaq_run_dir(self):
        """自动选择最大编号的 run 文件夹 (always follow the highest numbered folder)."""
        try:
            root = os.path.realpath(self.gddaq_search_dir)
            dirs = [d for d in os.listdir(root)
                    if re.fullmatch(r"[0-9]+", d)
                    and os.path.isdir(os.path.join(root, d))]
            if not dirs:
                return None, "No numbered run folders found"
            latest = max(dirs, key=lambda d: (int(d), d))
            return os.path.join(root, latest), latest
        except OSError as e:
            return None, str(e)

    @staticmethod
    def _gddaq_run_identity(base_dir, run_number):
        """校验轮次标识, 读不到时不能伪造 run 0 (validate folder + run identity)."""
        if not isinstance(base_dir, str) or not base_dir.strip():
            raise ValueError("no data folder available")
        if (type(run_number) is not int
                and not (isinstance(run_number, str)
                         and re.fullmatch(r"[0-9]+", run_number))):
            raise ValueError("invalid or missing run number")
        run_number = int(run_number)
        if run_number < 0:
            raise ValueError("invalid run number")
        return os.path.realpath(os.path.abspath(base_dir)), run_number

    def _stop_gddaq_recording(self):
        """Only GDDAQ owns these automatic stops; leave manual runs untouched."""
        if self.run_stat and self.run_source == "gddaq":
            self.stop_monitoring(source="gddaq")

    def _start_gddaq_run(self, base_dir, run_number):
        """轮次变化时换文件, 成功后才提交标识 (switch CSV, then commit identity)."""
        try:
            identity = self._gddaq_run_identity(base_dir, run_number)
        except ValueError as e:
            self._report_start_error("gddaq", str(e))
            return False
        if self.run_stat:
            if self.run_source != "gddaq":
                return False
            if self.gddaq_recording_run == identity:
                self._show_gddaq_running(identity[1])
                return True
            self._stop_gddaq_recording()

        raw_dir, run = identity
        if not os.path.isdir(raw_dir):
            self._report_start_error("gddaq", "GDDAQ data directory invalid: " + raw_dir)
            return False
        save_dir = os.path.join(os.path.dirname(raw_dir), "CurrentData")
        try:
            os.makedirs(save_dir, exist_ok=True)
        except OSError as e:
            self._report_start_error("gddaq", "Cannot create save directory: " + str(e))
            return False
        self.filename_input.setText(os.path.join(save_dir, linked_csv_filename("run", run)))
        self.file_mode = "append"
        self.file_mode_combo.setCurrentIndex(0)
        self._gddaq_start_dir = raw_dir
        try:
            self.start_monitoring(source="gddaq")
        finally:
            self._gddaq_start_dir = None
        if not self.run_stat:
            return False
        self.gddaq_recording_run = identity
        self._show_gddaq_running(run)
        return True

    def _show_gddaq_running(self, run):
        self.gddaq_last_state = "RUNNING"
        filename = linked_csv_filename("run", run)
        self._set_save_status(f"GDDAQ: Running {filename} ({self.gddaq_detect_method})", 'green')

    def _reset_log_tracking(self, run_dir=None):
        self._gddaq_last_run_dir = run_dir
        self._gddaq_log_signature = None
        self._gddaq_last_parse = None
        self._gddaq_data_baseline = {}
        self._gddaq_wait_for_activity = False
        self._status_error = None
        self._start_error_key = None
        self.gddaq_last_state = "IDLE"
        self.gddaq_finished_since = None

    @staticmethod
    def _gddaq_data_files(run_dir):
        """Collect nonempty GDDAQ data files belonging to the current run."""
        run = int(os.path.basename(run_dir))
        files = {}
        with os.scandir(run_dir) as entries:
            for entry in entries:
                match = re.fullmatch(r".*_R([0-9]+)_M[0-9]+\.bin", entry.name)
                if not match or int(match[1]) != run or not entry.is_file():
                    continue
                try:
                    st = entry.stat()
                except FileNotFoundError:
                    continue
                if st.st_size > 0:
                    files[entry.name] = (st.st_ino, st.st_size)
        return files

    def _gddaq_data_changed(self, run_dir, baseline=False):
        files = self._gddaq_data_files(run_dir)
        if baseline:
            self._gddaq_data_baseline = files
            return False
        for name, (inode, size) in files.items():
            old_inode, old_size = self._gddaq_data_baseline.get(name, (None, 0))
            if inode != old_inode or size > old_size:
                return True
            if size < old_size:
                self._gddaq_data_baseline[name] = (inode, size)
        return False

    def parse_gddaq_run_log(self, log_path):
        """
        解析 run.log 文件，返回 (start_time, stop_time, stop_count)。
        参考 run_timer.py 的解析逻辑:
        - 一个 run.log 可能含多个 Start/Stop 块 (重跑场景)，只取最后一个 Start 及其后是否有 Stop
        - Start 行格式: "Start: 2025-12-10 17:21:49"
        - Stop 行格式: "Stop : 2025-12-10 17:21:47" (注意 Stop 后有空格，用 split(":", 1) 处理)
        - 新的 Start 会使其之前的 Stop 失效
        - stop_count 为文件中成功解析出的 Stop 块总数 (含最后一个 Start 之前的),
          用于检测同文件夹重启取数追加的新 Stop 块
        实测 (GUI-Qt 20260709 版): 同一 run 文件夹内重启取数时 gddaq 不会写入新的
        Start 行, 只在该段结束时追加一个 Stop 块 —— 重启的"开始"在 run.log 中不可见,
        只能依靠数据文件活动检测 (见 _gddaq_data_files)。
        返回 (datetime, datetime or None, int)，读取失败抛出异常供轮询重试。
        """
        start_time = None
        stop_time = None
        stop_count = 0

        try:
            with open(log_path, "r") as f:
                for line in f:
                    if line.startswith("Start:"):
                        t_str = line.split("Start:")[1].strip()
                        try:
                            start_time = datetime.strptime(t_str, "%Y-%m-%d %H:%M:%S")
                            # 新的 Start 使之前的 Stop 失效
                            stop_time = None
                        except ValueError:
                            pass
                    elif line.startswith(("Stop ", "Stop:", "Stop\t")):
                        # 格式 "Stop : 2025-12-10 17:21:47" — 用 split(":", 1) 松散处理
                        # 前缀收窄为 "Stop"+空白/冒号, 避免误匹配 "Stopped..." 等行
                        # (Narrow the prefix so lines like "Stopped..." don't match)
                        parts = line.split(":", 1)
                        if len(parts) > 1:
                            t_str = parts[1].strip()
                            try:
                                stop_time = datetime.strptime(t_str, "%Y-%m-%d %H:%M:%S")
                                stop_count += 1
                            except ValueError:
                                pass
        except (OSError, UnicodeError):
            # Let the poller retry rather than cache a failed/partial read.
            raise

        return start_time, stop_time, stop_count

    def check_gddaq_status(self):
        """Follow the highest run directory and distinguish sessions within a run."""
        if self._closing or self.active_daq_mode != "gddaq":
            return
        if self.gddaq_detect_method == "memory":
            self.check_gddaq_mem_status()
            return

        alive = self.is_gddaq_running()
        if self.gddaq_proc_alive_last is not None and self.gddaq_proc_alive_last != alive:
            self.log_bus.log("INFO", "GDDAQ process " + ("detected" if alive else "exited"))
        self.gddaq_proc_alive_last = alive
        if not alive and self.gddaq_last_state != "CRASHED":
            self._stop_gddaq_recording()
            self.gddaq_last_state = "CRASHED"
            self._gddaq_wait_for_activity = True
            self.log_bus.log("WARNING", "GDDAQ process not found; recording stopped")

        if not os.path.isdir(self.gddaq_search_dir):
            self._status_unavailable("GDDAQ: data directory unavailable")
            return
        run_dir, run_id = self.get_gddaq_run_dir()
        if run_dir is None:
            if self._gddaq_last_run_dir and not os.path.isdir(self._gddaq_last_run_dir):
                self._stop_gddaq_recording()
                self._reset_log_tracking()
            self._status_unavailable("GDDAQ: " + run_id)
            return
        if run_dir != self._gddaq_last_run_dir:
            self._stop_gddaq_recording()
            self._reset_log_tracking(run_dir)
            self._set_save_status(f"GDDAQ: {run_id} waiting for Start...", "blue")

        log_path = os.path.join(run_dir, "run.log")
        previous = self._gddaq_last_parse
        try:
            stat = os.stat(log_path)
            signature = (stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns)
            if signature != self._gddaq_log_signature or previous is None:
                parsed = self.parse_gddaq_run_log(log_path)
                if parsed[0] is None:
                    self._status_unavailable("GDDAQ: waiting for valid Start in run.log")
                    return
                self._gddaq_last_parse = parsed
                self._gddaq_log_signature = signature
            if not alive:
                # Don't restart from a stale, unclosed Start when a new process appears.
                self.gddaq_last_state = "CRASHED"
                self._gddaq_wait_for_activity = True
                self._gddaq_data_changed(run_dir, baseline=True)
                self._set_save_status("GDDAQ: process not found! Waiting for restart.", "red")
                return
            self._follow_log_segment(run_dir, run_id, previous)
            self._status_recovered("GDDAQ")
        except (OSError, UnicodeError) as e:
            self._status_unavailable(f"GDDAQ: cannot read run.log or data files, retrying ({e})")

    def _follow_log_segment(self, run_dir, run_id, previous):
        start, stop, count = self._gddaq_last_parse
        was_running = self.gddaq_last_state == "RUNNING"
        new_stops = count - previous[2] if previous else 0
        new_start = previous is not None and start != previous[0]
        if was_running and (new_stops or new_start):
            self._stop_gddaq_recording()
            self.log_bus.log("INFO", f"GDDAQ: run {run_id} segment finished")
        missed = new_stops > int(was_running)
        if missed:
            self.log_bus.log("WARNING", f"GDDAQ: missed restarted acquisition in run {run_id}")

        if stop is None:
            if (self._gddaq_wait_for_activity and not new_start and not new_stops
                    and not self._gddaq_data_changed(run_dir)):
                self._set_save_status("GDDAQ: waiting for a new Start or data activity", "orange")
                return
            self._gddaq_wait_for_activity = False
            if not self._start_gddaq_run(self.gddaq_search_dir, run_id):
                self.gddaq_last_state = "IDLE"
            return

        if was_running and not new_stops and not new_start:
            # Following a restart detected from data growth; this Stop is old.
            self._show_gddaq_running(int(run_id))
            return

        now = time.monotonic()
        if self.gddaq_last_state != "FINISHED" or new_stops or new_start:
            self._stop_gddaq_recording()
            self.gddaq_last_state = "FINISHED"
            self.gddaq_finished_since = now
            self._gddaq_wait_for_activity = False
            self._set_save_status(f"GDDAQ: Run {run_id} Finished", "green")
            if missed:
                self._set_save_status(f"GDDAQ: Run {run_id} missed a restarted acquisition!", "orange")
            self._gddaq_data_changed(run_dir, baseline=True)
            return

        # Absorb the tail of the old acquisition. Only later activity on a
        # matching binary file can trigger a same-folder restart without Start.
        in_grace = now - self.gddaq_finished_since < self.gddaq_restart_grace
        if self._gddaq_data_changed(run_dir, baseline=in_grace):
            if self._start_gddaq_run(self.gddaq_search_dir, run_id):
                self.log_bus.log("INFO", f"GDDAQ: run {run_id} restarted acquisition detected")
        elif self._status_error:
            self._set_save_status(f"GDDAQ: Run {run_id} Finished", "green")

    def _reset_gddaq_mem_tracking(self):
        self.gddaq_mem_last_note = None
        self._gddaq_mem_last_publication = None
        self._gddaq_mem_last_valid = time.monotonic()
        self._gddaq_mem_fault = None

    def _gddaq_mem_unavailable(self, reason, immediate=False):
        """错误心跳不能延长 3 秒宽限期 (error heartbeats are not valid DAQ states)."""
        if not immediate and time.monotonic() - self._gddaq_mem_last_valid < 3.0:
            self._set_save_status("GDDAQ: waiting for valid memory status (3s grace)...", 'orange')
            return
        self._stop_gddaq_recording()
        self.gddaq_last_state = "CRASHED"
        if self._gddaq_mem_fault != reason:
            self.log_bus.log("WARNING", "GDDAQ: " + reason)
            self._gddaq_mem_fault = reason
        self._set_save_status("GDDAQ: " + reason, 'red')

    def check_gddaq_mem_status(self):
        """Follow valid snapshots without a GUI edge gate; retries and recovery are idempotent.

        The helper publishes once per second. Re-reading one publication never
        refreshes the monotonic valid-state deadline (3 s). Confirmed death stops
        immediately; transient read failures keep recording during the grace.
        """
        proc = self.gddaq_mem_proc
        if proc is None or proc.poll() is not None:
            self._gddaq_mem_unavailable("memory helper exited! Re-connect the link.", immediate=True)
            return
        try:
            with open(self.gddaq_mem_status_path, "r") as f:
                st = json.load(f)
            if not isinstance(st, dict):
                raise ValueError("status is not an object")
            ts = st.get("ts")
            if type(ts) not in (int, float) or not math.isfinite(ts):
                raise ValueError("invalid timestamp")
            if abs(time.time() - ts) >= 3.0:
                raise ValueError("stale timestamp")
        except (OSError, ValueError, TypeError):
            self._gddaq_mem_unavailable("memory status unavailable for 3s; recording stopped")
            return

        new_publication = ts != self._gddaq_mem_last_publication
        self._gddaq_mem_last_publication = ts
        status = st.get("status")
        if status == "process_missing":
            self._gddaq_mem_unavailable("gddaq process not found! Waiting for restart.", immediate=True)
            return
        running = st.get("running")
        note = st.get("note")
        if note and note != self.gddaq_mem_last_note:
            self.log_bus.log("WARNING", "GDDAQ memory reader: " + str(note))
        self.gddaq_mem_last_note = note
        if status != "ok" or type(running) is not bool:
            self._gddaq_mem_unavailable("no valid memory state for 3s; recording stopped")
            return
        identity = None
        if running:
            # rt_runno is the active run; GUI run_number may already show the next one.
            try:
                identity = self._gddaq_run_identity(
                    st.get("file_folder") or self.gddaq_search_dir, st.get("rt_runno"))
            except ValueError:
                self._gddaq_mem_unavailable("invalid run/folder for 3s; recording stopped")
                return
        if new_publication:
            self._gddaq_mem_last_valid = time.monotonic()
        elif time.monotonic() - self._gddaq_mem_last_valid >= 3.0:
            self._gddaq_mem_unavailable("memory heartbeat unchanged for 3s; recording stopped")
            return
        if self._gddaq_mem_fault is not None:
            self.log_bus.log("INFO", "GDDAQ memory status recovered")
            self._gddaq_mem_fault = None
        if running:
            if not self._start_gddaq_run(*identity):
                self.gddaq_last_state = "IDLE"
        else:
            self._stop_gddaq_recording()
            self.gddaq_last_state = "FINISHED"
            self._set_save_status("GDDAQ: Finished (memory)", 'green')

    # ===================== GDDAQ 联动功能结束 =====================

    def init_ui(self):
        # 主布局
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QVBoxLayout(main_widget)
        
        # 双串口设置区域
        serial_layout = QVBoxLayout()
        
        # 通道1串口设置
        serial1_layout = QHBoxLayout()
        self.port1_label = QLabel("Channel 1 Serial Port:")
        self.port1_input = QLineEdit(self.serialport1.port)
        self.port1_input.setMinimumWidth(150)
        self.port1_input.setToolTip("Enter Channel 1 Serial Port Device Name")
        
        self.test_serial1_button = QPushButton("Test Port 1")
        self.test_serial1_button.clicked.connect(lambda: self.test_serial_connection(1))
        self.test_serial1_button.setStyleSheet("background-color: #9C27B0; color: white; font-weight: bold;")
        
        serial1_layout.addWidget(self.port1_label)
        serial1_layout.addWidget(self.port1_input)
        serial1_layout.addWidget(self.test_serial1_button)
        
        # 通道2串口设置
        serial2_layout = QHBoxLayout()
        self.port2_label = QLabel("Channel 2 Serial Port:")
        self.port2_input = QLineEdit(self.serialport2.port)
        self.port2_input.setMinimumWidth(150)
        self.port2_input.setToolTip("Enter Channel 2 Serial Port Device Name")
        
        self.test_serial2_button = QPushButton("Test Port 2")
        self.test_serial2_button.clicked.connect(lambda: self.test_serial_connection(2))
        self.test_serial2_button.setStyleSheet("background-color: #9C27B0; color: white; font-weight: bold;")
        
        serial2_layout.addWidget(self.port2_label)
        serial2_layout.addWidget(self.port2_input)
        serial2_layout.addWidget(self.test_serial2_button)
        
        serial_layout.addLayout(serial1_layout)
        serial_layout.addLayout(serial2_layout)
        
        # 文件设置区域
        file_layout = QHBoxLayout()
        
        # 文件名输入框
        self.filename_label = QLabel("Save File Name:")
        self.filename_input = QLineEdit(self.filename)
        self.filename_input.setMinimumWidth(300)
        # 路径自动补全 (含目录和文件, 方便选择已有 CSV) (Path auto-completion: dirs + files)
        # 注: QCompleter.setModel 不接管模型所有权, 必须保存引用防止被GC回收
        # (QCompleter.setModel does not take ownership; keep a ref to avoid GC)
        _file_completer = QCompleter(self)
        self._file_model = QFileSystemModel()
        self._file_model.setFilter(QtCore.QDir.Dirs | QtCore.QDir.Files | QtCore.QDir.NoDotAndDotDot)
        self._file_model.setRootPath("")  # QFileSystemModel 需设置根路径才会加载
        _file_completer.setModel(self._file_model)
        _file_completer.setCompletionMode(QCompleter.PopupCompletion)
        _file_completer.setCaseSensitivity(QtCore.Qt.CaseInsensitive)
        self.filename_input.setCompleter(_file_completer)
        
        # 浏览按钮
        self.browse_button = QPushButton("Browse...")
        self.browse_button.clicked.connect(self.browse_file)
        self.browse_button.setStyleSheet("background-color: #2196F3; color: white; font-weight: bold;")
        
        # 文件模式选择
        self.file_mode_label = QLabel("File Mode:")
        self.file_mode_combo = QComboBox()
        self.file_mode_combo.addItem("Append (If File Exists)")
        self.file_mode_combo.addItem("Overwrite (If File Exists)")
        self.file_mode_combo.setCurrentIndex(0)
        self.file_mode_combo.currentIndexChanged.connect(self.file_mode_changed)
        
        file_layout.addWidget(self.filename_label)
        file_layout.addWidget(self.filename_input)
        file_layout.addWidget(self.browse_button)
        file_layout.addWidget(self.file_mode_label)
        file_layout.addWidget(self.file_mode_combo)
        
        # 状态显示区
        status_layout = QGridLayout()
        
        # 双通道显示标签
        self.current1_label = QLabel("Channel 1 Current: --- mA")
        self.current2_label = QLabel("Channel 2 Current: --- mA")
        self.runtime_label = QLabel("Run Time: ---")
        self.integral1_label = QLabel("Channel 1 Integral: --- mC")
        self.integral2_label = QLabel("Channel 2 Integral: --- mC")
        self.timestamp_label = QLabel("Last Update Time (Local): ---")
        self.utc_timestamp_label = QLabel("UTC Timestamp: ---")
        self.save_status_label = SaveStatusLabel()
        
        # 状态监控标签
        self.status_label1 = ClickableLabel("STOP")
        self.status_label1.setFixedSize(80, 50) # 设置合适的大小
        self.status_label1.clicked.connect(lambda: self._clear_channel_warning(self.monitor1))
        
        self.status_label2 = ClickableLabel("STOP")
        self.status_label2.setFixedSize(80, 50)
        self.status_label2.clicked.connect(lambda: self._clear_channel_warning(self.monitor2))

        # 设置标签样式
        for label in [self.runtime_label, self.integral1_label, self.integral2_label, self.timestamp_label,
                      self.utc_timestamp_label]:
            label.setStyleSheet("font-size: 14px; font-weight: bold;")
            label.setMinimumHeight(30)
        
        # 设置不同颜色区分通道
        self.current1_label.setStyleSheet("font-size: 14px; font-weight: bold; color: #1f77b4;")
        self.current2_label.setStyleSheet("font-size: 14px; font-weight: bold; color: #ff7f0e;")
        self.integral1_label.setStyleSheet("font-size: 14px; font-weight: bold; color: #1f77b4;")
        self.integral2_label.setStyleSheet("font-size: 14px; font-weight: bold; color: #ff7f0e;")
        
        # 添加到布局
        status_layout.addWidget(QLabel("Dual-Channel Monitoring Status:"), 0, 0, 1, 3)
        # Both readings fit beside the existing 50 px status indicator.
        self.peak1_label, self.peak2_label = QLabel(), QLabel()
        channels = ((self.current1_label, self.peak1_label),
                    (self.current2_label, self.peak2_label))
        for column, (current, peak) in enumerate(channels):
            peak.setStyleSheet(current.styleSheet())
            readings = QVBoxLayout()
            readings.setSpacing(0)
            readings.setAlignment(QtCore.Qt.AlignVCenter)
            readings.addWidget(current)
            readings.addWidget(peak)
            status_layout.addLayout(readings, 1, column)
        status_layout.addWidget(self.status_label1, 1, 2) 
        
        # 第二行：累计电荷与通道 2 状态
        status_layout.addWidget(self.integral1_label, 2, 0)
        status_layout.addWidget(self.integral2_label, 2, 1)
        status_layout.addWidget(self.status_label2, 2, 2)
        
        # 其他行保持不变
        status_layout.addWidget(self.runtime_label, 3, 0)
        status_layout.addWidget(self.timestamp_label, 3, 1)
        status_layout.addWidget(self.utc_timestamp_label, 4, 1)
        status_layout.addWidget(self.save_status_label, 4, 0)
        
        # 控制按钮
        button_layout = QHBoxLayout()
        
        self.start_button = QPushButton("Start Monitoring")
        # clicked 信号带 checked 参数, 用 lambda 拦截以保护 source 默认值
        # (clicked carries a checked bool that would land on the source arg)
        self.start_button.clicked.connect(lambda: self.start_monitoring())
        self.start_button.setStyleSheet("background-color: #4CAF50; color: white; font-weight: bold;")
        
        self.stop_button = QPushButton("Stop Monitoring")
        # 同上: 拦截 clicked 的 checked 参数 (discard checked to protect source)
        self.stop_button.clicked.connect(lambda: self.stop_monitoring())
        self.stop_button.setStyleSheet("background-color: #f44336; color: white; font-weight: bold;")
        self.stop_button.setEnabled(False)
        
        # 创建快照按钮
        self.snapshot_button = QPushButton("Create Snapshot")
        self.snapshot_button.clicked.connect(self.create_snapshot)
        self.snapshot_button.setStyleSheet("background-color: #FFC107; color: black; font-weight: bold;")
        self.snapshot_button.setToolTip("Create an Independent Copy of Current Data")
        
        button_layout.addWidget(self.start_button)
        button_layout.addWidget(self.stop_button)
        button_layout.addWidget(self.snapshot_button)
        
        # 绘图区域 - 双线绘图
        self.figure = Figure(figsize=(12, 6), dpi=100)
        self.canvas = FigureCanvas(self.figure)
        self.ax = self.figure.add_subplot(111)
        self.ax.set_xlabel('time (s)')

        # 左侧 Y 轴 - 通道 1 (蓝色)
        self.ax.set_ylabel(f'Channel 1 Current ({self.unit_ch1})', color='#1f77b4', fontweight='bold')
        self.ax.tick_params(axis='y', labelcolor='#1f77b4')
        
        # 右侧 Y 轴 - 通道 2 (橙色) - 共享 X 轴
        self.ax2 = self.ax.twinx()
        self.ax2.set_ylabel(f'Channel 2 Current ({self.unit_ch2})', color='#ff7f0e', fontweight='bold')
        self.ax2.tick_params(axis='y', labelcolor='#ff7f0e')
        
        # 创建两条线，分别绑定到不同的轴
        self.line1, = self.ax.plot(self.x_data, self.y_data1, '-', color='#1f77b4', label='Channel 1', linewidth=2)
        self.line2, = self.ax2.plot(self.x_data, self.y_data2, '-', color='#ff7f0e', label='Channel 2', linewidth=2)
        
        # 合并图例 (因为有两个轴，需要手动收集图例句柄)
        lines = [self.line1, self.line2]
        labels = [l.get_label() for l in lines]
        self.ax.legend(lines, labels, loc='best')
        self.ax.grid(True, alpha=0.3)

        # 鼠标悬停功能
        self.setup_mouse_hover()
        
        # 添加到主布局
        main_layout.addLayout(serial_layout)
        main_layout.addLayout(file_layout)
        main_layout.addLayout(status_layout)
        main_layout.addLayout(button_layout)
        main_layout.addWidget(self.canvas)

        # 底部日志栏 (一行, 显示最近一条日志, 点击打开日志窗口)
        # Bottom log bar: one line, shows latest entry, click to open log window
        self.log_bar = ClickableLabel("Event Log: (no events yet)")
        self.log_bar.setSizePolicy(QtWidgets.QSizePolicy.Ignored, QtWidgets.QSizePolicy.Fixed)
        self.log_bar.setFixedHeight(24)
        self.log_bar.setStyleSheet(
            "background: #f0f0f0; border-top: 1px solid #ccc; "
            "padding: 2px 6px; color: #555555; font-size: 12px; "
            "qproperty-alignment: AlignVCenter; border-radius: 0px;"
        )
        self.log_bar.setToolTip("Click to view full event log")
        self.log_bar.clicked.connect(self.open_log_window)
        main_layout.addWidget(self.log_bar)

    def on_log_updated(self):
        """日志总线更新回调: 刷新底部日志栏文本/颜色, 并在窗口可见时刷新窗口
        (Log bus update callback: refresh bottom bar text/color and window if visible)"""
        if not hasattr(self, 'log_bar'):
            return
        text = self.log_bus.get_latest_text()
        level = self.log_bus.get_latest_level()
        color = LogBus.LEVEL_COLORS.get(level, "#555555")
        self.log_bar.setText(text)
        self.log_bar.setStyleSheet(
            f"background: #f0f0f0; border-top: 1px solid #ccc; "
            f"padding: 2px 6px; color: {color}; font-size: 12px; "
            f"qproperty-alignment: AlignVCenter; border-radius: 0px;"
        )
        # 若日志窗口已打开, 同步刷新 (Sync the log window if it is visible)
        if self.log_window is not None and self.log_window.isVisible():
            self.log_window.refresh()

    def open_log_window(self):
        """打开日志窗口 (复用并提至前台, 不弹新窗口)
        Open the log window (reuse & raise to front, no new window)."""
        if self.log_window is None:
            self.log_window = LogWindow(self)
        self.log_window.show()
        self.log_window.raise_()
        self.log_window.activateWindow()

    def test_serial_connection(self, channel):
        """测试连接（串口和网络）"""
        # 运行中禁止测试: 测试流程会关闭并重开串口, 破坏正在进行的监控连接
        # (Forbid testing while running: the close/open cycle would break the
        #  active monitoring connection)
        if self.run_stat:
            QMessageBox.warning(self, "Warning",
                "Cannot test connection while monitoring is running!\n"
                "Please stop monitoring first.")
            return
        input_text = self.port1_input.text().strip() if channel == 1 else self.port2_input.text().strip()   # 获取输入内容
        channel_name = f"Channel {channel}"
        
        if not input_text:
            QMessageBox.warning(self, "Warning", f"Please Enter {channel_name} Configuration")
            return

        if self.connection_mode == "serial":
            # 串口测试
            serialport = self.serialport1 if channel == 1 else self.serialport2
            try:
                serialport.port = input_text
                if serialport.is_open: serialport.close()
                serialport.open()
                serialport.close()
                
                QMessageBox.information(self, "Test Successful", f"{channel_name} Serial Port Test Successful!")
                self._set_save_status(f"{channel_name} Serial Port Test: Successful", 'green')
                self.log_bus.log("INFO", f"Channel {channel} serial port test successful")
            except Exception as e:
                QMessageBox.critical(self, "Error", f"{channel_name} Serial Port Test Failed: {str(e)}")
                self._set_save_status(f"{channel_name} Serial Port Test: Failed - {str(e)}", 'red')
                self.log_bus.log("WARNING", f"Channel {channel} serial port test failed: {e}")
        
        else:
            # 网络测试
            try:
                if ":" not in input_text:
                    raise ValueError("Invalid Format. Use IP:Port (e.g., 192.168.1.253:1030)")
                
                ip, port_str = input_text.split(":")
                port = int(port_str)
                
                # 创建临时 socket 测试连接
                s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                s.settimeout(2) # 2秒超时
                s.connect((ip, port))
                s.close()
                
                QMessageBox.information(self, "Connect Successful", f"{channel_name} Network Connect Successful!")
                self._set_save_status(f"{channel_name} Network Test: Successful", 'green')
                self.log_bus.log("INFO", f"Channel {channel} network test successful")
            except Exception as e:
                QMessageBox.critical(self, "Error", f"{channel_name} Network Test Failed: {str(e)}")
                self._set_save_status(f"{channel_name} Network Test: Failed - {str(e)}", 'red')
                self.log_bus.log("WARNING", f"Channel {channel} network test failed: {e}")

    
    def file_mode_changed(self, index):
        """文件模式改变时的处理"""
        self.file_mode = "append" if index == 0 else "overwrite"
        print(f"File Mode Changed to: {self.file_mode}")
        self.log_bus.log("INFO", f"File mode set to {self.file_mode}")
    
    def browse_file(self):
        """浏览并选择保存文件"""
        filename, _ = QFileDialog.getSaveFileName(
            self, "Where to Save Data File?", self.filename_input.text(), "CSV File (*.csv)"
        )
        if filename:
            if not filename.lower().endswith('.csv'):
                filename += '.csv'
            self.filename_input.setText(filename)
    
    def open_data_file(self):
        """打开数据文件并写入表头"""
        self._data_file_error = None
        # strip() 去除首尾空白, 避免创建文件名带空格的文件
        # (Strip whitespace: avoids filenames with stray spaces)
        self.filename = self.filename_input.text().strip()
        if (not os.path.basename(self.filename).strip() or os.path.isdir(self.filename)
                or os.path.basename(self.filename).lower() == ".csv"):
            self._data_file_error = "Please specify a CSV filename, not a directory."
            return False

        # 确保文件名以.csv结尾
        if not self.filename.lower().endswith('.csv'):
            self.filename += '.csv'
            self.filename_input.setText(self.filename)
        
        try:
            # 检查文件是否存在
            file_exists = os.path.exists(self.filename)
            needs_header = (self.file_mode == "overwrite" or not file_exists
                            or os.path.getsize(self.filename) == 0)
            
            # 如果文件存在且模式为覆盖，提示用户确认
            if file_exists and self.file_mode == "overwrite":
                reply = QMessageBox.question(self, "Confirm Overwrite", 
                                        f"File '{self.filename}' Exists. Are You Sure You Want to Overwrite?",
                                        QMessageBox.Yes | QMessageBox.No)
                if reply == QMessageBox.No:
                    self._set_save_status("Save Status: User Canceled Overwrite Operation", 'orange')
                    return False
            
            # 在追加模式下，先检查文件末尾是否需要换行符
            needs_newline = False
            if file_exists and self.file_mode == "append":
                try:
                    with open(self.filename, 'rb') as f:
                        # 移到文件末尾
                        f.seek(0, 2)
                        file_size = f.tell()
                        if file_size > 0:
                            # 读取最后一个字节
                            f.seek(-1, 2)
                            last_byte = f.read(1)
                            # 检查是否为换行符
                            needs_newline = last_byte != b'\n'
                except Exception as e:
                    print(f"Warning: Cannot check file ending: {e}")
                    needs_newline = True
            
            # 打开文件
            mode = "w" if self.file_mode == "overwrite" else "a"
            self.file_handle = open(self.filename, mode)
            
            # 如果是新文件或覆盖模式，写入表头
            if needs_header:
                # 修改表头以包含双通道数据
                self.file_handle.write("UTC Timestamp, Run Time (Seconds), Channel 1 Current (mA), Channel 2 Current (mA), Channel 1 Integral (mC), Channel 2 Integral (mC)\n")
                timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
                self.file_handle.write(f"# New dual-channel monitoring session started at {timestamp}\n")
            else:
                # 追加模式且文件已存在，确保另起一行并添加分隔注释
                if needs_newline:
                    self.file_handle.write('\n')
                
                # 添加新会话开始的标记
                timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
                self.file_handle.write(f"# New dual-channel monitoring session started at {timestamp}\n")
            
            # Fail startup now if the header/session marker cannot be flushed.
            # 表头/会话标记落盘失败也属于启动失败, 不能先显示运行中。
            self.file_handle.flush()
            self._write_error = None
            self._set_save_status(f"Save Status: Saving to {self.filename} ({'Overwrite' if mode == 'w' else 'Append'})", 'green')
            print(f"Data File Opened: {self.filename} (Mode: {mode})")
            return True
        except Exception as e:
            # Opening may succeed before header writing fails. Always roll back.
            if self.file_handle is not None:
                try:
                    self.file_handle.close()
                except Exception:
                    pass
                self.file_handle = None
            self._data_file_error = str(e)
            self._set_save_status(f"Save Status: File Open Failed - {str(e)}", 'red')
            return False
    
    def close_data_file(self):
        """关闭数据文件"""
        if self.file_handle:
            try:
                self.file_handle.close()
                self._set_save_status(f"Save Status: Saved to {self.filename}", "green")
                print(f"Data File Closed: {self.filename}")
            except Exception as e:
                self._write_error = f"{self.filename}: close failed: {e}"
                self._set_save_status(f"Save Status: File Close Failed - {str(e)}", 'red')
                print(f"Failed to Close Data File: {e}")
                self.log_bus.log("ERROR", f"Data file close failed: {e}")
            finally:
                self.file_handle = None
    
    def write_data_row(self, time_val, runtime, current1, current2, integral1, integral2):
        """写入一行数据到文件"""
        if not self.file_handle:
            return
        
        try:
            # 写入双通道数据
            timestamp = f"{time_val:.6f}".rstrip("0")
            if timestamp.endswith("."):
                timestamp += "0"
            self.file_handle.write(f"{timestamp},{runtime:.4f},{current1:.8e},{current2:.8e},{integral1:.4e},{integral2:.4e}\n")
            self.file_handle.flush()  # 确保数据立即写入
        except Exception as e:
            error = f"{self.filename}: {e}"
            if error != self._write_error:
                self.log_bus.log("ERROR", "Data write failed: " + error)
                print(f"Failed to Write Data: {e}")
            self._write_error = error
            self._set_save_status("Save Status: Data may be incomplete", "red")

    def _set_save_status(self, text, color):
        """Keep data loss visible across DAQ polls, snapshots and shutdown."""
        if self._write_error is not None:
            text = f"Write Failed: data may be incomplete\n{text}\n{self._write_error}"
            color = "red"
        self.save_status_label.set_status(text, color)
    
    def create_snapshot(self):
        """创建当前数据的独立快照副本"""
        if not self.run_stat:
            QMessageBox.critical(self, "Error", "Monitoring Not Running, No Data to Create Snapshot!")
            return
        
        source = self.filename
        handle = self.file_handle
        session_id = self._session_id
        try:
            handle.flush()
            os.fsync(handle.fileno())
            recording = os.fstat(handle.fileno())
            if not recording.st_size:
                raise OSError("Data file is empty")
        except (OSError, ValueError) as e:
            self._write_error = f"{source}: snapshot flush failed: {e}"
            self._set_save_status("Snapshot failed", "red")
            self.log_bus.log("ERROR", self._write_error)
            QMessageBox.critical(self, "Snapshot failed", self._write_error)
            return False

        timestamp = time.strftime("%Y%m%d_%H%M%S")
        base_name, ext = os.path.splitext(source)
        prefix = f"{base_name}_snapshot_{timestamp}"
        temp_path = None
        try:
            run_seconds = time.monotonic() - self.start_monotonic
            hh, remainder = divmod(run_seconds, 3600)
            mm, ss = divmod(remainder, 60)
            int1_str = f"{float(self.column_int1):.4e} mC"
            int2_str = f"{float(self.column_int2):.4e} mC"
            # Open before checking identity. A replaced pathname must never
            # cause the snapshot to copy a different file.
            with open(source, "rb") as src:
                if not os.path.samestat(recording, os.fstat(src.fileno())):
                    raise OSError("The active CSV was moved or replaced")
                with tempfile.NamedTemporaryFile(dir=os.path.dirname(os.path.abspath(source)),
                                                 delete=False) as dest:
                    temp_path = dest.name
                    shutil.copyfileobj(src, dest)
                    if dest.tell() != recording.st_size:
                        raise OSError("CSV size changed during snapshot")
                    metadata = (
                        f"\n# Snapshot Creation Time (Local): {time.strftime('%Y-%m-%d %H:%M:%S %Z', time.localtime())}\n"
                        f"# Snapshot Creation Time (UTC): {time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())}\n"
                        f"# Monitoring Run Time: {int(hh):02d} Hours {int(mm):02d} Minutes {ss:05.2f} Seconds\n"
                        f"# Channel 1 Integral Value: {int1_str}\n"
                        f"# Channel 2 Integral Value: {int2_str}\n"
                        f"# Snapshot Source File: {os.path.basename(source)}\n"
                    )
                    dest.write(metadata.encode("utf-8"))
                    dest.flush()
                    os.fsync(dest.fileno())

            # Publish only a complete snapshot, never overwrite an earlier one.
            counter = 0
            while True:
                suffix = f"_{counter}" if counter else ""
                snapshot_file = f"{prefix}{suffix}{ext}"
                try:
                    if os.name == "nt":
                        os.rename(temp_path, snapshot_file)
                        temp_path = None
                    else:
                        try:
                            os.link(temp_path, snapshot_file)
                        except OSError as e:
                            if e.errno not in (errno.EOPNOTSUPP, errno.EPERM, errno.ENOSYS):
                                raise
                            # FAT and some network shares lack hard links. Reserve
                            # the name exclusively before publishing by rename.
                            with open(snapshot_file, "xb"):
                                pass
                            try:
                                os.replace(temp_path, snapshot_file)
                                temp_path = None
                            except OSError:
                                os.remove(snapshot_file)
                                raise
                    break
                except FileExistsError:
                    counter += 1

            self._set_save_status(f"Snapshot Status: Created {os.path.basename(snapshot_file)}", "blue")
            self.log_bus.log("INFO", f"Snapshot created: {os.path.basename(snapshot_file)}")
            # 显示成功消息
            msg = QMessageBox(self)
            msg.setIcon(QMessageBox.Information)
            msg.setWindowTitle("Snapshot Created Successfully")
            msg.setText(f"Data Snapshot File Created:\n{snapshot_file}")
            msg.setDetailedText(f"File Location: {os.path.abspath(snapshot_file)}\n"
                            f"Snapshot Time: {time.ctime()}\n"
                            f"Channel 1 Integral: {int1_str}\n"
                            f"Channel 2 Integral: {int2_str}")
            msg.setStandardButtons(QMessageBox.Ok)
            msg.exec_()
            
            return True

        except Exception as e:
            error_msg = f"Snapshot Creation Failed: {e}"
            if self._session_id == session_id:
                self._set_save_status(error_msg, "red")
            self.log_bus.log("ERROR", error_msg)
            QMessageBox.critical(self, "Error", error_msg)
            return False
        finally:
            if temp_path is not None:
                try:
                    os.unlink(temp_path)
                except OSError as e:
                    self.log_bus.log("WARNING", f"Cannot clean up temporary snapshot: {e}")

    def extract_number_from_filename(self, filename):
        """提取下划线后的三至五位编号，保留完整路径前缀。"""
        base_name = filename[:-4] if filename.lower().endswith(".csv") else filename
        match = re.search(r"_(\d{3,5})\Z", base_name)
        if match:
            return int(match[1]), base_name[:match.start()]
        return None, base_name

    def generate_next_filename(self, current_filename):
        """普通模式保持编号位数，仅在回绕时跳过已有文件。"""
        number, prefix = self.extract_number_from_filename(current_filename)
        if number is None:
            return current_filename

        digits = current_filename[len(prefix) + 1:].partition(".")[0]
        width = len(digits)
        next_number = (number + 1) % (10 ** width)
        if next_number == 0:
            while next_number < number and os.path.exists(f"{prefix}_{next_number:0{width}d}.csv"):
                next_number += 1
        return f"{prefix}_{next_number:0{width}d}.csv"

    def switch_connection_mode(self, mode):
        """切换连接模式：串口 or 网络"""
        if self.run_stat:
            QMessageBox.warning(self, "Warning", "Cannot switch mode while monitoring is running!")

            # 恢复勾选状态
            if self.connection_mode == "serial":
                self.mode_serial_action.setChecked(True)
            else:
                self.mode_network_action.setChecked(True)
            return

        self.connection_mode = mode
        self._forget_usb_meter()
        self._refresh_usb_option()
        
        if mode == "network":
            self.port1_label.setText("Channel 1 Address (IP:Port):")
            self.port1_input.setToolTip("Format: 192.168.1.253:1030")
            self.port1_input.setText("192.168.1.253:1030") # 默认值示例
            
            self.port2_label.setText("Channel 2 Address (IP:Port):")
            self.port2_input.setToolTip("Format: 192.168.1.253:1031")
            self.port2_input.setText("192.168.1.253:1031")  # 默认值示例
            
            self.test_serial1_button.setText("Test Network 1")
            self.test_serial2_button.setText("Test Network 2")
        else:
            self.port1_label.setText("Channel 1 Serial Port:")
            self.port1_input.setToolTip("Enter Channel 1 Serial Port Device Name")
            # 恢复默认串口名，根据系统判断
            default_port1 = 'COM3' if sys.platform.startswith('win') else '/dev/ttyUSB0'
            self.port1_input.setText(default_port1)

            self.port2_label.setText("Channel 2 Serial Port:")
            self.port2_input.setToolTip("Enter Channel 2 Serial Port Device Name")
            # 恢复默认串口名，根据系统判断
            default_port2 = 'COM4' if sys.platform.startswith('win') else '/dev/ttyUSB1'
            self.port2_input.setText(default_port2) 

            self.test_serial1_button.setText("Test Port 1")
            self.test_serial2_button.setText("Test Port 2")

        print(f"Switched to {mode} mode")
        self.log_bus.log("INFO", f"Connection mode switched to {mode}")

    def _reset_communication(self):
        self.usb_retry_timer.stop()
        # A new linked run must not inherit a tty number now owned by another device.
        if self.active_daq_mode is None:
            self._forget_usb_meter()
        self._usb_retry_since = None
        self._usb_retry_error = None
        self._last_valid = {}
        self._last_response = {}
        self._disconnected_channels = set()
        self._crc_since = {1: None, 2: None}
        self._resync_until = {1: None, 2: None}
        self.recv_warned_1 = self.recv_warned_2 = False
        self.send_err_logged = {1: False, 2: False}
        self.recv_err_logged = {1: False, 2: False}
        self.crc_err_warned = {1: False, 2: False}
        self._update_err_logged = False

    def _configure_timeouts(self):
        interval = self.update_interval / 1000.0
        self._tcp_rx_timeout = max(0.01, min(0.1, interval))
        # 8 request + 9 response bytes, 8N1, plus turnaround and USB latency.
        serial_timeout = max(self._tcp_rx_timeout, 170 / self.baud_rate + 0.01)
        for port in (self.serialport1, self.serialport2):
            port.timeout = serial_timeout
            port.write_timeout = 0.1

    def _usb_node_is_current(self):
        # is_open stays true after unplug, even when the same name has been reused.
        port = self.serialport1
        try:
            return port.is_open and os.path.samefile(port.fileno(), port.port)
        except OSError:
            return False

    def _open_ch1(self, path, meter):
        port = self.serialport1
        if port.is_open:
            port.close()
        port.port = path
        port.open()
        # A tty number may be reused between enumeration and open().
        if meter and (meter.find_port() != path or not self._usb_node_is_current()):
            raise OSError("CH1 USB adapter changed during open")

    def _schedule_usb_retry(self):
        elapsed = time.monotonic() - self._usb_retry_since
        self.usb_retry_timer.start(500 if elapsed < 10 else 2000)

    def _begin_usb_retry(self):
        if self._usb_retry_since is None:
            self._usb_retry_since = time.monotonic()
            self._usb_retry_error = None
            self.log_bus.log("INFO", f"Channel 1: searching for USB meter ({self.serialport1.port})")
        try:
            self.serialport1.close()
        except METER_IO_ERRORS as exc:
            self._report_usb_error(exc)
        self._schedule_usb_retry()

    def _report_usb_error(self, error):
        message = f"Channel 1: cannot reconnect {self.serialport1.port} ({error})"
        if message != self._usb_retry_error:
            self._usb_retry_error = message
            self.log_bus.log("WARNING", message)

    def _retry_usb(self):
        """Probe only the original device, using the normal CH1 validation and CSV path."""
        if not self.run_stat or self._closing or not self._usb_meter or self._usb_retry_since is None:
            return
        self.usb_retry_timer.stop()
        try:
            if not self.serialport1.is_open:
                candidate = self._usb_meter.find_port()
                if not candidate:
                    self._schedule_usb_retry()
                    return
                self._open_ch1(candidate, self._usb_meter)
            elif not self._usb_node_is_current():
                self._begin_usb_retry()
                return
        except METER_IO_ERRORS as exc:
            self._report_usb_error(exc)
            self._begin_usb_retry()
            return

        # Keep a live port open while waiting for the first usable reading.
        self._resync_until[1] = None
        self.update_data()
        if self._usb_retry_since is not None:
            if not self.usb_retry_timer.isActive():
                self._schedule_usb_retry()
        elif self.timer.isActive():
            self.timer.start(self.update_interval)

    def _mark_disconnected(self, channel, reason):
        if channel not in self._disconnected_channels:
            self._disconnected_channels.add(channel)
            self.log_bus.log("WARNING", f"Channel {channel}: meter disconnected ({reason})")

    def _handle_io_error(self, channel, error):
        # A closed socket or unplugged serial port needs no timeout grace period.
        if isinstance(error, METER_IO_ERRORS) and not isinstance(
                error, (socket.timeout, TimeoutError, serial.SerialTimeoutException)):
            self._mark_disconnected(channel, error)
            if channel == 1 and self._usb_meter:
                self._begin_usb_retry()

    def _comm_status(self, channel, responding, valid):
        """A complete over-limit frame proves communication, but is not a usable sample."""
        now = time.monotonic()
        warned = self.recv_warned_1 if channel == 1 else self.recv_warned_2
        if responding:
            self._last_response[channel] = now
        elif now - self._last_response[channel] >= METER_RESPONSE_TIMEOUT:
            self._mark_disconnected(channel, f"no valid response for ~{METER_RESPONSE_TIMEOUT:g}s")
            # A quiet meter or bad CRC alone does not justify switching ports.
            if (channel == 1 and self._usb_meter and self._usb_retry_since is None
                    and not self._usb_node_is_current()):
                self._begin_usb_retry()

        if valid:
            if channel == 1 and self._usb_meter and self.port1_input.text() != self.serialport1.port:
                self.log_bus.log("INFO", f"Channel 1: USB port changed "
                                         f"({self.port1_input.text()} -> {self.serialport1.port})")
                self.port1_input.setText(self.serialport1.port)
            if channel == 1 and self._usb_retry_since is not None:
                elapsed = now - self._usb_retry_since
                self.log_bus.log("INFO", f"Channel 1: data resumed on {self.serialport1.port} after {elapsed:.1f}s")
                self._usb_retry_since = None
            elif warned:
                self.log_bus.log("INFO", f"Channel {channel}: data resumed")
            self._disconnected_channels.discard(channel)
            self._last_valid[channel] = now
            warned = False
        elif channel in self._disconnected_channels:
            warned = True
        elif responding and not warned and now - self._last_valid[channel] >= 5.0:
            self.log_bus.log("WARNING",
                f"Channel {channel}: invalid or over-limit readings for ~5s (check units and limits)")
            warned = True
        if channel == 1:
            self.recv_warned_1 = warned
        else:
            self.recv_warned_2 = warned

    def send_data(self, channel):
        """Do not accept a response unless this channel sent a complete request."""
        try:
            request = build_request(1, 3, 42, 2)
            if self.connection_mode == "serial":
                port = self.serialport1 if channel == 1 else self.serialport2
                port.reset_input_buffer()
                if port.write(request) != len(request):
                    raise IOError("incomplete serial write")
            else:
                sock = self.socket1 if channel == 1 else self.socket2
                self._flush_tcp_rx(sock)
                sock.sendall(request)
            self.send_err_logged[channel] = False
            return True
        except Exception as e:
            self._handle_io_error(channel, e)
            if channel not in self._disconnected_channels and not self.send_err_logged[channel]:
                self.log_bus.log("WARNING", f"Channel {channel} send request failed: {e}")
                self.send_err_logged[channel] = True
            return False

    def _flush_tcp_rx(self, sock):
        """非阻塞排空 TCP 接收缓冲 (用于请求发送前与帧校验失败后的重新同步)
        Drain pending TCP RX bytes non-blocking (before requests / after bad frames)."""
        try:
            sock.settimeout(0)
            # Limit draining even if a misconfigured server streams continuously.
            for _ in range(16):
                if not sock.recv(4096):
                    raise ConnectionError("Connection closed by peer")
            raise TimeoutError("TCP receive buffer did not drain")
        except BlockingIOError:
            pass
        finally:
            try:
                sock.settimeout(self._tcp_rx_timeout)
            except OSError:
                pass

    def recv_data(self, channel):
        """接收并解析指定通道的数据"""
        try:
            response = b''

            if self.connection_mode == "serial":
                # 串口接收
                port = self.serialport1 if channel == 1 else self.serialport2
                response = port.read(9) # 期望读取9个字节
            else:
                # 网络接收
                sock = self.socket1 if channel == 1 else self.socket2
                if sock:
                    # 循环接收直到凑满9字节, 处理TCP分片/半包
                    # (Loop until 9 bytes: handles TCP fragmentation)
                    # 透传的Modbus RTU帧长度固定为9字节
                    # (地址1 + 功能1 + 字节数1 + 数据4 + CRC2 = 9)
                    # 超时随采样间隔动态调整 (timeout scales with the update interval)
                    deadline = time.monotonic() + self._tcp_rx_timeout
                    while len(response) < 9:
                        remaining = deadline - time.monotonic()
                        if remaining <= 0:
                            return None
                        sock.settimeout(remaining)
                        chunk = sock.recv(9 - len(response))
                        if not chunk:
                            # 对端关闭连接 (peer closed the connection)
                            raise ConnectionError("Connection closed by peer")
                        response += chunk 
            
            if len(response) < 9:
                # 可以在这里加个日志，但不抛出异常以免刷屏
                return None
            
            # 帧校验: 从站地址/功能码/字节数/CRC, 防止噪声或错位帧污染数据
            # (Frame validation: address/function/byte-count/CRC guards against
            #  noise and misaligned frames corrupting the readings)
            if not validate_response(response):
                # CRC/格式错误计数: 与超时无数据区分记录, 便于定位波特率/接线问题
                # (Track CRC/format errors separately from timeouts: persistent
                #  frame errors usually indicate baud-rate or wiring issues)
                now = time.monotonic()
                if self._crc_since[channel] is None:
                    self._crc_since[channel] = now
                if now - self._crc_since[channel] >= 5.0 and not self.crc_err_warned[channel]:
                    self.log_bus.log("WARNING",
                        f"Channel {channel}: repeated frame CRC/format errors (check baud rate/wiring)")
                    self.crc_err_warned[channel] = True
                return None

            # 解析响应
            slave_address, function_code, registers = parse_response(response)
            if len(registers) != 2:
                raise ValueError(f"Channel {channel} Incorrect Number of Registers")
            
            # 将两个寄存器组合成32位整数
            register_value = (registers[0] << 16) | registers[1]
            hex_str = format(register_value, '08X')
            # 数据有效, 清除该通道的 recv 错误与 CRC 错误去抖状态
            # (Valid frame: clear the channel's recv/CRC debounce state)
            self.recv_err_logged[channel] = False
            if self.crc_err_warned[channel]:
                self.log_bus.log("INFO", f"Channel {channel}: frame format recovered")
            self._crc_since[channel] = None
            self.crc_err_warned[channel] = False
            return hex2float(hex_str)
        except Exception as e:
            # 去抖: 断线期间每通道只打印一次, 拿到有效帧后自动重置
            # (Debounced: log once per channel until a valid frame arrives)
            self._handle_io_error(channel, e)
            if not self.recv_err_logged[channel]:
                print(f"Channel {channel} Parsing Error: {e}")
                self.recv_err_logged[channel] = True
            return None
    
    def get_time(self):
        """获取当前时间戳"""
        return time.time()
    
    def _report_start_error(self, source, message):
        """Automatic retries use deduplicated logs; only manual starts show dialogs."""
        key = (source, message)
        if source == "manual" or key != self._start_error_key:
            self.log_bus.log("ERROR", f"Start failed ({source}): {message}")
            self._start_error_key = key
        self._set_save_status(f"Start failed: {message}", 'red')
        if source == "manual":
            QMessageBox.critical(self, "Error", message)

    def start_monitoring(self, source="manual"):
        """开始监控
        source: 'manual' / 'daq_master' / 'gddaq' — 标识触发来源, 用于日志"""
        if self.run_stat or self._closing or self._helper_starting:
            return
        session_id = self._session_id
        # 联动模式下手动启动 = 收回所有权: 确认后先退出联动再启动, 取消则无事发生
        # (In link mode a manual start means taking back ownership: confirm,
        #  exit link mode, then start; cancelling is a no-op)
        if source == "manual" and self.active_daq_mode is not None:
            mode_name = "DAQ_Master" if self.active_daq_mode == "daq_master" else "GDDAQ"
            reply = QMessageBox.question(self, "Confirm",
                f"{mode_name} link mode is active.\n"
                "Starting manually will exit link mode. Continue?")
            if reply != QMessageBox.Yes or self.run_stat or self._session_id != session_id:
                self.log_bus.log("INFO", "Manual start cancelled (link mode kept)")
                return
            self._exit_active_daq_link("manual start")
            # 联动已退出, 继续正常手动启动流程
            # (Link mode exited; continue with the normal manual start flow)

        # GDDAQ 模式下启动前再次校验数据目录有效性 (勾选后目录可能被删除/卸载)
        # Re-validate GDDAQ data directory before starting (it may have become invalid)
        if source == "gddaq":
            raw_dir = self._gddaq_start_dir or self.gddaq_search_dir
            if not raw_dir or not os.path.isdir(raw_dir):
                self._report_start_error(source, "GDDAQ data directory invalid")
                return

        # 获取串口名/网络地址
        addr1 = self.port1_input.text().strip()
        addr2 = self.port2_input.text().strip()
        
        if not addr1:
            self._report_start_error(source, "Please Enter Channel 1 Configuration!")
            return
        if not self.single_channel_mode and not addr2:
            self._report_start_error(source, "Please Enter Channel 2 Configuration!")
            return

        # 防护: 双通道误配同一端口/地址会导致请求交错、数据错乱且极难排查
        # (Guard: both channels on the same port/address interleaves requests
        #  on one bus and corrupts data in ways that are hard to diagnose)
        if (not self.single_channel_mode and
                (addr1 == addr2 or (self.connection_mode == "serial" and
                 os.path.normcase(os.path.realpath(addr1)) == os.path.normcase(os.path.realpath(addr2))))):
            self._report_start_error(source,
                "Channel 1 and Channel 2 are configured with the same port/address!\n"
                "Please use different ports, or enable Single Channel Mode.")
            return

        auto_usb = self.usb_reconnect_action.isEnabled() and self.usb_reconnect_action.isChecked()
        meter = self._usb_meter if auto_usb and source != "manual" else None
        if meter:
            addr1 = meter.find_port()
            if not addr1:
                self._report_start_error(source, "Waiting for the original CH1 USB adapter")
                return

        try:
            if self.connection_mode == "serial":
                # 串口模式
                self._configure_timeouts()
                self._open_ch1(addr1, meter)
                if auto_usb and not meter:
                    meter = UsbMeter.capture(addr1)
                    if meter and not self._usb_node_is_current():
                        raise OSError("CH1 USB adapter changed during startup")
                self.serialport1.reset_input_buffer()
                
                if not self.single_channel_mode:
                    self.serialport2.port = addr2
                    if self.serialport2.is_open: self.serialport2.close()
                    self.serialport2.open()
                    self.serialport2.reset_input_buffer()
            else:
                # 网络模式
                # 解析地址1
                ip1, p1 = addr1.split(':')
                self.socket1 = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                self.socket1.settimeout(1.0) # 设置超时
                self.socket1.connect((ip1, int(p1)))
                
                if not self.single_channel_mode:
                    # 解析地址2
                    ip2, p2 = addr2.split(':')
                    self.socket2 = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                    self.socket2.settimeout(1.0)
                    self.socket2.connect((ip2, int(p2)))
                    if self.socket1.getpeername() == self.socket2.getpeername():
                        raise ValueError("Both channels use the same TCP endpoint")

        except Exception as e:
            # 回滚已建立的连接 (例如 socket1 已连上而 socket2 失败)
            # (Roll back partially-opened connections, e.g. socket1 OK but socket2 failed)
            self._close_connections()
            self._report_start_error(source, f"Connection Failed: {e}")
            return

        # 打开数据文件
        if not self.open_data_file():
            # 回滚已建立的串口/网络连接, 避免资源占用
            # (Roll back the connections opened above to avoid leaking them)
            self._close_connections()
            self._report_start_error(source, "Cannot Open Data File: " +
                                     (self._data_file_error or "open cancelled"))
            return
        
        self._usb_meter = meter
        self.run_stat = True
        self._session_id += 1
        self._start_error_key = None
        self.run_source = source  # 记录触发来源: DAQ 联动只自动停止自己启动的运行
        # 更新菜单状态
        self.start_action.setEnabled(False)
        self.stop_action.setEnabled(True)
        
        # 运行时禁止切换模式
        self.single_mode_action.setEnabled(False)
        self._refresh_usb_option()
        # 运行时禁止调整更新间隔
        self.update_interval_action.setEnabled(False)
        # 运行时禁止设置单位和阈值
        self.set_units_action.setEnabled(False)
        self.set_limit_action.setEnabled(False)
        # 禁用模式切换
        self.mode_serial_action.setEnabled(False)
        self.mode_network_action.setEnabled(False)
        # 运行时禁止修改波特率
        self.set_baudrate_action.setEnabled(False) 
        # 运行时禁止切换 DAQ 联动模式 (停止后由 stop_monitoring 恢复;
        # 避免误取消勾选触发联动停止逻辑)
        # (Lock DAQ link mode switches during a run; restored by
        #  stop_monitoring. Prevents accidental unchecking mid-run)
        self.daq_connect_action.setEnabled(False)
        self.gddaq_connect_action.setEnabled(False)
        self.gddaq_settings_action.setEnabled(False)

        # 运行时禁用端口输入框和测试按钮, 防止测试操作破坏活动连接
        # (Disable port inputs & test buttons while monitoring runs)
        self.port1_input.setEnabled(False)
        self.port2_input.setEnabled(False)
        self.test_serial1_button.setEnabled(False)
        self.test_serial2_button.setEnabled(False)
        # 运行时禁用文件名相关控件: 当前文件名在打开时已固定, 运行中修改
        # 不会生效, 禁用可避免误导 (Filename/mode edits don't apply mid-run;
        # disable to avoid confusion)
        self.filename_input.setEnabled(False)
        self.browse_button.setEnabled(False)
        self.file_mode_combo.setEnabled(False)

        # 初始化计时和数据
        self.start_time = self.get_time()
        self.start_monotonic = time.monotonic()
        self.last_sample_monotonic = self.start_monotonic
        self._last_valid = {1: self.start_monotonic, 2: self.start_monotonic}
        self._last_response = self._last_valid.copy()
        self.column_int1 = Decimal('0.0')  # 重置通道1电荷量
        self.column_int2 = Decimal('0.0')  # 重置通道2电荷量
        self.last_current1 = None  # 重置通道1上次电流值
        self.last_current2 = None  # 重置通道2上次电流值
        self._clear_measurement_display()
        self.status_label1.set_status("INIT" if self.monitor1.enabled else "OFF")
        self.status_label2.set_status("INIT" if self.monitor2.enabled and not self.single_channel_mode else "OFF")

        self.start_button.setEnabled(False)
        self.stop_button.setEnabled(True)

        # 重置提醒抑制状态
        self.reminder_suppressed = False

        # 如果脉冲提醒功能开启，启动10秒后的提醒定时器
        if self.pulse_reminder_enabled:
            self.pulse_reminder_timer.start(10 * 1000)  # 10秒后提醒
        
        # 启动监控逻辑
        self.monitor1.start()
        self.monitor2.start()
        # 更新参数以确保队列长度正确
        self.monitor1.update_params(self.update_interval)
        self.monitor2.update_params(self.update_interval)

        # 重新启动数据更新定时器
        self.timer.start(self.update_interval)                        
        print("Monitoring Started")
        self.log_bus.log("INFO", f"Monitoring started ({source})")
        if auto_usb and not meter and os.path.basename(os.path.realpath(addr1)).startswith("ttyUSB"):
            self.log_bus.log("WARNING", f"Channel 1: no unique USB identity for {addr1}, auto reconnect unavailable")
    
    def _close_connections(self):
        """Close serial ports and sockets on normal stop or startup rollback."""
        # 关闭串口
        if self.serialport1.is_open:
            try:
                self.serialport1.close()
                print("Serial Port 1 Closed")
            except Exception as e:
                print(f"Failed to Close Serial Port 1: {e}")

        if self.serialport2.is_open:
            try:
                self.serialport2.close()
                print("Serial Port 2 Closed")
            except Exception as e:
                print(f"Failed to Close Serial Port 2: {e}")

        # 关闭网络连接
        if self.socket1:
            try:
                self.socket1.close()
                print("Socket 1 Closed")
            except Exception:
                pass
            self.socket1 = None

        if self.socket2:
            try:
                self.socket2.close()
                print("Socket 2 Closed")
            except Exception:
                pass
            self.socket2 = None

    def stop_monitoring(self, source="manual"):
        """停止监控
        source: 'manual' / 'daq_master' / 'gddaq' / 'daq_disabled' / 'shutdown' — 标识触发来源"""
        # 未运行时直接返回: 避免误触发文件名自增等清理逻辑
        # (No-op when not running: prevents unwanted filename auto-increment
        #  when e.g. closing the app without ever starting a run)
        if not self.run_stat:
            return

        # 联动运行中手动停止 = 收回所有权: 外部仍在取数时弹确认框, 取消则运行继续
        # (Manual stop during a linked run takes back ownership: confirm when
        #  the external DAQ is still acquiring; cancelling keeps the run)
        if source == "manual" and self.active_daq_mode is not None:
            session_id = self._session_id
            confirmed = self._confirm_manual_override_stop()
            if not self.run_stat or self._session_id != session_id:
                self.log_bus.log("INFO", "Recording changed during confirmation, ignoring manual stop")
                return
            if not confirmed:
                self.log_bus.log("INFO", "Manual stop cancelled (run continues)")
                return

        self.monitor1.stop()
        self.monitor2.stop()
        self.status_label1.set_status("STOP")
        self.status_label2.set_status("STOP")

        # 断连时保留当前编号，便于恢复后追加。联动采集仍由 DAQ 决定轮号。
        advance_filename = self.run_source == "manual" and not self._disconnected_channels
        self._set_alarm(None)
        self.run_stat = False
        self.run_source = None  # 运行结束, 清除触发来源
        self.gddaq_recording_run = None
        self.timer.stop()  # 先停定时器，防止继续调用 send/recv
        self._peak_stopped_at = time.monotonic()
        self._refresh_peaks()

        self._reset_communication()

        self._close_connections()

        # 关闭数据文件
        self.close_data_file()

        # 更新菜单状态
        self.start_action.setEnabled(True)
        self.stop_action.setEnabled(False)   

        # 停止后允许切换模式
        self.single_mode_action.setEnabled(True)
        self._refresh_usb_option()
        # 停止后允许调整更新间隔
        self.update_interval_action.setEnabled(True)
        # 停止后允许设置单位和阈值
        self.set_units_action.setEnabled(True)
        self.set_limit_action.setEnabled(True)
        # 
        self.start_button.setEnabled(True)
        self.stop_button.setEnabled(False)
        # 启用模式切换
        self.mode_serial_action.setEnabled(True)
        self.mode_network_action.setEnabled(True)
        # 停止后允许修改波特率
        self.set_baudrate_action.setEnabled(True)
        # 恢复 DAQ 联动菜单 (激活的联动模式保持勾选, 仅恢复可点击)
        # (Re-enable DAQ link menu entries; an active link stays checked,
        #  only clickability is restored)
        self.daq_connect_action.setEnabled(self.active_daq_mode != "gddaq")
        self.gddaq_connect_action.setEnabled(self.active_daq_mode != "daq_master")
        self.gddaq_settings_action.setEnabled(True)

        # 恢复端口输入框和测试按钮 (单通道模式下通道2保持禁用)
        # (Re-enable port inputs & test buttons; CH2 stays disabled in single mode)
        is_dual = not self.single_channel_mode
        self.port1_input.setEnabled(True)
        self.test_serial1_button.setEnabled(True)
        self.port2_input.setEnabled(is_dual)
        self.test_serial2_button.setEnabled(is_dual)
        # 恢复文件名相关控件 (DAQ联动模式下保持禁用, 由 toggle_*_connection 管理)
        # (Re-enable filename controls unless a DAQ link mode keeps them disabled)
        daq_linked = self.active_daq_mode is not None
        self.filename_input.setEnabled(not daq_linked)
        self.browse_button.setEnabled(not daq_linked)
        self.file_mode_combo.setEnabled(not daq_linked)

        self._dismiss_pulse_reminder()

        if advance_filename:
            self.filename = self.generate_next_filename(self.filename)
            self.filename_input.setText(self.filename)

        print("Monitoring Stopped")
        self.log_bus.log("INFO", f"Monitoring stopped ({source})")

        # Manual stop exits link mode so the next poll cannot restart the same run.
        if source == "manual" and self.active_daq_mode is not None:
            self._exit_active_daq_link("manual stop")

    def open_data_folder(self):
        """打开数据文件所在的文件夹"""
        # 获取当前设置的文件路径
        filepath = self.filename_input.text().strip()
        
        # 如果文件路径为空，使用默认文件名
        if not filepath:
            filepath = self.filename
        
        # 获取文件所在的目录
        dir_path = os.path.dirname(os.path.abspath(filepath)) if filepath else os.getcwd()
        
        # 检查目录是否存在
        if not dir_path or not os.path.exists(dir_path):
            QMessageBox.warning(self, "Warning", "Directory Does Not Exist, Please Select a Valid Save Location First")
            self.log_bus.log("WARNING", "Cannot open folder: directory does not exist")
            return
        
        try:
            # 使用系统默认方式打开文件夹
            # 注: 一律通过 subprocess 列表参数调用, 不经 shell —— dir_path 可能
            # 来自 DAQ 状态文件等外部输入, 拼进 shell 命令存在注入风险
            # (Open the folder via subprocess argv, never a shell: dir_path may
            #  derive from external input; shell interpolation allows injection)
            if sys.platform == 'win32':
                os.startfile(dir_path)
            elif sys.platform == 'darwin':  # macOS
                subprocess.run(['open', dir_path], check=False)
            else:  # Linux
                subprocess.run(['xdg-open', dir_path], check=False)
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Cannot Open Folder: {str(e)}")
            self.log_bus.log("WARNING", f"Cannot open folder: {e}")

    def _custom_peak_window(self):
        seconds, ok = QInputDialog.getDouble(
            self, "Pulse Peak Window",
            f"Update interval: {self.update_interval} ms. Shorter pulses may be missed.\n"
            f"Show peak over the last 0.1–{PeakHistory.MAX_SECONDS} seconds:",
            self.peak_window_seconds, 0.1, PeakHistory.MAX_SECONDS, 2, QtCore.Qt.WindowFlags(), 0.1)
        if ok:
            self._set_peak_window(seconds)

    def _set_peak_window(self, seconds):
        self.peak_window_seconds = seconds
        for preset in self.peak_windows.actions():
            preset.setChecked(preset.data() == seconds)
        custom = self.peak_windows.checkedAction() is None
        self.custom_peak_action.setText(f"Custom Window ({seconds:g} s)..." if custom else "Custom Window...")
        # Selecting a duration also enables the readout in one step.
        if self.peak_action.isChecked():
            self._refresh_peaks()
        else:
            self.peak_action.setChecked(True)

    def _reset_peaks(self):
        self._peak_histories = (PeakHistory(), PeakHistory())
        self._peak_stopped_at = None
        self._refresh_peaks()

    def _refresh_peaks(self):
        """Expire peaks even if samples are missing or the next read is far away."""
        self._peak_timer.stop()
        enabled = self.peak_action.isChecked()
        self.peak1_label.setVisible(enabled)
        self.peak2_label.setVisible(enabled and not self.single_channel_mode)
        if not enabled:
            return

        now = self._peak_stopped_at if self._peak_stopped_at is not None else time.monotonic()
        window = self.peak_window_seconds
        deadline = math.inf
        for history, label, unit in zip(self._peak_histories,
                                        (self.peak1_label, self.peak2_label),
                                        (self.unit_ch1, self.unit_ch2)):
            if label.isHidden():
                continue
            peak = history.peak(now, window)
            if peak is None:
                value = "---"
                label.setToolTip("No valid samples in this window.")
            else:
                timestamp, current = peak
                value = f"{current:.4f}"
                deadline = min(deadline, timestamp + window)
                label.setToolTip(f"Peak sampled at {timestamp - self.start_monotonic:.3f} s of this run.")
            label.setText(f"Peak (last {window:g} s): {value} {unit}")

        if self.run_stat and deadline < math.inf:
            self._peak_timer.start(max(1, math.ceil((deadline - now) * 1000)))

    def _clear_measurement_display(self):
        self._reset_peaks()
        self.current1_label.setText(f"Channel 1 Current: --- {self.unit_ch1}")
        unit2 = "(Disabled)" if self.single_channel_mode else self.unit_ch2
        self.current2_label.setText(f"Channel 2 Current: --- {unit2}")
        self.integral1_label.setText("Channel 1 Integral: --- mC")
        self.integral2_label.setText("Channel 2 Integral: --- mC")
        self.runtime_label.setText("Run Time: ---")
        self.timestamp_label.setText("Last Update Time (Local): ---")
        self.utc_timestamp_label.setText("UTC Timestamp: ---")
        self.y_data1.fill(0)
        self.y_data2.fill(0)
        self.time_data.fill(0)
        self.line1.set_ydata(self.y_data1)
        self.line2.set_ydata(self.y_data2)
        self.line2.set_visible(not self.single_channel_mode)
        self.ax2.set_visible(not self.single_channel_mode)
        self.hover_annotation1.set_visible(False)
        self.hover_annotation2.set_visible(False)
        self.ax.set_xticks([])
        self.canvas.draw_idle()

    def set_channel_units(self):
        """设置两个通道的单位"""
        if self.run_stat:
            QMessageBox.warning(self, "Warning", "Cannot change units while monitoring is running!")
            return

        dialog = QDialog(self)
        dialog.setWindowTitle("Set Channel Units")
        dialog.setFixedSize(300, 150)
        
        layout = QGridLayout()
        
        # 通道 1 设置
        layout.addWidget(QLabel("Channel 1 Unit:"), 0, 0)
        combo1 = QComboBox()
        combo1.addItems(["mA", "μA", "nA"])
        combo1.setCurrentText(self.unit_ch1)
        layout.addWidget(combo1, 0, 1)
        
        # 通道 2 设置
        layout.addWidget(QLabel("Channel 2 Unit:"), 1, 0)
        combo2 = QComboBox()
        combo2.addItems(["mA", "μA", "nA"])
        combo2.setCurrentText(self.unit_ch2)
        layout.addWidget(combo2, 1, 1)
        
        # 按钮
        btn_box = QHBoxLayout()
        ok_btn = QPushButton("OK")
        ok_btn.clicked.connect(dialog.accept)
        cancel_btn = QPushButton("Cancel")
        cancel_btn.clicked.connect(dialog.reject)
        btn_box.addWidget(ok_btn)
        btn_box.addWidget(cancel_btn)
        layout.addLayout(btn_box, 2, 0, 1, 2)
        
        dialog.setLayout(layout)
        
        if dialog.exec_() == QDialog.Accepted and not self.run_stat:
            self.unit_ch1 = combo1.currentText()
            self.unit_ch2 = combo2.currentText()
            
            self._clear_measurement_display()

            # 更新绘图轴标签
            self.ax.set_ylabel(f'Channel 1 Current ({self.unit_ch1})', color='#1f77b4', fontweight='bold')
            self.ax2.set_ylabel(f'Channel 2 Current ({self.unit_ch2})', color='#ff7f0e', fontweight='bold')
            self.canvas.draw()
            
            print(f"Units set to: Ch1={self.unit_ch1}, Ch2={self.unit_ch2}")
            self.log_bus.log("INFO", f"Channel units set: Ch1={self.unit_ch1}, Ch2={self.unit_ch2}")

    def set_update_interval(self):
        """设置更新间隔对话框"""
        # 获取当前更新间隔
        current_interval = self.update_interval
        
        # 显示输入对话框
        interval, ok = QInputDialog.getInt(
            self, 
            'Set Update Interval', 
            'Update Interval (milliseconds):\n\nAvailable range: 1-5000ms\nCurrent value: {}ms'.format(current_interval),
            current_interval,  # 默认值
            1,               # 最小值
            5000,             # 最大值
            1                # 步长
        )
        
        if ok and not self.run_stat and interval != current_interval:
            # 更新间隔值
            self.update_interval = interval
            self.monitor1.update_params(self.update_interval)
            self.monitor2.update_params(self.update_interval)
            self._configure_timeouts()

            # 重启数据定时器使新间隔生效 (timer 自 __init__ 起始终活跃, 无论是否在监控)
            # (Restart the always-active data timer with the new interval)
            if self.timer.isActive():
                self.timer.stop()
                self.timer.start(self.update_interval)

            # 显示确认消息 (Show confirmation)
            QMessageBox.information(
                self, 
                'Update Interval Set', 
                f'Update interval has been set to {interval}ms.\n\n'
                f'This will take effect when monitoring starts.'
            )
            
            print(f"Update interval changed to: {interval}ms")
            self.log_bus.log("INFO", f"Update interval set to {interval}ms")

    # 设置波特率的逻辑函数
    def set_baud_rate(self):
        """设置波特率对话框"""
        # 常用波特率列表
        rates = ["4800", "9600", "19200", "38400", "57600", "115200"]
        
        # 获取当前索引
        current_str = str(self.baud_rate)
        try:
            index = rates.index(current_str)
        except ValueError:
            index = 1 # 默认 9600
            
        # 弹出选择框
        item, ok = QInputDialog.getItem(
            self, 
            "Set Baud Rate", 
            "Select Baud Rate:", 
            rates, 
            index, 
            False # False 表示不可编辑，只能从列表中选
        )
        
        if ok and item and not self.run_stat:
            self.baud_rate = int(item)
            # 更新串口对象的配置
            self.serialport1.baudrate = self.baud_rate
            self.serialport2.baudrate = self.baud_rate
            self._configure_timeouts()
            
            QMessageBox.information(
                self, 
                "Baud Rate Set", 
                f"Baud Rate has been set to {self.baud_rate}.\n"
                f"This will take effect when monitoring starts."
            )
            print(f"Baud Rate changed to: {self.baud_rate}")
            self.log_bus.log("INFO", f"Baud rate set to {self.baud_rate}")

    def open_monitor_settings(self):
        """打开状态监控设置对话框"""
        dialog = MonitorSettingsDialog(
            self.monitor1, self.monitor2, 
            self.unit_ch1, self.unit_ch2, 
            self.alarm_enabled,
            self
        )
        if dialog.exec_():
            # 读取报警音开关
            self.alarm_enabled = dialog.alarm_cb.isChecked()
            # 设置应用后，立即更新 Monitor 的采样率参数 (以防窗口时间改变)
            self.monitor1.update_params(self.update_interval)
            self.monitor2.update_params(self.update_interval)
            if self.run_stat:
                self._refresh_indicators()
            print(f"Monitor settings updated. Alarm sound: {'on' if self.alarm_enabled else 'off'}.")
            self.log_bus.log("INFO", "Status monitor settings applied")

    def set_current_threshold(self):
        """设置电流过滤阈值对话框"""
        dialog = QDialog(self)
        dialog.setWindowTitle("Set Current Threshold (Filter)")
        dialog.setFixedSize(350, 180)
        
        layout = QGridLayout()
        
        # 通道 1 设置
        layout.addWidget(QLabel("Channel 1 Max Limit:"), 0, 0)
        
        # 数值输入框
        spin1 = CurrentSpinBox(self.limit_ch1_ma, maximum_ma=999999.0)
        layout.addWidget(spin1, 0, 1)
        
        # 单位选择框
        combo1 = QComboBox()
        combo1.addItems(["mA", "μA", "nA"])
        combo1.setCurrentText("mA") # 默认显示单位为mA，因为spinbox里填的是mA值
        combo1.currentTextChanged.connect(spin1.set_unit)
        layout.addWidget(combo1, 0, 2)
        
        # 通道 2 设置
        layout.addWidget(QLabel("Channel 2 Max Limit:"), 1, 0)
        
        # 数值输入框
        spin2 = CurrentSpinBox(self.limit_ch2_ma, maximum_ma=999999.0)
        layout.addWidget(spin2, 1, 1)
        
        # 单位选择框
        combo2 = QComboBox()
        combo2.addItems(["mA", "μA", "nA"])
        combo2.setCurrentText("mA")
        combo2.currentTextChanged.connect(spin2.set_unit)
        layout.addWidget(combo2, 1, 2)
        
        # 说明标签
        note_label = QLabel("Note: Signals exceeding this value will be ignored.")
        note_label.setStyleSheet("color: gray; font-size: 10px;")
        layout.addWidget(note_label, 2, 0, 1, 3)

        # 按钮区域
        btn_box = QHBoxLayout()
        ok_btn = QPushButton("OK")
        ok_btn.clicked.connect(dialog.accept)
        cancel_btn = QPushButton("Cancel")
        cancel_btn.clicked.connect(dialog.reject)
        btn_box.addWidget(ok_btn)
        btn_box.addWidget(cancel_btn)
        layout.addLayout(btn_box, 3, 0, 1, 3)
        
        dialog.setLayout(layout)
        
        # 如果用户点击了OK
        if dialog.exec_() == QDialog.Accepted and not self.run_stat:
            # 计算并保存通道1阈值 (转换为 mA)
            val1 = spin1.value()
            unit1 = combo1.currentText()
            self.limit_ch1_ma = val1 * self.unit_factors[unit1]
            
            # 计算并保存通道2阈值 (转换为 mA)
            val2 = spin2.value()
            unit2 = combo2.currentText()
            self.limit_ch2_ma = val2 * self.unit_factors[unit2]
            
            print(f"Thresholds Updated: Ch1={self.limit_ch1_ma} mA, Ch2={self.limit_ch2_ma} mA")
            self.log_bus.log("INFO", f"Current filter thresholds set: Ch1={self.limit_ch1_ma} mA, Ch2={self.limit_ch2_ma} mA")

            # 状态栏反馈
            QMessageBox.information(self, "Updated",
                                  f"Filter Thresholds Set:\n"
                                  f"Ch1: {self.limit_ch1_ma} mA\n"
                                  f"Ch2: {self.limit_ch2_ma} mA")

    def _clear_channel_warning(self, monitor):
        if self.run_stat:
            monitor.clear_warning()
            self._refresh_indicators()

    def _refresh_indicators(self, state1=None, state2=None):
        # Settings changes and indicator clicks must not override a missing pair.
        def status(channel, monitor, state):
            if channel in self._disconnected_channels:
                return "LOST"
            if not monitor.enabled or (channel == 2 and self.single_channel_mode):
                return "OFF"
            if self.last_sample_monotonic is None:
                return "WAIT"
            return state or monitor.warning_state

        state1 = status(1, self.monitor1, state1)
        state2 = status(2, self.monitor2, state2)
        self.status_label1.set_status(state1)
        self.status_label2.set_status(state2)
        if not self.alarm_enabled:
            self._set_alarm(None)
        elif "LOST" in (state1, state2):
            self._set_alarm("LOST")
        elif "ZERO" in (state1, state2):
            self._set_alarm("ZERO")
        else:
            self._set_alarm(None)

    @property
    def alarm_active(self):
        return self._alarm_kind is not None

    def _set_alarm(self, kind):
        if kind == self._alarm_kind:
            return
        self.alarm_timer.stop()
        self._alarm_kind = kind
        self._alarm_step = 0
        if kind is not None:
            self.on_alarm_tick()

    def on_alarm_tick(self):
        if self._alarm_kind is None:
            return
        QApplication.beep()
        # Timer intervals follow each beep. Changing alarms cancels the old rhythm.
        intervals = (300, 300, 1000) if self._alarm_kind == "LOST" else (3000,)
        self.alarm_timer.start(intervals[self._alarm_step])
        self._alarm_step = (self._alarm_step + 1) % len(intervals)

    def toggle_pulse_reminder(self):
        """切换脉冲提醒开关"""
        self.pulse_reminder_enabled = self.pulse_reminder_action.isChecked()
        status = "enabled" if self.pulse_reminder_enabled else "disabled"
        print(f"Pulse reminder {status}")
        
        # 如果关闭提醒且定时器正在运行，停止定时器
        if not self.pulse_reminder_enabled:
            self._dismiss_pulse_reminder()

    def _dismiss_pulse_reminder(self):
        self.pulse_reminder_timer.stop()
        dialog = self._reminder_dialog
        self._reminder_dialog = None
        if dialog is not None:
            try:
                dialog.accept()
            except RuntimeError:
                pass  # WA_DeleteOnClose may already have destroyed it.

    def show_pulse_reminder(self):
        """显示脉冲提醒对话框 (非模态, 不阻塞数据采集)
        Show the pulse reminder (modeless so data acquisition keeps running)."""
        if not self.run_stat or not self.pulse_reminder_enabled or self.reminder_suppressed:
            return
        # 已有提醒窗口未关闭时不重复弹出; WA_DeleteOnClose 销毁后访问会抛
        # RuntimeError, 捕获后清空引用 (Don't stack reminders; a destroyed
        # dialog raises RuntimeError on access — clear the stale ref)
        if self._reminder_dialog is not None:
            try:
                if self._reminder_dialog.isVisible():
                    return
            except RuntimeError:
                self._reminder_dialog = None

        # 创建自定义对话框
        dialog = QDialog(self)
        dialog.setWindowTitle("Pulse Reminder")
        dialog.setFixedSize(300, 150)
        # 非模态: 模态对话框会阻塞事件循环, 导致 QTimer 停摆、采集暂停
        # (Modeless: a modal dialog blocks the event loop and halts acquisition)
        dialog.setModal(False)
        # 关闭即销毁: accept() 默认只隐藏对话框, 长期运行会累积隐藏窗口
        # (Delete on close: accept() only hides by default, and hidden dialogs
        #  would accumulate over long runs)
        dialog.setAttribute(QtCore.Qt.WA_DeleteOnClose)
        
        # 设置对话框图标 (统一走 resource_path, 兼容开发与打包环境)
        # (Dialog icon via resource_path: works both in dev and PyInstaller)
        icon_path = resource_path("logo.png")
        if os.path.exists(icon_path):
            dialog.setWindowIcon(QtGui.QIcon(icon_path))
        
        layout = QVBoxLayout()
        
        # 提醒文本
        message_label = QLabel("Reminder: Please apply pulse")
        message_label.setAlignment(QtCore.Qt.AlignCenter)
        message_label.setStyleSheet("font-size: 14px; font-weight: bold; margin: 10px;")
        layout.addWidget(message_label)
        
        # 按钮布局
        button_layout = QHBoxLayout()
        
        # "本轮内不再提醒"按钮
        no_more_button = QPushButton("No More in This Run")
        no_more_button.clicked.connect(lambda: self.handle_reminder_choice(dialog, "no_more"))
        no_more_button.setStyleSheet("background-color: #f44336; color: white; font-weight: bold; padding: 8px;")
        
        # "5分钟后再次提醒"按钮
        remind_later_button = QPushButton("Remind in 5 Minutes")
        remind_later_button.clicked.connect(lambda: self.handle_reminder_choice(dialog, "remind_later"))
        remind_later_button.setStyleSheet("background-color: #2196F3; color: white; font-weight: bold; padding: 8px;")
        
        button_layout.addWidget(no_more_button)
        button_layout.addWidget(remind_later_button)
        
        layout.addLayout(button_layout)
        dialog.setLayout(layout)
        
        # 保存引用防止被GC回收, 非模态显示不阻塞采集
        # (Keep a ref to avoid GC; modeless show keeps acquisition running)
        self._reminder_dialog = dialog
        dialog.show()

    def handle_reminder_choice(self, dialog, choice):
        """处理用户的提醒选择"""
        if dialog is not self._reminder_dialog:
            return  # Ignore callbacks belonging to an earlier run/dialog.
        self._reminder_dialog = None
        dialog.accept()  # 关闭对话框
        if not self.run_stat or not self.pulse_reminder_enabled:
            return
        
        if choice == "no_more":
            # 本轮内不再提醒
            self.reminder_suppressed = True
            print("Pulse reminder suppressed for this monitoring session")
        elif choice == "remind_later":
            # 5分钟后再次提醒
            self.pulse_reminder_timer.start(5 * 60 * 1000)  # 5分钟 = 300000毫秒
            print("Pulse reminder will show again in 5 minutes")

    def setup_mouse_hover(self):
        """设置鼠标悬停功能"""
        # 为通道 1 创建注释 (绑定到 ax，蓝色背景)
        self.hover_annotation1 = self.ax.annotate(
            '', 
            xy=(0, 0), 
            xytext=(20, 20), 
            textcoords="offset points",
            bbox=dict(boxstyle="round,pad=0.5", fc="lightblue", alpha=0.8),
            arrowprops=dict(arrowstyle="->", connectionstyle="arc3,rad=0"),
            fontsize=10,
            visible=False
        )
        
        # 为通道 2 创建注释 (绑定到 ax2，橙色背景)
        self.hover_annotation2 = self.ax2.annotate(
            '', 
            xy=(0, 0), 
            xytext=(20, 20), 
            textcoords="offset points",
            bbox=dict(boxstyle="round,pad=0.5", fc="#ffcc99", alpha=0.8),
            arrowprops=dict(arrowstyle="->", connectionstyle="arc3,rad=0"),
            fontsize=10,
            visible=False
        )
        
        # 连接鼠标移动事件
        self.canvas.mpl_connect('motion_notify_event', self.on_hover)

    def on_hover(self, event):
        """鼠标悬停事件处理"""
        # 检查鼠标是否在任意一个轴内 (ax 或 ax2)
        if event.inaxes not in [self.ax, self.ax2]:
            # 注释本就隐藏时无需重复隐藏与重绘 (skip when already hidden)
            if self.hover_annotation1.get_visible() or self.hover_annotation2.get_visible():
                self.hover_annotation1.set_visible(False)
                self.hover_annotation2.set_visible(False)
                self.canvas.draw_idle()
            return

        # 检查是否有有效数据
        if not hasattr(self, 'time_data') or len(self.time_data) == 0:
            if self.hover_annotation1.get_visible() or self.hover_annotation2.get_visible():
                self.hover_annotation1.set_visible(False)
                self.hover_annotation2.set_visible(False)
                self.canvas.draw_idle()
            return
        
        # 找到最接近的数据点 (传入 event 对象以处理坐标转换)
        closest_point = self.find_closest_point(event)
        
        if closest_point:
            channel, index, x_val, y_val, time_val = closest_point
            
            # 计算运行时间
            if self.start_time and time_val > 0:
                runtime = time_val
                time_str = f"{runtime:.2f}s"
            else:
                time_str = "N/A"
            
            # 获取当前通道的单位
            unit = self.unit_ch1 if channel == 1 else self.unit_ch2
            
            # 创建显示文本
            hover_text = f"Channel {channel}\nTime: {time_str}\nCurrent: {y_val:.4f} {unit}"
            
            # 根据通道显示对应的注释框，并隐藏另一个
            if channel == 1:
                self.hover_annotation1.xy = (x_val, y_val)
                self.hover_annotation1.set_text(hover_text)
                self.hover_annotation1.set_visible(True)
                self.hover_annotation2.set_visible(False)
            else:
                self.hover_annotation2.xy = (x_val, y_val)
                self.hover_annotation2.set_text(hover_text)
                self.hover_annotation2.set_visible(True)
                self.hover_annotation1.set_visible(False)
        else:
            self.hover_annotation1.set_visible(False)
            self.hover_annotation2.set_visible(False)
        
        self.canvas.draw_idle()

    def find_closest_point(self, event):
        """找到最接近鼠标位置的数据点 (向量化计算, 避免逐点Python循环)
        Find the closest data point (vectorized; no per-point Python loop)."""
        # 归一化距离阈值 (normalized distance threshold)
        THRESHOLD = 0.05
        best = None  # (distance, channel, index)

        # 获取鼠标在两个轴坐标系下的数据坐标
        # 注意：event.x 和 event.y 是屏幕像素坐标，我们需要将其分别转换回两个轴的数据坐标
        try:
            x1, y1 = self.ax.transData.inverted().transform((event.x, event.y))
            x2, y2 = self.ax2.transData.inverted().transform((event.x, event.y))
        except Exception:
            return None

        def scan(y_data, x_mouse, y_mouse, ax):
            # 单通道最近点: 归一化距离用 numpy 向量化计算
            # (Nearest point in one channel: vectorized normalized distance)
            xlim = ax.get_xlim()
            ylim = ax.get_ylim()
            x_range = xlim[1] - xlim[0]
            y_range = ylim[1] - ylim[0]
            if x_range <= 0 or y_range <= 0:
                return None
            dist = np.hypot((x_mouse - self.x_data) / x_range,
                            (y_mouse - y_data) / y_range)
            dist[self.time_data <= 0] = np.inf
            idx = int(np.argmin(dist))
            return float(dist[idx]), idx

        # 检查通道 1 的数据点 (使用 ax 的坐标系)
        r1 = scan(self.y_data1, x1, y1, self.ax)
        if r1 is not None and r1[0] < THRESHOLD:
            best = (r1[0], 1, r1[1])

        # 检查通道 2 的数据点 (使用 ax2 的坐标系)
        if not self.single_channel_mode:
            r2 = scan(self.y_data2, x2, y2, self.ax2)
            if r2 is not None and r2[0] < THRESHOLD and (best is None or r2[0] < best[0]):
                best = (r2[0], 2, r2[1])

        if best is None:
            return None

        _, channel, idx = best
        time_val = self.time_data[idx] if idx < len(self.time_data) else 0
        y_val = self.y_data1[idx] if channel == 1 else self.y_data2[idx]
        return (channel, idx, self.x_data[idx], y_val, time_val)

    def show_about(self):
        """显示关于对话框 (非模态, 单实例复用)

        若 About 对话框已存在 (即此前打开过、未被销毁)，则前置显示已存在的窗口，
        不重复创建。否则新建对话框并存入 self._about_dialog，以 show() 非模态弹出，
        允许用户在保留对话框打开的同时操作主程序。
        """
        # 单实例复用: 已打开则前置显示 (single-instance reuse: raise existing window)
        if self._about_dialog is not None:
            self._about_dialog.show()
            self._about_dialog.raise_()
            self._about_dialog.activateWindow()
            return

        about_dialog = QDialog(self)
        about_dialog.setWindowTitle("About")
        about_dialog.setFixedSize(520, 450)
        
        # 设置对话框图标 (统一走 resource_path, 兼容开发与打包环境)
        # (Dialog icon via resource_path: works both in dev and PyInstaller)
        icon_path = resource_path("logo.png")
        if os.path.exists(icon_path):
            about_dialog.setWindowIcon(QtGui.QIcon(icon_path))
        
        # 设置对话框样式
        about_dialog.setStyleSheet("""
            QDialog {
                background-color: #f5f5f5;
            }
            QLabel {
                background-color: white;
                padding: 10px;
                border: 1px solid #ddd;
                border-radius: 5px;
            }
            QPushButton {
                background-color: #4CAF50;
                color: white;
                border: none;
                padding: 8px 16px;
                border-radius: 4px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #45a049;
            }
            QPushButton:pressed {
                background-color: #3d8b40;
            }
            QScrollArea {
                border: none;
            }
            QScrollBar:vertical {
                border: none;
                background: #f0f0f0;
                width: 12px;
                border-radius: 6px;
            }
            QScrollBar::handle:vertical {
                background: #c0c0c0;
                border-radius: 6px;
                min-height: 20px;
            }
            QScrollBar::handle:vertical:hover {
                background: #a0a0a0;
            }
        """)
        
        # 创建主布局
        layout = QVBoxLayout()
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(10)
        
        # 创建滚动区域
        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)
        scroll_area.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarAsNeeded)
        scroll_area.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAsNeeded)
        
        # 创建内容标签
        content_label = QLabel()
        content_label.setWordWrap(True)
        content_label.setAlignment(QtCore.Qt.AlignTop)
        content_label.setTextInteractionFlags(QtCore.Qt.TextSelectableByMouse)
        
        # 读取外部HTML文件
        about_file = resource_path('about.html')
        
        try:
            with open(about_file, 'r', encoding='utf-8') as f:
                about_text = f.read()
        except FileNotFoundError:
            about_text = """
            <div style="font-family: Arial, sans-serif; line-height: 1.6;">
            <center>
            <h2 style="color: #2E86AB;">Real-Time Current Monitoring System</h2>
            <p><b>Error:</b> about.html file not found</p>
            <p>Please ensure the about.html file is in the same directory as the main program.</p>
            </center>
            </div>
            """
        except Exception as e:
            about_text = f"""
            <div style="font-family: Arial, sans-serif; line-height: 1.6;">
            <center>
            <h2 style="color: #2E86AB;">Real-Time Current Monitoring System</h2>
            <p><b>Error:</b> Failed to load about.html</p>
            <p>Error details: {str(e)}</p>
            </center>
            </div>
            """
        
        content_label.setText(about_text)
        
        # 将内容标签添加到滚动区域
        scroll_area.setWidget(content_label)
        
        # 将滚动区域添加到主布局
        layout.addWidget(scroll_area)
        
        # 添加按钮区域
        button_layout = QHBoxLayout()
        button_layout.setContentsMargins(0, 5, 0, 0)
        
        ok_button = QPushButton("OK")
        ok_button.setFixedSize(80, 32)
        ok_button.clicked.connect(about_dialog.accept)
        ok_button.setDefault(True)
        
        button_layout.addStretch()
        button_layout.addWidget(ok_button)
        button_layout.addStretch()
        
        layout.addLayout(button_layout)
        
        # 设置对话框布局
        about_dialog.setLayout(layout)

        # 保存单实例引用, 非模态弹出 (store singleton ref, modeless show)
        # QDialog 默认 windowModality 为 Qt.NonModal, show() 立即返回不阻塞主事件循环
        self._about_dialog = about_dialog
        about_dialog.show()

    def show_tutorial(self):
        """显示教程对话框 (非模态, 单实例复用)

        若 Tutorial 对话框已存在 (即此前打开过、未被销毁)，则前置显示已存在的窗口，
        不重复创建。否则新建对话框并存入 self._tutorial_dialog，以 show() 非模态弹出，
        允许用户在保留对话框打开的同时操作主程序。
        """
        # 单实例复用: 已打开则前置显示 (single-instance reuse: raise existing window)
        if self._tutorial_dialog is not None:
            self._tutorial_dialog.show()
            self._tutorial_dialog.raise_()
            self._tutorial_dialog.activateWindow()
            return

        dialog = QDialog(self)
        dialog.setWindowTitle("Tutorial")
        dialog.setFixedSize(600, 500)
        
        layout = QVBoxLayout()
        text_browser = QTextBrowser()
        text_browser.setOpenExternalLinks(True)
        
        # 获取 HTML 文件的绝对路径
        html_file = resource_path('tutorial.html')
        
        if os.path.exists(html_file):
            # 使用 file:// URL 协议
            file_url = QUrl.fromLocalFile(html_file)
            text_browser.setSource(file_url)
        else:
            text_browser.setHtml("<h1>Error</h1><p>tutorial.html File Not Found</p>")
        
        close_button = QPushButton("Close")
        close_button.clicked.connect(dialog.accept)
        
        layout.addWidget(text_browser)
        layout.addWidget(close_button)
        dialog.setLayout(layout)

        # 保存单实例引用, 非模态弹出 (store singleton ref, modeless show)
        # QDialog 默认 windowModality 为 Qt.NonModal, show() 立即返回不阻塞主事件循环
        self._tutorial_dialog = dialog
        dialog.show()

    def closeEvent(self, event):
        """关闭事件，确保资源被正确释放"""
        self._closing = True
        self._dismiss_pulse_reminder()
        # 停止 DAQ/GDDAQ 轮询定时器 (Stop DAQ/GDDAQ polling timers)
        self.daq_timer.stop()
        self.gddaq_timer.stop()
        # 内存法 root helper 清理 (删停止标志 + 信号兜底)
        # (Stop the memory-mode root helper: stop-file removal + signal fallback)
        self._stop_gddaq_mem_helper()
        # shutdown 来源: 跳过手动接管确认框, 静默停止 (关闭窗口无法响应模态框)
        # (source='shutdown' skips the manual-override confirmation: a modal
        #  dialog cannot be answered while the window is closing)
        self.stop_monitoring(source="shutdown")
        self.log_bus.log("INFO", "Application closed")
        event.accept()

    def update_data(self):
        """定时更新数据 - 支持单/双通道、多单位转换及双轴绘图"""
        if not self.run_stat or self.usb_retry_timer.isActive():
            return

        try:
            # A Modbus RTU response has no transaction ID. After a failed exchange
            # allow a quiet period before flushing and sending the next request.
            channels = (1,) if self.single_channel_mode else (1, 2)
            sent = set()
            for channel in channels:
                until = self._resync_until[channel]
                if until is not None and time.monotonic() < until:
                    continue
                self._resync_until[channel] = None
                if self.send_data(channel):
                    sent.add(channel)

            values = {1: None, 2: 0.0}
            currents = {1: None, 2: 0.0}
            for channel in channels:
                raw = self.recv_data(channel) if channel in sent else None
                unit = self.unit_ch1 if channel == 1 else self.unit_ch2
                limit = self.limit_ch1_ma if channel == 1 else self.limit_ch2_ma
                currents[channel] = None
                if raw is None:
                    if self._resync_until[channel] is None:
                        self._resync_until[channel] = time.monotonic() + 0.1
                else:
                    value = raw * self.unit_factors[unit]
                    if math.isfinite(value) and not (limit > 0 and above_threshold(abs(value), limit)):
                        values[channel], currents[channel] = raw, value
                self._comm_status(channel, responding=raw is not None, valid=currents[channel] is not None)

            if None in currents.values():
                # No valid pair means no evidence for either current in this interval.
                self.last_sample_monotonic = None
                self.last_current1 = self.last_current2 = None
                self.monitor1.missing_sample()
                self.monitor2.missing_sample()
                self._refresh_indicators()
                for channel in channels:
                    label = self.current1_label if channel == 1 else self.current2_label
                    reason = "Disconnected" if channel in self._disconnected_channels else "Waiting"
                    if self._usb_retry_since is not None:
                        reason = "Reconnecting..."
                    label.setText(f"Channel {channel} Current: --- ({reason})")
                if self.peak_action.isChecked():
                    self._refresh_peaks()
                return

            current1, current2 = values[1], values[2]
            current1_ma, current2_ma = currents[1], currents[2]

            # 获取当前时间
            now = self.get_time()
            sample_monotonic = time.monotonic()
            local_time = time.localtime(now)
            utc_time = time.gmtime(now)
            local_time_str = time.strftime("%Y-%m-%d %H:%M:%S (UTC%z)", local_time)
            utc_time_str = time.strftime("%Y-%m-%dT%H:%M:%SZ", utc_time)
            
            # 4. 积分计算 (必须使用 mA 值，确保积分单位是 mC)
            if self.last_sample_monotonic is not None:
                delta_t = sample_monotonic - self.last_sample_monotonic
                
                if delta_t > 0:
                    # 通道1积分
                    if self.last_current1 is not None:
                        # self.last_current1 存储的是上一次的 mA 值
                        avg_current1 = Decimal(str((self.last_current1 + current1_ma) / 2.0))
                        self.column_int1 += avg_current1 * Decimal(str(delta_t))
                    else:
                        self.column_int1 += Decimal(str(current1_ma)) * Decimal(str(delta_t))
                    
                    # 通道2积分
                    if not self.single_channel_mode:
                        if self.last_current2 is not None:
                            avg_current2 = Decimal(str((self.last_current2 + current2_ma) / 2.0))
                            self.column_int2 += avg_current2 * Decimal(str(delta_t))
                        else:
                            self.column_int2 += Decimal(str(current2_ma)) * Decimal(str(delta_t))
            
            # 保存当前的 mA 值用于下次积分计算
            self.last_current1 = current1_ma
            self.last_current2 = current2_ma
            self.last_sample_monotonic = sample_monotonic
            
            # 5. 更新 UI 显示 (显示原始数值 + 当前单位)
            runtime = sample_monotonic - self.start_monotonic
            h = int(runtime // 3600)
            m = int((runtime - h * 3600) // 60)
            s = runtime - h * 3600 - m * 60
            
            integral1_float = float(self.column_int1)
            integral2_float = float(self.column_int2)
            
            self.current1_label.setText(f"Channel 1 Current: {current1:.4f} {self.unit_ch1}")
            
            if self.single_channel_mode:
                self.current2_label.setText("Channel 2 Current: --- (Disabled)")
            else:
                self.current2_label.setText(f"Channel 2 Current: {current2:.4f} {self.unit_ch2}")

            # Use the same valid samples and units as the live readings.
            self._peak_histories[0].add(sample_monotonic, current1)
            if not self.single_channel_mode:
                self._peak_histories[1].add(sample_monotonic, current2)
            if self.peak_action.isChecked():
                self._refresh_peaks()

            self.runtime_label.setText(f"Run Time: {h:02d} Hours {m:02d} Minutes {s:05.2f} Seconds")
            self.integral1_label.setText(f"Channel 1 Integral: {integral1_float:.4e} mC")
            self.integral2_label.setText(f"Channel 2 Integral: {integral2_float:.4e} mC")
            self.timestamp_label.setText(f"Last Update Time (Local): {local_time_str}")
            self.utc_timestamp_label.setText(f"UTC Timestamp: {utc_time_str}")
            
            # 6. 更新绘图数据 (使用原始数值，因为是双纵轴，各自显示各自的单位数值)
            self.y_data1 = np.roll(self.y_data1, -1)
            self.y_data1[-1] = current1
            
            self.y_data2 = np.roll(self.y_data2, -1)
            self.y_data2[-1] = current2
            
            self.time_data = np.roll(self.time_data, -1)
            self.time_data[-1] = runtime
            
            # 更新曲线
            self.line1.set_ydata(self.y_data1)
            self.line2.set_ydata(self.y_data2)
            
            # 控制可见性
            self.line2.set_visible(not self.single_channel_mode)
            self.ax2.set_visible(not self.single_channel_mode)
            
            # 更新X轴标签: 仅计算刻度位置 (~10个), 避免每帧构造全部100个字符串
            # (Compute labels for tick positions only, ~10 strings per frame
            #  instead of 100)
            tick_indices = list(range(0, self.data_points, max(1, self.data_points//10)))
            tick_labels = []
            for i in tick_indices:
                t = self.time_data[i]
                time_sec = t
                tick_labels.append(f"{time_sec:.1f}")
            self.ax.set_xticks(tick_indices)
            self.ax.set_xticklabels(tick_labels)
            
            # 7. 自动调整 Y 轴范围 (双轴独立调整)
            # 调整左轴 (Channel 1)
            min_y1 = np.min(self.y_data1)
            max_y1 = np.max(self.y_data1)
            range_y1 = max_y1 - min_y1

            if range_y1 == 0:
                # 如果是直线（数值不变），上下各留 25% 的绝对值空间，或者默认 0.1
                margin1 = max(0.1, abs(max_y1) * 0.25)
            else:
                # 如果有波动，上下各留波动幅度的 25%
                margin1 = range_y1 * 0.25

            self.ax.set_ylim(min_y1 - margin1, max_y1 + margin1)
            
            # 调整右轴 (Channel 2)
            if not self.single_channel_mode:
                min_y2 = np.min(self.y_data2)
                max_y2 = np.max(self.y_data2)
                range_y2 = max_y2 - min_y2

                if range_y2 == 0:
                    margin2 = max(0.1, abs(max_y2) * 0.25)
                else:
                    margin2 = range_y2 * 0.25

                self.ax2.set_ylim(min_y2 - margin2, max_y2 + margin2)    

            # 重绘: draw_idle 将绘制合并到事件循环空闲时执行, 避免同步 draw
            # 阻塞定时器回调 (draw_idle merges repaints into the idle loop)
            self.canvas.draw_idle()
            
            # 8. 插入监控逻辑 (函数开头已检查 run_stat, 此处无需重复判断)
            # (run_stat was already verified at the top of this method)
            # 处理通道 1
            # 注意: process 接收 mA 值; StatusMonitor 阈值内部也以 mA
            # 存储, 与通道显示单位无关, 切换单位不影响阈值语义
            # (process receives mA; thresholds stored in mA, independent
            #  of the per-channel display unit)
            state1 = self.monitor1.process(current1_ma)
            state2 = None if self.single_channel_mode else self.monitor2.process(current2_ma)
            self._refresh_indicators(state1, state2)

            # 9. 写入文件 (传入转换后的 mA 值，write_data_row 内部需使用 .8e 格式)
            self.write_data_row(now, runtime, current1_ma, current2_ma, integral1_float, integral2_float)

            # 打印日志
            print(f"Ch1: {current1:.4f} {self.unit_ch1}, Ch2: {current2:.4f} {self.unit_ch2}, "
                  f"Int1: {integral1_float:.4f} mC, Int2: {integral2_float:.4f} mC")

            # 本帧处理成功, 清除顶层异常打印去抖标志
            # (Frame succeeded: clear the top-level error debounce flag)
            self._update_err_logged = False

        except Exception as e:
            # 去抖: 持续性故障 (如文件句柄被外部关闭) 只打印一次完整 traceback,
            # 避免以采样频率刷屏; 任一帧成功后自动恢复打印
            # (Debounced: persistent failures print the traceback once instead of
            #  flooding stdout at the sample rate; re-arms after any good frame)
            if not self._update_err_logged:
                print(f"Error Updating Data: {e}")
                import traceback
                traceback.print_exc()
                self._update_err_logged = True

def main():
    app = QApplication(sys.argv)

    # 启用文件锁
    instance_lock = SingleInstanceLock()    # 创建锁对象
        # 尝试获取锁，如果失败说明已有程序在运行
    if not instance_lock.acquire_lock():
        QMessageBox.warning(None, "Warning", "Program is already running!")
        sys.exit(1)

    # 设置应用程序图标 (统一走 resource_path, 兼容开发与打包环境)
    # (App icon via resource_path: works both in dev and PyInstaller)
    icon_path = resource_path("logo.png")
    if os.path.exists(icon_path):
        icon = QtGui.QIcon(icon_path)
        app.setWindowIcon(icon)

    window = RealTimePlotApp()
    window.show()
    sys.exit(app.exec_())

if __name__ == "__main__":
    main()
