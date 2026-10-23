# -*- coding: utf-8 -*-
"""环境静态巡检工具 V4

输入：待巡检环境信息.xlsx
      （os_ip / os账号密码 / 1213前台_ip / 1213前台账号密码 / 参数面组网）
规则：每日任务及进展.xlsx -> 环境静态检测
      （通用信息 + UBC平面 + 1825平面 + UboE平面，按每台机器的参数面组网类型选做）
输出：巡检总览矩阵（设备 × 检查项）+ 检查明细，支持导出 Excel / HTML
      多设备并发巡检，默认 32 并发，几十台设备也能在 1 分钟内出结果

用法：
  python inspect_app_v3.py                       # 图形界面
  python inspect_app_v3.py --cli --input x.xlsx  # 命令行巡检并导出
"""
from __future__ import annotations

import argparse
import base64
import html
import json
import os
import queue
import re
import socket
import sys
import threading
import time
import traceback
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime

APP_NAME = "环境静态巡检工具"
APP_VERSION = "4.0"
APP_TAG = "V4"
DEFAULT_XLSX_NAME = "待巡检环境信息.xlsx"
DEFAULT_JOBS = 64          # 并发巡检的任务数：88 台设备实测 40~50 秒完成

# ---------------------------------------------------------------- 状态定义
STATUS_META = {
    "PASS":  {"label": "正常",   "fg": "#0f6b36", "bg": "#e8f6ed", "dot": "#2e9e5b"},
    "FAIL":  {"label": "异常",   "fg": "#b42318", "bg": "#fdecea", "dot": "#d92d20"},
    "WARN":  {"label": "警告",   "fg": "#8a5300", "bg": "#fff6e2", "dot": "#e0a300"},
    "SKIP":  {"label": "未检查", "fg": "#5b6470", "bg": "#f2f4f7", "dot": "#98a2b3"},
    "ERROR": {"label": "失败",   "fg": "#b42318", "bg": "#fdecea", "dot": "#d92d20"},
}

PLANE_ORDER = ["通用信息", "UBC平面", "1825平面", "UboE平面"]

# 参数面组网类型 -> (平面名, 检查项, 展示名)
PLANE_INFO = {
    "1825": ("1825平面", "1825网卡", "1825"),
    "uboe": ("UboE平面", "Uboe网卡", "UboE"),
}
PARAM_PLANE_NAMES = ("1825平面", "UboE平面")
GIDS_EXPECT_UP = 16          # 1825：8 个 RDMA 端口 × 2 个 GID
GIDS_NETDEV_RE = re.compile(r"^ens[0-3]f[0-1]$")
OPTICAL_LANE_LINES = 12      # UboE：每个 NPU 的 optical_id 4 应有 12 行（Bias/TxPower/RxPower × 4 lane）

RULE_INFO = {
    ("通用信息", "HDK版本"): (
        "npu-smi info -t board -i 0",
        "取回显中的 Software Version 与 Firmware Version，分别作为驱动版本和固件版本号。"),
    ("通用信息", "NPU告警"): (
        "for i in $(seq 0 7); do npu-smi info -t health -i $i; done",
        "遍历全部 NPU 卡查询 Health Status，全部为 OK 上报正常，否则上报故障卡与错误码。"),
    ("通用信息", "rootinfo"): (
        "cat /etc/hccl_rootinfo.json；mindcluster-tools rootinfo --output hccl_rootinfo.json --max_level 2",
        "对比 /etc/hccl_rootinfo.json 与命令生成文件，需完全一致，不一致上报异常。"),
    ("通用信息", "版本一致性"): (
        "-", "附加提示：多台同型号设备的驱动/固件版本应保持一致。"),
    ("UBC平面", "1213版本"): (
        "display startup",
        "取 Startup system software 为版本号；Configured / Startup / Next startup 三处版本需一致。"),
    ("UBC平面", "CRC误码率"): (
        "reset interface counters；display interface brief",
        "先清零端口计数再查询，interface 的 inErrors 值 > 8 视为 CRC 误码率过高，统计端口名。"),
    ("UBC平面", "是否有降lane"): (
        "display interface info",
        "在线端口的 running-lane-num 与 real-lane-num 不相等即视为降 lane，统计端口名。"),
    ("UBC平面", "是否有端口down"): (
        "display interface brief",
        "除基线端口 400GUB1/17/9、400GUB1/18/9、MEth0/0/1 外，Protocol 为 down 的端口均视为异常。"),
    ("1825平面", "1825网卡"): (
        "hiroce5 gids",
        "net_dev 列每行应为 ens0f0～ens3f1（规则 $i=1-3、$j=0-1，实际存在 ens0* 网口，故按 0-3 判定）；"
        "link 列每行应为 up，且 up 数量等于 16（8 个 RDMA 端口 × 2 个 GID）。任一项不满足即异常。"),
    ("UboE平面", "Uboe网卡"): (
        "for i in 0 1 2 3 4 5 6 7; do hccn_tool -g -optical -i $i -optical_id 4 "
        "| grep \"Bias Lane\" -A8 | awk -F'|' '{print $10}'; done",
        "对 0~7 号 NPU 各查一次光模块，每条命令回显的状态列（第 10 列）应全部为 Normal，共 12 个 Normal"
        "（Bias / TxPower / RxPower × 4 lane）；数量不等于 12 即检查失败。"),
}

# 总览矩阵列（顺序即展示顺序）：(平面, 检查项, 类型)
# 类型 version = 直接展示版本号；status = 展示 OK / NOK；plane = 参数面（按组网类型展示 1825 / UboE 结果）
OVERVIEW_COLUMNS = [
    ("通用信息", "HDK版本", "version"),
    ("通用信息", "NPU告警", "status"),
    ("通用信息", "rootinfo", "status"),
    ("UBC平面", "1213版本", "version"),
    ("UBC平面", "CRC误码率", "status"),
    ("UBC平面", "是否有降lane", "status"),
    ("UBC平面", "是否有端口down", "status"),
    ("参数面", "参数面平台检查", "plane"),
]

BASELINE_DOWN = {"400gub1/17/9", "400gub1/18/9", "meth0/0/1"}
CRC_THRESHOLD = 8
ANSI_RE = re.compile(r"\x1b\[[0-9;?]*[a-zA-Z]|\x1b\][^\x07]*\x07|\x1b[()][A-Z0-9]")


# ---------------------------------------------------------------- 数据结构
@dataclass
class Env:
    name: str
    os_ip: str = ""
    os_user: str = ""
    os_pwd: str = ""
    sw_ip: str = ""
    sw_user: str = ""
    sw_pwd: str = ""
    plane: str = ""          # 参数面组网类型：1825 / uboe（空 = 环境信息未填写）

    def plane_title(self) -> str:
        return PLANE_INFO.get(self.plane, ("", "", ""))[2]


@dataclass
class Record:
    device: str
    plane: str
    item: str
    status: str
    summary: str = ""
    detail: str = ""
    raw: str = ""
    cmd: str = ""
    secs: float = 0.0
    os_ip: str = ""
    sw_ip: str = ""
    value: str = ""          # 总览矩阵直接展示的值（版本号等）

    def rule_desc(self) -> str:
        return RULE_INFO.get((self.plane, self.item), ("", ""))[1]


@dataclass
class Options:
    reset_counters: bool = True
    connect_timeout: int = 15
    cmd_timeout: int = 40
    total_timeout: int = 300
    deadline: float = 0.0
    jobs: int = DEFAULT_JOBS


class CmdTimeout(Exception):
    """单条命令硬超时（后台线程被放弃，保证整体巡检时间可控）"""


def short_err(e: BaseException) -> str:
    if isinstance(e, CmdTimeout):
        return str(e) or "命令执行超时"
    if isinstance(e, socket.timeout) or isinstance(e, TimeoutError):
        return "连接超时"
    try:
        import paramiko
        if isinstance(e, paramiko.AuthenticationException):
            return "认证失败（用户名或密码错误）"
        if isinstance(e, paramiko.SSHException):
            return "SSH 协议错误：%s" % str(e)
    except Exception:
        pass
    s = re.sub(r"\s+", " ", str(e) or e.__class__.__name__).strip()
    return s[:180]


def clean_text(s: str) -> str:
    s = ANSI_RE.sub("", s)
    return s.replace("\r\n", "\n").replace("\r", "\n")


# ---------------------------------------------------------------- 解析器
def parse_board(text: str):
    sw = re.search(r"Software Version\s*:\s*(\S+)", text)
    fw = re.search(r"Firmware Version\s*:\s*(\S+)", text)
    chip = re.search(r"Chip Name\s*:\s*(\S+)", text)
    return (sw.group(1) if sw else "", fw.group(1) if fw else "",
            chip.group(1) if chip else "")


def parse_health(text: str):
    cards = []
    for block in re.split(r"(?=NPU ID\s*:)", text):
        m_id = re.search(r"NPU ID\s*:\s*(\d+)", block)
        if not m_id:
            continue
        m_st = re.search(r"Health Status\s*:\s*(\S+)", block)
        m_code = re.search(r"Error Code\s*:\s*(\S+)", block)
        m_info = re.search(r"Error Information\s*:\s*(.+)", block)
        cards.append({
            "id": int(m_id.group(1)),
            "status": (m_st.group(1) if m_st else "UNKNOWN"),
            "code": (m_code.group(1) if m_code else ""),
            "info": (m_info.group(1).strip() if m_info else ""),
        })
    return cards


def parse_dis_st(text: str):
    out = {}
    for line in text.splitlines():
        m = re.match(r"\s*(Configured startup system software|Next startup system software|"
                     r"Startup system software)\s*:\s*(\S+)", line)
        if m:
            out[m.group(1)] = m.group(2)
    return out


def norm_ver(v: str) -> str:
    v = v.strip()
    if "/" in v:
        v = v.rsplit("/", 1)[-1]
    if v.lower().endswith(".cc"):
        v = v[:-3]
    return v


def _is_ifname(tok: str) -> bool:
    if not re.match(r"^[A-Za-z0-9][A-Za-z0-9\-\./:_]{1,40}$", tok):
        return False
    return any(c.isalpha() for c in tok) and any(c.isdigit() for c in tok)


def parse_int_brief(text: str):
    """返回 [(ifname, phy, protocol, in_errors, out_errors)]"""
    rows = []
    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("Interface") or s.startswith("PHY:"):
            continue
        if s.startswith("*") or s.startswith("^") or s.startswith("("):
            continue
        tok = s.split()
        if len(tok) < 6:
            continue
        if not _is_ifname(tok[0]):
            continue
        proto = tok[2].lower()
        try:
            inerr = int(tok[5])
        except (ValueError, IndexError):
            inerr = None
        try:
            outerr = int(tok[6]) if len(tok) > 6 else None
        except (ValueError, IndexError):
            outerr = None
        rows.append((tok[0], tok[1].lower(), proto, inerr, outerr))
    return rows


def parse_int_info(text: str):
    rows = []
    for line in text.splitlines():
        tok = line.split()
        if len(tok) != 3:
            continue
        if not tok[1].isdigit() or not tok[2].isdigit():
            continue
        if not _is_ifname(tok[0]):
            continue
        rows.append((tok[0], int(tok[1]), int(tok[2])))
    return rows


def json_diff(a, b, path="", out=None, limit=5):
    if out is None:
        out = []
    if len(out) >= limit:
        return out
    if type(a) is not type(b) and not (isinstance(a, (int, float)) and isinstance(b, (int, float))):
        out.append(f"{path or '/'}：类型不同（{type(a).__name__} / {type(b).__name__}）")
        return out
    if isinstance(a, dict):
        for k in a.keys() - b.keys():
            out.append(f"{path}/{k}：生成文件中缺失")
            if len(out) >= limit:
                return out
        for k in b.keys() - a.keys():
            out.append(f"{path}/{k}：生成文件多出该项")
            if len(out) >= limit:
                return out
        for k in a:
            if k in b:
                json_diff(a[k], b[k], f"{path}/{k}", out, limit)
                if len(out) >= limit:
                    return out
    elif isinstance(a, list):
        if len(a) != len(b):
            out.append(f"{path or '/'}：数组长度不同（{len(a)} / {len(b)}）")
        for i in range(min(len(a), len(b))):
            json_diff(a[i], b[i], f"{path}[{i}]", out, limit)
            if len(out) >= limit:
                return out
    else:
        if a != b:
            out.append(f"{path or '/'}：{a!r} ≠ {b!r}")
    return out


# ---------------------------------------------------------------- SSH 会话
class OSSession:
    def __init__(self, host, user, pwd, timeout):
        import paramiko
        self.client = paramiko.SSHClient()
        self.client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        self.client.connect(host, 22, user, pwd, timeout=timeout, banner_timeout=timeout,
                            auth_timeout=timeout, look_for_keys=False, allow_agent=False)

    def exec(self, cmd, timeout=40):
        stdin, stdout, stderr = self.client.exec_command(cmd, timeout=timeout)
        out = stdout.read().decode("utf-8", "ignore")
        err = stderr.read().decode("utf-8", "ignore")
        rc = stdout.channel.recv_exit_status()
        return rc, out + (("\n" + err) if err.strip() else "")

    def exec_cap(self, cmd, cap, timeout=None):
        """带整体硬超时的执行：超过 cap 秒直接放弃，返回超时异常（避免个别卡死拖慢整批）"""
        box = {}

        def _run():
            try:
                box["v"] = self.exec(cmd, timeout or cap)
            except BaseException as e:      # noqa: BLE001
                box["e"] = e

        th = threading.Thread(target=_run, daemon=True)
        th.start()
        th.join(cap)
        if th.is_alive():
            raise CmdTimeout(f"命令执行超过 {cap:.0f}s 未返回")
        if "e" in box:
            raise box["e"]
        return box["v"]

    def close(self):
        try:
            self.client.close()
        except Exception:
            pass

    def exec_many(self, cmds, cap):
        """并发执行多条命令（每条一个通道），返回与 cmds 等长列表，失败项为 None。

        用于把「8 张卡的 npu-smi 查询」从串行 8 次压成并发 1 次，
        个别卡响应慢时不会把整项检查拖到几十秒。
        """
        res = [None] * len(cmds)

        def one(i, c):
            try:
                _rc, txt = self.exec_cap(c, cap)
                res[i] = txt
            except BaseException:            # noqa: BLE001
                res[i] = None

        ths = [threading.Thread(target=one, args=(i, c), daemon=True)
               for i, c in enumerate(cmds)]
        for t in ths:
            t.start()
        for t in ths:
            t.join(cap + 2)
        return res


class SwitchSession:
    def __init__(self, host, user, pwd, timeout):
        import paramiko
        self.client = paramiko.SSHClient()
        self.client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        self.client.connect(host, 22, user, pwd, timeout=timeout, banner_timeout=timeout,
                            auth_timeout=timeout, look_for_keys=False, allow_agent=False)
        self.chan = self.client.invoke_shell(term="vt100", width=512, height=200)
        self.chan.settimeout(0.5)
        banner = clean_text(self._read(3.5, settle=0.5))
        m = re.search(r"([<\[][A-Za-z0-9_\-\./:]{1,60}[>\]])", banner)
        if not m:
            raise RuntimeError("无法识别设备提示符，返回内容：%s" % banner[-120:].replace("\n", " "))
        self.prompt = m.group(1)
        self.run("screen-length 0 temporary", timeout=15)

    def _read(self, timeout, settle=0.35):
        buf = ""
        end = time.time() + timeout
        idle = time.time() + settle
        while time.time() < end:
            try:
                d = self.chan.recv(65536)
                if not d:
                    break
                buf += d.decode("utf-8", "ignore")
                idle = time.time() + settle
                if "[Y/N]" in buf:
                    self.chan.send("Y\n")
                    buf = buf.replace("[Y/N]", "[Y/N] ")
                if "---- More ----" in buf:
                    self.chan.send(" ")
                    buf = buf.replace("---- More ----", "")
            except socket.timeout:
                pass
            prompt = getattr(self, "prompt", None)
            if prompt and time.time() > idle and clean_text(buf).rstrip().endswith(prompt):
                break
        return buf

    def run(self, cmd, timeout=40):
        self.chan.send(cmd + "\n")
        text = clean_text(self._read(timeout))
        idx = text.find(cmd)
        if idx != -1:
            nl = text.find("\n", idx)
            if nl != -1:
                text = text[nl + 1:]
        text = text.rstrip()
        if text.endswith(self.prompt):
            text = text[:-len(self.prompt)]
        text = re.sub(r"(?m)^\s*<[^>\n]{1,60}>\s*", "", text)
        return text.strip("\n")

    def close(self):
        try:
            self.chan.close()
        except Exception:
            pass
        try:
            self.client.close()
        except Exception:
            pass

    def run_cap(self, cmd, cap, timeout=None):
        """带整体硬超时的命令（超时则放弃该命令，避免拖慢整批）"""
        box = {}

        def _run():
            try:
                box["v"] = self.run(cmd, timeout or cap)
            except BaseException as e:      # noqa: BLE001
                box["e"] = e

        th = threading.Thread(target=_run, daemon=True)
        th.start()
        th.join(cap)
        if th.is_alive():
            raise CmdTimeout(f"命令执行超过 {cap:.0f}s 未返回")
        if "e" in box:
            raise box["e"]
        return box["v"]


# ---------------------------------------------------------------- 巡检逻辑
def mk(env: Env, plane: str, item: str, status: str, summary: str,
       detail: str = "", raw: str = "", secs: float = 0.0, value: str = "") -> Record:
    return Record(device=env.name, plane=plane, item=item, status=status, summary=summary,
                  detail=detail, raw=raw, secs=round(secs, 2),
                  os_ip=env.os_ip, sw_ip=env.sw_ip, value=value,
                  cmd=RULE_INFO.get((plane, item), ("", ""))[0])


def parse_gids(text: str):
    """解析 hiroce5 gids 回显 -> [(ib_dev, net_dev, link)]"""
    rows = []
    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("ib_dev") or s.startswith("---"):
            continue
        tok = s.split()
        if len(tok) < 3:
            continue
        link = tok[-1].lower().strip("*^")
        if link not in ("up", "down"):
            continue
        if not re.match(r"^[A-Za-z][A-Za-z0-9_\-\.]{1,40}$", tok[1]):
            continue
        rows.append((tok[0], tok[1], link))
    return rows


def parse_uboe_optical(text: str):
    """解析 UboE 光模块回显 -> {npu_id: [(项目, 状态), ...]}"""
    res = {}
    cur = None
    for line in text.splitlines():
        m = re.match(r"^===\s*i=(\d+)\s*===?$", line.strip())
        if m:
            cur = int(m.group(1))
            res.setdefault(cur, [])
            continue
        if cur is None or not line.strip().startswith("|"):
            continue
        parts = line.split("|")
        if len(parts) >= 10:
            res[cur].append((parts[3].strip(), parts[9].strip()))
    return res


def _plane_skip(env: Env, why: str, detail: str, status: str = "SKIP"):
    """参数面检查未执行时，只按该机器实际组网类型记一条（未填组网则不记）"""
    info = PLANE_INFO.get(env.plane)
    if not info:
        return []
    return [mk(env, info[0], info[1], status, why, detail=detail)]


def check_1825(env: Env, sess, opts: Options, cb) -> Record:
    """参数面 = 1825：hiroce5 gids 的 net_dev 命名 + link 状态"""
    plane, item = "1825平面", "1825网卡"
    t = time.time()
    try:
        _rc, raw = sess.exec_cap("hiroce5 gids 2>&1", 12)
    except Exception as e:
        return mk(env, plane, item, "ERROR", f"查询失败：{short_err(e)}", secs=time.time() - t)
    low = raw.lower()
    if ("command not found" in low) or ("hiroce5: not found" in low) or ("no such file" in low and "hiroce5" in low):
        return mk(env, plane, item, "ERROR", "设备上未找到 hiroce5 命令",
                  detail="请确认 1825 网卡驱动与工具已安装后重试。", raw=raw,
                  secs=time.time() - t)
    rows = parse_gids(raw)
    if not rows:
        return mk(env, plane, item, "FAIL", "hiroce5 gids 未返回任何 GID 记录",
                  detail="回显中只有表头没有 GID 行：请确认 1825 网卡驱动已加载、业务网口已 up。",
                  raw=raw, secs=time.time() - t)

    net_devs = sorted({r[1] for r in rows})
    bad_names = sorted({r[1] for r in rows if not GIDS_NETDEV_RE.match(r[1])})
    downs = [r for r in rows if r[2] != "up"]
    ups = sum(1 for r in rows if r[2] == "up")
    ibs = len({r[0] for r in rows})

    detail = [f"GID 记录 {len(rows)} 行，RDMA 端口 {ibs} 个，net_dev {len(net_devs)} 个："
              f"{'、'.join(net_devs[:12])}{' 等' if len(net_devs) > 12 else ''}",
              f"link 为 up 的行数：{ups}（期望 {GIDS_EXPECT_UP}）"]
    if bad_names:
        detail.append("net_dev 命名不符（应为 ens0f0～ens3f1）：" + "、".join(bad_names[:12]) +
                      ("" if len(bad_names) <= 12 else f" 等 {len(bad_names)} 个"))
    if downs:
        detail.append("link 非 up：" + "、".join(f"{r[1]}" for r in downs[:12]) +
                      ("" if len(downs) <= 12 else f" 等 {len(downs)} 行"))
    if not bad_names and not downs and ups != GIDS_EXPECT_UP:
        detail.append(f"up 数量与期望不一致：若该机型只有 {ibs} 个 RDMA 端口，"
                      f"正常应为 {ibs * 2} 行 up，请确认机型与组网。")

    reasons = []
    if bad_names:
        reasons.append(f"{len(bad_names)} 个 net_dev 命名不符")
    if downs:
        reasons.append(f"{len(downs)} 个 GID 非 up")
    if ups != GIDS_EXPECT_UP:
        reasons.append(f"up 数量 {ups}（期望 {GIDS_EXPECT_UP}）")
    ok = not reasons
    summary = (f"{ups} 个 GID 全部 up，net_dev 命名合规" if ok
               else "；".join(reasons))
    return mk(env, plane, item, "PASS" if ok else "FAIL", summary,
              detail="\n".join(detail), raw=raw, secs=time.time() - t)


def check_uboe(env: Env, sess, opts: Options, cb) -> Record:
    """参数面 = UboE：hccn_tool 光模块状态是否全为 Normal"""
    plane, item = "UboE平面", "Uboe网卡"
    t = time.time()
    cmd = ("for i in 0 1 2 3 4 5 6 7; do echo \"=== i=$i ===\"; "
           "hccn_tool -g -optical -i $i -optical_id 4 2>&1 | grep \"Bias Lane\" -A8; done")
    try:
        _rc, raw = sess.exec_cap(cmd, 25, max(opts.cmd_timeout, 60))
    except Exception as e:
        return mk(env, plane, item, "ERROR", f"查询失败：{short_err(e)}", secs=time.time() - t)

    blocks = parse_uboe_optical(raw)
    total_lines = sum(len(v) for v in blocks.values())
    if not blocks or total_lines == 0:
        err = ""
        for line in raw.splitlines():
            if re.search(r"error|fail|not found|No such", line, re.I):
                err = line.strip()
                break
        return mk(env, plane, item, "FAIL", "hccn_tool 未返回光模块信息",
                  detail=("0~7 号 NPU 均未取到 Bias Lane 数据。" +
                          (f"\n设备回显：{err}" if err else "") +
                          "\n请确认 hccn_tool 可用、NPU 驱动正常。"),
                  raw=raw, secs=time.time() - t)

    bad, lines_bad, detail = [], [], []
    normal_total = 0
    for i in sorted(blocks):
        rows = blocks[i]
        normal_total += sum(1 for _it, st in rows if st.lower() == "normal")
        odd = [(it, st) for it, st in rows if st.lower() != "normal"]
        if len(rows) != OPTICAL_LANE_LINES or odd:
            bad.append(i)
            lines_bad.append(f"NPU{i}：{len(rows)} 行，Normal {len(rows) - len(odd)} 行"
                             + ("，异常项 " + "、".join(f"{it}={st}" for it, st in odd[:4]) if odd else ""))
            detail.append(lines_bad[-1])
    if bad:
        summary = (f"{len(bad)} 个 NPU 光模块异常（Normal {normal_total}/{len(blocks) * OPTICAL_LANE_LINES}）")
    else:
        summary = f"8 个 NPU 光模块全部 Normal（{normal_total} 个 Normal）"
    head = (f"检查 NPU 0~7 共 {len(blocks)} 组，每组应 {OPTICAL_LANE_LINES} 行 Normal；"
            f"实际 Normal {normal_total} 个。")
    return mk(env, plane, item, "FAIL" if bad else "PASS", summary,
              detail="\n".join([head] + detail), raw=raw, secs=time.time() - t)


def check_os(env: Env, opts: Options, cb) -> list:
    def emit(r):
        cb("record", r)
        return r

    recs = []
    if not env.os_ip:
        cb("log", f"[{env.name}] 未配置 os_ip，跳过通用信息与参数面检查")
        for item in ("HDK版本", "NPU告警", "rootinfo"):
            recs.append(emit(mk(env, "通用信息", item, "SKIP", "未配置 os_ip",
                                detail="环境信息表中该设备未填写 os_ip，跳过通用信息检查。")))
        recs.extend(_plane_skip(env, "未配置 os_ip",
                                "环境信息表中该设备未填写 os_ip，无法执行参数面检查。", "SKIP"))
        return recs
    t_conn = time.time()
    try:
        sess = OSSession(env.os_ip, env.os_user, env.os_pwd, opts.connect_timeout)
    except Exception as e:
        msg = short_err(e)
        cb("log", f"[{env.name}] OS {env.os_ip} 连接失败：{msg}")
        for item in ("HDK版本", "NPU告警", "rootinfo"):
            recs.append(emit(mk(env, "通用信息", item, "ERROR", f"SSH 连接失败：{msg}",
                                detail="请确认 os_ip、账号密码及网络连通性，或该设备是否已开机。",
                                secs=time.time() - t_conn)))
        for r in _plane_skip(env, f"SSH 连接失败：{msg}",
                             "os_ip 无法登录，参数面检查未执行；请确认账号密码与网络连通性。",
                             "ERROR"):
            recs.append(emit(r))
        return recs

    cb("log", f"[{env.name}] OS {env.os_ip} 已连接（{time.time()-t_conn:.1f}s）")
    try:
        # ---- HDK 版本
        t = time.time()
        try:
            rc, raw = sess.exec_cap("npu-smi info -t board -i 0 2>&1", 10)
            sw, fw, chip = parse_board(raw)
            if not sw and not fw:
                recs.append(emit(mk(env, "通用信息", "HDK版本", "FAIL", "未解析到驱动/固件版本",
                                    detail="命令回显中未找到 Software Version / Firmware Version，"
                                           "请确认 npu-smi 可用。", raw=raw, secs=time.time() - t)))
            else:
                recs.append(emit(mk(env, "通用信息", "HDK版本", "PASS",
                                    f"驱动 {sw or '未知'} / 固件 {fw or '未知'}",
                                    detail=f"芯片：{chip or '未知'}；Software Version={sw or '未获取'}；"
                                           f"Firmware Version={fw or '未获取'}。",
                                    raw=raw, secs=time.time() - t,
                                    value=f"{sw or '未知'} / {fw or '未知'}")))
        except Exception as e:
            recs.append(emit(mk(env, "通用信息", "HDK版本", "ERROR", f"查询失败：{short_err(e)}",
                                secs=time.time() - t)))

        # ---- NPU 健康
        t = time.time()
        try:
            raws = sess.exec_many([f"npu-smi info -t health -i {i} 2>&1" for i in range(8)], 12)
            missing = [i for i, x in enumerate(raws) if not x]
            if missing:        # 个别卡响应慢：对缺失的卡再给一次机会
                retry = sess.exec_many(
                    [f"npu-smi info -t health -i {i} 2>&1" for i in missing], 10)
                for i, txt in zip(missing, retry):
                    if txt:
                        raws[i] = txt
            got = [x for x in raws if x]
            if len(got) >= 4:
                raw = "\n".join(got)
            else:      # 并发通道不被支持时回退为单次串行查询
                rc, raw = sess.exec_cap("for i in $(seq 0 7); do npu-smi info -t health -i $i; "
                                        "done 2>&1", 22)
            cards = parse_health(raw)
            bad = [c for c in cards if c["status"].upper() != "OK"]
            if not cards:
                recs.append(emit(mk(env, "通用信息", "NPU告警", "FAIL", "未采集到 NPU 健康信息",
                                    detail="命令回显中未解析到 NPU ID / Health Status。",
                                    raw=raw, secs=time.time() - t)))
            elif bad:
                desc = "；".join(f"NPU{c['id']} {c['status']}（Error Code={c['code'] or 'NA'}，"
                                f"{c['info'] or '无描述'}）" for c in bad)
                recs.append(emit(mk(env, "通用信息", "NPU告警", "FAIL",
                                    f"{len(bad)}/{len(cards)} 张卡告警", detail=desc,
                                    raw=raw, secs=time.time() - t)))
            elif len(cards) < 8:
                recs.append(emit(mk(env, "通用信息", "NPU告警", "ERROR",
                                    f"仅采集到 {len(cards)}/8 张卡",
                                    detail="部分 NPU 健康查询未返回（卡响应过慢），"
                                           "请复检该设备；已采集到的卡状态："
                                           + "、".join(f"NPU{c['id']}={c['status']}" for c in cards),
                                    raw=raw, secs=time.time() - t)))
            else:
                recs.append(emit(mk(env, "通用信息", "NPU告警", "PASS",
                                    f"{len(cards)}/8 张卡健康",
                                    detail="8 张 NPU 卡 Health Status 全部为 OK。",
                                    raw=raw, secs=time.time() - t)))
        except Exception as e:
            recs.append(emit(mk(env, "通用信息", "NPU告警", "ERROR", f"查询失败：{short_err(e)}",
                                secs=time.time() - t)))

        # ---- rootinfo 一致性
        t = time.time()
        try:
            rc, local = sess.exec_cap("cat /etc/hccl_rootinfo.json 2>&1", 12)
            if "No such file" in local or not local.strip():
                recs.append(emit(mk(env, "通用信息", "rootinfo", "FAIL",
                                    "/etc/hccl_rootinfo.json 不存在",
                                    detail="设备上未找到 /etc/hccl_rootinfo.json，无法比对。",
                                    raw=local, secs=time.time() - t)))
            else:
                gen_cmd = ("cd /tmp && rm -f hccl_rootinfo_check.json && "
                           "timeout 90 mindcluster-tools rootinfo --output hccl_rootinfo_check.json "
                           "--max_level 2 2>&1; echo RC=$?; ls -l /tmp/hccl_rootinfo_check.json 2>&1")
                rc2, gen_log = sess.exec_cap(gen_cmd, 18, max(opts.cmd_timeout, 100))
                rc3, gen = sess.exec_cap("cat /tmp/hccl_rootinfo_check.json 2>&1", 12)
                sess.exec_cap("rm -f /tmp/hccl_rootinfo_check.json", 10)
                if not gen.strip() or "No such file" in gen:
                    recs.append(emit(mk(env, "通用信息", "rootinfo", "FAIL",
                                        "生成 rootinfo 文件失败",
                                        detail="mindcluster-tools rootinfo 未生成结果文件，"
                                               "可能未安装该工具（可执行 python3 -m pip install "
                                               "--force-reinstall --upgrade unofficial-ascend-tools）。",
                                        raw=gen_log + "\n" + gen, secs=time.time() - t)))
                else:
                    same = False
                    note = ""
                    try:
                        a, b = json.loads(local), json.loads(gen)
                        same = a == b
                        if not same:
                            diffs = json_diff(a, b)
                            note = "差异：" + "；".join(diffs) if diffs else "内容结构化差异"
                    except Exception:
                        same = local.strip() == gen.strip()
                        note = "非 JSON 内容，按文本比对"
                    detail = f"本地文件 {len(local)} 字节，生成文件 {len(gen)} 字节。"
                    if note:
                        detail += "\n" + note
                    recs.append(emit(mk(env, "通用信息", "rootinfo", "PASS" if same else "FAIL",
                                        "与 /etc/hccl_rootinfo.json 完全一致" if same else "与本地文件不一致",
                                        detail=detail, raw="--- 本地 ---\n" + local + "\n--- 生成 ---\n" + gen,
                                        secs=time.time() - t)))
        except Exception as e:
            recs.append(emit(mk(env, "通用信息", "rootinfo", "ERROR", f"比对失败：{short_err(e)}",
                                secs=time.time() - t)))

        # ---- 参数面（1825 / UboE，按环境信息中的参数面组网类型选做一项）
        if env.plane == "1825":
            recs.append(emit(check_1825(env, sess, opts, cb)))
        elif env.plane == "uboe":
            recs.append(emit(check_uboe(env, sess, opts, cb)))
        else:
            cb("log", f"[{env.name}] 参数面组网未填写，跳过参数面检查（总览显示“未配置”）")
    finally:
        sess.close()
    return recs


def check_switch(env: Env, opts: Options, cb) -> list:
    def emit(r):
        cb("record", r)
        return r

    recs = []
    if not env.sw_ip:
        cb("log", f"[{env.name}] 未配置 1213 前台地址，跳过 UBC 平面检查")
        for item in ("1213版本", "CRC误码率", "是否有降lane", "是否有端口down"):
            recs.append(emit(mk(env, "UBC平面", item, "SKIP", "未配置 1213 前台地址",
                                detail="环境信息表中该设备未填写 1213前台_ip，跳过 UBC 平面检查。")))
        return recs
    t_conn = time.time()
    try:
        sess = SwitchSession(env.sw_ip, env.sw_user, env.sw_pwd, opts.connect_timeout)
    except Exception as e:
        msg = short_err(e)
        cb("log", f"[{env.name}] 1213 {env.sw_ip} 连接失败：{msg}")
        for item in ("1213版本", "CRC误码率", "是否有降lane", "是否有端口down"):
            recs.append(emit(mk(env, "UBC平面", item, "ERROR", f"SSH 连接失败：{msg}",
                                detail="请确认 1213前台_ip、账号密码及网络连通性。",
                                secs=time.time() - t_conn)))
        return recs

    cb("log", f"[{env.name}] 1213 {env.sw_ip} 已连接（{time.time()-t_conn:.1f}s）")
    raw_intb, raw_info = "", ""

    # ---- 1213 版本
    t = time.time()
    try:
        raw = sess.run_cap("display startup", 12)
        d = parse_dis_st(raw)
        need = ["Configured startup system software", "Startup system software",
                "Next startup system software"]
        got = {k: d.get(k, "") for k in need}
        vals = [norm_ver(v) for v in got.values()]
        if not any(vals):
            recs.append(emit(mk(env, "UBC平面", "1213版本", "FAIL", "未解析到启动版本信息",
                                detail="display startup 回显中未找到 Startup system software。",
                                raw=raw, secs=time.time() - t)))
        elif len(set(vals)) == 1:
            recs.append(emit(mk(env, "UBC平面", "1213版本", "PASS", f"版本 {vals[0]}（三处一致）",
                                detail="Configured / Startup / Next startup 三处版本号一致。",
                                raw=raw, secs=time.time() - t, value=vals[0])))
        else:
            detail = "\n".join(f"{k}: {v}" for k, v in got.items())
            recs.append(emit(mk(env, "UBC平面", "1213版本", "FAIL", "三处启动版本不一致",
                                detail=detail, raw=raw, secs=time.time() - t)))
    except Exception as e:
        recs.append(emit(mk(env, "UBC平面", "1213版本", "ERROR", f"查询失败：{short_err(e)}",
                            secs=time.time() - t)))

    # ---- 端口表（CRC + down 共用一次采集）
    t = time.time()
    intb_err = ""
    try:
        if opts.reset_counters:
            sess.run_cap("reset interface counters", 25)
            time.sleep(1.5)
        raw_intb = sess.run_cap("display interface brief", 22)
    except Exception as e:
        intb_err = short_err(e)
        cb("log", f"[{env.name}] 端口表查询失败：{intb_err}")

    ports = parse_int_brief(raw_intb) if raw_intb else []

    if intb_err or not ports:
        for item in ("CRC误码率", "是否有端口down"):
            recs.append(emit(mk(env, "UBC平面", item, "ERROR",
                                f"端口表查询失败：{intb_err or '未解析到端口数据'}",
                                raw=raw_intb, secs=time.time() - t)))
    else:
        bad_crc = [(p, e) for p, _phy, _pr, e, _o in ports if e is not None and e > CRC_THRESHOLD]
        if bad_crc:
            bad_crc.sort(key=lambda x: -x[1])
            names = "、".join(f"{p}({e})" for p, e in bad_crc[:10])
            more = "" if len(bad_crc) <= 10 else f" 等 {len(bad_crc)} 个端口"
            recs.append(emit(mk(env, "UBC平面", "CRC误码率", "FAIL",
                                f"{len(bad_crc)} 个端口 inErrors > {CRC_THRESHOLD}",
                                detail=f"端口：{names}{more}\n判定门限：inErrors > {CRC_THRESHOLD}",
                                raw=raw_intb, secs=time.time() - t)))
        else:
            recs.append(emit(mk(env, "UBC平面", "CRC误码率", "PASS",
                                f"全部 {len(ports)} 个端口 inErrors ≤ {CRC_THRESHOLD}",
                                detail=f"共统计 {len(ports)} 个端口，未发现 inErrors > {CRC_THRESHOLD} 的端口。",
                                raw=raw_intb, secs=time.time() - t)))

        bad_down = [p for p, _phy, pr, _e, _o in ports
                    if pr.startswith("down") or pr in ("^down", "*down")
                    if p.lower() not in BASELINE_DOWN]
        if bad_down:
            recs.append(emit(mk(env, "UBC平面", "是否有端口down", "FAIL",
                                f"{len(bad_down)} 个非基线端口 down",
                                detail="端口：" + "、".join(bad_down[:20]) +
                                       ("" if len(bad_down) <= 20 else f" 等 {len(bad_down)} 个") +
                                       "\n基线端口：400GUB1/17/9、400GUB1/18/9、MEth0/0/1 允许 down。",
                                raw=raw_intb, secs=time.time() - t)))
        else:
            recs.append(emit(mk(env, "UBC平面", "是否有端口down", "PASS",
                                "除基线端口外无端口 down",
                                detail="全部端口 Protocol 正常，基线 down 端口（400GUB1/17/9、"
                                       "400GUB1/18/9、MEth0/0/1）已按规则排除。",
                                raw=raw_intb, secs=time.time() - t)))

    # ---- 降 lane
    t = time.time()
    try:
        raw_info = sess.run_cap("display interface info", 22)
        lanes = parse_int_info(raw_info)
        up_names = {p.lower() for p, phy, pr, _e, _o in ports
                    if phy.startswith("up") and pr.startswith("up")} if ports else None
        mism = [(p, r, real) for p, r, real in lanes if r != real]
        if up_names is not None:
            mism_online = [m for m in mism if m[0].lower() in up_names]
            skipped_down = len(mism) - len(mism_online)
        else:
            mism_online, skipped_down = mism, 0
        if not lanes:
            recs.append(emit(mk(env, "UBC平面", "是否有降lane", "FAIL", "未解析到 lane 信息",
                                detail="display interface info 回显中未找到 "
                                       "running-lane-num / real-lane-num 数据。",
                                raw=raw_info, secs=time.time() - t)))
        elif mism_online:
            recs.append(emit(mk(env, "UBC平面", "是否有降lane", "FAIL",
                                f"{len(mism_online)} 个在线端口降lane",
                                detail="端口（running / real）：" +
                                       "、".join(f"{p}({r}/{real})" for p, r, real in mism_online[:20]) +
                                       ("" if len(mism_online) <= 20 else f" 等 {len(mism_online)} 个"),
                                raw=raw_info, secs=time.time() - t)))
        else:
            extra = f"；已忽略 {skipped_down} 个 down 端口的 0 lane 记录" if skipped_down else ""
            recs.append(emit(mk(env, "UBC平面", "是否有降lane", "PASS",
                                f"在线端口未发现降lane{extra}",
                                detail=f"共检查 {len(lanes)} 个端口，在线端口的 running-lane-num 与 "
                                       f"real-lane-num 均一致。",
                                raw=raw_info, secs=time.time() - t)))
    except Exception as e:
        recs.append(emit(mk(env, "UBC平面", "是否有降lane", "ERROR", f"查询失败：{short_err(e)}",
                            secs=time.time() - t)))
    finally:
        sess.close()
    return recs


def rec_sort_key(r):
    return (PLANE_ORDER.index(r.plane) if r.plane in PLANE_ORDER else 9,
            list(RULE_INFO).index((r.plane, r.item))
            if (r.plane, r.item) in RULE_INFO else 9)


def inspect_env(env: Env, opts: Options, cb) -> list:
    cb("env_start", env)
    t0 = time.time()
    recs = []
    with ThreadPoolExecutor(max_workers=2) as ex:
        f_os = ex.submit(check_os, env, opts, cb)
        f_sw = ex.submit(check_switch, env, opts, cb)
        for f in (f_os, f_sw):
            try:
                recs.extend(f.result())
            except Exception as e:
                cb("log", f"[{env.name}] 巡检异常：{short_err(e)}\n{traceback.format_exc()}")
    recs.sort(key=rec_sort_key)
    cb("env_done", (env, recs, time.time() - t0))
    return recs


def run_inspection(envs, opts, cb):
    """多设备并发：每台设备拆成「OS + 参数面」与「UBC 平面」两个任务，统一进一个线程池。

    设备多时（几十台）也能在 1 分钟内出结果；并发数由 opts.jobs 控制。
    """
    cb("start", envs)
    opts.deadline = time.time() + opts.total_timeout
    t0 = time.time()
    all_recs = []
    if not envs:
        cb("done", ([], 0.0))
        return []

    jobs = max(1, int(getattr(opts, "jobs", DEFAULT_JOBS) or DEFAULT_JOBS))
    jobs = min(jobs, max(2, len(envs) * 2))
    pending = {e.name: [2, [], time.time()] for e in envs}
    cb("log", f"并发巡检：{len(envs)} 台设备 / {len(envs) * 2} 个任务，并发数 {jobs}")

    def on_task(env, part, recs, ok=True):
        all_recs.extend(recs)
        st = pending[env.name]
        st[1].extend(recs)
        st[0] -= 1
        if st[0] <= 0:
            cb("env_done", (env, sorted(st[1], key=rec_sort_key), time.time() - st[2]))

    with ThreadPoolExecutor(max_workers=jobs) as ex:
        futs = {}
        for e in envs:
            futs[ex.submit(check_os, e, opts, cb)] = (e, "通用信息/参数面")
            futs[ex.submit(check_switch, e, opts, cb)] = (e, "UBC平面")
        for f in as_completed(futs):
            env, part = futs[f]
            try:
                recs = f.result()
            except Exception as e:
                cb("log", f"[{env.name}] {part} 巡检线程异常：{short_err(e)}")
                recs = []
            on_task(env, part, recs)

    # 附加：多设备驱动/固件版本一致性
    hdk = {}
    for r in all_recs:
        if r.item == "HDK版本" and r.status == "PASS" and "/" in r.summary:
            hdk.setdefault(r.summary, []).append(r.device)
    if len(hdk) > 1:
        detail = "\n".join(f"{'、'.join(d)}：{v}" for v, d in hdk.items())
        all_recs.append(Record(device="全部设备", plane="通用信息", item="版本一致性", status="WARN",
                               summary=f"驱动/固件版本存在 {len(hdk)} 种组合，请确认是否符合预期",
                               detail=detail, cmd="-", secs=0.0, os_ip="—", sw_ip=""))
    order = {e.name: n for n, e in enumerate(envs)}
    all_recs.sort(key=lambda r: (order.get(r.device, 99),) + rec_sort_key(r))
    cb("done", (all_recs, time.time() - t0))
    return all_recs


# ---------------------------------------------------------------- 总览矩阵
def overview_cell(rec):
    """总览单元格文本：版本类显示版本号，其余显示 OK / NOK。"""
    if rec is None:
        return "—"
    if rec.status == "PASS":
        return rec.value or "OK"
    if rec.status == "FAIL":
        return "NOK"
    if rec.status == "ERROR":
        return "失败"
    if rec.status == "WARN":
        return "警告"
    return "—"


def find_record(records, device, plane, item):
    for r in records:
        if r.device == device and r.plane == plane and r.item == item:
            return r
    return None


def plane_record(env, records):
    """该设备参数面对应的检查记录（按组网类型选 1825 / UboE）"""
    info = PLANE_INFO.get(env.plane)
    if not info:
        return None
    return find_record(records, env.name, info[0], info[1])


def overview_entry(env, col, records):
    """-> (展示文本, 状态, Record|None)，参数面列按组网类型展示 1825 / UboE 结果"""
    plane, item, typ = col
    if typ == "plane":
        if not env.plane:
            return ("未配置", "SKIP", None)
        rec = plane_record(env, records)
        label = env.plane_title()
        if rec is None:
            return (f"{label} —", "SKIP", None)
        txt = {"PASS": "OK", "FAIL": "NOK", "ERROR": "失败",
               "WARN": "警告"}.get(rec.status, "—")
        return (f"{label} {txt}", rec.status, rec)
    rec = find_record(records, env.name, plane, item)
    return (overview_cell(rec), (rec.status if rec else "SKIP"), rec)


def overview_rows(envs, records):
    """[(env, [(文本, 状态, Record|None), ...]), ...]，列顺序同 OVERVIEW_COLUMNS。"""
    rows = []
    for e in envs:
        rows.append((e, [overview_entry(e, c, records) for c in OVERVIEW_COLUMNS]))
    return rows


def overview_records(records):
    """与 overview_rows 对应的 Record 矩阵，用于取状态着色/详情。"""
    return records


# ---------------------------------------------------------------- 环境文件
def read_env_xlsx(path: str):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        raise ValueError("环境信息表为空")

    header = [str(c or "").strip() for c in rows[0]]
    idx = {"name": None, "os_ip": None, "os_auth": None, "sw_ip": None, "sw_auth": None,
           "plane": None}
    for i, h in enumerate(header):
        hl = h.lower()
        if not h:
            continue
        if "参数面" in h or "组网" in h:
            if idx["plane"] is None:
                idx["plane"] = i
        elif ("1213" in h) or ("前台" in h):
            if "ip" in hl and idx["sw_ip"] is None:
                idx["sw_ip"] = i
            elif ("账号" in h or "密码" in h or "pass" in hl) and idx["sw_auth"] is None:
                idx["sw_auth"] = i
        elif "ip" in hl and idx["os_ip"] is None:
            idx["os_ip"] = i
        elif ("账号" in h or "密码" in h or "pass" in hl) and idx["os_auth"] is None:
            idx["os_auth"] = i
        elif ("序号" in h or "设备" in h or "名称" in h) and idx["name"] is None:
            idx["name"] = i

    if idx["os_ip"] is None and idx["sw_ip"] is None:
        raise ValueError("未识别到 os_ip / 1213前台_ip 列，请检查表头")

    def cell(r, key):
        i = idx[key]
        if i is None or i >= len(r) or r[i] is None:
            return ""
        return str(r[i]).strip()

    def plane_of(v: str) -> str:
        s = (v or "").strip().lower().replace(" ", "")
        if "1825" in s:
            return "1825"
        if "uboe" in s or s.startswith("ubo"):
            return "uboe"
        return ""

    envs = []
    for n, r in enumerate(rows[1:], start=1):
        os_ip, sw_ip = cell(r, "os_ip"), cell(r, "sw_ip")
        if not os_ip and not sw_ip:
            continue
        os_user, _, os_pwd = cell(r, "os_auth").partition("/")
        sw_user, _, sw_pwd = cell(r, "sw_auth").partition("/")
        if not os_user and os_ip:
            os_user = "root"
        if not sw_user and sw_ip:
            sw_user = "huawei"
        envs.append(Env(name=cell(r, "name") or f"设备{n}", os_ip=os_ip,
                        os_user=os_user, os_pwd=os_pwd, sw_ip=sw_ip,
                        sw_user=sw_user, sw_pwd=sw_pwd,
                        plane=plane_of(cell(r, "plane"))))
    if not envs:
        raise ValueError("未读取到有效的设备行")
    return envs


# ---------------------------------------------------------------- 导出
def export_xlsx(path, envs, records, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    navy = "1F3A5F"
    thin = Side(style="thin", color="D5DBE3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def fill_of(status):
        m = STATUS_META.get(status, STATUS_META["SKIP"])
        return PatternFill("solid", fgColor=m["bg"].lstrip("#"))

    def font_of(status, bold=True):
        m = STATUS_META.get(status, STATUS_META["SKIP"])
        return Font(bold=bold, color=m["fg"].lstrip("#"))

    # ---------------- 总览矩阵：设备为行，检查项为列
    ws = wb.active
    ws.title = "巡检总览"
    ws.sheet_view.showGridLines = False
    ncol = 3 + len(OVERVIEW_COLUMNS) + 1
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(1, 1, f"{APP_NAME} · 巡检总览")
    c.font = Font(size=18, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=navy)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 42

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    ws.cell(2, 1, meta.get("input", "")).font = Font(size=9, color="6B7785")

    ws.cell(4, 1, "巡检时间").font = Font(bold=True, color="4A5568")
    ws.cell(4, 2, meta.get("time", ""))
    ws.cell(4, 4, "巡检用时").font = Font(bold=True, color="4A5568")
    ws.cell(4, 5, f"{meta.get('secs', 0):.1f} 秒")
    ws.cell(4, 7, "设备数量").font = Font(bold=True, color="4A5568")
    ws.cell(4, 8, f"{len(envs)} 台")

    hdr = ["设备", "OS IP", "1213 IP"] + [i for _p, i, _t in OVERVIEW_COLUMNS] + ["结论"]
    row0 = 6
    for j, h in enumerate(hdr, 1):
        cell = ws.cell(row0, j, h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=navy)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[row0].height = 32

    r = row0
    for env, cells in overview_rows(envs, records):
        r += 1
        vals = [env.name, env.os_ip, env.sw_ip] + [t for t, _s, _r in cells]
        fails = 0
        for j, v in enumerate(vals, 1):
            cell = ws.cell(r, j, v)
            cell.border = border
            cell.alignment = Alignment(horizontal="left" if j == 1 else "center",
                                       vertical="center", wrap_text=j in (4, 7))
            if j > 3 and j <= 3 + len(OVERVIEW_COLUMNS):
                st = cells[j - 4][1]
                if st in ("FAIL", "ERROR"):
                    fails += 1
                cell.fill = fill_of(st)
                cell.font = font_of(st, bold=(st != "PASS"))
        verdict = "存在异常" if fails else "正常"
        vc = ws.cell(r, ncol, verdict)
        vc.border = border
        vc.alignment = Alignment(horizontal="center", vertical="center")
        vc.font = Font(bold=True, color="B42318" if fails else "0F6B36")
        ws.row_dimensions[r].height = 34

    # 版本一致性等全局提示
    notes = [x for x in records if x.item == "版本一致性"]
    if notes:
        r += 2
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        cell = ws.cell(r, 1, "提示：" + "；".join(
            n.summary + "（" + n.detail.replace("\n", "；") + "）" for n in notes))
        cell.fill = fill_of("WARN")
        cell.font = font_of("WARN", bold=False)
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[r].height = 30

    widths = [12, 17, 17, 24, 12, 12, 33, 12, 14, 15, 16, 10]
    for i, w in enumerate(widths[:ncol], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ---------------- 明细
    ws2 = wb.create_sheet("检查明细")
    headers = ["序号", "设备", "OS IP", "1213 IP", "平面", "检查项", "状态",
               "结论", "详情", "命令", "耗时(s)"]
    widths = [6, 12, 16, 16, 10, 16, 8, 46, 52, 40, 9]
    for j, h in enumerate(headers, 1):
        cell = ws2.cell(1, j, h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=navy)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws2.row_dimensions[1].height = 26
    for i, rec in enumerate(records, 1):
        m = STATUS_META.get(rec.status, STATUS_META["SKIP"])
        vals = [i, rec.device, rec.os_ip, rec.sw_ip, rec.plane, rec.item,
                m["label"], rec.summary, rec.detail, rec.cmd, rec.secs]
        for j, v in enumerate(vals, 1):
            cell = ws2.cell(i + 1, j, v)
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if j in (1, 5, 7, 11) else "left",
                                       vertical="top", wrap_text=j in (8, 9, 10))
            if j == 7:
                cell.fill = fill_of(rec.status)
                cell.font = Font(bold=True, color=m["fg"].lstrip("#"))
    for j, w in enumerate(widths, 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:K{max(1, len(records) + 1)}"

    # ---------------- 原始回显
    ws3 = wb.create_sheet("原始回显")
    for j, h in enumerate(["设备", "平面", "检查项", "命令", "回显"], 1):
        cell = ws3.cell(1, j, h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=navy)
        cell.alignment = Alignment(horizontal="center")
    for i, rec in enumerate(records, 2):
        ws3.cell(i, 1, rec.device)
        ws3.cell(i, 2, rec.plane)
        ws3.cell(i, 3, rec.item)
        ws3.cell(i, 4, rec.cmd).alignment = Alignment(wrap_text=True, vertical="top")
        cell = ws3.cell(i, 5, rec.raw)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.font = Font(name="Consolas", size=8)
    for j, w in enumerate([12, 10, 16, 38, 110], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A2"

    wb.save(path)
    return path


def export_html(path, envs, records, meta):
    esc = html.escape
    by_status = {}
    for rec in records:
        by_status[rec.status] = by_status.get(rec.status, 0) + 1

    def cls(status):
        return {"PASS": "ok", "FAIL": "nok", "ERROR": "nok",
                "WARN": "warn", "SKIP": "skip"}.get(status, "skip")

    # ---- 总览矩阵
    ov_head = "".join(f"<th>{esc(i)}</th>" for _p, i, _t in OVERVIEW_COLUMNS)
    ov_rows = []
    for env, cells in overview_rows(envs, records):
        tds = []
        for (text, st, rec) in cells:
            title = f"{rec.summary}" if rec is not None else text
            tds.append(f'<td class="ovc {cls(st)}" title="{esc(title)}">{esc(text)}</td>')
        fails = sum(1 for rec in records
                    if rec.device == env.name and rec.status in ("FAIL", "ERROR"))
        verdict = ('<span class="bad">存在异常</span>' if fails
                   else '<span class="good">正常</span>')
        ptag = env.plane_title()
        ptxt = (f'<span class="ptag">{esc(ptag)}</span>' if ptag
                else '<span class="ptag none">未配置</span>')
        ov_rows.append(
            f'<tr data-device="{esc(env.name)}">'
            f'<td class="ovdev"><b>{esc(env.name)}</b>{ptxt}'
            f'<div class="sub">{esc(env.os_ip)} / {esc(env.sw_ip)}</div></td>'
            f'{"".join(tds)}<td class="ovv">{verdict}</td></tr>')

    notes = [x for x in records if x.item == "版本一致性"]
    note_html = ""
    if notes:
        note_html = ('<div class="note">⚠ ' + "；".join(
            esc(n.summary) + "（" + esc(n.detail).replace("\n", "；") + "）" for n in notes)
            + "</div>")

    # ---- 明细
    rows = []
    for i, rec in enumerate(records, 1):
        m = STATUS_META.get(rec.status, STATUS_META["SKIP"])
        raw_block = ""
        if rec.raw:
            raw_block = (f"<details><summary>查看原始回显</summary>"
                         f"<pre>{esc(rec.raw[:20000])}</pre></details>")
        rows.append(f"""
        <tr data-status="{rec.status}" data-device="{esc(rec.device)}">
          <td class="idx">{i}</td>
          <td>{esc(rec.device)}</td>
          <td class="mono">{esc(rec.os_ip)}<br><span class="sub">{esc(rec.sw_ip)}</span></td>
          <td>{esc(rec.plane)}</td>
          <td class="item">{esc(rec.item)}</td>
          <td><span class="pill" style="color:{m['fg']};background:{m['bg']}">
              <i style="background:{m['dot']}"></i>{m['label']}</span></td>
          <td class="sum">{esc(rec.summary)}
              <div class="detail">{esc(rec.detail)}</div>{raw_block}</td>
          <td class="mono small">{esc(rec.cmd)}</td>
          <td class="num">{rec.secs:.1f}</td>
        </tr>""")

    device_cards = []
    for env in envs:
        rs = [rec for rec in records if rec.device == env.name]
        f = sum(1 for rec in rs if rec.status in ("FAIL", "ERROR"))
        p = sum(1 for rec in rs if rec.status == "PASS")
        device_cards.append(
            f"<div class='dcard'><div class='dname'>{esc(env.name)}</div>"
            f"<div class='dip'>{esc(env.os_ip)} · {esc(env.sw_ip)}</div>"
            f"<div class='dstat'><b class='{'bad' if f else 'good'}'>"
            f"{'存在 ' + str(f) + ' 项异常' if f else '全部正常'}</b>"
            f"<span>正常 {p} 项</span></div></div>")

    device_options = "".join(f'<option value="{esc(e.name)}">{esc(e.name)}</option>' for e in envs)

    doc = f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{APP_NAME} {APP_TAG} 报告 · {esc(meta.get('time',''))}</title>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:"Microsoft YaHei UI","PingFang SC",Segoe UI,sans-serif;background:#f2f5f9;color:#1a2433;font-size:13px}}
.hero{{background:linear-gradient(120deg,#16324f,#1f4d7a);color:#fff;padding:26px 34px 30px}}
.hero h1{{font-size:21px;font-weight:600;letter-spacing:.5px}}
.hero .meta{{margin-top:8px;font-size:12px;color:#b9cde2}}
.chips{{display:flex;gap:14px;margin:-22px 34px 0;flex-wrap:wrap}}
.chip{{background:#fff;border-radius:10px;padding:14px 20px;box-shadow:0 4px 14px rgba(20,45,75,.08);min-width:120px}}
.chip .k{{font-size:11px;color:#6b7c93;letter-spacing:.5px}}
.chip .v{{font-size:22px;font-weight:600;margin-top:4px}}
.sec{{margin:22px 34px 8px;font-size:14px;font-weight:600;color:#1f3a5f}}
.sec small{{font-weight:400;color:#8b98aa;margin-left:8px;font-size:12px}}
.wrap{{margin:0 34px;background:#fff;border-radius:12px;box-shadow:0 4px 18px rgba(20,45,75,.07);overflow:auto}}
table{{width:100%;border-collapse:collapse}}
thead th{{background:#f7f9fc;color:#4a5a70;font-weight:600;font-size:12px;text-align:left;padding:11px 12px;border-bottom:1px solid #e4eaf2;white-space:nowrap}}
td{{padding:10px 12px;border-bottom:1px solid #eef2f7;vertical-align:middle}}
tr:hover td{{background:#fbfcfe}}
.ovc{{text-align:center;font-weight:600;font-size:12px;border-left:1px solid #eef2f7}}
.ovc.ok{{color:#0f6b36;background:#e8f6ed}}
.ovc.nok{{color:#b42318;background:#fdecea}}
.ovc.warn{{color:#8a5300;background:#fff6e2}}
.ovc.skip{{color:#8b98aa;background:#f7f8fa}}
.ovdev{{min-width:150px}}
.ovv{{text-align:center;font-size:12px}}
.note{{margin:12px 34px 0;background:#fff6e2;color:#8a5300;border-left:3px solid #e0a300;padding:10px 14px;border-radius:6px;font-size:12px}}
.toolbar{{display:flex;gap:10px;align-items:center;margin:12px 34px 10px;flex-wrap:wrap}}
.btn{{border:1px solid #d5dde8;background:#fff;border-radius:7px;padding:6px 14px;cursor:pointer;font-size:12px}}
.btn.on{{background:#1f3a5f;color:#fff;border-color:#1f3a5f}}
select,input.search{{border:1px solid #d5dde8;border-radius:7px;padding:7px 10px;font-size:12px;outline:none;background:#fff}}
input.search{{width:220px}}
.idx{{color:#98a4b5;width:44px}}.num{{text-align:right;color:#6b7c93}}
.mono{{font-family:Consolas,"Courier New",monospace;font-size:11.5px}}
.small{{font-size:11px;color:#7b8798;max-width:230px}}
.sub{{color:#9aa7b8;font-size:11px;font-weight:400}}
.ptag{{display:inline-block;margin-left:6px;padding:1px 6px;border-radius:4px;
 background:#eaf1fe;color:#1d4ed8;font-size:10px;font-weight:600;vertical-align:middle}}
.ptag.none{{background:#f2f4f7;color:#8a96a8}}
.item{{font-weight:600;white-space:nowrap}}
.sum{{max-width:520px}}.detail{{color:#5b6b80;font-size:12px;margin-top:4px;white-space:pre-wrap}}
.pill{{display:inline-flex;align-items:center;gap:6px;padding:3px 10px;border-radius:20px;font-size:12px;white-space:nowrap}}
.pill i{{width:6px;height:6px;border-radius:50%;display:inline-block}}
details{{margin-top:6px}}summary{{cursor:pointer;color:#1f5f9e;font-size:12px}}
pre{{background:#0f1c2b;color:#cfe1f2;padding:12px;border-radius:8px;overflow:auto;max-height:340px;font-size:11px;line-height:1.5;margin-top:6px}}
footer{{color:#8b98aa;font-size:11px;text-align:center;padding:22px 0 26px}}
@media print{{.toolbar{{display:none}}}}
</style></head><body>
<div class="hero">
  <h1>{APP_NAME} {APP_TAG} · 巡检报告</h1>
  <div class="meta">巡检时间 {esc(meta.get('time',''))} &nbsp;·&nbsp; 用时 {meta.get('secs',0):.1f} 秒
   &nbsp;·&nbsp; 设备 {len(envs)} 台 &nbsp;·&nbsp; 规则来源：每日任务及进展.xlsx / 环境静态检测</div>
</div>
<div class="chips">
  <div class="chip"><div class="k">检查项</div><div class="v">{len(records)}</div></div>
  <div class="chip"><div class="k">正常</div><div class="v" style="color:#0f6b36">{by_status.get('PASS',0)}</div></div>
  <div class="chip"><div class="k">异常</div><div class="v" style="color:#b42318">{by_status.get('FAIL',0)+by_status.get('ERROR',0)}</div></div>
  <div class="chip"><div class="k">警告</div><div class="v" style="color:#8a5300">{by_status.get('WARN',0)}</div></div>
</div>
<div class="dcards" style="display:none">{''.join(device_cards)}</div>

<div class="sec">巡检总览<small>设备为行，检查项为列；版本类显示版本号，其余 OK / NOK</small></div>
<div class="wrap"><table id="ov">
<thead><tr><th>设备</th>{ov_head}<th>结论</th></tr></thead>
<tbody>{''.join(ov_rows)}</tbody></table></div>
{note_html}

<div class="sec">检查明细<small>支持按设备、状态、关键字筛选</small></div>
<div class="toolbar">
  <select id="dev"><option value="">全部设备</option>{device_options}</select>
  <button class="btn on" data-f="all">全部</button>
  <button class="btn" data-f="bad">仅异常</button>
  <button class="btn" data-f="PASS">仅正常</button>
  <input class="search" id="q" placeholder="搜索设备 / 检查项 / 结论">
  <span style="color:#8b98aa;font-size:12px" id="cnt"></span>
</div>
<div class="wrap"><table id="t">
<thead><tr><th>#</th><th>设备</th><th>IP</th><th>平面</th><th>检查项</th><th>状态</th>
<th>结论 / 详情</th><th>命令</th><th>耗时(s)</th></tr></thead>
<tbody>{''.join(rows)}</tbody></table></div>
<footer>{APP_NAME} {APP_TAG} · 报告生成于 {esc(meta.get('time',''))}</footer>
<script>
const rows=[...document.querySelectorAll('#t tbody tr')];
const ovrows=[...document.querySelectorAll('#ov tbody tr')];
const q=document.getElementById('q'), dev=document.getElementById('dev'), cnt=document.getElementById('cnt');
let filter='all';
function apply(){{
  const kw=q.value.trim().toLowerCase(), d=dev.value; let n=0;
  rows.forEach(tr=>{{
    const st=tr.dataset.status;
    let ok=(filter==='all')||(filter==='bad'?['FAIL','ERROR','WARN'].includes(st):st===filter);
    if(ok&&d) ok=tr.dataset.device===d;
    if(ok&&kw) ok=tr.innerText.toLowerCase().includes(kw);
    tr.style.display=ok?'':'none'; if(ok)n++;
  }});
  ovrows.forEach(tr=>{{ tr.style.display=(!d||tr.dataset.device===d)?'':'none'; }});
  cnt.textContent='显示 '+n+' / '+rows.length+' 项';
}}
document.querySelectorAll('.btn').forEach(b=>b.onclick=()=>{{
  document.querySelectorAll('.btn').forEach(x=>x.classList.remove('on'));
  b.classList.add('on'); filter=b.dataset.f; apply();}});
q.oninput=apply; dev.onchange=apply; apply();
</script></body></html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(doc)
    return path


# ---------------------------------------------------------------- 配置 / 路径
def base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def resource_path(name):
    return os.path.join(getattr(sys, "_MEIPASS", base_dir()), name)


def default_input_path():
    cands = []
    for name in ("待巡检环境信息_V4.xlsx", "待巡检环境信息_V3.xlsx",
                 "待巡检环境信息(1).xlsx", DEFAULT_XLSX_NAME):
        cands.append(os.path.join(base_dir(), name))
        cands.append(os.path.join(os.path.dirname(base_dir()), name))
    cands.append(r"D:\责任田看护\26年重点工作\版本测试\环境巡检工具\待巡检环境信息(1).xlsx")
    cands.append(r"D:\责任田看护\26年重点工作\版本测试\环境巡检工具\待巡检环境信息.xlsx")
    for c in cands:
        if os.path.exists(c):
            return c
    return cands[0]


def fmt_secs(s):
    return f"{s:.1f} 秒" if s < 60 else f"{s/60:.1f} 分钟"


# ---------------------------------------------------------------- 图形界面
UI = "Microsoft YaHei UI"
BG = "#F2F5F9"
CARD = "#FFFFFF"
LINE = "#E3E8F1"
LINE_SOFT = "#F0F3F8"
INK = "#141B26"
TEXT_SUB = "#4B5A6E"
TEXT_MUTED = "#8A96A8"
BRAND = "#12395F"
ACCENT = "#2563EB"
ACCENT_DARK = "#1D4ED8"
NAVY = BRAND
MUTED = TEXT_MUTED
ROW_ALT = "#FAFBFD"
PILL = {
    "PASS": ("#E9F8F0", "#067647"),
    "FAIL": ("#FEECEB", "#B42318"),
    "ERROR": ("#FEECEB", "#B42318"),
    "WARN": ("#FFF6E5", "#B54708"),
    "SKIP": ("#F2F4F7", "#667085"),
}
# 总览矩阵：逻辑像素基准宽度 / 弹性权重 / 最小宽度（全部按 DPI 缩放后再用）
OV_BASE_W = [265, 164, 70, 74, 190, 86, 100, 104, 132, 78]
OV_WEIGHT = [15, 17, 8, 8, 19, 9, 10, 11, 13, 9]
OV_MIN_W = [60, 60, 32, 34, 64, 36, 40, 42, 62, 38]
OV_HEADERS = ["设备", "HDK版本", "NPU告警", "rootinfo", "1213版本",
              "CRC误码率", "是否有降lane", "是否有端口down", "参数面平台检查", "结论"]
OV_CENTER = {2, 3, 5, 6, 7, 8, 9}
OV_BANDS = ((1, 3, "通用信息"), (4, 7, "UBC平面"), (8, 8, "参数面"))
# 总览“结论”筛选
OV_RESULT_ALL = "全部"
OV_RESULT_FILTERS = (OV_RESULT_ALL, "仅异常", "仅正常")


def enable_dpi_awareness():
    """让窗口按物理像素渲染，避免系统位图拉伸导致字体发虚"""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        # 2 = PROCESS_PER_MONITOR_DPI_AWARE（Win8.1+），失败再退回系统级
        if ctypes.windll.shcore.SetProcessDpiAwareness(2) != 0:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        try:
            import ctypes
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


class App:
    def __init__(self, root):
        import tkinter as tk
        from tkinter import ttk
        self.tk, self.ttk = tk, ttk
        self.root = root
        self.records = []
        self.envs = []
        self.q = queue.Queue()
        self.running = False
        self.t_start = 0.0
        self.input_path = default_input_path()
        self.current_tab = 0
        self._log_open = False
        self._ov_fit_items = []
        self._ov_cells = {}
        self._ov_key = None
        self._ov_pending = []
        self._render_timer = None
        self._fit_pending = False
        self._fit_sig = None
        self._apply_style()
        self._build()
        self.root.bind_all("<MouseWheel>", self._wheel, add="+")
        self.root.after(80, self._pump)

    # ------------------------------------------------------------ 尺寸换算
    def P(self, v):
        """逻辑像素 -> 当前 DPI 下的实际像素"""
        return max(1, int(round(v * self.sf)))

    def _apply_style(self):
        tk, ttk = self.tk, self.ttk
        root = self.root

        try:
            dpi = float(root.winfo_fpixels("1i"))
        except Exception:
            dpi = 96.0
        if dpi < 72:
            dpi = 96.0
        forced = os.environ.get("DSH_UI_SCALE", "").strip()
        if forced:
            try:
                dpi = 96.0 * float(forced)
            except ValueError:
                pass
        self.dpi = dpi
        self.sf = max(1.0, dpi / 96.0)
        # 字体按点(pt)给，配合 tk scaling 随 DPI 自动放大，保持清晰
        root.tk.call("tk", "scaling", dpi / 72.0)

        root.title(f"{APP_NAME} {APP_TAG}")
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        want_w, want_h = self.P(1420), self.P(864)
        w = max(self.P(940), min(want_w, sw - self.P(40)))
        h = max(self.P(600), min(want_h, sh - self.P(90)))
        root.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 2)}")
        root.minsize(min(self.P(1000), sw - self.P(24)),
                     min(self.P(660), sh - self.P(70)))
        root.configure(bg=BG)
        try:
            ico = resource_path("icon.ico")
            if os.path.exists(ico):
                root.iconbitmap(ico)
        except Exception:
            pass

        st = ttk.Style(root)
        try:
            st.theme_use("clam")
        except Exception:
            pass
        st.configure(".", font=(UI, 9), background=CARD, foreground=INK)
        st.configure("Treeview", background=CARD, fieldbackground=CARD, borderwidth=0,
                     rowheight=self.P(24), font=(UI, 8))
        st.configure("Treeview.Heading", background="#F7F9FC", foreground=TEXT_SUB,
                     relief="flat", borderwidth=0, font=(UI, 8, "bold"),
                     padding=(self.P(8), self.P(5)))
        st.map("Treeview.Heading", background=[("active", "#EFF3FA")])
        st.map("Treeview", background=[("selected", "#E9F1FE")],
               foreground=[("selected", INK)])
        st.configure("TCombobox", padding=(self.P(7), self.P(3)), borderwidth=1,
                     relief="flat", fieldbackground="#F5F7FB", background="#F5F7FB",
                     arrowcolor=TEXT_SUB)
        st.map("TCombobox", fieldbackground=[("readonly", "#F5F7FB")],
               selectbackground=[("readonly", "#F5F7FB")],
               selectforeground=[("readonly", INK)])
        st.configure("Thin.Horizontal.TProgressbar", troughcolor="#ECF0F6",
                     background=ACCENT, thickness=self.P(4), borderwidth=0)
        st.configure("Vertical.TScrollbar", background="#D9E0EB", troughcolor=CARD,
                     borderwidth=0, arrowsize=self.P(11), relief="flat")

    def _btn(self, parent, text, cmd, kind="ghost", width=0):
        tk = self.tk
        palette = {
            "primary": (ACCENT, "#FFFFFF", ACCENT_DARK),
            "ghost":   ("#F4F6FB", TEXT_SUB, "#E9EEF7"),
            "plain":   (CARD, TEXT_SUB, "#F1F5FA"),
        }
        bg, fg, hover = palette[kind]
        b = tk.Button(parent, text=text, command=cmd, relief="flat", bd=0, bg=bg, fg=fg,
                      activebackground=hover, activeforeground=fg, highlightthickness=0,
                      cursor="hand2", padx=self.P(12), pady=self.P(5),
                      font=(UI, 9, "bold" if kind == "primary" else "normal"),
                      disabledforeground="#AEB8C6")
        if width:
            b.configure(width=width)

        def on_enter(_e):
            if str(b["state"]) != "disabled":
                b.configure(bg=hover)

        def on_leave(_e):
            if str(b["state"]) != "disabled":
                b.configure(bg=bg)

        b.bind("<Enter>", on_enter)
        b.bind("<Leave>", on_leave)
        return b

    def _field(self, parent, bg="#F5F7FB"):
        tk = self.tk
        return tk.Frame(parent, bg=bg, highlightthickness=1,
                        highlightbackground="#E7ECF5")

    # ------------------------------------------------------------ 布局
    def _build(self):
        self._build_top()
        self._build_toolbar()
        self._build_stats()
        self._build_body()
        self._build_footer()
        self._render_overview()
        # 布局稳定后再对齐一次（DPI 与窗口尺寸都在此之后才确定）
        for delay in (120, 400):
            self.root.after(delay, self._fit_overview)

    def _build_top(self):
        tk = self.tk
        top = tk.Frame(self.root, bg=CARD)
        top.pack(fill="x")
        inner = tk.Frame(top, bg=CARD)
        inner.pack(fill="x", padx=self.P(20), pady=(self.P(10), self.P(9)))

        brand = tk.Frame(inner, bg=CARD)
        brand.pack(side="left")
        d = self.P(30)
        logo = tk.Canvas(brand, width=d, height=d, bg=CARD, highlightthickness=0)
        logo.create_oval(1, 1, d - 1, d - 1, fill=BRAND, outline="")
        logo.create_text(d // 2, d // 2, text="巡", fill="#FFFFFF",
                         font=(UI, max(9, int(12 * self.sf) - 1), "bold"))
        logo.pack(side="left")

        titles = tk.Frame(brand, bg=CARD)
        titles.pack(side="left", padx=self.P(11))
        line = tk.Frame(titles, bg=CARD)
        line.pack(anchor="w")
        tk.Label(line, text=APP_NAME, bg=CARD, fg=INK,
                 font=(UI, 12, "bold")).pack(side="left")
        tk.Label(line, text=APP_TAG, bg="#EAF1FE", fg=ACCENT, font=(UI, 7, "bold"),
                 padx=self.P(6), pady=1).pack(side="left", padx=(self.P(7), 0))
        tk.Label(titles, text="通用信息 · UBC平面 · 参数面  静态检测", bg=CARD, fg=TEXT_MUTED,
                 font=(UI, 8)).pack(anchor="w", pady=(self.P(2), 0))

        self.header_right = tk.Label(inner, text="就绪", bg="#F2F5F9", fg=TEXT_SUB,
                                     font=(UI, 8), padx=self.P(12), pady=self.P(4))
        self.header_right.pack(side="right")

        tk.Frame(self.root, bg=LINE, height=1).pack(fill="x")

    def _build_toolbar(self):
        tk = self.tk
        bar = tk.Frame(self.root, bg=CARD)
        bar.pack(fill="x")
        row = tk.Frame(bar, bg=CARD)
        row.pack(fill="x", padx=self.P(20), pady=(self.P(11), self.P(11)))

        chip = self._field(row)
        chip.pack(side="left", fill="x", expand=True)
        tk.Label(chip, text="环境信息", bg="#F5F7FB", fg=TEXT_MUTED,
                 font=(UI, 8)).pack(side="left", padx=(self.P(12), self.P(10)))
        self.var_path = tk.StringVar(value=self.input_path)
        entry = tk.Entry(chip, textvariable=self.var_path, relief="flat", bd=0,
                         bg="#F5F7FB", fg=INK, font=(UI, 9), insertbackground=INK)
        entry.pack(side="left", fill="x", expand=True, ipady=self.P(6))
        self._btn(chip, "浏览", self._choose_file, "plain", 4).pack(side="left",
                                                                    padx=(self.P(2), self.P(4)))

        right = tk.Frame(row, bg=CARD)
        right.pack(side="left", padx=(self.P(12), 0))

        self.var_reset = tk.BooleanVar(value=True)
        tk.Checkbutton(right, text="先清零端口计数", variable=self.var_reset,
                       bg=CARD, fg=TEXT_SUB, activebackground=CARD, activeforeground=INK,
                       selectcolor=CARD, font=(UI, 8), bd=0, highlightthickness=0,
                       cursor="hand2").pack(side="left", padx=(0, self.P(10)))

        tk.Label(right, text="并发", bg=CARD, fg=TEXT_MUTED,
                 font=(UI, 8)).pack(side="left", padx=(0, self.P(5)))
        self.var_jobs = tk.StringVar(value=str(DEFAULT_JOBS))
        self.cmb_jobs = self.ttk.Combobox(right, textvariable=self.var_jobs, width=4,
                                          state="readonly",
                                          values=["8", "16", "24", "32", "48", "64", "96"])
        self.cmb_jobs.pack(side="left", padx=(0, self.P(12)))

        self.btn_xlsx = self._btn(right, "导出 Excel", self._export_xlsx, "ghost", 8)
        self.btn_xlsx.pack(side="left", padx=(0, self.P(6)))
        self.btn_html = self._btn(right, "导出 HTML", self._export_html, "ghost", 8)
        self.btn_html.pack(side="left", padx=(0, self.P(10)))

        self.btn_run = self._btn(right, "开始巡检", self._start, "primary", 8)
        self.btn_run.pack(side="left")

        tk.Frame(self.root, bg=LINE, height=1).pack(fill="x")

    def _build_stats(self):
        tk = self.tk
        wrap = tk.Frame(self.root, bg=BG)
        wrap.pack(fill="x", padx=self.P(20), pady=self.P(11))
        card = tk.Frame(wrap, bg=CARD, highlightthickness=1, highlightbackground=LINE)
        card.pack(fill="x")
        self.card_vars = {}
        specs = [("设备", "—", INK), ("检查项", "—", INK), ("正常", "—", "#067647"),
                 ("异常", "—", "#B42318"), ("警告", "—", "#B54708"), ("用时", "—", ACCENT)]
        for i, (title, val, color) in enumerate(specs):
            if i:
                tk.Frame(card, bg=LINE_SOFT, width=1).pack(side="left", fill="y",
                                                           pady=self.P(10))
            cell = tk.Frame(card, bg=CARD)
            cell.pack(side="left", fill="both", expand=True)
            v = tk.Label(cell, text=val, bg=CARD, fg=color, font=(UI, 16, "bold"))
            v.pack(anchor="w", padx=self.P(16), pady=(self.P(6), 0))
            tk.Label(cell, text=title, bg=CARD, fg=TEXT_MUTED,
                     font=(UI, 8)).pack(anchor="w", padx=self.P(16), pady=(0, self.P(6)))
            self.card_vars[title] = v

    def _build_body(self):
        tk = self.tk
        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=self.P(20), pady=(0, self.P(11)))
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, minsize=self.P(250), weight=0)
        body.rowconfigure(0, weight=1)
        self._body = body

        card = tk.Frame(body, bg=CARD, highlightthickness=1, highlightbackground=LINE)
        card.grid(row=0, column=0, sticky="nsew")
        side = tk.Frame(body, bg=CARD, highlightthickness=1, highlightbackground=LINE,
                        width=self.P(350))
        side.grid(row=0, column=1, sticky="nsew", padx=(self.P(12), 0))
        side.pack_propagate(False)
        self._side = side
        body.bind("<Configure>", self._fit_side, add="+")

        # ---- 标签栏（右侧带设备筛选）
        tabs = tk.Frame(card, bg=CARD)
        tabs.pack(fill="x", padx=self.P(16), pady=(self.P(9), 0))
        self.tab_labels = {}
        for idx, name in enumerate(("巡检总览", "检查明细")):
            holder = tk.Frame(tabs, bg=CARD)
            holder.pack(side="left", padx=(0, self.P(24)))
            lb = tk.Label(holder, text=name, bg=CARD, fg=TEXT_MUTED, font=(UI, 10),
                          cursor="hand2")
            lb.pack(pady=(self.P(2), self.P(6)))
            ul = tk.Frame(holder, bg=CARD, height=self.P(2))
            ul.pack(fill="x")
            lb.bind("<Button-1>", lambda e, i=idx: self._show_tab(i))
            self.tab_labels[idx] = (lb, ul)

        pick = tk.Frame(tabs, bg=CARD)
        pick.pack(side="right")
        tk.Label(pick, text="设备", bg=CARD, fg=TEXT_MUTED,
                 font=(UI, 8)).pack(side="left", padx=(0, self.P(7)))
        self.var_device = tk.StringVar(value="全部设备")
        self.cmb_device = self.ttk.Combobox(pick, textvariable=self.var_device, width=12,
                                            state="readonly", values=["全部设备"])
        self.cmb_device.pack(side="left", pady=(0, self.P(5)))
        self.cmb_device.bind("<<ComboboxSelected>>", lambda e: self._refresh_all())

        tk.Frame(card, bg=LINE_SOFT, height=1).pack(fill="x", padx=self.P(16))

        self.stack = tk.Frame(card, bg=CARD)
        self.stack.pack(fill="both", expand=True)
        self.stack.rowconfigure(0, weight=1)
        self.stack.columnconfigure(0, weight=1)
        # 两页叠放在同一个格子，用 tkraise 切页：只做层级提升，不重建/不重新映射，
        # 设备多时切页也不会卡
        self.tab_overview = tk.Frame(self.stack, bg=CARD)
        self.tab_detail = tk.Frame(self.stack, bg=CARD)
        for f in (self.tab_overview, self.tab_detail):
            f.grid(row=0, column=0, sticky="nsew")
        self.tab_overview.tkraise()
        self._paint_tabs()

        self._build_overview_page()
        self._build_detail_page()
        self._build_side(side)

    def _fit_side(self, _evt=None):
        """详情面板宽度随窗口比例收缩，避免挤掉总览表"""
        try:
            bw = self._body.winfo_width()
        except Exception:
            return
        if bw <= 1:
            return
        want = min(self.P(350), max(self.P(240), int(bw * 0.30)))
        if getattr(self, "_side_w", None) == want:
            return
        self._side_w = want
        self._side.configure(width=want)

    def _build_overview_page(self):
        tk, ttk = self.tk, self.ttk
        info = tk.Frame(self.tab_overview, bg=CARD)
        info.pack(fill="x", padx=self.P(16), pady=(self.P(10), self.P(7)))
        tk.Label(info, text="设备为行、检查项为列；版本类展示版本号，其余展示 OK / NOK；"
                            "参数面按组网类型展示 1825 / UboE 检查结果。点击单元格查看详情，滚轮可上下翻。",
                 bg=CARD, fg=TEXT_MUTED, font=(UI, 8)).pack(side="left")
        self.ov_hint = tk.Label(info, text="", bg=CARD, fg="#B54708", font=(UI, 8))
        self.ov_hint.pack(side="right")

        # 结论筛选：一眼筛出有异常的设备行
        fbar = tk.Frame(self.tab_overview, bg=CARD)
        fbar.pack(fill="x", padx=(self.P(15), 0), pady=(0, self.P(6)))
        tk.Label(fbar, text="结论", bg=CARD, fg=TEXT_MUTED,
                 font=(UI, 8)).pack(side="left", padx=(0, self.P(7)))
        self.var_ov_result = tk.StringVar(value=OV_RESULT_ALL)
        self.cmb_ov_result = ttk.Combobox(fbar, textvariable=self.var_ov_result, width=7,
                                          state="readonly", values=list(OV_RESULT_FILTERS))
        self.cmb_ov_result.pack(side="left")
        self.cmb_ov_result.bind("<<ComboboxSelected>>", lambda e: self._render_overview())
        self.ov_count = tk.Label(fbar, text="", bg=CARD, fg=TEXT_MUTED, font=(UI, 8))
        self.ov_count.pack(side="left", padx=(self.P(14), 0))

        # 固定表头：不随表体滚动（分组行 + 列名行）
        self._ov_head = tk.Frame(self.tab_overview, bg=CARD)
        self._ov_head.pack(fill="x", padx=(self.P(15), 0), pady=(0, 0))
        self._ov_head_tbl = None
        self._ov_head_fit = []

        wrap = tk.Frame(self.tab_overview, bg=CARD)
        wrap.pack(fill="both", expand=True, padx=(self.P(15), 0), pady=(0, self.P(8)))
        self._ov_canvas = tk.Canvas(wrap, bg=CARD, highlightthickness=0, bd=0)
        ovsb = ttk.Scrollbar(wrap, orient="vertical", command=self._ov_canvas.yview)
        self._ov_canvas.configure(yscrollcommand=ovsb.set)
        self._ov_canvas.pack(side="left", fill="both", expand=True)
        ovsb.pack(side="right", fill="y")
        self.ov_frame = tk.Frame(self._ov_canvas, bg=CARD)
        self._ov_win = self._ov_canvas.create_window((0, 0), window=self.ov_frame, anchor="nw")
        self.ov_frame.bind("<Configure>", self._ov_scrollregion, add="+")
        self._ov_canvas.bind("<Configure>", self._ov_canvas_resize, add="+")

    def _ov_scrollregion(self, _evt=None):
        try:
            self._ov_canvas.configure(scrollregion=self._ov_canvas.bbox("all"))
        except Exception:
            pass

    def _ov_canvas_resize(self, evt):
        try:
            self._ov_canvas.itemconfigure(self._ov_win, width=max(1, evt.width))
        except Exception:
            pass
        self._ov_apply_widths()

    def _ov_col_widths(self):
        """按可用总宽算出一组固定像素列宽；表头与表体共用，保证上下严格对齐"""
        try:
            total = self._ov_canvas.winfo_width()
        except Exception:
            total = 0
        if total <= 1:
            try:
                total = self.tab_overview.winfo_width() - self.P(15) - self.P(18)
            except Exception:
                total = self.P(1200)
        total = max(self.P(420), total - 2)  # 减去表格 1px 边框
        base = [self.P(x) for x in OV_BASE_W]
        mins = [self.P(x) for x in OV_MIN_W]
        bsum = float(sum(base)) or 1.0
        if total <= bsum:
            widths = [max(mins[i], int(base[i] * total / bsum))
                      for i in range(len(base))]
        else:
            extra = total - bsum
            wsum = float(sum(OV_WEIGHT)) or 1.0
            widths = [max(mins[i], int(base[i] + extra * OV_WEIGHT[i] / wsum))
                      for i in range(len(base))]
        # 取整余数补到最后一列，表格正好铺满表体宽度（不留白条）
        widths[-1] = max(mins[-1], widths[-1] + (total - sum(widths)))
        return widths

    def _ov_apply_widths(self, force=False):
        """把同一组列宽套到固定表头与可滚动表体上"""
        widths = self._ov_col_widths()
        if not force and widths == getattr(self, "_ov_widths", None):
            return False
        self._ov_widths = widths
        for tbl in (getattr(self, "_ov_head_tbl", None), getattr(self, "_tbl", None)):
            if tbl is None:
                continue
            try:
                if not tbl.winfo_exists():
                    continue
                for i, w in enumerate(widths):
                    tbl.grid_columnconfigure(i, minsize=w, weight=0)
            except Exception:
                continue
        # 列宽一变，换行宽度立刻同步（否则旧 wrap 会把列撑宽，表头与表体错位）
        self._ov_set_wraps(widths)
        self._queue_fit()
        return True

    def _wheel(self, evt):
        """滚轮：总览页滚动总览表，明细页交给 Treeview 自己处理"""
        try:
            w = self.root.winfo_containing(evt.x_root, evt.y_root)
        except Exception:
            w = None
        while w is not None:
            # 固定表头本身不滚动，但鼠标停在表头上时也让表体跟随滚动
            if w is getattr(self, "_ov_canvas", None) or w is getattr(self, "_ov_head", None):
                step = -3 if getattr(evt, "delta", 0) > 0 else 3
                self._ov_canvas.yview_scroll(step, "units")
                return "break"
            try:
                w = w.master
            except Exception:
                break
        return None

    def _build_detail_page(self):
        tk, ttk = self.tk, self.ttk
        bar = tk.Frame(self.tab_detail, bg=CARD)
        bar.pack(fill="x", padx=self.P(16), pady=(self.P(10), self.P(9)))
        tk.Label(bar, text="状态", bg=CARD, fg=TEXT_MUTED,
                 font=(UI, 8)).pack(side="left", padx=(0, self.P(7)))
        self.var_filter = tk.StringVar(value="全部")
        cb = ttk.Combobox(bar, textvariable=self.var_filter, width=8, state="readonly",
                          values=["全部", "仅异常", "仅正常"])
        cb.pack(side="left", padx=(0, self.P(14)))
        cb.bind("<<ComboboxSelected>>", lambda e: self._refresh_detail())

        box = self._field(bar)
        box.pack(side="left", fill="x", expand=True, padx=(0, self.P(12)))
        tk.Label(box, text="搜索", bg="#F5F7FB", fg=TEXT_MUTED,
                 font=(UI, 8)).pack(side="left", padx=(self.P(10), self.P(6)))
        self.var_search = tk.StringVar()
        se = tk.Entry(box, textvariable=self.var_search, relief="flat", bd=0, bg="#F5F7FB",
                      fg=INK, font=(UI, 9), insertbackground=INK)
        se.pack(side="left", fill="x", expand=True, ipady=self.P(5),
                padx=(0, self.P(8)))
        se.bind("<KeyRelease>", lambda e: self._refresh_detail())
        self.tree_count = tk.Label(bar, text="", bg=CARD, fg=TEXT_MUTED, font=(UI, 8))
        self.tree_count.pack(side="left")

        tf = tk.Frame(self.tab_detail, bg=CARD)
        tf.pack(fill="both", expand=True, padx=self.P(16), pady=(0, self.P(12)))
        cols = ("idx", "device", "plane", "item", "status", "secs", "summary")
        self.tree = ttk.Treeview(tf, columns=cols, show="headings", selectmode="browse")
        heads = {"idx": ("#", 42), "device": ("设备", 100), "plane": ("平面", 74),
                 "item": ("检查项", 120), "status": ("状态", 78), "secs": ("耗时", 52),
                 "summary": ("结论 / 详情", 420)}
        for c in cols:
            text, width = heads[c]
            self.tree.heading(c, text=text)
            self.tree.column(c, width=self.P(width), minwidth=self.P(36),
                             stretch=(c == "summary"),
                             anchor="center" if c in ("idx", "status", "secs") else "w")
        vs = ttk.Scrollbar(tf, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")
        self.tree.tag_configure("PASS", foreground=INK)
        self.tree.tag_configure("FAIL", foreground="#B42318")
        self.tree.tag_configure("ERROR", foreground="#B42318")
        self.tree.tag_configure("WARN", foreground="#B54708")
        self.tree.tag_configure("SKIP", foreground=TEXT_MUTED)
        self.tree.tag_configure("odd", background=ROW_ALT)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        # 滚轮一次滚 3 行（默认只滚 1 行，行高较大时几乎看不出在动）
        try:
            self.tree.bind_class("Treeview", "<MouseWheel>",
                                 "%W yview scroll [expr {-%D / 120 * 3}] units")
        except Exception:
            pass

    def _build_side(self, side):
        tk, ttk = self.tk, self.ttk
        head = tk.Frame(side, bg=CARD)
        head.pack(fill="x", padx=self.P(16), pady=(self.P(12), self.P(4)))
        tk.Label(head, text="检查详情", bg=CARD, fg=INK,
                 font=(UI, 10, "bold")).pack(side="left")
        self.detail_head = tk.Label(side, text="在左侧选择一条检查项",
                                    bg=CARD, fg=TEXT_MUTED, font=(UI, 8),
                                    justify="left", anchor="w",
                                    wraplength=self.P(310))
        self.detail_head.pack(fill="x", padx=self.P(16), pady=(0, self.P(9)))
        tk.Frame(side, bg=LINE_SOFT, height=1).pack(fill="x", padx=self.P(16))

        dtf = tk.Frame(side, bg=CARD)
        dtf.pack(fill="both", expand=True, padx=self.P(12), pady=(self.P(10), self.P(12)))
        self.detail = tk.Text(dtf, width=1, height=12, wrap="word", relief="flat", bd=0,
                              bg="#FBFCFE", fg="#28323F", font=(UI, 9),
                              padx=self.P(12), pady=self.P(10), spacing1=1, spacing3=3)
        ds = ttk.Scrollbar(dtf, orient="vertical", command=self.detail.yview)
        self.detail.configure(yscrollcommand=ds.set, state="disabled")
        self.detail.pack(side="left", fill="both", expand=True)
        ds.pack(side="right", fill="y")
        self.detail.tag_configure("h", font=(UI, 9, "bold"), foreground=BRAND,
                                  spacing1=self.P(8))
        self.detail.tag_configure("k", foreground=TEXT_MUTED, font=(UI, 8))
        self.detail.tag_configure("mono", font=("Consolas", 8), foreground="#3A4A5E")
        self.detail.tag_configure("warn", foreground="#B54708")

    def _build_footer(self):
        tk, ttk = self.tk, self.ttk
        self.log_wrap = tk.Frame(self.root, bg="#0B1220")
        self.log = tk.Text(self.log_wrap, height=6, relief="flat", bd=0, bg="#0B1220",
                           fg="#9FB3C8", font=("Consolas", 8), state="disabled",
                           wrap="none", padx=self.P(14), pady=self.P(8))
        self.log.pack(fill="both", expand=True)

        foot = tk.Frame(self.root, bg=CARD)
        foot.pack(fill="x", side="bottom")
        self._foot = foot
        tk.Frame(foot, bg=LINE, height=1).pack(fill="x", side="top")
        self.progress = ttk.Progressbar(foot, style="Thin.Horizontal.TProgressbar",
                                        mode="determinate", maximum=100)
        self.progress.pack(fill="x")
        srow = tk.Frame(foot, bg=CARD)
        srow.pack(fill="x", padx=self.P(20), pady=self.P(8))
        self.status = tk.Label(srow, text="准备就绪，点击“开始巡检”读取环境信息并执行检查。",
                               bg=CARD, fg=TEXT_SUB, font=(UI, 9), anchor="w")
        self.status.pack(side="left", fill="x", expand=True)
        tk.Label(srow, text=APP_TAG + "." + APP_VERSION.split(".")[-1], bg=CARD, fg="#B7C0CE",
                 font=(UI, 8)).pack(side="right", padx=(self.P(10), 0))
        self.btn_log = self._btn(srow, "日志 ▴", self._toggle_log, "plain", 4)
        self.btn_log.pack(side="right")

    # ------------------------------------------------------------ 标签 / 日志
    def _paint_tabs(self):
        for i, (lb, ul) in self.tab_labels.items():
            on = (i == self.current_tab)
            lb.configure(fg=INK if on else TEXT_MUTED,
                         font=(UI, 10, "bold") if on else (UI, 10))
            ul.configure(bg=ACCENT if on else CARD)

    def _show_tab(self, idx):
        if idx == self.current_tab:
            return
        self.current_tab = idx
        # 叠放的两页只提升层级，不破坏已有布局与滚动位置
        (self.tab_overview if idx == 0 else self.tab_detail).tkraise()
        self._paint_tabs()
        if idx == 0:
            self._queue_fit()

    def _toggle_log(self):
        self._log_open = not self._log_open
        if self._log_open:
            self.log_wrap.pack(fill="x", before=self._foot)
            self.btn_log.configure(text="日志 ▾")
        else:
            self.log_wrap.pack_forget()
            self.btn_log.configure(text="日志 ▴")

    # ------------------------------------------------------------ 总览矩阵
    def _queue_fit(self, _evt=None):
        if self._fit_pending:
            return
        self._fit_pending = True
        # 用定时器而不是 idle：避免布局回调把事件循环饿死
        self.root.after(80, self._fit_overview)

    def _fit_overview(self):
        """按实际列宽重算换行宽度，保证任意分辨率下都不截断"""
        self._fit_pending = False
        if not getattr(self, "_tbl", None) or not self._tbl.winfo_exists():
            return
        self._ov_set_wraps(getattr(self, "_ov_widths", None) or self._ov_col_widths(),
                           refine=True)
        self._fit_side()

    def _ov_set_wraps(self, widths, refine=False):
        """表头与表体共用列宽 -> 换行宽度也必须同步，否则内容会把列撑宽"""
        if not widths:
            return
        for col, lbl in list(self._ov_fit_items):
            if col >= len(widths):
                continue
            avail = max(self.P(36), widths[col] - self.P(18))
            wrap = max(self.P(36), widths[col] - self.P(22))
            try:
                if int(float(str(lbl.cget("wraplength")))) != wrap:
                    lbl.configure(wraplength=wrap)
                if not refine or lbl.winfo_reqwidth() <= avail:
                    continue
                # Tk 断行后的实际宽度可能略大于 wraplength，逐次收缩到刚好放得下
                for _ in range(6):
                    wrap = max(self.P(16), wrap - self.P(8))
                    lbl.configure(wraplength=wrap)
                    if lbl.winfo_reqwidth() <= avail:
                        break
            except Exception:
                continue

    def _cell(self, row, col, bg, columnspan=1, parent=None):
        """普通表格的一格：单元格之间留 1px 空隙，露出底色形成网格线"""
        f = self.tk.Frame(parent if parent is not None else self._tbl, bg=bg)
        f.grid(row=row, column=col, columnspan=columnspan, sticky="nsew",
               padx=(0, 1), pady=(0, 1))
        return f

    def _render_later(self):
        """设备多时合并刷新：避免每台设备完成都重建整张总览表"""
        if getattr(self, "_render_timer", None):
            return
        self._render_timer = self.root.after(500, self._render_now)

    def _render_now(self):
        self._render_timer = None
        self._render_overview()

    # ------------------------------------------------------------ 总览：表头（一次）+ 数据行（增量/分片）
    @staticmethod
    def _ov_row_bad(cells):
        """该设备行是否存在异常（与“结论”列口径一致：任一检查 FAIL/ERROR）"""
        return any(st in ("FAIL", "ERROR") for _t, st, _r in cells)

    def _ov_rows_data(self):
        dev = self.var_device.get()
        want = self.var_ov_result.get()
        rows = []
        total = bad_total = 0
        for env, cells in overview_rows(self.envs, self.records):
            if dev not in ("", "全部设备", env.name):
                continue
            total += 1
            bad = self._ov_row_bad(cells)
            if bad:
                bad_total += 1
            if want == "仅异常" and not bad:
                continue
            if want == "仅正常" and bad:
                continue
            rows.append((env, cells))
        self._ov_stats = (total, bad_total, len(rows))
        return rows

    def _update_ov_count(self):
        total, bad, shown = getattr(self, "_ov_stats", (0, 0, 0))
        txt = f"设备 {total} 台 · 结论异常 {bad} 台 · 显示 {shown} 台"
        try:
            if str(self.ov_count.cget("text")) != txt:
                self.ov_count.configure(text=txt,
                                        fg=("#B42318" if bad else TEXT_MUTED))
        except Exception:
            pass

    def _render_overview(self):
        tk = self.tk
        if getattr(self, "_render_timer", None):
            try:
                self.root.after_cancel(self._render_timer)
            except Exception:
                pass
            self._render_timer = None

        if not self.envs:
            for w in self.ov_frame.winfo_children():
                w.destroy()
            self._tbl = None
            self._ov_cells = {}
            self._ov_fit_items = []
            self._ov_key = None
            box = tk.Frame(self.ov_frame, bg=CARD)
            box.pack(pady=(self.P(56), self.P(60)))
            tk.Label(box, text="◎", bg=CARD, fg="#CBD5E4",
                     font=(UI, 24)).pack()
            tk.Label(box, text="尚无巡检结果", bg=CARD, fg=INK,
                     font=(UI, 11, "bold")).pack(pady=(self.P(6), self.P(2)))
            tk.Label(box, text="确认环境信息后，点击右上角“开始巡检”", bg=CARD,
                     fg=TEXT_MUTED, font=(UI, 9)).pack()
            self.ov_hint.configure(text="")
            self.ov_count.configure(text="")
            return

        rows = self._ov_rows_data()
        self._update_ov_count()
        key = (self.var_ov_result.get(),) + tuple(e.name for e, _c in rows)
        if key == getattr(self, "_ov_key", None) and getattr(self, "_tbl", None) is not None:
            # 结构没变：只刷新文字与颜色（巡检过程中每次刷新都很便宜）
            self._ov_update(rows)
            self._update_ov_hint()
            self._queue_fit()
            return

        # 结构变了：重建（分片进行，界面不冻结）
        self._ov_key = key
        for w in self.ov_frame.winfo_children():
            w.destroy()
        if getattr(self, "_ov_head_tbl", None) is None or not self._ov_head_tbl.winfo_exists():
            self._ov_build_header()
        self._ov_fit_items = list(self._ov_head_fit)
        self._ov_cells = {}
        self._ov_pending = list(rows)
        self._ov_row_idx = 0

        self._tbl = tk.Frame(self.ov_frame, bg="#DCE1EA", highlightthickness=1,
                             highlightbackground="#DCE1EA")
        self._tbl.pack(anchor="nw")
        self._ov_apply_widths(force=True)

        if not rows:
            f = self._cell(0, 0, "#FFFFFF", columnspan=len(OV_HEADERS))
            tk.Label(f, text="当前筛选条件下没有设备行。", bg="#FFFFFF", fg=TEXT_MUTED,
                     font=(UI, 9)).pack(pady=self.P(24))
            self._ov_pending = []
        self._update_ov_hint()
        self._ov_pump()

    def _ov_build_header(self):
        """固定表头：第 0 行平面分组 + 第 1 行列标题，放在滚动区之外"""
        tk = self.tk
        HC = "#F3F5F9"
        for w in self._ov_head.winfo_children():
            w.destroy()
        tbl = tk.Frame(self._ov_head, bg="#DCE1EA", highlightthickness=1,
                       highlightbackground="#DCE1EA")
        tbl.pack(anchor="nw")
        self._ov_head_tbl = tbl
        self._ov_head_fit = []
        for c0, c1, name in OV_BANDS:
            f = self._cell(0, c0, HC, columnspan=c1 - c0 + 1, parent=tbl)
            tk.Label(f, text=name, bg=HC, fg=TEXT_SUB, font=(UI, 8)).pack(pady=self.P(4))
        for c in (0, len(OV_HEADERS) - 1):
            self._cell(0, c, HC, parent=tbl)
        for i, text in enumerate(OV_HEADERS):
            f = self._cell(1, i, HC, parent=tbl)
            lbl = tk.Label(f, text=text, bg=HC, fg=TEXT_SUB, font=(UI, 8, "bold"),
                           anchor=("center" if i in OV_CENTER else "w"),
                           justify=("center" if i in OV_CENTER else "left"),
                           wraplength=self.P(OV_BASE_W[i] - 20))
            lbl.pack(fill="both", expand=True, padx=self.P(8), pady=self.P(6))
            self._ov_head_fit.append((i, lbl))

    def _ov_pump(self):
        """分片建行：每片约 40ms，设备多时界面依然可点可切页"""
        t0 = time.time()
        while self._ov_pending and (time.time() - t0) < 0.04:
            env, cells = self._ov_pending.pop(0)
            self._ov_add_row(self._ov_row_idx, env, cells)
            self._ov_row_idx += 1
        if self._ov_pending:
            self.root.after(1, self._ov_pump)
        else:
            self._ov_scrollregion()
            self._queue_fit()

    def _ov_add_row(self, r, env, cells):
        tk = self.tk
        BODY = "#FFFFFF"
        dev = tk.Frame(self._cell(r, 0, BODY), bg=BODY)
        dev.pack(fill="both", expand=True, padx=self.P(8), pady=self.P(4))
        w0 = getattr(self, "_ov_widths", None) or self._ov_col_widths()
        wrap0 = max(self.P(40), w0[0] - self.P(22))
        dname = tk.Label(dev, text=env.name, bg=BODY, fg=INK, font=(UI, 9, "bold"),
                         anchor="w", justify="left", wraplength=wrap0)
        dname.pack(anchor="w")
        dsub = tk.Label(dev, text=f"OS {env.os_ip} · 1213 {env.sw_ip}", bg=BODY,
                        fg=TEXT_MUTED, font=(UI, 7), anchor="w", justify="left",
                        wraplength=wrap0)
        dsub.pack(anchor="w", pady=(1, 0))
        self._ov_fit_items.append((0, dname))
        self._ov_fit_items.append((0, dsub))

        refs = []
        for cidx, (text, st, rec) in enumerate(cells, start=1):
            typ = OVERVIEW_COLUMNS[cidx - 1][2]
            f = self._cell(r, cidx, BODY)
            if typ == "version":
                wrapc = max(self.P(40), w0[cidx] - self.P(22))
                lbl = tk.Label(f, text=text, bg=BODY, fg=INK, font=(UI, 8),
                               anchor="w", justify="left",
                               wraplength=wrapc,
                               cursor="hand2")
                lbl.pack(fill="both", expand=True, padx=self.P(8), pady=self.P(5))
                self._ov_fit_items.append((cidx, lbl))
            else:
                lbl = tk.Label(f, text=text, bg=BODY,
                               fg=PILL.get(st, PILL["SKIP"])[1],
                               font=(UI, 8, "bold"), cursor="hand2")
                lbl.pack(expand=True)
            if rec is not None:
                lbl.bind("<Button-1>", lambda e, rr=rec: self.show_record(rr))
                f.bind("<Button-1>", lambda e, rr=rec: self.show_record(rr))
            refs.append((typ, lbl, f, rec))

        vcell = self._cell(r, len(OVERVIEW_COLUMNS) + 1, BODY)
        vlab = tk.Label(vcell, text="", bg=BODY, font=(UI, 8, "bold"))
        vlab.pack(expand=True)
        self._ov_cells[env.name] = (refs, vlab)
        self._ov_update_row(env, cells)

    def _ov_update_row(self, env, cells):
        item = self._ov_cells.get(env.name)
        if not item:
            return
        refs, vlab = item
        fails = 0
        for i, (text, st, rec) in enumerate(cells):
            if i >= len(refs):
                break
            typ, lbl, frame, old = refs[i]
            if str(lbl.cget("text")) != text:
                lbl.configure(text=text)
            fg = INK if typ == "version" else PILL.get(st, PILL["SKIP"])[1]
            if str(lbl.cget("fg")) != fg:
                lbl.configure(fg=fg)
            if rec is not None and rec is not old:
                lbl.bind("<Button-1>", lambda e, rr=rec: self.show_record(rr))
                frame.bind("<Button-1>", lambda e, rr=rec: self.show_record(rr))
            refs[i] = (typ, lbl, frame, rec)
            if st in ("FAIL", "ERROR"):
                fails += 1
        vtxt = "存在异常" if fails else "正常"
        vfg = "#B42318" if fails else "#067647"
        if str(vlab.cget("text")) != vtxt:
            vlab.configure(text=vtxt)
        if str(vlab.cget("fg")) != vfg:
            vlab.configure(fg=vfg)

    def _ov_update(self, rows):
        for env, cells in rows:
            self._ov_update_row(env, cells)

    def _update_ov_hint(self):
        notes = [x for x in self.records if x.item == "版本一致性"]
        self.ov_hint.configure(text=("⚠ " + notes[0].summary) if notes else "")


    # ------------------------------------------------------------ 逻辑
    def _choose_file(self):
        from tkinter import filedialog
        p = filedialog.askopenfilename(title="选择待巡检环境信息",
                                       filetypes=[("Excel 文件", "*.xlsx *.xlsm"),
                                                  ("所有文件", "*.*")])
        if p:
            self.var_path.set(p)

    def _log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg.rstrip() + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _start(self):
        if self.running:
            return
        path = self.var_path.get().strip().strip('"')
        if not os.path.exists(path):
            from tkinter import messagebox
            messagebox.showwarning("找不到环境信息文件",
                                   f"文件不存在：\n{path}\n\n请点击“浏览”选择。")
            return
        try:
            envs = read_env_xlsx(path)
        except Exception as e:
            from tkinter import messagebox
            messagebox.showerror("读取失败", f"解析环境信息失败：\n{e}")
            return
        self.envs = envs
        self.records = []
        self.cmb_device.configure(values=["全部设备"] + [e.name for e in envs])
        self.var_device.set("全部设备")
        self.var_ov_result.set(OV_RESULT_ALL)
        self._refresh_all()
        self.detail.configure(state="normal")
        self.detail.delete("1.0", "end")
        self.detail.configure(state="disabled")
        self.detail_head.configure(text="巡检进行中…")
        self.running = True
        self.t_start = time.time()
        self.btn_run.configure(state="disabled", text="巡检中…", bg="#9DB0C6")
        self.btn_xlsx.configure(state="disabled")
        self.btn_html.configure(state="disabled")
        self.progress.configure(value=0)
        self.status.configure(text=f"已读取 {len(envs)} 台设备，开始巡检…")
        self.header_right.configure(text="巡检中", bg="#EAF1FE", fg=ACCENT)
        self.ov_hint.configure(text="巡检进行中…")
        opts = Options(reset_counters=self.var_reset.get(),
                       jobs=int(self.var_jobs.get() or DEFAULT_JOBS))
        threading.Thread(target=self._worker, args=(envs, opts), daemon=True).start()

    def _worker(self, envs, opts):
        def cb(kind, data=None):
            self.q.put((kind, data))
        try:
            run_inspection(envs, opts, cb)
        except Exception as e:
            cb("log", f"巡检异常：{short_err(e)}\n{traceback.format_exc()}")
            cb("done", ([], time.time() - self.t_start))

    def _pump(self):
        try:
            while True:
                kind, data = self.q.get_nowait()
                if kind == "record":
                    self.records.append(data)
                    if self._visible(data):
                        self._add_row(data)
                elif kind == "log":
                    self._log(str(data))
                elif kind == "env_start":
                    self._log(f"→ 开始巡检 {data.name}")
                elif kind == "env_done":
                    env, recs, secs = data
                    self._log(f"✓ {env.name} 完成，{len(recs)} 项，用时 {secs:.1f}s")
                    self._render_later()
                elif kind == "done":
                    self._finish(data)
        except queue.Empty:
            pass
        self.root.after(120, self._pump)

    def _finish(self, data):
        recs, secs = data
        if recs:
            self.records = recs
        self.running = False
        self._refresh_all()
        self.btn_run.configure(state="normal", text="开始巡检", bg=ACCENT)
        self.progress.configure(value=100)
        p = sum(1 for r in self.records if r.status == "PASS")
        f = sum(1 for r in self.records if r.status in ("FAIL", "ERROR"))
        w = sum(1 for r in self.records if r.status == "WARN")
        self.card_vars["设备"].configure(text=str(len(self.envs)))
        self.card_vars["检查项"].configure(text=str(len(self.records)))
        self.card_vars["正常"].configure(text=str(p))
        self.card_vars["异常"].configure(text=str(f))
        self.card_vars["警告"].configure(text=str(w))
        self.card_vars["用时"].configure(text=f"{secs:.0f}s")
        verdict = "存在异常" if f else ("存在告警，请关注" if w else "全部正常")
        self.status.configure(
            text=f"巡检完成：{len(self.records)} 项，正常 {p}，异常 {f}，警告 {w}，"
                 f"用时 {secs:.1f} 秒。{verdict}，可导出报告。")
        self.header_right.configure(text="完成", bg="#E9F8F0", fg="#067647")
        for b in (self.btn_xlsx, self.btn_html):
            b.configure(state="normal")
        self._log(f"完成：{len(self.records)} 项，用时 {secs:.1f}s")

    def _device_ok(self, rec):
        d = self.var_device.get()
        return not d or d == "全部设备" or rec.device == d

    def _visible(self, r):
        if not self._device_ok(r):
            return False
        f = self.var_filter.get()
        if f == "仅异常" and r.status not in ("FAIL", "ERROR", "WARN"):
            return False
        if f == "仅正常" and r.status != "PASS":
            return False
        kw = self.var_search.get().strip().lower()
        if kw and kw not in f"{r.device} {r.plane} {r.item} {r.summary} {r.detail}".lower():
            return False
        return True

    def _add_row(self, r):
        """巡检过程中增量插一行：不再整表重建，几百条记录也流畅"""
        idx = len(self.records) - 1
        n = len(self.tree.get_children())
        m = STATUS_META.get(r.status, STATUS_META["SKIP"])
        dot = {"PASS": "✓", "FAIL": "✕", "ERROR": "✕", "WARN": "!", "SKIP": "–"}.get(r.status, "·")
        tags = (r.status,) if n % 2 == 0 else (r.status, "odd")
        try:
            self.tree.insert("", "end", iid=str(idx), tags=tags,
                             values=(n + 1, r.device, r.plane, r.item,
                                     f"{dot} {m['label']}", f"{r.secs:.1f}",
                                     (r.summary or "").replace("\n", " ")))
        except Exception:
            self._refresh_detail()
            return
        self.tree_count.configure(text=f"显示 {n + 1} / {len(self.records)} 项")

    def _refresh_all(self):
        self._render_overview()
        self._refresh_detail()

    def _refresh_detail(self):
        self.tree.delete(*self.tree.get_children())
        n = 0
        for i, r in enumerate(self.records):
            if not self._visible(r):
                continue
            m = STATUS_META.get(r.status, STATUS_META["SKIP"])
            dot = {"PASS": "✓", "FAIL": "✕", "ERROR": "✕", "WARN": "!",
                   "SKIP": "–"}.get(r.status, "·")
            tags = (r.status,)
            if n % 2:
                tags = (r.status, "odd")
            self.tree.insert("", "end", iid=str(i), tags=tags,
                             values=(n + 1, r.device, r.plane, r.item, f"{dot} {m['label']}",
                                     f"{r.secs:.1f}",
                                     (r.summary or "").replace("\n", " ")))
            n += 1
        self.tree_count.configure(text=f"显示 {n} / {len(self.records)} 项")

    def _on_select(self, _evt):
        sel = self.tree.selection()
        if not sel:
            return
        try:
            r = self.records[int(sel[0])]
        except (ValueError, IndexError):
            return
        self.show_record(r)

    def show_record(self, r):
        m = STATUS_META.get(r.status, STATUS_META["SKIP"])
        self.detail_head.configure(text=f"{r.device} · {r.plane} · {r.item}    "
                                        f"{m['label']}    {r.secs:.1f}s")
        t = self.detail
        t.configure(state="normal")
        t.delete("1.0", "end")
        t.insert("end", "设备    ", "k"); t.insert("end", f"{r.device}\n")
        t.insert("end", "地址    ", "k")
        t.insert("end", f"OS {r.os_ip}    /    1213 {r.sw_ip}\n")
        t.insert("end", "结论    ", "k")
        t.insert("end", f"{r.summary}\n",
                 "warn" if r.status in ("FAIL", "ERROR", "WARN") else "")
        t.insert("end", "判定规则\n", "h")
        t.insert("end", f"{r.rule_desc()}\n")
        t.insert("end", "执行命令\n", "h")
        t.insert("end", f"{r.cmd}\n", "mono")
        if r.detail:
            t.insert("end", "详细信息\n", "h")
            t.insert("end", f"{r.detail}\n")
        if r.raw:
            t.insert("end", "原始回显\n", "h")
            t.insert("end", (r.raw[:12000] + ("\n…（已截断）" if len(r.raw) > 12000 else "")),
                     "mono")
        t.configure(state="disabled")

    # ------------------------------------------------------------ 导出
    def _meta(self):
        st = {}
        for r in self.records:
            st[r.status] = st.get(r.status, 0) + 1
        return {"input": self.var_path.get(),
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "secs": time.time() - self.t_start if self.t_start else 0.0,
                "pass": st.get("PASS", 0), "fail": st.get("FAIL", 0) + st.get("ERROR", 0)}

    def _export_xlsx(self):
        self._export("xlsx")

    def _export_html(self):
        self._export("html")

    def _export(self, kind):
        from tkinter import filedialog, messagebox
        if not self.records:
            messagebox.showinfo("暂无结果", "请先执行巡检。")
            return
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        ext = "xlsx" if kind == "xlsx" else "html"
        default = os.path.join(os.path.dirname(self.var_path.get() or base_dir()),
                               f"环境巡检报告_{APP_TAG}_{stamp}.{ext}")
        path = filedialog.asksaveasfilename(
            title="导出报告", defaultextension=f".{ext}",
            initialfile=os.path.basename(default),
            initialdir=os.path.dirname(default),
            filetypes=[("Excel 工作簿", "*.xlsx")] if kind == "xlsx" else [("HTML 报告", "*.html")])
        if not path:
            return
        try:
            meta = self._meta()
            if kind == "xlsx":
                export_xlsx(path, self.envs, self.records, meta)
            else:
                export_html(path, self.envs, self.records, meta)
            self._log(f"已导出：{path}")
            if messagebox.askyesno("导出成功", f"报告已保存：\n{path}\n\n是否立即打开？"):
                os.startfile(path)
        except Exception as e:
            messagebox.showerror("导出失败", f"{e}\n\n{traceback.format_exc()[:800]}")


# ---------------------------------------------------------------- 命令行
def cli(path, outdir, reset, jobs=DEFAULT_JOBS, quiet=False):
    os.makedirs(outdir, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = os.path.join(outdir, f"巡检日志_{APP_TAG}_{stamp}.log")
    logf = open(log_path, "w", encoding="utf-8")

    def say(*args):
        line = " ".join(str(a) for a in args)
        try:
            print(line)
        except Exception:
            pass
        logf.write(line + "\n")
        logf.flush()

    envs = read_env_xlsx(path)
    say(f"读取到 {len(envs)} 台设备：")
    for e in envs:
        say(f"  - {e.name}: OS {e.os_ip}（{e.os_user}） / 1213 {e.sw_ip}（{e.sw_user}）"
            f" / 参数面 {e.plane_title() or '未配置'}")

    done_n = [0]

    def cb(kind, data=None):
        if quiet:
            return
        if kind == "log":
            say("   ", data)
        elif kind == "env_done":
            env, recs, secs = data
            done_n[0] += 1
            bad = sum(1 for r in recs if r.status in ("FAIL", "ERROR"))
            say(f"  [{done_n[0]}/{len(envs)}] {env.name} 完成 {len(recs)} 项"
                f"（异常 {bad}），{secs:.1f}s")

    opts = Options(reset_counters=reset, jobs=jobs)
    t0 = time.time()
    recs = run_inspection(envs, opts, cb)
    secs = time.time() - t0

    say("")
    say(f"{'设备':<8}{'平面':<10}{'检查项':<14}{'状态':<8}结论")
    for r in recs:
        say(f"{r.device:<8}{r.plane:<10}{r.item:<14}{STATUS_META[r.status]['label']:<8}{r.summary}")

    p = sum(1 for r in recs if r.status == "PASS")
    f = sum(1 for r in recs if r.status in ("FAIL", "ERROR"))
    w = sum(1 for r in recs if r.status == "WARN")
    s = sum(1 for r in recs if r.status == "SKIP")
    say(f"\n合计 {len(recs)} 项：正常 {p}，异常 {f}，警告 {w}，未检查 {s}，用时 {secs:.1f}s")

    meta = {"input": path, "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "secs": secs, "pass": p, "fail": f}
    xp = export_xlsx(os.path.join(outdir, f"环境巡检报告_{APP_TAG}_{stamp}.xlsx"), envs, recs, meta)
    hp = export_html(os.path.join(outdir, f"环境巡检报告_{APP_TAG}_{stamp}.html"), envs, recs, meta)
    say("Excel:", xp)
    say("HTML :", hp)
    say("LOG  :", log_path)
    logf.close()
    return 1 if f else 0


def main():
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    ap = argparse.ArgumentParser(description=APP_NAME)
    ap.add_argument("--cli", action="store_true", help="命令行模式")
    ap.add_argument("--input", default="", help="待巡检环境信息.xlsx")
    ap.add_argument("--outdir", default="", help="报告输出目录")
    ap.add_argument("--no-reset", action="store_true", help="不执行 reset interface counters")
    ap.add_argument("--jobs", type=int, default=DEFAULT_JOBS, help="并发巡检任务数")
    ap.add_argument("--autorun", action="store_true", help="启动后自动开始巡检")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args()

    if args.cli:
        path = args.input or default_input_path()
        outdir = args.outdir or os.path.join(base_dir(), "巡检报告")
        sys.exit(cli(path, outdir, not args.no_reset, args.jobs, args.quiet))

    enable_dpi_awareness()
    import tkinter as tk
    root = tk.Tk()
    app = App(root)
    if args.input:
        app.var_path.set(args.input)
        app.input_path = args.input
    if args.autorun:
        root.after(400, app._start)
    root.mainloop()
    # Tk 在解释器退出阶段偶发 Tcl 通道告警，直接退出更干净
    try:
        os._exit(0)
    except Exception:
        pass


if __name__ == "__main__":
    main()





