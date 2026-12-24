#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
H3C / 新华三交换机日志 → 二层端口 / MAC / IP 对应表

关联逻辑：
    dis int brief (bridge mode) : 所有二层端口 + 端口状态（主表）
    dis mac-address             : 端口 → MAC 地址
    dis arp                     : MAC → IP（全局）

输出 Excel 表头：序号 | 交换机名称 | 端口 | 所属聚合口 | 端口状态 | MAC地址 | IP地址
    （所属聚合口：物理口属于某聚合口时填对应聚合口名，否则留空）

规则：
    - 交换机名称取自日志命令行 <> 内的内容
    - 列出所有二层端口，不论 UP / DOWN / ADM、是否有 MAC、是否有 ARP
    - 端口状态：UP / DOWN / ADM
    - 一个端口多个 MAC：每个 MAC 一行，端口列纵向合并
    - MAC 找不到对应 IP 时留空
    - 出现重复的 MAC 地址，单元格标黄

互联口（接入上联口 / 核心下联口 / 堆叠互联口）排除——只通过 LLDP 判断：
    1) 先从所有日志收集「日志所涉及的全部设备名」（<> 内的名字）
    2) 解析 LLDP 邻居的 System Name
    3) 判断并排除：
       a. 本端交换机名 == 对端 System Name → 堆叠互联口
       b. 对端 System Name 命中设备名集合 → 互联口
          （本端是接入=上联口，本端是核心=下联口）
       c. 命中的端口若属于某聚合口（来自 display link-aggregation verbose），
          则把该聚合口也一并排除
    不使用端口描述、MAC 数量等模糊规则。被排除的端口见「已排除互联口」页签。

重复 MAC 排除（同一交换机内）：
    物理口的 MAC 若与其所属聚合口上的 MAC 相同 → 保留聚合口那条，
    删除物理口的该 MAC（只删 MAC/IP，端口行本身保留）。
    因该排除导致 MAC 留空的单元格标注「存在重复MAC」（本来无 MAC 的端口仍留空）。
    被删的记录见「已排除重复MAC」页签。

用法（PyCharm 直接右键 Run 即可，无需参数）：
    1. 安装依赖：pip install openpyxl
    2. 把各设备日志放进脚本同目录的 port-ip 文件夹（.log / .txt 均可）
    3. 运行脚本 → 同目录生成「端口对应表.xlsx」
    4. 可选参数：--input 指定日志目录，--output 指定输出路径，--demo 生成示例

日志输入：核心和接入设备各自保存一份日志，每份含以下输出（可分散在多段/多文件）：
         dis arp / dis mac-address / dis int brief /
         dis lldp neighbor-information list （必须采集，用于判断互联口）
         display link-aggregation verbose （必须采集，用于聚合口连带排除）
         编码自动识别（UTF-8 / UTF-8 BOM / GBK / GB18030 / BIG5 / UTF-16 LE/BE）。
注意：同一台设备的 MAC 表和端口表靠 <> 内交换机名关联；若日志无 <> 提示符，
      则用文件名（去扩展名）作为交换机名。
"""

from __future__ import annotations

import argparse
import codecs
import re
import sys
from collections import defaultdict, OrderedDict
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("缺少依赖，请先执行：pip install openpyxl")


# ===========================================================================
# 1. 通用工具
# ===========================================================================

# ---- 日志编码自动识别（BOM → NUL 比例判 UTF-16 → 逐个试解）----

def detect_encoding(data: bytes) -> str:
    if data.startswith(codecs.BOM_UTF8):
        return "utf-8-sig"
    if data.startswith(codecs.BOM_UTF32_LE) or data.startswith(codecs.BOM_UTF32_BE):
        return "utf-32"
    if data.startswith(codecs.BOM_UTF16_LE) or data.startswith(codecs.BOM_UTF16_BE):
        return "utf-16"

    sample = data[:8192]
    if sample and sample.count(0) / len(sample) > 0.15:
        even_nul = sample[0::2].count(0) / max(len(sample[0::2]), 1)
        odd_nul = sample[1::2].count(0) / max(len(sample[1::2]), 1)
        return "utf-16-be" if even_nul > odd_nul else "utf-16-le"

    for enc in ("utf-8", "gb18030", "big5"):
        try:
            data.decode(enc)
            return enc
        except UnicodeDecodeError:
            continue
    return "latin-1"


def read_text_auto(path: Path) -> tuple[str, str]:
    """返回 (文本, 检测到的编码)。"""
    data = path.read_bytes()
    enc = detect_encoding(data)
    return data.decode(enc, errors="replace"), enc


SWITCH_RE = re.compile(r"<([^>]+)>")

# H3C: 00e0-fc00-0005 / 思科: 00e0.fc12.3456 / 通用: 00:e0:fc:12:34:56
MAC_PATTERNS = [
    re.compile(r"\b[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}\b"),
    re.compile(r"\b[0-9a-fA-F]{4}\.[0-9a-fA-F]{4}\.[0-9a-fA-F]{4}\b"),
    re.compile(r"\b(?:[0-9a-fA-F]{2}[:-]){5}[0-9a-fA-F]{2}\b"),
    re.compile(r"\b[0-9A-Fa-f]{12}\b"),
]


ZERO_MAC = "00:00:00:00:00:00"   # 全 0 保留 MAC，视为「无 MAC」


def norm_mac(text: str) -> str | None:
    """统一为 xx:xx:xx:xx:xx:xx 小写；全 0 MAC 视为无效返回 None。"""
    for p in MAC_PATTERNS:
        m = p.search(text)
        if m:
            hexs = re.sub(r"[^0-9a-fA-F]", "", m.group()).lower()
            if len(hexs) == 12:
                mac = ":".join(hexs[i:i + 2] for i in range(0, 12, 2))
                return None if mac == ZERO_MAC else mac
    return None


def display_mac(mac: str) -> str:
    """输出成 H3C 常见写法 xxxx-xxxx-xxxx；空值返回空串。"""
    if not mac:
        return ""
    hexs = mac.replace(":", "")
    if len(hexs) != 12 or hexs == "0" * 12:
        return ""
    return f"{hexs[0:4]}-{hexs[4:8]}-{hexs[8:12]}"


def valid_ip(ip: str) -> bool:
    return bool(re.fullmatch(r"(?:\d{1,3}\.){3}\d{1,3}", ip)) and all(
        0 <= int(x) <= 255 for x in ip.split(".")
    )


def norm_port(text: str) -> str:
    """端口名统一：去空格、大写、各种全称 → 简称。"""
    t = re.sub(r"\s+", "", text).upper()
    t = re.sub(r"^BRIDGE-AGGREGATION", "BAGG", t)
    t = re.sub(r"^LINK-AGGREGATION", "BAGG", t)
    t = re.sub(r"^FORTYGIGABITETHERNET", "FGE", t)
    t = re.sub(r"^HUNDREDGIGABITETHERNET", "HGE", t)
    t = re.sub(r"^TEN-GIGABITETHERNET|^TENGIGABITETHERNET", "XGE", t)
    t = re.sub(r"^GIGABITETHERNET", "GE", t)
    t = re.sub(r"^FASTETHERNET", "FE", t)
    return t


# 整行里找第一个 MAC / IPv4 / 端口 token（不依赖固定列位置）
IP_RE = re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")
PORT_TOKEN_RE = re.compile(
    r"\b(?:Bridge-Aggregation|Ten-GigabitEthernet|GigabitEthernet|FastEthernet|"
    r"XGE|MGE|TGE|HGE|GE|FE|BAGG|Eth-Trunk|Eth|Po|Gi|Fa)[0-9][0-9/.:-]*\b",
    re.IGNORECASE,
)


def first_mac(text: str) -> str | None:
    """取一行里的 MAC，跳过全 0 保留 MAC。"""
    for p in MAC_PATTERNS:
        for m in p.finditer(text):
            hexs = re.sub(r"[^0-9a-fA-F]", "", m.group()).lower()
            if len(hexs) == 12:
                mac = ":".join(hexs[i:i + 2] for i in range(0, 12, 2))
                if mac != ZERO_MAC:
                    return mac
    return None


# ===========================================================================
# 2. 日志解析
# ===========================================================================

def parse_logs(paths: Iterable[Path]):
    """
    返回：
      arp_by_mac:     {mac_norm: ip}               全局 MAC → IP
      mac_by_switch:  {switch: {port_norm: [mac]}}  各交换机端口 → MAC 列表
      port_by_switch: {switch: OrderedDict{port_norm: (原名, 状态, 描述)}}
    """
    arp_by_mac: dict[str, str] = {}
    mac_by_switch: dict[str, dict[str, list[str]]] = defaultdict(lambda: defaultdict(list))
    port_by_switch: dict[str, OrderedDict[str, tuple[str, str, str]]] = defaultdict(OrderedDict)

    # 诊断计数
    diag = {"arp": 0, "mac": 0, "port": 0}

    # 状态列取值：UP / DOWN / ADM（含 * 号标记，如 UP*、ADM*）
    STATUS_RE = re.compile(r"^(UP|DOWN|ADM)\*?$", re.IGNORECASE)

    for path in paths:
        try:
            text, enc = read_text_auto(path)
        except OSError as exc:
            print(f"[警告] 无法读取 {path}: {exc}", file=sys.stderr)
            continue
        print(f"[读取] {path.name}  编码={enc}")
        lines = text.splitlines()

        current_switch: str | None = path.stem
        in_bridge = False   # 是否进入 dis int brief 的 bridge mode（二层端口）段
        in_lldp = False     # 是否处于 LLDP 输出段（跳过，避免误判 MAC 行）

        for raw in lines:
            line = raw.strip()
            if not line:
                continue

            low = line.lower()

            # ---- 交换机名称：<提示符> 内的内容，每行都刷新 ----
            sm = SWITCH_RE.search(line)
            if sm:
                current_switch = sm.group(1)

            # ---- LLDP 段标记（整段跳过，不属于 ARP/MAC/端口表）----
            if re.search(r"\b(display|dis|show)\s+lldp\b", low):
                in_lldp = True
                continue
            if re.search(r"(?:^|>|\])\s*(display|dis|show)\s+\w", low) and not re.search(r"\blldp\b", low):
                in_lldp = False
            if in_lldp:
                continue

            # ---- 端口表分段：只在 bridge mode 段收集二层端口 ----
            if "bridge mode" in low:
                in_bridge = True
                continue
            if re.search(r"\b(display|dis|show)\s+(interface|int)\b", low):
                in_bridge = False
            if re.search(r"^brief information on interfaces in route mode", low):
                in_bridge = False

            # 跳过命令回显行 / 分隔线
            if re.search(r"^\s*(display|dis|show)\s+", low):
                continue
            if re.match(r"^[-=]{3,}", line):
                continue

            parts = line.split()

            # ============ 1) ARP 行：同一行含 IPv4 + MAC ============
            # 典型：10.10.6.20  00e0-fc00-0002  1201  GE1/0/1  512  D
            ip_m = IP_RE.search(line)
            mac = first_mac(line)
            if ip_m and mac and valid_ip(ip_m.group()):
                arp_by_mac.setdefault(mac, ip_m.group())
                diag["arp"] += 1
                continue

            # ============ 2) MAC 行：同一行含 MAC + 端口（无 IP）============
            # 典型：00e0-fc00-0002  1201  Learned  GE1/0/1  Y
            if mac:
                pm = PORT_TOKEN_RE.search(line)
                if pm:
                    mac_by_switch[current_switch][norm_port(pm.group())].append(mac)
                    diag["mac"] += 1
                    continue

            # ============ 3) 端口行：bridge mode 段内，第2列是 UP/DOWN/ADM ============
            # 典型：BAGG1  UP  40G(a)  F(a)  T  1  to_xxx
            if in_bridge and len(parts) >= 2 and STATUS_RE.match(parts[1]):
                port_raw = parts[0]
                status = parts[1].upper().rstrip("*")
                if re.match(r"^(GE|XGE|MGE|TGE|HGE|FE|BAGG|Eth|Po|Bridge|Ten|Forty|Hundred|Gi|Fa)", port_raw, re.I):
                    # 描述取表头 Description 列之后的文本（端口表数据行通常列固定）
                    desc = " ".join(parts[6:]) if len(parts) >= 7 else ""
                    port_by_switch[current_switch][norm_port(port_raw)] = (port_raw, status, desc)
                    diag["port"] += 1
                continue

    print(f"[诊断] 逐行特征识别：ARP {diag['arp']} 行 / MAC {diag['mac']} 行 / 端口 {diag['port']} 行")
    return arp_by_mac, dict(mac_by_switch), dict(port_by_switch)


# ===========================================================================
# 2b. LLDP 邻居解析（用于精确判断上联口）
# ===========================================================================

@dataclass
class LldpNeighbor:
    """某交换机某端口收到的 LLDP 邻居信息。"""
    sys_name: str = ""      # 对端 System Name（判断互联口的关键字段）
    chassis_id: str = ""
    port_id: str = ""       # 对端端口
    local_port: str = ""    # 本端端口（list 格式直接给出）
    sys_desc: str = ""
    capabilities: str = ""


def parse_lldp(paths: Iterable[Path]) -> dict[tuple[str, str], LldpNeighbor]:
    """
    解析 LLDP 邻居信息，支持两种 H3C 输出：

    (A) 列表格式 display lldp neighbor-information list：
          System Name          Local Interface Chassis ID       Port ID
          System1              GE2/0/1         00e0-fc00-0031  GigabitEthernet2/0/5
        第一列=对端 System Name，第二列=本端端口。

    (B) 详细格式 display lldp neighbor-information：
          LLDP neighbor-information of port 1[BAGG1]:
            System name : CORE-SW-01
            ...

    返回 {(交换机, 本端端口规范名): LldpNeighbor}。一个端口多邻居取第一个。
    """
    result: dict[tuple[str, str], LldpNeighbor] = {}

    def save(switch: str, local_port: str, nb: LldpNeighbor):
        key = (switch, norm_port(local_port))
        if key not in result and nb.sys_name:   # 第一个邻居优先，且必须有系统名
            nb.local_port = local_port
            result[key] = nb

    for path in paths:
        try:
            text, _ = read_text_auto(path)
        except OSError as exc:
            print(f"[警告] 无法读取 {path}: {exc}", file=sys.stderr)
            continue
        lines = text.splitlines()
        current_switch = path.stem
        mode: str | None = None          # 'list' | 'detail'
        list_cols: list[tuple[int, str]] = []   # list 表头：(起始位置, 字段名)
        block_port: str | None = None
        block_nb: LldpNeighbor | None = None
        seen_index = False

        def flush_block():
            nonlocal block_port, block_nb
            if block_port and block_nb:
                save(current_switch, block_port, block_nb)
            block_port, block_nb = None, None

        for raw in lines:
            line = raw.strip()
            if not line:
                continue

            sm = SWITCH_RE.search(line)
            if sm:
                current_switch = sm.group(1)

            low = line.lower()
            if re.search(r"\b(display|dis|show)\s+lldp\b", low):
                flush_block()
                mode, list_cols = None, []
                if "list" in low:
                    mode = "list"
                continue
            if re.search(r"(?:^|>|\])\s*(display|dis|show)\s+\w", low):
                flush_block()
                mode, list_cols = None, []
                continue

            # ---------- (A) 列表格式 ----------
            # 真实表头（H3C）：Local Interface  Chassis ID  Port ID  System Name
            # System Name 在最后一列。各列定宽对齐，用原始行的列位置切片。
            if re.match(r"^Local\s+Interface\b", line, re.I) and "system" in low and "chassis" in low:
                mode = "list"
                list_cols = []
                for pat, tag in [
                    (r"Local\s+Interface", "local"),
                    (r"Chassis\s*ID", "chassis"),
                    (r"Port\s*ID", "portid"),
                    (r"System\s+Name", "name"),
                ]:
                    mm = re.search(pat, raw, re.I)   # 用原始行定位列
                    if mm:
                        list_cols.append((mm.start(), tag))
                list_cols.sort()
                continue
            if mode == "list":
                # 数据行结构：Local Interface | Chassis ID(MAC) | Port ID(端口) | System Name(末列)
                # 用正则提取，避免列宽漂移；系统名允许字母数字/_/-/. 
                mrow = re.match(
                    r"^(?P<local>(?:GE|XGE|MGE|TGE|HGE|FE|BAGG|Eth|Po|Gi|Fa|Ten|Forty|Hundred|Bridge)[A-Za-z0-9/.:-]*)\s+"
                    r"(?P<chassis>[0-9a-fA-F]{4}[-.][0-9a-fA-F]{4}[-.][0-9a-fA-F]{4})\s+"
                    r"(?P<portid>(?:GigabitEthernet|Ten-GigabitEthernet|FortyGigabitEthernet|HundredGigabitEthernet|"
                    r"Ethernet|GE|XGE|MGE|BAGG|Eth|Po)[A-Za-z0-9/.:-]*)\s+"
                    r"(?P<name>\S+)\s*$",
                    line, re.I,
                )
                if mrow:
                    nb = LldpNeighbor(
                        sys_name=mrow.group("name"),
                        local_port=mrow.group("local"),
                        chassis_id=mrow.group("chassis"),
                        port_id=mrow.group("portid"),
                    )
                    save(current_switch, mrow.group("local"), nb)
                continue

            # ---------- (B) 详细格式 ----------
            m = re.search(r"LLDP neighbor-information of port\s+\d+\[([^\]]+)\]", line, re.I)
            if m:
                flush_block()
                mode = "detail"
                block_port = m.group(1)
                block_nb = LldpNeighbor()
                seen_index = False
                continue
            if mode != "detail" or block_nb is None:
                continue
            if re.match(r"^Neighbor index\s*:", line, re.I):
                if seen_index:
                    flush_block()
                else:
                    seen_index = True
                continue
            kv = re.match(r"^([^:]+?)\s*:\s*(.+)$", line)
            if not kv:
                continue
            key, val = kv.group(1).strip().lower(), kv.group(2).strip()
            if key == "system name":
                block_nb.sys_name = val
            elif key == "chassis id":
                block_nb.chassis_id = val
            elif key == "port id" and not block_nb.port_id:
                block_nb.port_id = val
            elif key.startswith("system capabilities"):
                block_nb.capabilities = val
            elif key == "system description":
                block_nb.sys_desc = val

        flush_block()
    return result


def parse_aggregation(paths: Iterable[Path]) -> dict[tuple[str, str], str]:
    """
    解析 display link-aggregation verbose，建立 {(交换机, 成员端口规范名): 聚合口规范名}。

    典型结构：
        Aggregate Interface: Bridge-Aggregation1
          ...
        Port        Status  Priority Oper-Key
        XGE1/0/51(R) s      32768    1
        XGE1/0/52    s      32768    1
        ...
        Remote:                          <- Remote 段不算成员，忽略
    """
    member2agg: dict[tuple[str, str], str] = {}
    agg_re = re.compile(r"^Aggregate\s+Interface\s*:\s*(\S+)", re.I)
    # 成员口行：端口名（可带 (R)/(D) 后缀），后跟状态/优先级等；排除表头与关键字
    member_re = re.compile(
        r"^((?:GE|XGE|MGE|TGE|HGE|FE|BAGG|Eth|Po|Bridge|Ten|Forty|Hundred)[A-Za-z0-9/.:-]*?)(\([RD]\))?\s+",
        re.I,
    )
    stop_words = ("port", "remote", "local", "actor", "system", "flag", "aggregate",
                  "aggregation", "loadsharing", "management", "priority", "index",
                  "oper-key", "status", "portstatus", "flags", "default")

    for path in paths:
        try:
            text, _ = read_text_auto(path)
        except OSError:
            continue
        current_switch = path.stem
        current_agg: str | None = None
        in_remote = False

        for raw in text.splitlines():
            line = raw.strip()
            if not line:
                continue
            sm = SWITCH_RE.search(line)
            if sm:
                current_switch = sm.group(1)

            m = agg_re.match(line)
            if m:
                current_agg = norm_port(m.group(1))   # Bridge-Aggregation1 -> ?
                in_remote = False
                continue
            if re.match(r"^Remote\s*:", line, re.I):
                in_remote = True
                continue
            if re.match(r"^Local\s*:", line, re.I):
                in_remote = False
                continue
            if not current_agg or in_remote:
                continue
            mm = member_re.match(line)
            if not mm:
                continue
            port_raw = mm.group(1)
            if port_raw.lower() in stop_words:
                continue
            # 聚合口自身不登记为成员
            if norm_port(port_raw) == current_agg:
                continue
            member2agg.setdefault((current_switch, norm_port(port_raw)), current_agg)

    return member2agg


def collect_device_names(paths: Iterable[Path], port_by_switch: dict) -> set[str]:
    """收集日志所涉及的全部设备名：来自 <提示符> 与已解析的交换机名。"""
    names: set[str] = set()
    for path in paths:
        try:
            text, _ = read_text_auto(path)
        except OSError:
            continue
        for m in SWITCH_RE.finditer(text):
            names.add(m.group(1).strip())
    names.update(k for k in port_by_switch if k)
    return names


# ===========================================================================
# 3. 生成输出行
# ===========================================================================

DUP_MARK = "存在重复MAC"   # 因重复 MAC 排除被清空的单元格标注


@dataclass
class OutRow:
    seq: int
    switch: str
    port: str
    agg: str          # 所属聚合口，物理口属于某聚合口时填充，否则空
    status: str
    mac: str = ""
    ip: str = ""


# 核心交换机命名特征：用于区分「接入上联口」还是「核心下联口」（仅标注，不影响排除）
CORE_NAME_HINT = re.compile(r"(core|cor|cs\b|-cs|c7503|s7503|s7500|s10500|s12500)", re.I)


def is_interconnect(local_switch: str, port_norm: str,
                    lldp: LldpNeighbor | None,
                    device_names: set[str]) -> tuple[bool, str, str]:
    """
    判断是否为互联口（接入上联口 / 核心下联口 / 堆叠互联口）——只依据 LLDP。
    规则：
      1) 本端交换机名 == 对端 System Name → 堆叠互联口
      2) 对端 System Name 命中「日志所涉及的全部设备名」→ 互联口
    返回 (是否互联口, 对端系统名, 判断类型)。
    """
    if lldp is None or not lldp.sys_name:
        return False, "", ""
    peer = lldp.sys_name.strip()
    # 规则1：堆叠（本端名 == 对端名）
    if peer.lower() == local_switch.strip().lower():
        return True, peer, "堆叠互联口"
    # 规则2：对端命中设备名集合
    for name in device_names:
        if name.strip().lower() == peer.lower():
            return True, name.strip(), ""
    return False, peer, ""


def resolve_dup_mac(mac_by_switch: dict, agg_map: dict[tuple[str, str], str],
                    port_by_switch: dict, arp_by_mac: dict[str, str],
                    skip_ports: set[tuple[str, str]]):
    """
    重复 MAC 处理：同一交换机内，若某物理口的 MAC 与其所属聚合口上的 MAC 相同，
    则保留聚合口那条，删除物理口上的该 MAC（只删 MAC，端口行本身保留）。

    返回 (处理后的 mac_by_switch 副本, 排除记录列表)。
    排除记录元素: (交换机, 端口, 状态, MAC地址, IP地址, 所属聚合口)
    """
    # 聚合口 -> 成员口（跳过已被互联口排除的端口）
    agg_members: dict[tuple[str, str], list[str]] = defaultdict(list)
    for (switch, port), agg in agg_map.items():
        if (switch, port) in skip_ports or (switch, agg) in skip_ports:
            continue
        agg_members[(switch, agg)].append(port)

    # 深拷贝一份 MAC 表，避免改动原始数据
    result = {
        sw: {p: list(macs) for p, macs in ports.items()}
        for sw, ports in mac_by_switch.items()
    }
    excluded: list[tuple[str, str, str, str, str, str]] = []

    for (switch, agg), members in agg_members.items():
        agg_macs = set(result.get(switch, {}).get(agg, []))
        if not agg_macs:
            continue
        for member in members:
            member_macs = result.get(switch, {}).get(member, [])
            dup = [m for m in member_macs if m in agg_macs]
            for mac in dup:
                # 只删该物理口上的这个 MAC
                result[switch][member] = [m for m in result[switch][member] if m != mac]
                port_raw, status, _ = port_by_switch.get(switch, {}).get(
                    member, (member, "—", "")
                )
                excluded.append((
                    switch, port_raw, status,
                    display_mac(mac), arp_by_mac.get(mac, ""), agg,
                ))

    return result, excluded


def build_rows(arp_by_mac, mac_by_switch, port_by_switch,
               lldp: dict[tuple[str, str], LldpNeighbor] | None = None,
               device_names: set[str] | None = None,
               agg_map: dict[tuple[str, str], str] | None = None):
    """
    先把所有信息整理成行，再用 LLDP 判断并排除互联口。
    若被判互联口的是聚合成员口，则把整个聚合口也一并排除。
    最后处理重复 MAC（物理口与聚合口相同 → 删物理口 MAC）。
    返回 (主表行, 被排除的互联口列表, 重复MAC排除列表)。
    互联口元素: (交换机, 端口, 状态, MAC数, 对端系统名, 端口类型, 排除原因)
    """
    lldp = lldp or {}
    device_names = device_names or set()
    agg_map = agg_map or {}

    # ---- 第1遍：找出所有直接命中的互联口，并收集需连带排除的聚合口 ----
    direct: dict[tuple[str, str], tuple[str, str, str]] = {}  # (sw,port) -> (peer, ptype, reason)
    agg_to_exclude: set[tuple[str, str]] = set()
    for switch, ports in port_by_switch.items():
        for port_norm in ports:
            is_up, peer, stack_type = is_interconnect(
                switch, port_norm, lldp.get((switch, port_norm)), device_names
            )
            if not is_up:
                continue
            ptype = stack_type or (
                "核心下联口" if CORE_NAME_HINT.search(switch) else "接入上联口"
            )
            direct[(switch, port_norm)] = (peer, ptype, "LLDP对端命中")
            # 该端口若属于某聚合口，聚合口也要排除
            agg = agg_map.get((switch, port_norm))
            if agg:
                agg_to_exclude.add((switch, agg))

    # 给需连带排除的聚合口补一条原因
    uplink_info: dict[tuple[str, str], tuple[str, str, str]] = dict(direct)
    for sw, agg in agg_to_exclude:
        if (sw, agg) not in uplink_info:
            uplink_info[(sw, agg)] = ("—", "聚合口连带排除", "成员口为互联口")

    # ---- 第2遍：重复 MAC 处理（物理口 MAC == 所属聚合口 MAC → 删物理口 MAC）----
    skip_ports = set(uplink_info.keys())
    mac_resolved, dup_excluded = resolve_dup_mac(
        mac_by_switch, agg_map, port_by_switch, arp_by_mac, skip_ports
    )
    # 因重复 MAC 排除而被清空的端口（用于标注「存在重复MAC」）
    dup_cleared = {(sw, norm_port(port_raw)) for sw, port_raw, *_ in dup_excluded}

    # ---- 第3遍：生成结果，跳过互联口，用处理后的 MAC 表 ----
    rows: list[OutRow] = []
    uplinks: list[tuple[str, str, str, int, str, str, str]] = []
    seq = 1
    for switch, ports in port_by_switch.items():
        mac_map = mac_resolved.get(switch, {})
        for port_norm, (port_raw, status, desc) in ports.items():
            if (switch, port_norm) not in uplink_info:
                # 物理口若属于某聚合口，填其聚合口名；聚合口本身留空
                agg_of_port = agg_map.get((switch, port_norm), "")
                if agg_of_port == port_norm:
                    agg_of_port = ""
                macs = sorted(set(mac_map.get(port_norm, [])))
                if not macs:
                    # 因重复 MAC 排除被清空 → 标注；本来无 MAC → 留空
                    mark = DUP_MARK if (switch, port_norm) in dup_cleared else ""
                    rows.append(OutRow(seq, switch, port_raw, agg_of_port, status, mark))
                    seq += 1
                else:
                    for mac in macs:
                        rows.append(OutRow(
                            seq, switch, port_raw, agg_of_port, status,
                            display_mac(mac), arp_by_mac.get(mac, ""),
                        ))
                        seq += 1

    # 汇总被排除端口（含未在端口表中出现的聚合口）
    for (switch, port_norm), (peer, ptype, reason) in uplink_info.items():
        ports = port_by_switch.get(switch, {})
        if port_norm in ports:
            port_raw, status, _ = ports[port_norm]
            mac_count = len(set(mac_by_switch.get(switch, {}).get(port_norm, [])))
        else:
            port_raw, status, mac_count = port_norm, "—", 0
        uplinks.append((switch, port_raw, status, mac_count, peer, ptype, reason))

    return rows, uplinks, dup_excluded


# ===========================================================================
# 4. 写 Excel
# ===========================================================================

HEADERS = ["序号", "交换机名称", "端口", "所属聚合口", "端口状态", "MAC地址", "IP地址"]


def write_excel(rows: list[OutRow], out_path: Path, port_count: int,
                uplinks: list[tuple[str, str, str, int, str, str, str]] | None = None,
                dup_mac: list[tuple[str, str, str, str, str, str]] | None = None) -> None:
    uplinks = uplinks or []
    dup_mac = dup_mac or []
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "端口对应表"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="305496")
    dup_fill = PatternFill("solid", fgColor="FFFF00")

    # 表头
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    # 数据
    for r in rows:
        ws.append([r.seq, r.switch, r.port, r.agg, r.status, r.mac, r.ip])

    # 统计重复 MAC（非空，排除「存在重复MAC」标注文字）
    mac_counts: dict[str, int] = defaultdict(int)
    for r in rows:
        if r.mac and r.mac != DUP_MARK:
            mac_counts[r.mac] += 1

    # 先设样式，后合并单元格（避免 MergedCell 赋值问题）
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(HEADERS)):
        for c in row:
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")

    for i in range(2, ws.max_row + 1):
        cell = ws.cell(i, 6)   # MAC 列现为第 6 列
        if cell.value and mac_counts.get(str(cell.value), 0) > 1:
            cell.fill = dup_fill

    # 合并同一交换机 + 同一端口的「端口」列（第 3 列）
    start = 2
    merge_ranges: list[tuple[int, int]] = []
    for i in range(2, ws.max_row + 2):
        cur_key = (
            ws.cell(i, 2).value, ws.cell(i, 3).value
        ) if i <= ws.max_row else None
        prev_key = (
            ws.cell(start, 2).value, ws.cell(start, 3).value
        ) if start <= ws.max_row else None
        if cur_key != prev_key:
            if i - 1 > start:
                merge_ranges.append((start, i - 1))
            start = i

    for s, e in merge_ranges:
        # 端口(3)、所属聚合口(4)、端口状态(5) 随同一端口纵向合并
        for col in (3, 4, 5):
            ws.merge_cells(start_row=s, start_column=col, end_row=e, end_column=col)
            ws.cell(s, col).alignment = Alignment(horizontal="center", vertical="center")

    # 列宽 / 冻结 / 筛选
    for idx, width in enumerate([7, 30, 16, 16, 11, 20, 17], 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    if ws.max_row >= 1:
        ws.auto_filter.ref = f"A1:G{ws.max_row}"

    # ---- 已排除的互联口页签（LLDP / 堆叠 / 聚合连带，便于核对）----
    if uplinks:
        ws4 = wb.create_sheet("已排除互联口")
        up_headers = ["交换机名称", "端口", "端口状态", "端口MAC数", "对端系统名", "端口类型", "排除原因"]
        ws4.append(up_headers)
        for c in ws4[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border
        for item in sorted(uplinks):
            ws4.append(list(item))
        for row in ws4.iter_rows(min_row=2, max_row=ws4.max_row, max_col=len(up_headers)):
            for c in row:
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for idx, width in enumerate([30, 16, 11, 12, 26, 16, 16], 1):
            ws4.column_dimensions[get_column_letter(idx)].width = width
        ws4.freeze_panes = "A2"

    # ---- 重复 MAC 排除页签（物理口与聚合口重复，删物理口 MAC）----
    if dup_mac:
        ws5 = wb.create_sheet("已排除重复MAC")
        dup_headers = ["交换机名称", "端口", "端口状态", "被删MAC地址", "IP地址", "保留的聚合口"]
        ws5.append(dup_headers)
        for c in ws5[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border
        for item in sorted(dup_mac):
            ws5.append(list(item))
        for row in ws5.iter_rows(min_row=2, max_row=ws5.max_row, max_col=len(dup_headers)):
            for c in row:
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for idx, width in enumerate([30, 16, 11, 20, 17, 16], 1):
            ws5.column_dimensions[get_column_letter(idx)].width = width
        ws5.freeze_panes = "A2"

    wb.save(out_path)

    dup_count = sum(1 for v in mac_counts.values() if v > 1)
    print(f"[完成] 二层端口 {port_count} 个，展开为 {len(rows)} 行")
    print(f"[完成] 重复 MAC {dup_count} 个（已标黄）")
    print(f"[完成] Excel 已生成：{out_path}")


# ===========================================================================
# 5. 输入辅助 + 示例
# ===========================================================================

def collect_logs(root: Path) -> list[Path]:
    if root.is_file():
        return [root]
    if not root.exists():
        return []
    return sorted(
        p for p in root.rglob("*")
        if p.is_file() and p.suffix.lower() in (".txt", ".log")
        and p.name != "uplink_ports.txt"   # 排除配置清单，不当日志解析
    )


def make_demo(root: Path) -> None:
    root.mkdir(parents=True, exist_ok=True)
    content = """<CORE-SW-02>dis arp
                  Type: S-Static    D-Dynamic    O-Openflow    R-Rule    M-Multiport    I-Invalid
IP address      MAC address    VLAN/VSI  Interface        Aging Type
10.10.252.6      00e0-fc00-0005 1200      BAGG1            622   D
10.10.6.16       00e0-fc00-0007 1206      BAGG144         1127  D
10.10.6.18       00e0-fc00-0008 1206      BAGG111         359   D
10.10.6.20       00e0-fc00-0002 1201      GE1/0/1         512   D
10.10.6.33       00e0-fc00-0004 1206      GE1/0/1         1171  D
10.10.6.34       00e0-fc00-0003 1206      GE1/0/1         1152  D

<ACC-SW-01>dis mac-address
MAC Address    VLAN ID  State      Port/Nickname   Aging
00e0-fc00-0009 1        Learned    GE1/0/15       Y
00e0-fc00-0005 1200     Learned    BAGG1          Y
00e0-fc00-0001 1201     Learned    GE1/0/7        Y
00e0-fc00-0001 1201     Learned    GE1/0/3        Y
00e0-fc00-0002 1201     Learned    GE1/0/1        Y
00e0-fc00-0004 1206     Learned    GE1/0/1        Y
00e0-fc00-0003 1206     Learned    GE1/0/1        Y
00e0-fc00-0007 1206     Learned    BAGG144        Y
00e0-fc00-0001 1201     Learned    BAGG144        Y
00e0-fc00-0008 1206     Learned    BAGG111        Y

<ACC-SW-01>dis int brief
Brief information on interfaces in route mode:
Link: ADM - administratively down; Stby - standby
Protocol: (s) - spoofing
Interface            Link Protocol Primary IP      Description
InLoop0              UP   UP(s)    --
MGE0/0/0             UP   UP       10.10.100.1
NULL0                UP   UP(s)    --
Vlan999              UP   UP       192.0.2.1      MAD-BFD

Brief information on interfaces in bridge mode:
Link: ADM - administratively down; Stby - standby
Speed: (a) - auto
Duplex: (a)/A - auto; H - half; F - full
Type: A - access; T - trunk; H - hybrid
Interface   Link  Speed  Duplex  Type PVID Description
BAGG1       UP    40G(a) F(a)    T    1    to_CORE-SW-01
BAGG111     UP    2G(a)  F(a)    A    105  app-server-02
BAGG144     UP    2G(a)  F(a)    A    106  app-server-01
GE1/0/1     DOWN  auto   A       T    1    app-server-01:10.10.2.15
GE1/0/3     UP    1G(a)  F(a)    A    1201 db-server-02
GE1/0/7     UP    1G(a)  F(a)    A    1201 db-server-01
GE1/0/15    ADM   auto   A       A    1    unused-port
GE1/0/2     DOWN  auto   A       A    1    empty-port
GE1/0/48    UP    1G(a)  F(a)    T    1    to_AS8
XGE1/0/49   UP    10G(a) F(a)    T    1    to_AS8
XGE1/0/50   UP    10G(a) F(a)    T    1    to_AS8
XGE1/0/51   UP    10G(a) F(a)    T    1    to_CORE
XGE1/0/52   UP    10G(a) F(a)    T    1    to_CORE
XGE2/0/51   UP    10G(a) F(a)    T    1    to_CORE
XGE2/0/52   UP    10G(a) F(a)    T    1    to_CORE
GE2/0/48    UP    1G(a)  F(a)    T    1    to_AS8

<ACC-SW-01>dis lldp nei list
Chassis ID : * - Nearest non-TP0 bridge neighbor
             # - Nearest customer bridge neighbor
             Default - Nearest bridge neighbor
Local Interface Chassis ID      Port ID                    System Name
GE1/0/48        00e0-fc00-000b GigabitEthernet2/0/48      DIST-SW-01
XGE1/0/49       00e0-fc00-000b Ten-GigabitEthernet2/0/50   DIST-SW-01
XGE1/0/50       00e0-fc00-000b Ten-GigabitEthernet2/0/49   DIST-SW-01
XGE1/0/51       00e0-fc00-000b Ten-GigabitEthernet2/0/51   CORE-SW-01
XGE1/0/52       00e0-fc00-000b Ten-GigabitEthernet2/0/52   CORE-SW-01
XGE2/0/51       00e0-fc00-000b Ten-GigabitEthernet1/0/51   CORE-SW-01
XGE2/0/52       00e0-fc00-000b Ten-GigabitEthernet1/0/52   CORE-SW-01
MGE0/0/0        00e0-fc00-000d GigabitEthernet1/0/30      OOB-SW-01
GE2/0/48        00e0-fc00-000b GigabitEthernet1/0/48      DIST-SW-01

<ACC-SW-01>display link-aggregation verbose
Loadsharing Type: Shar -- Loadsharing, NonS -- Non-Loadsharing
Port Status: S -- Selected, U -- Unselected, I -- Individual
Port: A -- Auto port, M -- Management port, R -- Reference port
Flags:  A -- LACP_Activity, B -- LACP_Timeout, C -- Aggregation,
        D -- Synchronization, E -- Collecting, F -- Distributing,
        G -- Defaulted, H -- Expired

Aggregate Interface: Bridge-Aggregation1
Aggregation Mode: Static
Loadsharing Type: Shar
Management VLANs: None
Port                  Status   Priority Oper-Key
XGE1/0/51(R)          S        32768    1
XGE1/0/52             S        32768    1
XGE2/0/51             S        32768    1
XGE2/0/52             S        32768    1

Aggregate Interface: Bridge-Aggregation113
Aggregation Mode: Dynamic
Loadsharing Type: Shar
Management VLANs: None
System ID: 0x8000, 00e0-fc00-000c
Local:
Port                  Status   Priority Index   Oper-Key               Flag
GE1/0/13              S        32768    5        2                      {ACDEF}
GE2/0/13              S        32768    6        2                      {ACDEF}
Remote:
Actor                 Priority Index   Oper-Key SystemID               Flag
GE1/0/13              0        2        0        0x0  , 00e0-fc00-0006   {ABCDEF}
GE2/0/13(R)           0        1        0        0x0  , 00e0-fc00-0006   {ABCDEF}

Aggregate Interface: Bridge-Aggregation144
Aggregation Mode: Static
Loadsharing Type: Shar
Management VLANs: None
Port                  Status   Priority Oper-Key
GE1/0/3               S        32768    3

<DIST-SW-01>dis arp
IP address      MAC address    VLAN/VSI  Interface        Aging Type
10.10.7.1        00e0-fc00-000b 1201      GE1/0/48         300   D

<CORE-SW-01>dis arp
IP address      MAC address    VLAN/VSI  Interface        Aging Type
10.10.7.2        00e0-fc00-000a 1201      XGE1/0/15        300   D
"""
    (root / "sample_logs.txt").write_text(content, encoding="utf-8")
    print(f"[演示] 示例日志已写入：{root / 'sample_logs.txt'}")


# ===========================================================================
# 6. 主流程
# ===========================================================================

def main() -> None:
    # PyCharm 直接运行时，以脚本所在目录为基准
    base_dir = Path(__file__).resolve().parent

    ap = argparse.ArgumentParser(description="H3C 交换机日志 → 端口/MAC/IP 对应表")
    ap.add_argument("--input", default=str(base_dir / "port-ip"),
                    help="日志目录（默认：脚本同目录 port-ip），读取其中所有 .log / .txt")
    ap.add_argument("--output", default=str(base_dir / "端口对应表.xlsx"),
                    help="输出 Excel 路径（默认：脚本同目录 端口对应表.xlsx）")
    ap.add_argument("--demo", action="store_true",
                    help="在 port-ip 目录生成示例日志并跑通全流程")
    args = ap.parse_args()

    root, out = Path(args.input), Path(args.output)
    if args.demo:
        make_demo(root)

    logs = collect_logs(root)
    if not logs:
        sys.exit(f"[错误] 在 {root} 下没有找到 .txt / .log 日志。")

    # ===== 第1步：整理所有信息 =====
    arp_by_mac, mac_by_switch, port_by_switch = parse_logs(logs)
    port_count = sum(len(v) for v in port_by_switch.values())
    mac_count = sum(len(m) for ports in mac_by_switch.values() for m in ports.values())
    print(f"[读取] 日志文件 {len(logs)} 个 / ARP {len(arp_by_mac)} 条 / "
          f"MAC 表 {mac_count} 条 / 二层端口 {port_count} 个")

    if not port_by_switch:
        sys.exit("[错误] 未解析到二层端口，请检查 dis int brief 日志格式（bridge mode 段）。")

    device_names = collect_device_names(logs, port_by_switch)
    print(f"[设备名] 日志涉及 {len(device_names)} 台设备：" + ", ".join(sorted(device_names)))

    lldp = parse_lldp(logs)
    print(f"[LLDP] 解析到 {len(lldp)} 个端口邻居")

    agg_map = parse_aggregation(logs)
    print(f"[聚合] 解析到 {len(agg_map)} 个成员口→聚合口映射")

    # ===== 第2步：判断互联口（LLDP / 堆叠 / 聚合连带）=====
    # ===== 第3步：重复 MAC 处理（物理口与聚合口相同 → 删物理口 MAC）=====
    rows, uplinks, dup_excluded = build_rows(
        arp_by_mac, mac_by_switch, port_by_switch,
        lldp=lldp, device_names=device_names, agg_map=agg_map,
    )
    type_count: dict[str, int] = defaultdict(int)
    for u in uplinks:
        type_count[u[5]] += 1
    detail = " / ".join(f"{k} {v}" for k, v in sorted(type_count.items()))
    print(f"[互联口] 排除 {len(uplinks)} 个（{detail}）（详见 Excel「已排除互联口」页签）")
    print(f"[重复MAC] 删除物理口重复 MAC {len(dup_excluded)} 条"
          f"（详见 Excel「已排除重复MAC」页签）")
    write_excel(rows, out, port_count, uplinks, dup_excluded)


if __name__ == "__main__":
    main()
