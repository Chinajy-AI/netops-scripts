#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""汇总 H3C 交换机日志中的光模块信息与 XGE 端口状态。

用法：
    python parse_transceivers.py [日志目录] [-o 输出文件] [--csv] [--no-dedupe]

默认扫描当前工作目录下的 port-manuinfo 目录中的所有文件，输出 <日志目录>/光模块序列号汇总.xlsx。

兼容的日志内容：
  1. display transceiver manuinfo interface（完整格式：端口、序列号、日期、absent）
  2. display transceiver manuinfo interface | in Serial（简略格式：只有序列号）
  3. The transceiver does not support this function.（型号不支持，状态填「未知」）
  4. display interface brief（XGE 端口的 Link / Protocol 状态）
     route 段有 Protocol 列；bridge 段没有 Protocol 列，该列留空。
表格只列 XGE 端口（XGE / Ten-GigabitEthernet），HundredGigE 等其他端口不列。
XGE1/0/1 与 Ten-GigabitEthernet1/0/1 视为同一端口，统一显示为 Ten-GigabitEthernet 并合并为一行。
"""

import argparse
import csv
import re
import sys
from pathlib import Path

# 去掉终端控制字符（如日志里出现的 ESC[1D ESC[J）
ANSI_RE = re.compile(r"\x1b\[[0-?]*[ -/]*[@-~]")
# 提示符/命令回显：<设备名>...，排除帮助输出里的 <cr>
PROMPT_RE = re.compile(r"^<([^<>\r\n]{2,})>")
# 光模块端口块起始行，例如 Ten-GigabitEthernet1/0/1 transceiver manufacture information:
PORT_RE = re.compile(
    r"^([A-Za-z][A-Za-z0-9-]*\d+(?:/\d+)+)\s+transceiver\s+manufacture\s+information\s*:\s*$",
    re.IGNORECASE,
)
SERIAL_RE = re.compile(r"Manu\.\s*Serial\s*Number\s*:\s*(\S+)", re.IGNORECASE)
DATE_RE = re.compile(r"Manufacturing\s*Date\s*:\s*(.+?)\s*$", re.IGNORECASE)
ABSENT_RE = re.compile(r"The\s+transceiver\s+is\s+absent\.", re.IGNORECASE)
UNSUPPORTED_RE = re.compile(
    r"The\s+transceiver\s+does\s+not\s+support\s+this\s+function\.", re.IGNORECASE
)

# display interface brief 相关
ROUTE_MODE_RE = re.compile(r"Brief information on interfaces in route mode", re.IGNORECASE)
BRIDGE_MODE_RE = re.compile(r"Brief information on interfaces in bridge mode", re.IGNORECASE)
BRIEF_HEADER_RE = re.compile(r"^Interface\s+Link\s+(\S+)", re.IGNORECASE)
# 第二列限定为 Link 状态，避免把 "XGE1/2/0/1 transceiver manufacture information:" 误认成端口状态行
BRIEF_XGE_RE = re.compile(
    r"^((?:XGE|Ten-GigabitEthernet)\d+(?:/\d+)+)\s+(UP|DOWN|ADM|Stby)\s+(\S+)",
    re.IGNORECASE,
)
XGE_PORT_RE = re.compile(r"^(?:XGE|Ten-GigabitEthernet)\d+(?:/\d+)+$", re.IGNORECASE)

HEADERS = ["序号", "设备名称", "端口号", "Link状态", "Protocol状态",
           "是否有光模块", "光模块序列号", "光模块生产日期"]


def read_text(path: Path) -> str:
    """优先 UTF-8，失败则按 GBK 读取（兼容中文 Windows 导出）。"""
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        return path.read_text(encoding="gbk", errors="replace")


def is_xge(port: str) -> bool:
    """XGE / Ten-GigabitEthernet 属于 XGE 端口，HundredGigE 等不算。"""
    return bool(XGE_PORT_RE.match(port))


def normalize_port(port: str) -> str:
    """XGE1/0/1 与 Ten-GigabitEthernet1/0/1 是同一端口，统一为后者。"""
    m = re.match(r"^XGE(\d+(?:/\d+)+)$", port, re.IGNORECASE)
    return "Ten-GigabitEthernet" + m.group(1) if m else port


def make_tx_row(device, port, has_module, serial, date, source, brief=False):
    return {
        "device": device or "",
        "port": port or "",
        "has": has_module,
        "serial": serial or "",
        "date": date or "",
        "source": source,
        "brief": brief,  # 来自只有序列号的简略格式日志
    }


def parse_file(path: Path, tx_rows: list, brief_rows: list, stats: dict) -> None:
    """解析单个文件：光模块信息进 tx_rows，端口状态进 brief_rows。"""
    device = None
    current_port = None
    pending = None  # 已读到序列号、还没读到生产日期的记录
    brief_has_protocol = False

    def flush():
        nonlocal pending
        if pending is not None:
            tx_rows.append(pending)
            pending = None

    for raw in read_text(path).splitlines():
        # 部分交换机导出含 NUL 字节，需清除
        line = ANSI_RE.sub("", raw).replace("\x00", "").rstrip("\r")
        stripped = line.strip()

        m = PROMPT_RE.match(line)
        if m and m.group(1).strip().lower() != "cr":
            flush()
            device = m.group(1).strip()
            current_port = None
            continue

        if ROUTE_MODE_RE.search(stripped):
            brief_has_protocol = True
            continue
        if BRIDGE_MODE_RE.search(stripped):
            brief_has_protocol = False
            continue
        m = BRIEF_HEADER_RE.match(stripped)
        if m:
            brief_has_protocol = m.group(1).lower() == "protocol"
            continue
        m = BRIEF_XGE_RE.match(stripped)
        if m and device:
            brief_rows.append({
                "device": device,
                "port": m.group(1),
                "link": m.group(2),
                # bridge 段没有 Protocol 列，留空而不是拿 Speed 冒充
                "protocol": m.group(3) if brief_has_protocol else "",
                "source": path.name,
            })
            stats["brief_ports"] += 1
            continue

        m = PORT_RE.match(line)
        if m:
            flush()
            current_port = m.group(1)
            continue

        if ABSENT_RE.search(stripped):
            flush()
            if device and current_port:
                tx_rows.append(make_tx_row(device, current_port, "否", "", "", path.name))
                stats["absent"] += 1
            current_port = None
            continue

        if UNSUPPORTED_RE.search(stripped):
            # 模块在位但型号不支持读取制造信息，状态记为「未知」而非「否」
            flush()
            if device and current_port:
                tx_rows.append(make_tx_row(device, current_port, "未知", "", "", path.name))
                stats["unsupported"] += 1
            current_port = None
            continue

        m = SERIAL_RE.search(stripped)
        if m:
            serial = m.group(1)
            if current_port:
                # 完整格式：等生产日期读完再落库
                flush()
                pending = make_tx_row(device, current_port, "是", serial, "", path.name)
            elif device:
                # 简略格式：只有序列号，端口/日期无从得知
                tx_rows.append(make_tx_row(device, "", "是", serial, "", path.name, brief=True))
                stats["brief"] += 1
            continue

        m = DATE_RE.search(stripped)
        if m and pending is not None:
            pending["date"] = m.group(1)

    flush()


def score(row: dict) -> int:
    """信息完整度得分，用于去重时保留最完整的那条。"""
    return sum(bool(row[k]) for k in ("port", "serial", "date"))


def dedupe_tx(rows: list, stats: dict) -> list:
    """只合并同一设备、跨日志文件重复导出的光模块记录。

    同一次导出内重复出现的序列号视为不同端口上的模块，全部保留。
    """
    groups = {}
    for row in rows:
        if row["serial"]:
            key = ("S", row["device"], row["serial"])
        else:
            key = ("A", row["device"], row["port"])
        groups.setdefault(key, []).append(row)

    result = []
    for group in groups.values():
        by_source = {}
        for row in group:
            by_source.setdefault(row["source"], []).append(row)
        # 信息最完整的那次导出为准；并列时取最先出现的文件
        best_source = min(
            by_source,
            key=lambda source: (-sum(score(r) for r in by_source[source]), source),
        )
        result.extend(by_source[best_source])

    stats["duplicates_removed"] = len(rows) - len(result)
    return result


def dedupe_brief(rows: list, stats: dict) -> list:
    """同一设备同一端口只保留一条端口状态；route 段的 Protocol 优先。"""
    groups = {}
    for row in rows:
        groups.setdefault((row["device"], row["port"]), []).append(row)
    result = [
        min(group, key=lambda r: (-int(bool(r["protocol"])), -int(bool(r["link"])), r["source"]))
        for group in groups.values()
    ]
    stats["brief_duplicates_removed"] = len(rows) - len(result)
    return result


def natural_key(text: str):
    """让 1/0/2 排在 1/0/10 前面。"""
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", text)]


def merge_rows(tx_rows: list, brief_rows: list, stats: dict) -> list:
    """按设备 + XGE 端口合并光模块信息与端口状态，端口从小到大排列。

    XGE 与 Ten-GigabitEthernet 端口名先归一化，避免同一端口生成两行。
    """
    raw_ports = {(r["device"], r["port"]) for r in tx_rows if r["port"] and is_xge(r["port"])}
    raw_ports |= {(r["device"], r["port"]) for r in brief_rows}
    stats["alias_merged"] = len(raw_ports) - len({
        (device, normalize_port(port)) for device, port in raw_ports
    })

    tx_by_port = {}
    for row in tx_rows:
        if not row["port"]:
            continue  # 简略格式的序列号没有端口，后面单独列出
        if not is_xge(row["port"]):
            stats["non_xge_tx"] += 1
            continue
        key = (row["device"], normalize_port(row["port"]))
        if key not in tx_by_port or score(row) > score(tx_by_port[key]):
            tx_by_port[key] = row

    brief_by_port = {(r["device"], normalize_port(r["port"])): r for r in brief_rows}

    result = []
    devices = set(d for d, _ in tx_by_port) | set(d for d, _ in brief_by_port)
    for device in sorted(devices, key=natural_key):
        ports = set(p for d, p in tx_by_port if d == device) | set(
            p for d, p in brief_by_port if d == device
        )
        for port in sorted(ports, key=natural_key):
            tx = tx_by_port.get((device, port))
            br = brief_by_port.get((device, port))
            result.append({
                "device": device,
                "port": port,
                "link": br["link"] if br else "",
                "protocol": br["protocol"] if br else "",
                "has": tx["has"] if tx else "",
                "serial": tx["serial"] if tx else "",
                "date": tx["date"] if tx else "",
                "brief": tx["brief"] if tx else False,
            })

    # 简略格式只有序列号、没有端口可关联，保留在表格末尾，不参与 XGE 筛选
    loose = sorted(
        (r for r in tx_rows if not r["port"]),
        key=lambda r: (natural_key(r["device"]), r["serial"]),
    )
    for row in loose:
        result.append({
            "device": row["device"],
            "port": "",
            "link": "",
            "protocol": "",
            "has": row["has"],
            "serial": row["serial"],
            "date": row["date"],
            "brief": True,
        })
    return result


def table_values(rows: list):
    """生成带序号的表格数据。"""
    return [
        [index, r["device"], r["port"], r["link"], r["protocol"],
         r["has"], r["serial"], r["date"]]
        for index, r in enumerate(rows, 1)
    ]


def write_xlsx(rows: list, output: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "光模块汇总"
    ws.append(HEADERS)

    header_fill = PatternFill("solid", fgColor="D9E2F3")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for values in table_values(rows):
        ws.append(values)

    for col, width in enumerate([8, 32, 24, 12, 16, 14, 26, 18], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    for cells in ws.iter_rows(min_row=2):
        for cell in cells:
            cell.alignment = Alignment(vertical="center", horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(output)


def write_csv(rows: list, output: Path) -> None:
    with output.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS)
        writer.writerows(table_values(rows))


def main() -> int:
    parser = argparse.ArgumentParser(description="汇总交换机日志中的光模块信息与 XGE 端口状态")
    parser.add_argument("input_dir", nargs="?", default="port-manuinfo",
                        help="日志目录（默认：当前工作目录下的 port-manuinfo）")
    parser.add_argument("-o", "--output", help="输出文件路径（默认：<日志目录>/光模块序列号汇总.xlsx）")
    parser.add_argument("--csv", action="store_true", help="输出 CSV 而不是 Excel")
    parser.add_argument("--no-dedupe", action="store_true", help="保留所有原始记录，不去重")
    args = parser.parse_args()

    input_dir = Path(args.input_dir).expanduser().resolve()
    if not input_dir.is_dir():
        print(f"错误：日志目录不存在：{input_dir}", file=sys.stderr)
        return 1

    if args.output:
        output = Path(args.output).expanduser().resolve()
    else:
        output = input_dir / ("光模块序列号汇总.csv" if args.csv else "光模块序列号汇总.xlsx")

    # 扫描目录下所有文件（含子目录），排除脚本自身生成的汇总表和 Office 临时文件
    logs = sorted(
        p for p in input_dir.rglob("*")
        if p.is_file() and p.resolve() != output and not p.name.startswith("~$")
    )
    if not logs:
        print(f"错误：目录中没有可解析的文件：{input_dir}", file=sys.stderr)
        return 1

    tx_rows = []
    brief_rows = []
    stats = {
        "absent": 0, "brief": 0, "duplicates_removed": 0, "brief_ports": 0,
        "brief_duplicates_removed": 0, "non_xge_tx": 0, "alias_merged": 0,
        "unsupported": 0,
    }
    for path in logs:
        parse_file(path, tx_rows, brief_rows, stats)

    if not args.no_dedupe:
        tx_rows = dedupe_tx(tx_rows, stats)
        brief_rows = dedupe_brief(brief_rows, stats)
    rows = merge_rows(tx_rows, brief_rows, stats)

    output.parent.mkdir(parents=True, exist_ok=True)

    if args.csv:
        write_csv(rows, output)
    else:
        try:
            write_xlsx(rows, output)
        except ImportError:
            output = output.with_suffix(".csv")
            write_csv(rows, output)
            print("提示：未安装 openpyxl，已改为输出 CSV（可运行 pip install openpyxl 后重试）")

    present = sum(1 for r in rows if r["has"] == "是")
    absent = sum(1 for r in rows if r["has"] == "否")
    unknown = sum(1 for r in rows if r["has"] == "未知")
    no_info = sum(1 for r in rows if not r["has"])
    port_rows = sum(1 for r in rows if r["port"])
    print(f"处理文件：{len(logs)} 个")
    print(f"输出记录：{len(rows)} 条（XGE 端口 {port_rows} 条，无端口序列号 {len(rows) - port_rows} 条）")
    print(f"有光模块 {present} 条，无光模块 {absent} 条，型号不支持（未知）{unknown} 条，无光模块信息 {no_info} 条")
    print(f"端口状态记录 {stats['brief_ports']} 条，跨日志合并 {stats['brief_duplicates_removed']} 条")
    print(f"XGE/Ten-GigabitEthernet 别名合并 {stats['alias_merged']} 条")
    print(f"非 XGE 端口（未列入）{stats['non_xge_tx']} 条，跨日志重复光模块记录合并 {stats['duplicates_removed']} 条")
    print(f"结果文件：{output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
