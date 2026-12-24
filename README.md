# netops-scripts

Network operations Python utilities for switch IP-to-port mapping and optical transceiver inventory parsing.

面向网络运维的两个 Python 命令行工具：从 H3C 交换机日志中整理「端口 / MAC / IP 对应表」，以及汇总光模块序列号与生产日期。

> All sample data in this repository is fictional (hostnames such as `ACC-SW-01`, addresses from `10.10.0.0/16` and `192.0.2.0/24`, MAC addresses `00e0-fc00-xxxx`).
> 仓库内所有示例数据均为虚构。

## Contents / 目录

```
netops-scripts/
├── port-manuinfo/
│   └── parse_transceivers.py        # 光模块序列号与生产日期汇总
├── switch-ip-port-mapper/
│   └── switch_ip_port_mapper.py     # 端口 / MAC / IP 对应表
├── requirements.txt
├── LICENSE
└── README.md
```

## Requirements / 依赖

- Python 3.9+
- `openpyxl` (Excel output)

```bash
pip install -r requirements.txt
```

## 1. port-manuinfo — transceiver inventory / 光模块信息汇总

Parses H3C `display transceiver manuinfo interface` and `display interface brief` output and writes one row per XGE port: device name, port, link/protocol state, module presence, serial number and manufacturing date.

解析 H3C `display transceiver manuinfo interface` 与 `display interface brief` 日志，按 XGE 端口输出：设备名称、端口号、Link/Protocol 状态、是否有光模块、光模块序列号、生产日期。

Features / 功能：

- Supports full output, the `| in Serial` short form, "transceiver is absent" and "does not support this function".
  兼容完整输出、`| in Serial` 简略格式、模块不在位、型号不支持四种情况。
- Treats `XGE1/0/1` and `Ten-GigabitEthernet1/0/1` as the same port.
- Merges repeated exports of the same device across log files.
- Reads UTF-8 or GBK logs and strips terminal control characters.
- Falls back to CSV if `openpyxl` is not installed.

Usage / 用法：

```bash
# Scan ./port-manuinfo and write ./port-manuinfo/光模块序列号汇总.xlsx
python port-manuinfo/parse_transceivers.py

python port-manuinfo/parse_transceivers.py /path/to/logs -o result.xlsx
python port-manuinfo/parse_transceivers.py /path/to/logs --csv
python port-manuinfo/parse_transceivers.py /path/to/logs --no-dedupe
```

## 2. switch-ip-port-mapper — IP-to-port mapping / 端口对应表

Correlates H3C switch logs (`dis int brief`, `dis mac-address`, `dis arp`, `dis lldp neighbor-information list`, `display link-aggregation verbose`) into a spreadsheet mapping each Layer 2 port to its MAC and IP addresses.

关联交换机日志，生成 Excel：序号 | 交换机名称 | 端口 | 所属聚合口 | 端口状态 | MAC地址 | IP地址。

Features / 功能：

- Lists every Layer 2 port (UP / DOWN / ADM), with or without learned MACs.
- One row per MAC on a port; duplicate MAC addresses are highlighted.
- Uses LLDP neighbor system names to exclude interconnect ports (uplinks, downlinks, stack links), including the aggregate interface they belong to.
- Removes a member port's MAC when the same MAC is learned on its aggregate interface, and records it on a separate sheet.
- Auto-detects log encoding (UTF-8, GBK, GB18030, BIG5, UTF-16).
- Extra sheets list excluded interconnect ports and removed duplicate MACs.

Usage / 用法：

```bash
cd switch-ip-port-mapper

# Put .log / .txt files into ./port-ip, then run. Output: ./端口对应表.xlsx
python switch_ip_port_mapper.py

python switch_ip_port_mapper.py --input /path/to/logs --output result.xlsx

# Generate fictional sample logs in ./port-ip and run the full pipeline
python switch_ip_port_mapper.py --demo
```

## License

MIT License. See [LICENSE](LICENSE).
