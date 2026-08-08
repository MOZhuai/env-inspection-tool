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

