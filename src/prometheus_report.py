#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 支持多个 prometheus URL 与多个 match 规则；保留原有注释

import argparse
import datetime as dt
import re
import sys
import os
import time
import math
from typing import Dict, List, Tuple, Optional

import numpy as np
import pandas as pd
import requests

import matplotlib
matplotlib.use("Agg")  # 无界面后端，适合批量渲染/并行渲染
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib import font_manager as font_manager
from matplotlib import ticker as ticker

import concurrent.futures as futures
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font  # 用于条件着色
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

# ==================== 字体与基本工具 ====================
def configure_cn_font():
    """
    设置支持中文的字体（优先 微软雅黑/黑体），主进程与子进程都应调用。
    可避免 "Glyph missing from font Arial" 告警。
    """
    try:
        candidates = [
            ("Microsoft YaHei", r"C:\Windows\Fonts\msyh.ttc"),
            ("SimHei",          r"C:\Windows\Fonts\simhei.ttf"),
            ("SimSun",          r"C:\Windows\Fonts\simsun.ttc"),
            ("DengXian",        r"C:\Windows\Fonts\Deng.ttf"),
        ]
        picked = None
        for name, path in candidates:
            if os.path.exists(path):
                try:
                    font_manager.fontManager.addfont(path)
                except Exception:
                    pass
                picked = name
                break
        if picked is None:
            for name, _ in candidates:
                try:
                    font_manager.findfont(name, fallback_to_default=False)
                    picked = name
                    break
                except Exception:
                    continue
        if picked:
            matplotlib.rcParams["font.sans-serif"] = [picked]
            matplotlib.rcParams["font.family"] = "sans-serif"
        matplotlib.rcParams["axes.unicode_minus"] = False
    except Exception:
        pass

def parse_duration_to_seconds(s: str) -> int:
    """
    解析形如 60s/5m/2h/7d/1w 的 duration 为秒；若为纯数字字符串，则直接按秒。
    """
    if not s:
        raise ValueError("Empty duration")
    m = re.match(r"^(\d+)([smhdw])$", s)
    if not m:
        if s.isdigit():
            return int(s)
        raise ValueError(f"Invalid duration format: {s}")
    val = int(m.group(1))
    unit = m.group(2)
    factor = {"s": 1, "m": 60, "h": 3600, "d": 86400, "w": 7 * 86400}[unit]
    return val * factor

def to_unix_seconds(dt_obj: dt.datetime) -> int:
    return int(dt_obj.timestamp())

def now_utc() -> dt.datetime:
    """
    返回当前 UTC 时间。
    """
    return dt.datetime.now(dt.timezone.utc)

def query_range(prom_url: str, promql: str, start: int, end: int, step_seconds: int,
                timeout: int = 60, verify_tls: bool = True) -> Dict:
    """
    调 Prometheus /api/v1/query_range 返回 data 字段。
    Args:
        - prom_url: Prometheus 基础 URL
        - promql: PromQL 查询语句
        - start/end: unix seconds
        - step_seconds: 步长，单位秒
        - timeout: HTTP 请求超时，单位秒
        - verify_tls: 是否验证 TLS 证书
    Returns:
        - Dict: 返回 Prometheus /api/v1/query_range 的 data 字段。
    """
    url = prom_url.rstrip("/") + "/api/v1/query_range"
    params = {"query": promql, "start": start, "end": end, "step": step_seconds}
    resp = requests.get(url, params=params, timeout=timeout, verify=verify_tls)
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") != "success":
        raise RuntimeError(f"Prometheus API returned non-success: {data}")
    return data["data"]

def safe_float(x: str) -> float:
    """
    将字符串转 float，非法/NaN/Inf 统一返回 np.nan。
    """
    try:
        v = float(x)
        if np.isnan(v) or np.isinf(v):
            return np.nan
        return v
    except Exception:
        return np.nan

def nanpercentile(arr: np.ndarray, q: float) -> float:
    """
    忽略 NaN 的百分位。
    """
    arr = arr[~np.isnan(arr)]
    if arr.size == 0:
        return np.nan
    return float(np.percentile(arr, q))

def sanitize_sheet_name(name: str, seen: Dict[str, int]) -> str:
    """
    合法化 Excel sheet 名称并去重（<=31、替换非法字符、追加 (n)）。
    """
    invalid = r'[:\\/?*\[\]]'
    name = re.sub(invalid, "_", str(name) if name is not None else "")
    if not name:
        name = "instance"
    name = name[:31]
    base = name
    idx = seen.get(base, 0)
    while name in seen:
        idx += 1
        suffix = f"({idx})"
        name = (base[: 31 - len(suffix)] + suffix)
    seen[name] = idx or 0
    return name

def build_series_map(data: Dict, value_col: str) -> Dict[str, pd.DataFrame]:
    """
    将 Prometheus 返回的时序数据转为 {instance: DataFrame(ts, value_col)}。
    Args:
        - data: Prometheus /api/v1/query_range 返回的 data 字段,json格式，用Dict接收
        - value_col: DataFrame 中的值列名
    Returns:
        - Dict[str, pd.DataFrame]: key=instance，value=DataFrame(ts, value_col)
    """
    out: Dict[str, pd.DataFrame] = {}
    for series in data.get("result", []):
        labels = series.get("metric", {})
        instance = labels.get("instance", "")
        values = series.get("values", [])
        if not instance or not values:
            continue
        ts = [int(t) for t, _ in values]
        vals = [safe_float(v) for _, v in values]
        out_df = pd.DataFrame({"ts": ts, value_col: vals})
        if instance in out:
            # 合并（多 URL / 多 match 重复实例）
            merged = pd.concat([out[instance], out_df], ignore_index=True)
            merged = merged.drop_duplicates(subset=["ts"], keep="last").sort_values("ts")
            out[instance] = merged
        else:
            out[instance] = out_df
    return out

def parse_alias_str(s: Optional[str]) -> Dict[str, str]:
    """
    解析 --alias 'old=new;old2=new2' 为 dict。
    """
    result: Dict[str, str] = {}
    if not s:
        return result
    parts = re.split(r"[;,]", s)
    for p in parts:
        if not p.strip() or "=" not in p:
            continue
        k, v = p.split("=", 1)
        k = k.strip()
        v = v.strip()
        if k:
            result[k] = v
    return result

def load_alias_file(path: Optional[str]) -> Dict[str, str]:
    """
    读取别名 CSV 文件（两列：instance,alias）。
    """
    result: Dict[str, str] = {}
    if not path or not os.path.exists(path):
        return result
    try:
        df = pd.read_csv(path)
        cols = [c.lower().strip() for c in df.columns]
        if "instance" in cols and "alias" in cols:
            inst_col = df.columns[cols.index("instance")]
            alias_col = df.columns[cols.index("alias")]
            for _, row in df.iterrows():
                i = str(row[inst_col]).strip()
                a = str(row[alias_col]).strip()
                if i:
                    result[i] = a
    except Exception as e:
        print(f"Failed to read alias file: {e}", file=sys.stderr)
    return result

# ==================== 折线图（每实例：CPU+内存+磁盘三条线） ====================
def render_multi_line_chart(inst_display: str,
                            dates: List[str],
                            series: List[Tuple[str, List[Optional[float]], str, str]],
                            out_path: str,
                            title: str = "Usage",
                            ylabel: str = "Usage(%)",
                            max_points: int = 500) -> str:
    """
    渲染一张多折线图（最多三条：CPU/内存/磁盘）。
    参数:
      - inst_display: 展示名（应用别名后的实例名，用于标题）
      - dates: 时间字符串列表（ISO 或 "YYYY-MM-DD HH:MM:SSZ"）
      - series: 列表: (key, yvals, color, legend_label)
      - out_path: 图片输出路径
      - title/ylabel: 标题与 y 轴标签
      - max_points: 超过则等步长下采样，避免“涂黑”
    """

    def parse_to_dt(s: str) -> Optional[dt.datetime]:
        try:
            if isinstance(s, str):
                ss = s.replace("Z", "+00:00") if s.endswith("Z") else s
                dtt = dt.datetime.fromisoformat(ss)
            elif isinstance(s, (int, float)):
                dtt = dt.datetime.fromtimestamp(int(s), dt.timezone.utc)
            else:
                dtt = s
            if isinstance(dtt, dt.datetime) and dtt.tzinfo is not None:
                dtt = dtt.astimezone(dt.timezone.utc).replace(tzinfo=None)
            return dtt
        except Exception:
            return None

    x_all: List[dt.datetime] = []
    for s in dates:
        dtt = parse_to_dt(s)
        if dtt is not None:
            x_all.append(dtt)

    if not x_all:
        fig, ax = plt.subplots(figsize=(10, 4.5))
        ax.set_title(f"{title} {inst_display}")
        ax.set_ylabel(ylabel)
        ax.set_ylim(0, 100)
        ax.grid(True, linestyle="--", alpha=0.25)
        os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
        fig.tight_layout()
        fig.savefig(out_path, dpi=144, bbox_inches="tight")
        plt.close(fig)
        return out_path

    x_all = sorted(set(x_all))
    n = len(x_all)
    if n > max_points:
        stride = (n + max_points - 1) // max_points
        x_all = x_all[::stride]

    date_index_map: Dict[dt.datetime, int] = {}
    def parse_to_dt_quiet(s: str) -> Optional[dt.datetime]:
        try:
            if isinstance(s, str):
                ss = s.replace("Z", "+00:00") if s.endswith("Z") else s
                dtt = dt.datetime.fromisoformat(ss)
            elif isinstance(s, (int, float)):
                dtt = dt.datetime.fromtimestamp(int(s), dt.timezone.utc)
            else:
                dtt = s
            if isinstance(dtt, dt.datetime) and dtt.tzinfo is not None:
                dtt = dtt.astimezone(dt.timezone.utc).replace(tzinfo=None)
            return dtt
        except Exception:
            return None

    for idx, d in enumerate(dates):
        dd = parse_to_dt_quiet(d)
        if dd is not None:
            date_index_map.setdefault(dd, idx)

    def build_series_aligned(yvals_raw: List[Optional[float]]) -> List[float]:
        out_vals: List[float] = []
        for xx in x_all:
            src_idx = date_index_map.get(xx, None)
            if src_idx is None or src_idx >= len(yvals_raw):
                out_vals.append(np.nan)
            else:
                out_vals.append(yvals_raw[src_idx])
        out_vals = [float(v) if (isinstance(v, (int, float)) and math.isfinite(float(v)) and 0 <= float(v) <= 100) else np.nan for v in out_vals]
        return out_vals

    aligned_series: List[Tuple[str, List[float], str, str]] = []
    for key, ys, color, label in series:
        ys_aligned = build_series_aligned(ys or [])
        aligned_series.append((key, ys_aligned, color, label))

    plt.style.use("seaborn-v0_8")
    fig, ax = plt.subplots(figsize=(11, 4.8))
    x_num = mdates.date2num(x_all)
    for key, yvals, color, label in aligned_series:
        if np.all(np.isnan(np.array(yvals))):
            continue
        ax.plot(x_num, yvals, linewidth=1.8, color=color, label=label)

    ax.set_title(f"{title} {inst_display}")
    ax.set_ylabel(ylabel)
    ax.set_ylim(0, 100)
    ax.grid(True, linestyle="--", alpha=0.25)
    ax.yaxis.set_major_formatter(ticker.PercentFormatter(xmax=100))

    dt_min, dt_max = min(x_all), max(x_all)
    dt_min_day = dt.datetime(dt_min.year, dt_min.month, dt_min.day)
    dt_max_day = dt.datetime(dt_max.year, dt_max.month, dt_max.day)
    from datetime import timedelta
    right_edge = dt_max_day + timedelta(days=0)
    total_days = max(1, (dt_max_day - dt_min_day).days + 1)
    target_ticks = 12
    interval = max(1, math.ceil(total_days / target_ticks))
    ticks: List[dt.datetime] = []
    cur = dt_min_day
    while cur <= right_edge:
        ticks.append(cur)
        cur += timedelta(days=interval)
    if ticks[-1] != right_edge:
        ticks.append(right_edge)
    ticks = sorted(dict.fromkeys(ticks))
    ax.set_xlim(dt_min_day, right_edge)
    ax.set_xticks(mdates.date2num(ticks))
    ax.set_xticklabels([t.strftime("%m-%d") for t in ticks], rotation=0, ha="center")
    ax.tick_params(axis="x", which="major", pad=10)
    try:
        ax.set_xmargin(0)
    except Exception:
        ax.margins(x=0)
    ax.legend(loc="upper left", bbox_to_anchor=(1.02, 1.0), ncol=1, frameon=False, borderaxespad=0)
    fig.tight_layout()
    fig.subplots_adjust(bottom=0.20)
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    fig.savefig(out_path, dpi=144, bbox_inches="tight")
    plt.close(fig)
    return out_path

def style_summary_sheet(out_path: str):
    """
    给“汇总报告”添加条件格式：
    - 列名包含“使用率”或“percent”的列，>80 时字体标红。
    说明：两位小数已在写入前 round(2)，不在这里逐单元格设格式，以提升速度。
    """
    wb = load_workbook(out_path)
    if "汇总报告" not in wb.sheetnames:
        wb.close()
        return
    ws = wb["汇总报告"]
    if ws.max_row < 2:
        wb.save(out_path)
        wb.close()
        return
    headers = [cell.value if cell.value is not None else "" for cell in ws[1]]
    percent_col_indexes = [
        i + 1 for i, h in enumerate(headers)
        if isinstance(h, str) and (("percent" in h.lower()) or ("使用率" in h))
    ]
    if not percent_col_indexes:
        wb.save(out_path); wb.close(); return
    max_row = ws.max_row
    for col_idx in percent_col_indexes:
        col_letter = get_column_letter(col_idx)
        cell_range = f"{col_letter}2:{col_letter}{max_row}"
        ws.conditional_formatting.add(
            cell_range,
            CellIsRule(operator='greaterThan', formula=['80'], stopIfTrue=False, font=Font(color="FFFF0000"))
        )
    wb.save(out_path); wb.close()

# ========== 汇总列名中文替换 ==========
SUMMARY_FIELD_RENAME: Dict[str, str] = {
    "instance": "主机ID",
    "time_period": "统计时间段",
    "cpu_total": "cpu总核数",
    "cpu_avg_percent": "cpu平均使用率",
    "cpu_min_percent": "cpu最低使用率",
    "cpu_max_percent": "cpu最高使用率",
    "mem_total": "内存总容量(GB)",
    "mem_avg": "内存平均使用量(GB)",
    "mem_min": "内存最小使用量(GB)",
    "mem_max": "内存最大使用量(GB)",
    "mem_avg_percent": "内存平均使用率",
    "mem_min_percent": "内存最低使用率",
    "mem_max_percent": "内存最高使用率",
    "disk_total": "磁盘总容量(GB)",
    "disk_avg": "磁盘平均使用量(GB)",
    "disk_min": "磁盘最小使用量(GB)",
    "disk_max": "磁盘最大使用量(GB)",
    "disk_avg_percent": "磁盘平均使用率",
    "disk_min_percent": "磁盘最低使用率",
    "disk_max_percent": "磁盘最高使用率",
}

PER_SHEET_RENAME: Dict[str, str] = {
    "cpu_use_percent": "cpu使用率",
    "mem_use_percent": "内存使用率",
    "disk_use_percent": "磁盘使用率",
    "cpu_use": "cpu使用核数",
    "mem_use": "内存使用量(GB)",
    "disk_use": "磁盘使用量(GB)",
    "date": "日期",
}

# ==================== 主程序 ====================
if __name__ == '__main__':
    start_time = time.time()
    parser = argparse.ArgumentParser(description="Export CPU/Disk/Mem usage report to Excel from Prometheus (支持多个URL与多个匹配).")
    parser.add_argument("--prometheus", nargs='+', required=True, help="一个或多个 Prometheus 基础地址")
    parser.add_argument("--range", help="时间范围 24h / 7d 等，与 --start/--end 互斥")
    parser.add_argument("--start", help="开始 RFC3339 或 unix 秒")
    parser.add_argument("--end", help="结束 RFC3339 或 unix 秒（默认 now）")
    parser.add_argument("--step", default="5m", help="步长，如 5m / 60s")
    parser.add_argument("--match", nargs='+', default=['job=~"node.*exporter"'], help="一个或多个标签匹配片段, 不要加外层花括号")
    parser.add_argument("--timeout", type=int, default=60, help="HTTP 超时秒")
    parser.add_argument("--insecure", action="store_true", help="跳过 TLS 证书验证")
    parser.add_argument("--out", default="node_total_report.xlsx", help="输出文件名")
    parser.add_argument("--alias", help="别名映射 'old=new;old2=new2'")
    parser.add_argument("--alias-file", help="别名 CSV 文件 (instance,alias)")
    args = parser.parse_args()

    if args.range and (args.start or args.end):
        print("Error: --range 与 --start/--end 互斥", file=sys.stderr); sys.exit(2)

    if args.range:
        dur_s = parse_duration_to_seconds(args.range)
        end_ts = to_unix_seconds(now_utc())
        start_ts = end_ts - dur_s
    else:
        def parse_time(v: str) -> int:
            if v.isdigit(): return int(v)
            try:
                vv = v.replace("Z", "+00:00") if v.endswith("Z") else v
                dt_obj = dt.datetime.fromisoformat(vv)
                if dt_obj.tzinfo is None:
                    dt_obj = dt_obj.replace(tzinfo=dt.timezone.utc)
                return to_unix_seconds(dt_obj)
            except Exception as e:
                raise ValueError(f"Invalid time format: {v}") from e
        if not args.start:
            print("Error: 需要 --range 或 --start/--end", file=sys.stderr); sys.exit(2)
        start_ts = parse_time(args.start)
        end_ts = parse_time(args.end) if args.end else to_unix_seconds(now_utc())

    step_s = parse_duration_to_seconds(args.step)
    verify_tls = not args.insecure

    alias_map = {}
    alias_map.update(parse_alias_str(args.alias))
    alias_map.update(load_alias_file(args.alias_file))

    # 累积所有实例的时序映射
    cpu_pct_map: Dict[str, pd.DataFrame] = {}
    cpu_cores_map: Dict[str, pd.DataFrame] = {}
    mem_total_map: Dict[str, pd.DataFrame] = {}
    mem_avail_map: Dict[str, pd.DataFrame] = {}
    disk_total_map: Dict[str, pd.DataFrame] = {}
    disk_avail_map: Dict[str, pd.DataFrame] = {}

    # 多 URL * 多 match 查询
    for prom_url in args.prometheus:
        for match_rule in args.match:
            match_with_comma = (match_rule + ",") if match_rule else ""
            promql_cpu_pct = f'100 * (1 - avg by (instance) (rate(node_cpu_seconds_total{{{match_with_comma}mode="idle"}}[{args.step}])))'
            promql_cpu_cores = f'count by (instance) (node_cpu_seconds_total{{{match_with_comma}mode="idle"}})'
            promql_mem_total = f'node_memory_MemTotal_bytes{{{match_rule}}}'
            promql_mem_avail = f'node_memory_MemAvailable_bytes{{{match_rule}}}'
            fs_filter = 'fstype!~"tmpfs|devtmpfs|overlay|squashfs"'
            promql_disk_total = f'sum by (instance) (node_filesystem_size_bytes{{{match_with_comma}{fs_filter}}})'
            promql_disk_avail = f'sum by (instance) (node_filesystem_avail_bytes{{{match_with_comma}{fs_filter}}})'

            try:
                data_cpu_pct = query_range(prom_url, promql_cpu_pct, start_ts, end_ts, step_s, timeout=args.timeout, verify_tls=verify_tls)
                data_cpu_cores = query_range(prom_url, promql_cpu_cores, start_ts, end_ts, step_s, timeout=args.timeout, verify_tls=verify_tls)
                data_mem_total = query_range(prom_url, promql_mem_total, start_ts, end_ts, step_s, timeout=args.timeout, verify_tls=verify_tls)
                data_mem_avail = query_range(prom_url, promql_mem_avail, start_ts, end_ts, step_s, timeout=args.timeout, verify_tls=verify_tls)
                data_disk_total = query_range(prom_url, promql_disk_total, start_ts, end_ts, step_s, timeout=args.timeout, verify_tls=verify_tls)
                data_disk_avail = query_range(prom_url, promql_disk_avail, start_ts, end_ts, step_s, timeout=args.timeout, verify_tls=verify_tls)
            except Exception as e:
                print(f"[WARN] 查询失败 url={prom_url} match={match_rule} err={e}", file=sys.stderr)
                continue

            # 合并到总映射
            def merge_map(target: Dict[str, pd.DataFrame], new_map: Dict[str, pd.DataFrame]):
                for inst, df_new in new_map.items():
                    if inst in target:
                        merged = pd.concat([target[inst], df_new], ignore_index=True)
                        merged = merged.drop_duplicates(subset=["ts"], keep="last").sort_values("ts")
                        target[inst] = merged
                    else:
                        target[inst] = df_new

            merge_map(cpu_pct_map, build_series_map(data_cpu_pct, "cpu_use_percent"))
            merge_map(cpu_cores_map, build_series_map(data_cpu_cores, "cpu_cores"))
            merge_map(mem_total_map, build_series_map(data_mem_total, "mem_total"))
            merge_map(mem_avail_map, build_series_map(data_mem_avail, "mem_available"))
            merge_map(disk_total_map, build_series_map(data_disk_total, "disk_total"))
            merge_map(disk_avail_map, build_series_map(data_disk_avail, "disk_available"))

    raw_instances = set(cpu_pct_map) | set(cpu_cores_map) | set(mem_total_map) | set(mem_avail_map) | set(disk_total_map) | set(disk_avail_map)
    instances = sorted({str(x) for x in raw_instances if x is not None and str(x).strip() != ""})

    def fmt_iso(ts: int) -> str:
        return dt.datetime.fromtimestamp(ts, dt.timezone.utc).strftime("%Y-%m-%d %H:%M:%SZ")

    time_period_text = f"{fmt_iso(start_ts)} ~ {fmt_iso(end_ts)}"
    summary_cpu_rows: List[Dict] = []
    summary_mem_rows: List[Dict] = []
    summary_disk_rows: List[Dict] = []
    per_instance_frames: Dict[str, pd.DataFrame] = {}

    for inst in instances:
         # ---------- CPU ----------
        df_cpu = None
        if inst in cpu_pct_map and inst in cpu_cores_map:
            df_cpu = pd.merge(cpu_pct_map[inst], cpu_cores_map[inst], on="ts", how="inner")
            if not df_cpu.empty:
                df_cpu["cpu_use"] = np.where(
                    ~np.isnan(df_cpu["cpu_use_percent"]) & ~np.isnan(df_cpu["cpu_cores"]),
                    df_cpu["cpu_use_percent"] / 100.0 * df_cpu["cpu_cores"],
                    np.nan
                )
                pct_vals = df_cpu["cpu_use_percent"].to_numpy(dtype=float)
                summary_cpu_rows.append({
                    "instance": inst,
                    "cpu_total": float(np.nanmedian(df_cpu["cpu_cores"].to_numpy(dtype=float))),
                    "cpu_avg_percent": float(np.nanmean(pct_vals)) if pct_vals.size else np.nan,
                    "cpu_min_percent": float(np.nanmin(pct_vals)) if pct_vals.size else np.nan,
                    "cpu_max_percent": float(np.nanmax(pct_vals)) if pct_vals.size else np.nan,
                })
        # ---------- MEM ----------
        df_mem = None
        if inst in mem_total_map and inst in mem_avail_map:
            df_mem = pd.merge(mem_total_map[inst], mem_avail_map[inst], on="ts", how="inner")
            if not df_mem.empty:
                df_mem["mem_use"] = df_mem["mem_total"] - df_mem["mem_available"]
                df_mem["mem_use_percent"] = np.where(df_mem["mem_total"] > 0,
                                                     df_mem["mem_use"] / df_mem["mem_total"] * 100.0,
                                                     np.nan)
                use_gb = (df_mem["mem_use"] / (1024 ** 3)).to_numpy(dtype=float)
                pct_vals = df_mem["mem_use_percent"].to_numpy(dtype=float)
                summary_mem_rows.append({
                    "instance": inst,
                    "mem_total": float(np.nanmedian((df_mem["mem_total"] / (1024 ** 3)).to_numpy(dtype=float))),
                    "mem_avg": float(np.nanmean(use_gb)) if use_gb.size else np.nan,
                    "mem_min": float(np.nanmin(use_gb)) if use_gb.size else np.nan,
                    "mem_max": float(np.nanmax(use_gb)) if use_gb.size else np.nan,
                    "mem_avg_percent": float(np.nanmean(pct_vals)) if pct_vals.size else np.nan,
                    "mem_min_percent": float(np.nanmin(pct_vals)) if pct_vals.size else np.nan,
                    "mem_max_percent": float(np.nanmax(pct_vals)) if pct_vals.size else np.nan,
                })
        # ---------- DISK ----------
        df_disk = None
        if inst in disk_total_map and inst in disk_avail_map:
            df_disk = pd.merge(disk_total_map[inst], disk_avail_map[inst], on="ts", how="inner")
            if not df_disk.empty:
                df_disk["disk_use"] = df_disk["disk_total"] - df_disk["disk_available"]
                df_disk["disk_use_percent"] = np.where(df_disk["disk_total"] > 0,
                                                       df_disk["disk_use"] / df_disk["disk_total"] * 100.0,
                                                       np.nan)
                use_gb = (df_disk["disk_use"] / (1024 ** 3)).to_numpy(dtype=float)
                pct_vals = df_disk["disk_use_percent"].to_numpy(dtype=float)
                summary_disk_rows.append({
                    "instance": inst,
                    "disk_total": float(np.nanmedian((df_disk["disk_total"] / (1024 ** 3)).to_numpy(dtype=float))),
                    "disk_avg": float(np.nanmean(use_gb)) if use_gb.size else np.nan,
                    "disk_min": float(np.nanmin(use_gb)) if use_gb.size else np.nan,
                    "disk_max": float(np.nanmax(use_gb)) if use_gb.size else np.nan,
                    "disk_avg_percent": float(np.nanmean(pct_vals)) if pct_vals.size else np.nan,
                    "disk_min_percent": float(np.nanmin(pct_vals)) if pct_vals.size else np.nan,
                    "disk_max_percent": float(np.nanmax(pct_vals)) if pct_vals.size else np.nan,
                })

        frames_for_merge: List[pd.DataFrame] = []
        if df_cpu is not None and not df_cpu.empty:
            f = pd.DataFrame()
            f["date"] = pd.to_datetime(df_cpu["ts"], unit="s", utc=True).dt.strftime("%Y-%m-%d %H:%M:%SZ")
            f["cpu_use"] = df_cpu["cpu_use"].round(2)
            f["cpu_use_percent"] = df_cpu["cpu_use_percent"].round(2)
            frames_for_merge.append(f)
        if df_mem is not None and not df_mem.empty:
            f = pd.DataFrame()
            f["date"] = pd.to_datetime(df_mem["ts"], unit="s", utc=True).dt.strftime("%Y-%m-%d %H:%M:%SZ")
            f["mem_use"] = (df_mem["mem_use"] / (1024 ** 3)).round(2)
            f["mem_use_percent"] = df_mem["mem_use_percent"].round(2)
            frames_for_merge.append(f)
        if df_disk is not None and not df_disk.empty:
            f = pd.DataFrame()
            f["date"] = pd.to_datetime(df_disk["ts"], unit="s", utc=True).dt.strftime("%Y-%m-%d %H:%M:%SZ")
            f["disk_use"] = (df_disk["disk_use"] / (1024 ** 3)).round(2)
            f["disk_use_percent"] = df_disk["disk_use_percent"].round(2)
            frames_for_merge.append(f)
        if frames_for_merge:
            df_inst = frames_for_merge[0]
            for extra in frames_for_merge[1:]:
                df_inst = pd.merge(df_inst, extra, on="date", how="outer")
            df_inst = df_inst.sort_values("date")
            ordered_cols = [
                "date",
                "cpu_use_percent", "mem_use_percent", "disk_use_percent",
                "cpu_use", "mem_use", "disk_use"
            ]
            df_inst = df_inst.reindex(columns=[c for c in ordered_cols if c in df_inst.columns])
            per_instance_frames[inst] = df_inst

    summary_cpu_df = pd.DataFrame(summary_cpu_rows) if summary_cpu_rows else pd.DataFrame(columns=[
        "instance","cpu_total","cpu_avg_percent","cpu_min_percent","cpu_max_percent"
    ])
    summary_mem_df = pd.DataFrame(summary_mem_rows) if summary_mem_rows else pd.DataFrame(columns=[
        "instance","mem_total","mem_avg","mem_min","mem_max","mem_avg_percent","mem_min_percent","mem_max_percent"
    ])
    summary_disk_df = pd.DataFrame(summary_disk_rows) if summary_disk_rows else pd.DataFrame(columns=[
        "instance","disk_total","disk_avg","disk_min","disk_max","disk_avg_percent","disk_min_percent","disk_max_percent"
    ])

    # 统一 instance 列类型为字符串，避免 merge 时出现 float64/object 冲突
    for _df in (summary_cpu_df, summary_mem_df, summary_disk_df):
        if not _df.empty and "instance" in _df.columns:
            _df["instance"] = _df["instance"].astype("string")

    base_df = pd.DataFrame({"instance": pd.Series(instances, dtype="string")})
    summary_df = base_df.merge(summary_cpu_df, on="instance", how="left") \
                        .merge(summary_mem_df, on="instance", how="left") \
                        .merge(summary_disk_df, on="instance", how="left")
    summary_df["time_period"] = time_period_text

    value_cols = summary_df.select_dtypes(include=[np.number]).columns.tolist()
    if value_cols:
        summary_df[value_cols] = summary_df[value_cols].round(2)
    summary_df = summary_df.sort_values(by="instance")
    summary_df = summary_df.rename(columns=SUMMARY_FIELD_RENAME)

    out_path = args.out
    if not out_path.lower().endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
        out_path += ".xlsx"

    chart_dir = os.path.join(os.path.dirname(out_path) or ".", "charts_total")
    os.makedirs(chart_dir, exist_ok=True)

    sheet_seen: Dict[str, int] = {}
    jobs: List[Tuple[str, str, List[str], List[Tuple[str, List[Optional[float]], str, str]], str]] = []

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="汇总报告", index=False)
        ws = writer.sheets["汇总报告"]
        headers = list(summary_df.columns)
        percent_col_indexes = [
            i + 1 for i, h in enumerate(headers)
            if isinstance(h, str) and (("percent" in h.lower()) or ("使用率" in h))
        ]
        if percent_col_indexes:
            max_row = ws.max_row  # 已经含表头
            if max_row >= 2:  # 只有存在数据行才添加，避免空数据生成 A2:A1
                for col_idx in percent_col_indexes:
                    col_letter = get_column_letter(col_idx)
                    cell_range = f"{col_letter}2:{col_letter}{max_row}"
                    ws.conditional_formatting.add(
                        cell_range,
                        CellIsRule(operator="greaterThan", formula=["80"], stopIfTrue=False, font=Font(color="FFFF0000"))
                    )

        # for inst in instances:
            # inst_display = alias_map.get(inst, inst)
            # if inst not in per_instance_frames:
            #     safe_name = sanitize_sheet_name(inst_display, sheet_seen)
            #     pd.DataFrame({"date": [], "cpu_use_percent": [], "mem_use_percent": [], "disk_use_percent": []}) \
            #         .to_excel(writer, sheet_name=safe_name, index=False)
            #     continue
            # safe_name = sanitize_sheet_name(inst_display, sheet_seen)
            # df_inst = per_instance_frames[inst].copy()
            # df_inst_xls = df_inst.rename(columns=PER_SHEET_RENAME)
            # df_inst_xls.to_excel(writer, sheet_name=safe_name, index=False)
            # dates = df_inst["date"].tolist()
            # cpu_pct = df_inst["cpu_use_percent"].astype(float).tolist() if "cpu_use_percent" in df_inst else []
            # mem_pct = df_inst["mem_use_percent"].astype(float).tolist() if "mem_use_percent" in df_inst else []
            # disk_pct = df_inst["disk_use_percent"].astype(float).tolist() if "disk_use_percent" in df_inst else []
            # series = [
            #     ("cpu", cpu_pct,  "#d62728", "CPU"),
            #     ("mem", mem_pct,  "#ffbf00", "Memory"),
            #     ("disk", disk_pct, "#1f77b4", "Disk"),
            # ]
            # img_path = os.path.join(chart_dir, f"{safe_name}_resources_usage.png")
            # jobs.append((safe_name, inst_display, dates, series, img_path))

    # max_workers = min(8, (os.cpu_count() or 4))
    # with futures.ProcessPoolExecutor(max_workers=max_workers) as executor:
    #     futs = [
    #         executor.submit(
    #             render_multi_line_chart,
    #             inst_display, dates, series, img_path,
    #             "Usage", "Usage(%)"
    #         )
    #         for (safe_name, inst_display, dates, series, img_path) in jobs
    #     ]
    #     for f in futures.as_completed(futs):
    #         f.result()

    # wb = load_workbook(out_path)
    # for safe_name, inst_display, dates, series, img_path in jobs:
    #     if safe_name in wb.sheetnames and os.path.exists(img_path):
    #         ws = wb[safe_name]
    #         img = XLImage(img_path)
    #         ws.add_image(img, "J2")
    # wb.save(out_path); wb.close()

    print(f"Excel 导出到 {out_path}")
    print(f"程序执行完毕，耗时 {time.time() - start_time:.2f} 秒")