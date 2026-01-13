import subprocess
import os
import sys
import configuration
from datetime import datetime, timedelta

from zabbix_report import ZabbixDailyReport

os.chdir(os.path.dirname(os.path.abspath(__file__)))

prom = configuration.config["prometheus"]
zabbix = configuration.config["zabbix"]

def get_last_month_range():
    today = datetime.today()
    first_this_month = today.replace(day=1)
    last_day_last_month = first_this_month - timedelta(days=1)
    first_day_last_month = last_day_last_month.replace(day=1)
    start = first_day_last_month.strftime("%Y-%m-%d")
    end = last_day_last_month.strftime("%Y-%m-%d")
    return start, end

def get_today_str():
    return datetime.today().strftime("%Y%m")

def _as_str_list(seq):
    """把序列元素全部转为字符串，适配 Windows/Linux 的 subprocess 参数要求"""
    return [str(x) for x in seq]

def execute_prometheus_report():
    start, end = get_last_month_range()
    step = prom.get('step', '5m')
    timeout = str(prom.get('timeout', '5000'))  # 显式转成字符串
    insecure_flag = prom.get('insecure', 'false')
    report_mode = prom.get('report_mode', 'aggregate')

    # 兼容旧写法 url / match
    urls = prom.get('urls') or []
    if not urls and prom.get('url'):
        urls = [prom['url']]
    # 统一为字符串
    urls = [str(u) for u in urls]

    matches = prom.get('matches') or []
    if not matches and prom.get('match'):
        matches = [prom['match']]
    matches = [str(m) for m in matches]

    if not urls:
        print("未配置任何 Prometheus urls", file=sys.stderr)
        sys.exit(1)
    if not matches:
        print("未配置任何 Prometheus matches", file=sys.stderr)
        sys.exit(1)

    if str(report_mode).lower() == "split":
        # 每个 (url, match) 输出单独文件
        for u_idx, u in enumerate(urls):
            for m_idx, m in enumerate(matches):
                out_file = f"prometheus_reports/prometheus_monthly_report_{get_today_str()}_{u_idx}_{m_idx}.xlsx"
                cmd = [
                    sys.executable,
                    "prometheus_report.py",
                    "--prometheus", u,
                    "--start", start,
                    "--end", end,
                    "--step", step,
                    "--timeout", timeout,
                    "--match", m,
                    "--out", out_file
                ]
                if str(insecure_flag).lower() == "true":
                    cmd.append("--insecure")
                # 打印与执行前都转换为字符串列表（Windows 必须）
                print("执行命令：", " ".join(_as_str_list(cmd)))
                result = subprocess.run(_as_str_list(cmd), capture_output=True, text=True)
                print(result.stdout)
                if result.returncode != 0:
                    print(result.stderr)
                    sys.exit(result.returncode)
    else:
        # aggregate：所有 url 与 match 一次性汇总到一个文件
        out_file = f"prometheus_reports/prometheus_monthly_report_{get_today_str()}.xlsx"
        cmd = [
            sys.executable,
            "prometheus_report.py",
            "--prometheus", *urls,
            "--start", start,
            "--end", end,
            "--step", step,
            "--timeout", timeout,
            "--match", *matches,
            "--out", out_file
        ]
        if str(insecure_flag).lower() == "true":
            cmd.append("--insecure")
        print("执行命令：", " ".join(_as_str_list(cmd)))
        result = subprocess.run(_as_str_list(cmd), capture_output=True, text=True)
        print(result.stdout)
        if result.returncode != 0:
            print(result.stderr)
            sys.exit(result.returncode)

def execute_zabbix_report():
    cmd = [sys.executable, "zabbix_report.py"]
    print("执行命令：", " ".join(_as_str_list(cmd)))
    result = subprocess.run(_as_str_list(cmd), capture_output=True, text=True)
    print(result.stdout)
    if result.returncode != 0:
        print(result.stderr)
        sys.exit(result.returncode)

def execute_send_email():
    cmd = [sys.executable, "Zemail.py"]
    print("执行命令：", " ".join(_as_str_list(cmd)))
    result = subprocess.run(_as_str_list(cmd), capture_output=True, text=True)
    print(result.stdout)
    if result.returncode != 0:
        print(result.stderr)
        sys.exit(result.returncode)

def main():
    if prom.get("enable", True):
        execute_prometheus_report()
    if zabbix.get("enable", False):
        execute_zabbix_report()
    if prom.get("enable", True) or zabbix.get("enable", False):
        execute_send_email()

if __name__ == "__main__":
    main()