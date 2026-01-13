#!/usr/bin/python3
# coding: utf-8

import xlsxwriter
import pymysql
import psycopg  # PostgreSQL 支持
import time
import sqlite3
import pandas as pd
from datetime import datetime, timedelta
import os
import configuration

class ZabbixDailyReport:
    def __init__(self):
        # Zabbix数据库配置
        zabbix = configuration.config["zabbix"]
        self.db_type = (zabbix.get("db_type", "mysql") or "mysql").lower()
        self.db_config = {
            'host': zabbix["host"],
            'port': zabbix["port"],
            'user': zabbix["user"],
            'password': zabbix["password"],
            'database': zabbix["database"],
            'charset': zabbix.get("charset", "utf8mb4")
        }

        print(f"Zabbix数据库类型: {self.db_type}")
        print(f"Zabbix数据库连接信息: {self.db_config['user']}@{self.db_config['host']}:{self.db_config['port']}/{self.db_config['database']}")

        # 指标 key 配置（允许多候选，按顺序尝试）
        self.cpu_keys = zabbix.get("cpu_keys") or [
            "system.cpu.util",
            "system.cpu.load[all,avg1]",
        ]
        self.memory_keys = zabbix.get("memory_keys") or [
            "vm.memory.util",
            "vm.memory.size[pused]",
        ]
        self.disk_keys = zabbix.get("disk_keys") or [
            "vfs.fs.size[/,pused]",
        ]

        # 报表配置
        self.report_dir = "./zabbix_reports"
        self.local_db_file = os.path.join(self.report_dir, "zabbix_history.db")
        os.makedirs(self.report_dir, exist_ok=True)

        # 初始化本地数据库
        self.init_local_database()

    def init_local_database(self):
        """初始化SQLite数据库用于存储历史数据"""
        conn = sqlite3.connect(self.local_db_file)
        cursor = conn.cursor()

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS host_metrics (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                report_date TEXT NOT NULL,
                hostname TEXT NOT NULL,
                ip TEXT,
                host_groups TEXT,
                cpu_current REAL,
                cpu_max REAL,
                cpu_avg REAL,
                memory_current REAL,
                memory_max REAL,
                memory_avg REAL,
                disk_current REAL,
                disk_max REAL,
                disk_avg REAL,
                created_time DATETIME DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(report_date, hostname)
            )
        ''')

        cursor.execute('CREATE INDEX IF NOT EXISTS idx_date_host ON host_metrics (report_date, hostname)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_hostname ON host_metrics (hostname)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_date ON host_metrics (report_date)')

        conn.commit()
        conn.close()
        print("本地数据库初始化完成")

    def connect_zabbix_db(self):
        """连接Zabbix数据库"""
        try:
            if self.db_type == "postgres":
                if psycopg is None:
                    raise RuntimeError("未安装 psycopg，请先安装: pip install psycopg[binary]")
                conn = psycopg.connect(
                    host=self.db_config["host"],
                    port=self.db_config["port"],
                    user=self.db_config["user"],
                    password=self.db_config["password"],
                    dbname=self.db_config["database"],
                    connect_timeout=10,
                )
                return conn
            else:
                # MySQL
                conn = pymysql.connect(
                    host=self.db_config["host"],
                    port=self.db_config["port"],
                    user=self.db_config["user"],
                    password=self.db_config["password"],
                    database=self.db_config["database"],
                    charset=self.db_config["charset"],
                    connect_timeout=10,
                )
                return conn
        except Exception as e:
            print(f"连接Zabbix数据库失败: {e}")
            return None

    def is_valid_host(self, hostname, groups):
        """判断是否为有效的主机（过滤掉云服务、模板等）"""
        exclude_patterns = [
            '{#', 'API', 'Controller', 'Scheduler', 'Kubelet', 'Consul',
            'AWS.', 'Azure', 'Control-M', 'Cosmos', 'CLOUD_SQL', 'GCE',
            'OpenStack', 'Acronis', 'YugabyteDB', 'OCI', 'NUTANIX',
            'Template', 'Discovery', 'Hypervisor', 'VMware'
        ]
        hostname_upper = hostname.upper()
        for pattern in exclude_patterns:
            if pattern.upper() in hostname_upper:
                return False
        if groups:
            groups_upper = groups.upper()
            for pattern in exclude_patterns:
                if pattern.upper() in groups_upper:
                    return False
        if hostname.startswith('Template') or hostname.startswith('Discovery'):
            return False
        return True

    def get_all_hosts(self):
        """获取所有启用的主机（过滤掉云服务和特殊主机）"""
        conn = self.connect_zabbix_db()
        if not conn:
            return []
        try:
            cursor = conn.cursor()
            query = """
            SELECT 
                h.hostid, h.host, h.name, h.status,
                hi.ip, hi.port, hi.type,
                GROUP_CONCAT(DISTINCT hg.name) as host_groups
            FROM hosts h
            LEFT JOIN interface hi ON h.hostid = hi.hostid AND hi.main = 1
            LEFT JOIN hosts_groups hhg ON h.hostid = hhg.hostid
            LEFT JOIN hstgrp hg ON hhg.groupid = hg.groupid
            WHERE h.status = 0
            GROUP BY h.hostid, h.host, h.name, hi.ip, hi.port, hi.type
            """
            if self.db_type == "postgres":
                query = """
                SELECT 
                    h.hostid, h.host, h.name, h.status,
                    hi.ip, hi.port, hi.type,
                    string_agg(DISTINCT hg.name, ',') as host_groups
                FROM hosts h
                LEFT JOIN interface hi ON h.hostid = hi.hostid AND hi.main = 1
                LEFT JOIN hosts_groups hhg ON h.hostid = hhg.hostid
                LEFT JOIN hstgrp hg ON hhg.groupid = hg.groupid
                WHERE h.status = 0
                GROUP BY h.hostid, h.host, h.name, hi.ip, hi.port, hi.type
                """
            cursor.execute(query)
            hosts = cursor.fetchall()
            host_list = []
            for host in hosts:
                hostname = host[1]
                groups = host[7] if host[7] else ''
                if self.is_valid_host(hostname, groups):
                    host_list.append({
                        'hostid': host[0],
                        'host': hostname,
                        'name': host[2],
                        'status': host[3],
                        'ip': host[4],
                        'port': host[5],
                        'type': host[6],
                        'groups': groups
                    })
            return host_list
        except Exception as e:
            print(f"获取主机列表失败: {e}")
            return []
        finally:
            conn.close()

    def _get_single_itemid(self, cursor, hostid, key_):
        """内部工具：获取某个 hostid+key_ 对应的 itemid 和 value_type"""
        query_item = "SELECT itemid, value_type FROM items WHERE hostid = %s AND key_ = %s"
        cursor.execute(query_item, (hostid, key_))
        return cursor.fetchone()  # (itemid, value_type) or None

    def get_item_history_stats(self, hostid, item_keys, hours=24):
        """
        获取监控项的历史统计信息
        item_keys: 可以是字符串或字符串列表，按顺序尝试
        """
        if isinstance(item_keys, str):
            keys_to_try = [item_keys]
        else:
            keys_to_try = list(item_keys) or []

        conn = self.connect_zabbix_db()
        if not conn:
            return {'current': 0, 'max': 0, 'avg': 0}

        try:
            cursor = conn.cursor()
            time_till = int(time.time())
            time_from = time_till - hours * 3600

            itemid = None
            value_type = None
            used_key = None

            # 依次尝试多个 key，直到找到存在的 item
            for k in keys_to_try:
                info = self._get_single_itemid(cursor, hostid, k)
                if info:
                    itemid, value_type = info
                    used_key = k
                    break

            if not itemid:
                # 全部 key 都不存在
                for k in keys_to_try:
                    print(f"监控项不存在: {k} for hostid: {hostid}")
                return {'current': 0, 'max': 0, 'avg': 0}

            # 选择正确的历史表
            if value_type == 0:
                history_table = "history"
            elif value_type == 3:
                history_table = "history_uint"
            else:
                history_table = "history_str"

            # 当前值
            query_current = f"""
            SELECT value FROM {history_table} 
            WHERE itemid = %s AND clock >= %s 
            ORDER BY clock DESC LIMIT 1
            """
            cursor.execute(query_current, (itemid, time_from))
            current_result = cursor.fetchone()
            current_value = float(current_result[0]) if current_result else 0

            # 最大值和平均值
            query_stats = f"""
            SELECT MAX(value), AVG(value) 
            FROM {history_table} 
            WHERE itemid = %s AND clock >= %s
            """
            cursor.execute(query_stats, (itemid, time_from))
            stats_result = cursor.fetchone()
            max_value = float(stats_result[0]) if stats_result and stats_result[0] is not None else 0
            avg_value = float(stats_result[1]) if stats_result and stats_result[1] is not None else 0

            return {
                'current': round(current_value, 2),
                'max': round(max_value, 2),
                'avg': round(avg_value, 2)
            }
        except Exception as e:
            print(f"获取监控项统计失败 hostid={hostid} keys={keys_to_try}: {e}")
            return {'current': 0, 'max': 0, 'avg': 0}
        finally:
            conn.close()

    def get_host_metrics(self, host):
        """获取主机的CPU、内存、磁盘使用率"""
        hostid = host['hostid']
        hostname = host.get('name', host['host'])
        ip = host.get('ip', 'N/A')

        print(f"正在获取主机 {hostname} 的监控数据...")

        cpu_usage = self.get_item_history_stats(hostid, self.cpu_keys, 24)
        memory_usage = self.get_item_history_stats(hostid, self.memory_keys, 24)
        disk_usage = self.get_item_history_stats(hostid, self.disk_keys, 24)

        metrics = {
            'hostname': hostname,
            'ip': ip,
            'groups': host.get('groups', ''),
            'cpu_usage': cpu_usage,
            'memory_usage': memory_usage,
            'disk_usage': disk_usage
        }
        return metrics

    def save_metrics_to_local_db(self, hosts_metrics):
        """保存指标数据到本地数据库"""
        conn = sqlite3.connect(self.local_db_file)
        cursor = conn.cursor()

        today = datetime.now().strftime("%Y-%m-%d")
        saved_count = 0

        for host in hosts_metrics:
            try:
                cursor.execute('''
                    INSERT OR REPLACE INTO host_metrics 
                    (report_date, hostname, ip, host_groups, 
                     cpu_current, cpu_max, cpu_avg,
                     memory_current, memory_max, memory_avg,
                     disk_current, disk_max, disk_avg)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ''', (
                    today,
                    host['hostname'],
                    host['ip'],
                    host['groups'],
                    host['cpu_usage']['current'],
                    host['cpu_usage']['max'],
                    host['cpu_usage']['avg'],
                    host['memory_usage']['current'],
                    host['memory_usage']['max'],
                    host['memory_usage']['avg'],
                    host['disk_usage']['current'],
                    host['disk_usage']['max'],
                    host['disk_usage']['avg']
                ))
                saved_count += 1
            except Exception as e:
                print(f"保存主机 {host['hostname']} 数据失败: {e}")

        conn.commit()
        conn.close()
        print(f"成功保存 {saved_count} 台主机的监控数据到本地数据库")
        return saved_count

    def get_monthly_data(self, year=None, month=None):
        """获取月度数据，如果未指定年月则获取当前月数据"""
        if year is None:
            year = datetime.now().year
        if month is None:
            month = datetime.now().month

        first_day = datetime(year, month, 1)
        if month == 12:
            last_day = datetime(year + 1, 1, 1) - timedelta(days=1)
        else:
            last_day = datetime(year, month + 1, 1) - timedelta(days=1)

        today = datetime.now()
        if today < last_day:
            last_day = today

        start_date = first_day.strftime("%Y-%m-%d")
        end_date = last_day.strftime("%Y-%m-%d")

        conn = sqlite3.connect(self.local_db_file)
        query = """
        SELECT report_date, hostname, ip, host_groups,
               cpu_current, cpu_max, cpu_avg,
               memory_current, memory_max, memory_avg,
               disk_current, disk_max, disk_avg
        FROM host_metrics 
        WHERE report_date >= ? AND report_date <= ?
        ORDER BY report_date, hostname
        """
        df = pd.read_sql_query(query, conn, params=[start_date, end_date])
        conn.close()

        print(f"获取到 {len(df)} 条月度数据，时间范围: {start_date} 至 {end_date}")
        return df

    def generate_monthly_report(self, year=None, month=None):
        """生成月度详细报表"""
        if year is None:
            year = datetime.now().year
        if month is None:
            month = datetime.now().month

        monthly_data = self.get_monthly_data(year, month)
        if monthly_data.empty:
            print(f"没有找到 {year}年{month}月 的监控数据")
            return False

        excel_file = os.path.join(self.report_dir, f"zabbix_monthly_report_{year}{month:02d}.xlsx")
        workbook = xlsxwriter.Workbook(excel_file)

        header_format = workbook.add_format({
            'bold': True, 'fg_color': '#366092', 'font_color': 'white',
            'border': 1, 'align': 'center', 'text_wrap': True
        })
        cell_format = workbook.add_format({'border': 1, 'align': 'center'})
        percent_format = workbook.add_format({'border': 1, 'align': 'center', 'num_format': '0.00%'})
        warning_percent_format = workbook.add_format({
            'border': 1, 'align': 'center', 'num_format': '0.00%',
            'bg_color': '#FFC7CE', 'font_color': '#9C0006'
        })

        worksheet = workbook.add_worksheet('月度明细')
        headers = [
            '日期', '主机名', 'IP地址', '主机组',
            'CPU当前使用率', 'CPU最大使用率', 'CPU平均使用率',
            '内存当前使用率', '内存最大使用率', '内存平均使用率',
            '磁盘当前使用率', '磁盘最大使用率', '磁盘平均使用率'
        ]
        for col, header in enumerate(headers):
            worksheet.write(0, col, header, header_format)

        row = 1
        for _, record in monthly_data.iterrows():
            worksheet.write(row, 0, record['report_date'], cell_format)
            worksheet.write(row, 1, record['hostname'], cell_format)
            worksheet.write(row, 2, record['ip'], cell_format)
            worksheet.write(row, 3, record['host_groups'], cell_format)

            cpu_current_format = warning_percent_format if record['cpu_current'] > 80 else percent_format
            cpu_max_format = warning_percent_format if record['cpu_max'] > 80 else percent_format
            cpu_avg_format = warning_percent_format if record['cpu_avg'] > 80 else percent_format

            worksheet.write(row, 4, record['cpu_current'] / 100, cpu_current_format)
            worksheet.write(row, 5, record['cpu_max'] / 100, cpu_max_format)
            worksheet.write(row, 6, record['cpu_avg'] / 100, cpu_avg_format)

            memory_current_format = warning_percent_format if record['memory_current'] > 80 else percent_format
            memory_max_format = warning_percent_format if record['memory_max'] > 80 else percent_format
            memory_avg_format = warning_percent_format if record['memory_avg'] > 80 else percent_format

            worksheet.write(row, 7, record['memory_current'] / 100, memory_current_format)
            worksheet.write(row, 8, record['memory_max'] / 100, memory_max_format)
            worksheet.write(row, 9, record['memory_avg'] / 100, memory_avg_format)

            disk_current_format = warning_percent_format if record['disk_current'] > 80 else percent_format
            disk_max_format = warning_percent_format if record['disk_max'] > 80 else percent_format
            disk_avg_format = warning_percent_format if record['disk_avg'] > 80 else percent_format

            worksheet.write(row, 10, record['disk_current'] / 100, disk_current_format)
            worksheet.write(row, 11, record['disk_max'] / 100, disk_max_format)
            worksheet.write(row, 12, record['disk_avg'] / 100, disk_avg_format)

            row += 1

        column_widths = [12, 20, 15, 25, 12, 12, 12, 12, 12, 12, 12, 12, 12]
        for col, width in enumerate(column_widths):
            worksheet.set_column(col, col, width)

        self._create_monthly_stats_sheet(workbook, monthly_data, header_format, cell_format)
        workbook.close()
        print(f"月度报表已生成: {excel_file}")
        return excel_file

    def _create_monthly_stats_sheet(self, workbook, monthly_data, header_format, cell_format):
        """创建月度统计工作表"""
        stats_sheet = workbook.add_worksheet('月度统计')
        stats_sheet.set_column('A:A', 25)
        stats_sheet.set_column('B:B', 15)

        total_days = len(monthly_data['report_date'].unique())
        total_hosts = len(monthly_data['hostname'].unique())
        total_records = len(monthly_data)

        high_cpu_days = len(monthly_data[monthly_data['cpu_current'] > 80])
        high_memory_days = len(monthly_data[monthly_data['memory_current'] > 80])
        high_disk_days = len(monthly_data[monthly_data['disk_current'] > 80])

        high_cpu_hosts = len(monthly_data[monthly_data['cpu_current'] > 80]['hostname'].unique())
        high_memory_hosts = len(monthly_data[monthly_data['memory_current'] > 80]['hostname'].unique())
        high_disk_hosts = len(monthly_data[monthly_data['disk_current'] > 80]['hostname'].unique())

        stats_data = [
            ['统计项目', '数值'],
            ['总天数', total_days],
            ['总主机数', total_hosts],
            ['总记录数', total_records],
            ['', ''],
            ['告警统计', ''],
            ['CPU使用率>80%的天数', high_cpu_days],
            ['内存使用率>80%的天数', high_memory_days],
            ['磁盘使用率>80%的天数', high_disk_days],
            ['', ''],
            ['告警主机统计', ''],
            ['CPU告警主机数', high_cpu_hosts],
            ['内存告警主机数', high_memory_hosts],
            ['磁盘告警主机数', high_disk_hosts],
            ['', ''],
            ['报表生成时间', datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
            ['', ''],
            ['颜色说明', ''],
            ['红色背景', '使用率超过80%']
        ]

        for row, data in enumerate(stats_data):
            for col, value in enumerate(data):
                if row in (0, 5, 10, 17):
                    stats_sheet.write(row, col, value, header_format)
                else:
                    stats_sheet.write(row, col, value, cell_format)

    def generate_today_report(self, hosts_metrics):
        """生成今日详细报表"""
        today = datetime.now().strftime("%Y%m%d")
        excel_file = os.path.join(self.report_dir, f"zabbix_daily_report_{today}.xlsx")

        workbook = xlsxwriter.Workbook(excel_file)

        header_format = workbook.add_format({
            'bold': True, 'fg_color': '#366092', 'font_color': 'white',
            'border': 1, 'align': 'center'
        })
        cell_format = workbook.add_format({'border': 1, 'align': 'center'})
        percent_format = workbook.add_format({'border': 1, 'align': 'center', 'num_format': '0.00%'})

        worksheet = workbook.add_worksheet('今日监控')
        headers = [
            '主机名', 'IP地址', '主机组',
            'CPU当前使用率', 'CPU最大使用率', 'CPU平均使用率',
            '内存当前使用率', '内存最大使用率', '内存平均使用率',
            '磁盘当前使用率', '磁盘最大使用率', '磁盘平均使用率'
        ]
        for col, header in enumerate(headers):
            worksheet.write(0, col, header, header_format)

        for row, host in enumerate(hosts_metrics, 1):
            worksheet.write(row, 0, host['hostname'], cell_format)
            worksheet.write(row, 1, host['ip'], cell_format)
            worksheet.write(row, 2, host['groups'], cell_format)
            worksheet.write(row, 3, host['cpu_usage']['current'] / 100, percent_format)
            worksheet.write(row, 4, host['cpu_usage']['max'] / 100, percent_format)
            worksheet.write(row, 5, host['cpu_usage']['avg'] / 100, percent_format)
            worksheet.write(row, 6, host['memory_usage']['current'] / 100, percent_format)
            worksheet.write(row, 7, host['memory_usage']['max'] / 100, percent_format)
            worksheet.write(row, 8, host['memory_usage']['avg'] / 100, percent_format)
            worksheet.write(row, 9, host['disk_usage']['current'] / 100, percent_format)
            worksheet.write(row, 10, host['disk_usage']['max'] / 100, percent_format)
            worksheet.write(row, 11, host['disk_usage']['avg'] / 100, percent_format)

        worksheet.set_column('A:A', 20)
        worksheet.set_column('B:B', 15)
        worksheet.set_column('C:C', 20)
        for col in range(3, 12):
            worksheet.set_column(col, col, 12)

        stats_sheet = workbook.add_worksheet('统计信息')
        stats_sheet.set_column('A:A', 25)
        stats_sheet.set_column('B:B', 15)

        total_hosts = len(hosts_metrics)
        high_cpu_hosts = len([h for h in hosts_metrics if h['cpu_usage']['current'] > 80])
        high_memory_hosts = len([h for h in hosts_metrics if h['memory_usage']['current'] > 80])
        high_disk_hosts = len([h for h in hosts_metrics if h['disk_usage']['current'] > 80])

        stats_data = [
            ['统计项目', '数量'],
            ['总主机数', total_hosts],
            ['CPU使用率>80%', high_cpu_hosts],
            ['内存使用率>80%', high_memory_hosts],
            ['磁盘使用率>80%', high_disk_hosts],
            ['报表生成时间', datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
            ['数据时间范围', '最近24小时']
        ]
        for row, data in enumerate(stats_data):
            for col, value in enumerate(data):
                if row == 0:
                    stats_sheet.write(row, col, value, header_format)
                else:
                    stats_sheet.write(row, col, value, cell_format)

        workbook.close()
        print(f"今日报表已生成: {excel_file}")
        return excel_file

    def generate_daily_report(self):
        """生成每日报表"""
        print("开始生成Zabbix每日监控报表...")
        print(f"时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

        hosts = self.get_all_hosts()
        if not hosts:
            print("没有找到可用的主机（请检查数据库连通性或 host 过滤条件）")
            return False

        hosts_metrics = []
        for host in hosts:
            metrics = self.get_host_metrics(host)
            hosts_metrics.append(metrics)
            time.sleep(0.1)

        self.save_metrics_to_local_db(hosts_metrics)
        self.generate_today_report(hosts_metrics)

        print("每日监控报表生成完成!")
        return True

def main():
    reporter = ZabbixDailyReport()

    print("=== 生成今日报表 ===")
    success_daily = reporter.generate_daily_report()

    print("\n=== 生成月度报表 ===")
    current_date = datetime.now()
    success_monthly = reporter.generate_monthly_report(current_date.year, current_date.month)

    if success_daily and success_monthly:
        print("\n所有报表生成成功!")
        return 0
    else:
        print("\n部分报表生成失败!")
        return 1

if __name__ == "__main__":
    exit(main())