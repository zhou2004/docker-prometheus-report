import os
import time
from datetime import datetime, timedelta
import smtplib
import ssl
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.header import Header 
import configuration
class Email(object):

    def __init__(self):

        # file=open(globals.args.config,'r',encoding='utf-8')

        mailconfig=configuration.config
        self.sender = mailconfig['email']['sender']
        self.port = mailconfig['email'].get('port', 465)  #默认为465端口
        self.code = mailconfig['email']['code']
        self.receer = mailconfig['email']['receer']
        self.server = mailconfig['email']['server']
        self.insecure = mailconfig['email']['insecure']
        self.subject = mailconfig['email']['subject']
        self.content = mailconfig['email']['content']


        # file.close()

    def sendmail(self,msg_subject: str,msg_content: str,attachments: list = None):
        """
        发送邮件，用于发送邮件内容，包括附件等等，可带本地文件或 URL 附件
        Args:
            msg_subject (str): 邮件主题
            msg_content (str): 邮件内容
            attachments (list, optional): 附件列表（本地路径或URL），默认为 None.
        """

        #实例化邮件信息
        msg = MIMEMultipart()
        msg.attach(MIMEText(msg_content, 'plain', 'utf-8'))
        msg['From'] = self.sender
        msg['To'] = self.receer
        msg['Subject'] = Header(msg_subject, 'utf-8')

        # 添加附件（本地文件或URL）
        if attachments:
            for file_path in attachments:
                if isinstance(file_path, str) and file_path.lower().startswith("http"):
                    # URL 附件
                    try:
                        resp = requests.get(file_path, timeout=30)
                        resp.raise_for_status()
                        filename = file_path.split("/")[-1] or "attachment"
                        part = MIMEApplication(resp.content, Name=filename)
                        part['Content-Disposition'] = f'attachment; filename="{filename}"'
                        msg.attach(part)
                        print(f"已添加URL附件: {file_path}")
                    except Exception as e:
                        print(f"下载URL附件失败: {file_path}, 错误: {e}")
                elif os.path.isfile(file_path):
                    # 本地文件附件
                    with open(file_path, 'rb') as f:
                        part = MIMEApplication(f.read(), Name=os.path.basename(file_path))
                    part['Content-Disposition'] = f'attachment; filename="{os.path.basename(file_path)}"'
                    msg.attach(part)
                    print(f"已添加本地附件: {file_path}")
                else:
                    print(f"附件不存在或格式错误: {file_path}")


        try:
            # 连接SMTP服务器并发送邮件 
            if self.port == 465:
                server = smtplib.SMTP_SSL(self.server, self.port, timeout=200)
                server.login(self.sender, self.code)
            elif self.port == 587:
                server = smtplib.SMTP(self.server, self.port, timeout=200)
                # 1) 先打招呼，获取扩展能力
                server.ehlo()
                # 2) 升级为 TLS（587 必须）
                context = ssl.create_default_context()

                # 允许不验证服务器证书
                if self.insecure == 'true':
                    context.check_hostname = False
                    context.verify_mode = ssl.CERT_NONE
                # 开启tls，加密传输
                server.starttls(context=context)
                # 3) TLS 后再 ehlo 一次，让服务器重新宣告 AUTH
                server.ehlo()
                server.login(self.sender, self.code)
            else:
                print(f"不支持的端口号: {self.port}")
                return 
            server.sendmail(self.sender, self.receer, msg.as_string())
            print("邮件发送成功！")
        except Exception as e:
            print(f"邮件发送失败: {e}")
        finally:
            # 关闭连接
            if 'server' in locals():
                server.quit()



# ==================== 主程序 ====================
if __name__ == '__main__':
    today = datetime.today()
    first_this_month = today.replace(day=1)
    last_month = first_this_month - timedelta(days=1)

    email = Email()
    email.sendmail(
        msg_subject=f"{last_month.year}年{last_month.month}月份监控汇总报告",
        msg_content="系统自动生成的监控汇总报告，请查收。\n祝工作顺利！",
        attachments=[
            # 本地文件路径示例
            f'prometheus_reports/prometheus_monthly_report_{datetime.today().strftime("%Y%m")}.xlsx',
            f'zabbix_reports/zabbix_monthly_report_{datetime.today().strftime("%Y%m")}.xlsx'
        ]
    )