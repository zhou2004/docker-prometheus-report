import yaml
import argparse
import os
class Configuration():
    def __init__(self):
        parser = argparse.ArgumentParser(description="config")
        parser.add_argument('-c',  '--config', type=str, help="配置文件路径-yml", default=None)  #加载配置文件
        parser.add_argument('-v',  '--loglevel', type=str, help="配置日志等级", default='info')  #配置日志等级，默认info
        parser.add_argument('-f',  '--logfile', type=str, help="配置日志文件路径", default='')  #配置日志文件路径，默认为空，即没有日志文件
        args = parser.parse_args() 
        # print(f"解析后的 args.config:  {args}")   # 调试输出 

         # 获取 src 目录的绝对路径
        src_dir = os.path.dirname(os.path.abspath(__file__))
        # 默认配置文件路径为 src/config.yaml
        default_config_path = os.path.join(src_dir, "config.yaml")

        # 如果没传-c，则用默认路径
        config_path = args.config if args.config else default_config_path
        # 如果传的是相对路径，自动转为绝对路径（以当前工作目录为基准）
        if not os.path.isabs(config_path):
            config_path = os.path.join(os.getcwd(), config_path)
            # 如果找不到，再尝试 src 目录下
            if not os.path.exists(config_path):
                config_path = default_config_path

        self.config=yaml.safe_load(open(config_path,'r',encoding='utf-8'))
        self.loglevel = args.loglevel
        self.logfile = args.logfile
    def get_config(self):
        return self.config  #返回配置文件信息
    def get_loglevel(self):
        return self.loglevel
    def get_logfile(self):
        return self.logfile


configuration = Configuration()
#加载配置信息
config = configuration.get_config()
    
    