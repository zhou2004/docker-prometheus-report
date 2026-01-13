#FROM python:3.13-slim
FROM swr.cn-north-4.myhuaweicloud.com/ddn-k8s/ghcr.io/astral-sh/uv:python3.13-alpine
# 代码与依赖
COPY ./src /app/export
WORKDIR /app/export
RUN pip3 install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple

ENTRYPOINT ["python3"]
CMD ["/app/export/main.py"]