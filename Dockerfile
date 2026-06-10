FROM python:3.12-slim

WORKDIR /app

RUN pip install --no-cache-dir openpyxl

COPY process.py .

RUN mkdir -p /app/input /app/output /app/data

CMD ["python", "process.py"]
