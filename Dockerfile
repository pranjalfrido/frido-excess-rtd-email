FROM python:3.11-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY sa_key.json .
COPY generate_excess_rtd_report.py .
COPY send_excess_rtd_email.py .

ENV GOOGLE_APPLICATION_CREDENTIALS=/app/sa_key.json

CMD ["python", "send_excess_rtd_email.py"]
