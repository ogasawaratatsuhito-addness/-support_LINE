FROM python:3.11-slim

# ffmpegをインストール（音声抽出・分割に必要）
RUN apt-get update && apt-get install -y --no-install-recommends ffmpeg && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY main.py .

CMD ["functions-framework", "--target=transcribe_interviews", "--port=8080"]
