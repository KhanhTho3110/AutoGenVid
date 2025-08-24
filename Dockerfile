# Sử dụng base image Python 3.10
FROM python:3.10-slim

# Cài đặt các dependencies hệ thống, quan trọng nhất là ffmpeg
RUN apt-get update && apt-get install -y \
    ffmpeg \
    && rm -rf /var/lib/apt/lists/*

# Thiết lập thư mục làm việc
WORKDIR /app

# Sao chép file requirements và cài đặt thư viện Python
COPY requirements.txt requirements.txt
RUN pip install --no-cache-dir -r requirements.txt

# Sao chép toàn bộ code của ứng dụng vào
COPY . .

# Lệnh để chạy ứng dụng khi container khởi động
CMD ["python", "app.py"] 
