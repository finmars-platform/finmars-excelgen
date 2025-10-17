FROM python:3.10-alpine

RUN apk update && apk add --no-cache \
    build-base \
    python3-dev \
    openssl-dev \
    libxrender \
    wget \
    && rm -rf /var/cache/apk/*

COPY requirements.txt .
RUN pip install --upgrade pip && \
    pip install --no-cache-dir -r requirements.txt

WORKDIR /var/www/excelgen
COPY . .

RUN adduser \
    --disabled-password \
    finmars
USER finmars

EXPOSE 8080

ENTRYPOINT ["/usr/local/bin/gunicorn"]

CMD [ "-b", "0.0.0.0:8080", "--log-file", "-", "app:application", "--reload", "--log-level", "DEBUG", "--timeout", "90"]
