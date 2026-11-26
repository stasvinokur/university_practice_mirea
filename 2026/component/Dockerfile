FROM python:3.12-slim

# Непривилегированный пользователь: сервису не нужны права root.
RUN useradd --create-home --uid 10001 maintplan
WORKDIR /app

COPY pyproject.toml ./
COPY src ./src
COPY data ./data
RUN pip install --no-cache-dir .

USER maintplan
EXPOSE 8000
HEALTHCHECK --interval=10s --timeout=3s --start-period=5s --retries=3 \
  CMD python -c "import urllib.request,sys; sys.exit(0 if urllib.request.urlopen('http://127.0.0.1:8000/health', timeout=2).status == 200 else 1)"
CMD ["python", "-m", "maintplan", "serve", "--port", "8000"]
