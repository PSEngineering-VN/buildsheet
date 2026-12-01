FROM python:3.13-slim

WORKDIR /app

COPY pyproject.toml ./
COPY src ./src

RUN pip install --no-cache-dir ".[web]"

EXPOSE 8000

CMD ["uvicorn", "buildsheet.web.app:app", "--host", "0.0.0.0", "--port", "8000"]
