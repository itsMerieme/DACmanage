FROM python:3.13-slim

WORKDIR /app

COPY pyapp/requirements.txt ./requirements.txt
RUN pip install --no-cache-dir -r requirements.txt

COPY pyapp ./pyapp
COPY render.yaml Procfile README.md ./

ENV PORT=7860
EXPOSE 7860

CMD ["waitress-serve", "--host=0.0.0.0", "--port=7860", "pyapp.app:app"]
