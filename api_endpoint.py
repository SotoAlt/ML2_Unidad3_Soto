"""Endpoint de scoring en tiempo real (FastAPI). Ejecutar: uvicorn api_endpoint:app --port 8000
Recibe UNA transacción (30 variables) y devuelve probabilidad de fraude y decisión según el umbral de costo."""
import time, logging
import joblib, pandas as pd
from fastapi import FastAPI
from pydantic import BaseModel, create_model

FEATURES = ["Time"] + [f"V{i}" for i in range(1, 29)] + ["Amount"]
MODEL_VERSION = "fraud-xgb:1.0.0"
THRESHOLD = 10 / (10 + 122.21)         # umbral de costo de la U2 = 0,0756 (FN = USD 122,21, FP = USD 10)

pipe = joblib.load("artefactos/fraud_pipeline_v1.joblib")   # preprocesamiento + modelo, un solo artefacto
log = logging.getLogger("scoring")

# Esquema de entrada validado (rechaza campos faltantes o con tipo inválido con HTTP 422)
Transaction = create_model("Transaction", **{f: (float, ...) for f in FEATURES})

class Prediction(BaseModel):
    fraud_probability: float
    is_fraud: bool
    threshold: float
    model_version: str
    latency_ms: float

app = FastAPI(title="Detección de fraude – scoring en línea")

@app.get("/health")
def health():
    return {"status": "ok", "model_version": MODEL_VERSION}

@app.post("/predict", response_model=Prediction)
def predict(tx: Transaction):
    t0 = time.perf_counter()
    x = pd.DataFrame([tx.model_dump()])[FEATURES]            # mismo orden de columnas que en entrenamiento
    p = float(pipe.predict_proba(x)[0, 1])
    ms = (time.perf_counter() - t0) * 1000
    log.info("score p=%.5f model=%s ms=%.2f", p, MODEL_VERSION, ms)   # se registra para monitoreo (sin datos personales)
    return Prediction(fraud_probability=p, is_fraud=p >= THRESHOLD, threshold=THRESHOLD, model_version=MODEL_VERSION, latency_ms=ms)
