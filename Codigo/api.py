# -*- coding: utf-8 -*-
from contextlib import asynccontextmanager
import logging
import os
import queue
import secrets
import sys
import threading
import uuid
import uvicorn

from fastapi import Depends, FastAPI, HTTPException, status
from fastapi.responses import JSONResponse
from fastapi.security import APIKeyHeader

from main import ejecutar_proceso

api_logger = logging.getLogger("rpa_api")
api_logger.setLevel(logging.INFO)
api_logger.propagate = False
if not api_logger.handlers:
    _handler = logging.StreamHandler(sys.stdout)
    _handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    api_logger.addHandler(_handler)

job_queue: queue.Queue = queue.Queue()
current_job_id: str | None = None
stop_event = threading.Event()


def _worker_loop() -> None:
    """Procesa las solicitudes de scraping de forma secuencial (1 a la vez)."""
    global current_job_id

    while not stop_event.is_set():
        try:
            item = job_queue.get(timeout=1.0)
        except queue.Empty:
            continue

        job_id, data = item
        current_job_id = job_id
        api_logger.info(f"▶ Iniciando job {job_id} (cliente={data.get('cliente')}, proceso={data.get('proceso')})")

        try:
            ejecutar_proceso(data, cerrar_driver=True)
            api_logger.info(f"✅ Finalizado job {job_id}")
        except Exception as exc:
            api_logger.exception(f"❌ Error ejecutando job {job_id}: {exc}")
        finally:
            current_job_id = None
            job_queue.task_done()


@asynccontextmanager
async def lifespan(_app: FastAPI):
    worker = threading.Thread(target=_worker_loop, name="rpa-worker", daemon=True)
    worker.start()
    try:
        yield
    finally:
        stop_event.set()
        worker.join(timeout=5.0)


app = FastAPI(title="Web Corredor RPA API", lifespan=lifespan)

api_key_header = APIKeyHeader(name="X-API-Key", auto_error=False)


def verificar_api_key(x_api_key: str | None = Depends(api_key_header)) -> None:
    expected_key = os.getenv("WC_API_KEY").strip()
    if not expected_key:
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail="API_KEY no está configurada en el entorno.",
        )
    if not x_api_key or not secrets.compare_digest(x_api_key, expected_key):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="API Key inválida o faltante.",
        )


@app.post("/ejecutar", status_code=status.HTTP_202_ACCEPTED, dependencies=[Depends(verificar_api_key)])
def ejecutar(payload: dict):
    if not isinstance(payload, dict) or not payload:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="El cuerpo debe ser un JSON válido no vacío.",
        )

    data = payload.get("data") if "cliente" not in payload and isinstance(payload.get("data"), dict) else payload

    if "cliente" not in data:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
            detail="El JSON recibido no contiene el campo requerido 'cliente'.",
        )

    job_id = str(uuid.uuid4())
    job_queue.put((job_id, data))

    return JSONResponse(
        status_code=status.HTTP_202_ACCEPTED,
        content={
            "status": "queued",
            "job_id": job_id,
            "posicion_cola": job_queue.qsize(),
        },
    )


if __name__ == "__main__":
    port = int(os.getenv("API_PORT"))
    uvicorn.run(app, host="0.0.0.0", port=port)
