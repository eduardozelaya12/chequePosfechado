"""
API FastAPI Cheques Posfechados Argentina
Lê um arquivo Excel (.xlsx) cujo caminho vem no campo FILE_INBOUND do request body.
O Excel deve ter duas abas:
  - Sheet 0 (CABECERA): cabeçalho do cheque
  - Sheet 1 (DETALLE) : linhas/detalhe do cheque

Retorna JSON no formato AJ_POSCQ_H_DOC / AJ_POSCQ_L_DOC.
"""

import io
import os
import math
import logging
import json
from typing import Any

import pandas as pd
from fastapi import FastAPI, HTTPException, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import JSONResponse
from pydantic import BaseModel

logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")
logger = logging.getLogger(__name__)

app = FastAPI(title="Cheques Posfechados API", version="1.0.0")

# ── Tradução de caminhos UNC → volume Docker ─────────────────────────────────
# O PeopleSoft envia o path no formato Windows UNC.
# Dentro do container o share está montado em /data/LOGS_BR.
UNC_PREFIX = os.getenv("UNC_PREFIX", r"\\ajbogapps1\LOGS_BR")
DOCKER_MOUNT = os.getenv("DOCKER_MOUNT", "/data/LOGS_BR")


def _translate_path(raw_path: str) -> str:
    """Converte caminho UNC Windows para o ponto de montagem Docker."""
    normalized = raw_path.strip().replace("\\", "/")
    
    # Forçar duas barras no começo caso o usuário tenha enviado apenas uma 
    # (ex: \ajbogapps1 -> //ajbogapps1)
    if normalized.startswith("/") and not normalized.startswith("//"):
        normalized = "/" + normalized
        
    unc_normalized = UNC_PREFIX.replace("\\", "/")
    if normalized.lower().startswith(unc_normalized.lower()):
        return DOCKER_MOUNT + normalized[len(unc_normalized):]
    return raw_path


@app.get("/health")
async def health():
    return {"status": "ok"}

# ── Mapeamento de colunas ────────────────────────────────────────────────────
CABECERA_COLS = {
    "SECUENCIA":        "SECUENCIA",
    "DEPOSIT_BU":       "DEPOSIT_BU",
    "CUST_ID":          "CUST_ID",
    "*TIPO_CHEQUE (nuevo)": "AJ_TIPO_CHEQUE",
    "LC_NUM_CHEQUE":    "LC_NUM_CHEQUE",
    "LC_PLAZA_BANCO":   "LC_PLAZA_BANCO",
    "LC_CODIGO_BANCO":  "LC_CODIGO_BANCO",
    "SALES_PERSON":     "SALES_PERSON",
    "LC_CUENTA_BANCO":  "LC_CUENTA_BANCO",
    "LC_FECHA_RECAUDO": "LC_FECHA_RECAUDO",
    "LC_FECHA_VENC":    "LC_FECHA_VENC",
    "LC_FECHA_EMISION": "LC_FECHA_EMISION",
    "LC_NRO_RECIBO":    "LC_NRO_RECIBO",
    "CURRENCY_CD":      "CURRENCY_CD",
    "TOTAL_AMT":        "TOTAL_AMT",
}

DETALLE_COLS = {
    "SECUENCIA CABECERA": "SECUENCIA_CABECERA",
    "ANTICIPO":           "AJ_ANTICIPO",
    "ID_ITEM":            "ID_ITEM",
    "IMPORTE":            "IMPORTE",
}

DATE_COLS = {"LC_FECHA_RECAUDO", "LC_FECHA_VENC", "LC_FECHA_EMISION"}


# ── Schema do request ─────────────────────────────────────────────────────────
class ChequeRequest(BaseModel):
    FILE_INBOUND: str


# ── Helpers ──────────────────────────────────────────────────────────────────

def _clean_value(val: Any) -> Any:
    """Converte NaN / NaT para None e Timestamps para string ISO."""
    if val is None:
        return None
    if isinstance(val, float) and math.isnan(val):
        return None
    if hasattr(val, "strftime"):
        return val.strftime("%Y-%m-%d")
    return val


def _read_sheet(xls: pd.ExcelFile, sheet_name: str, col_map: dict) -> pd.DataFrame:
    """Lê uma aba do Excel pelo nome e renomeia colunas conforme o mapeamento.

    Sempre retorna TODAS as colunas de `col_map`, mesmo que a coluna não
    exista na planilha ou esteja 100% vazia — o PeopleCode do lado do
    PeopleSoft espera essas chaves presentes no JSON (como null), e uma
    coluna vazia sendo descartada silenciosamente já causou falha de
    validação de data no AE (chave ausente em vez de null).
    """
    df = xls.parse(sheet_name, dtype=str)
    df.columns = df.columns.str.strip()

    # Mantém apenas as colunas mapeadas que existem no arquivo, renomeia,
    # e usa reindex para garantir que toda coluna do mapeamento apareça
    # no resultado (preenchida com NaN quando ausente/vazia na planilha).
    existing = {k: v for k, v in col_map.items() if k in df.columns}
    df = df.rename(columns=existing)
    df = df.reindex(columns=list(col_map.values()))
    return df


def _coerce_numeric(df: pd.DataFrame, cols: list) -> pd.DataFrame:
    """Converte colunas numéricas — substitui vírgula por ponto antes."""
    for col in cols:
        if col in df.columns:
            df[col] = (
                df[col]
                .astype(str)
                .str.replace(",", ".", regex=False)
                .str.strip()
            )
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def _coerce_dates(df: pd.DataFrame, cols: set) -> pd.DataFrame:
    """Formata colunas de data para 'YYYY-MM-DD'."""
    for col in cols:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce").dt.strftime("%Y-%m-%d")
    return df


# ── Endpoint ──────────────────────────────────────────────────────────────────

@app.post("/cheques")
async def processar_cheques(request: Request):
    # Lemos o corpo puro (raw) da requisição antes do FastAPI tentar validar o JSON
    body_bytes = await request.body()
    body_str = body_bytes.decode("utf-8")

    # O JSON do PeopleSoft pode vir com barras literais simples "\", o que quebra o parser.
    # Para salvar o JSON, fazemos replace de "\" por "\\", tornando o raw JSON válido.
    # Exceção: não substituímos duplicamente se por acaso já mandarem "\\".
    fixed_body = body_str.replace("\\", "\\\\").replace("\\\\\\\\", "\\\\")

    try:
        payload_dict = json.loads(fixed_body)
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=422, detail=f"Erro fatal de JSON: impossível converter. Detalhe: {str(exc)}")

    raw_path = payload_dict.get("FILE_INBOUND")
    if not raw_path:
        raise HTTPException(status_code=422, detail="Campo FILE_INBOUND não encontrado no JSON")

    # Toda a parte de I/O (resolução do arquivo no mount CIFS + parsing do Excel)
    # roda em threadpool para não bloquear o event loop do Uvicorn — um único
    # engasgo do CIFS não pode mais travar /health e as demais requisições.
    result = await run_in_threadpool(_processar_arquivo, raw_path)
    return JSONResponse(content={"AJ_POSCQ_H_DOC": result})


def _processar_arquivo(raw_path: str) -> list:
    file_path = _translate_path(raw_path)

    logger.info(f"=== INICIO PROCESSAMENTO ===")
    logger.info(f"Caminho original recebido do request: {raw_path}")
    logger.info(f"Caminho traduzido procurado no container: {file_path}")

    if not os.path.isfile(file_path):
        # PeopleSoft às vezes manda o FILE_INBOUND sem a extensão (.xlsx).
        # Antes de falhar, tentamos o mesmo caminho com .xlsx anexado.
        candidate = file_path + ".xlsx"
        if os.path.isfile(candidate):
            logger.warning(f"Caminho recebido sem extensão; usando fallback: {candidate}")
            file_path = candidate
        else:
            logger.error(f"Arquivo não foi encontrado localmente no container: {file_path}")
            raise HTTPException(status_code=404, detail=f"Arquivo não encontrado: {file_path}")

    # ── Bypass de cache CIFS/OS (robusto) ────────────────────────────────
    # Montagens CIFS cacheiam metadados e conteúdo. posix_fadvise não
    # funciona nesse cenário. A estratégia abaixo é:
    #   1) Forçar refresh de metadados CIFS (listando o diretório pai)
    #   2) Ler o arquivo com O_DIRECT se disponível (bypass page cache)
    #   3) Caso O_DIRECT falhe (comum em CIFS), ler normalmente mas
    #      invalidar o page cache ANTES e DEPOIS da leitura
    #   4) Calcular hash MD5 para logs de auditoria

    import hashlib

    # 1) Forçar refresh dos metadados CIFS listando o diretório pai
    #    Isso obriga o cliente CIFS a re-consultar o servidor SMB para
    #    obter os metadados atualizados (tamanho, mtime, etc.)
    parent_dir = os.path.dirname(file_path)
    try:
        os.listdir(parent_dir)
        logger.info(f"Listagem do diretório pai forçada para refresh CIFS: {parent_dir}")
    except OSError as e:
        logger.warning(f"Falha ao listar diretório pai {parent_dir}: {e}")

    # 2) Stat APÓS o refresh de metadados
    stat_info = os.stat(file_path)
    logger.info(f"Arquivo encontrado! size={stat_info.st_size} bytes, "
                f"mtime={stat_info.st_mtime}, ctime={stat_info.st_ctime}")

    try:
        # 3) Invalidar page cache ANTES da leitura
        try:
            fd_pre = os.open(file_path, os.O_RDONLY)
            try:
                os.posix_fadvise(fd_pre, 0, 0, os.POSIX_FADV_DONTNEED)
                logger.info("Page cache invalidado ANTES da leitura (DONTNEED)")
            except (AttributeError, OSError):
                logger.info("posix_fadvise não disponível; continuando")
            finally:
                os.close(fd_pre)
        except OSError:
            pass

        # 4) Tentar leitura com O_DIRECT (bypass total do page cache)
        file_bytes = None
        try:
            flags = os.O_RDONLY | getattr(os, "O_DIRECT", 0)
            fd = os.open(file_path, flags)
            try:
                file_bytes = b""
                while True:
                    # O_DIRECT requer leituras alinhadas; usamos 512KB chunks
                    chunk = os.read(fd, 524288)
                    if not chunk:
                        break
                    file_bytes += chunk
                logger.info(f"Leitura O_DIRECT bem sucedida: {len(file_bytes)} bytes")
            finally:
                os.close(fd)
        except OSError as e:
            # O_DIRECT frequentemente falha em CIFS — fallback para leitura normal
            logger.info(f"O_DIRECT falhou ({e}); usando leitura padrão com invalidação de cache")
            file_bytes = None

        # 5) Fallback: leitura normal
        if file_bytes is None:
            with open(file_path, "rb") as f:
                file_bytes = f.read()
            logger.info(f"Leitura padrão: {len(file_bytes)} bytes")

        # 6) Invalidar page cache DEPOIS da leitura (para não poluir futuras leituras)
        try:
            fd_post = os.open(file_path, os.O_RDONLY)
            try:
                os.posix_fadvise(fd_post, 0, 0, os.POSIX_FADV_DONTNEED)
                logger.info("Page cache invalidado APÓS a leitura (DONTNEED)")
            except (AttributeError, OSError):
                pass
            finally:
                os.close(fd_post)
        except OSError:
            pass

        # 7) Hash MD5 para auditoria — permite verificar se o conteúdo mudou
        content_hash = hashlib.md5(file_bytes).hexdigest()
        logger.info(f"MD5 do conteúdo lido: {content_hash}")

        buf = io.BytesIO(file_bytes)

        with pd.ExcelFile(buf, engine="openpyxl") as xls:
            # ── CABECERA ─────────────────────────────────────────────────
            df_cab = _read_sheet(xls, "CABECERA", CABECERA_COLS)
            df_cab = _coerce_numeric(df_cab, ["SECUENCIA", "TOTAL_AMT"])
            df_cab = _coerce_dates(df_cab, DATE_COLS)
            df_cab["SECUENCIA"] = df_cab["SECUENCIA"].astype("Int64")

            # ── DETALLE ──────────────────────────────────────────────────
            df_det = _read_sheet(xls, "DETALLE", DETALLE_COLS)
            df_det = _coerce_numeric(df_det, ["SECUENCIA_CABECERA", "IMPORTE"])
            df_det["SECUENCIA_CABECERA"] = df_det["SECUENCIA_CABECERA"].astype("Int64")

            # ── Montagem do JSON ─────────────────────────────────────────
            result = []
            for _, row in df_cab.iterrows():
                cab_dict: dict[str, Any] = {}
                for col in df_cab.columns:
                    val = row[col]
                    if col == "SECUENCIA":
                        cab_dict[col] = int(val) if pd.notna(val) else None
                    elif col == "TOTAL_AMT":
                        cab_dict[col] = float(val) if pd.notna(val) else None
                    else:
                        cab_dict[col] = _clean_value(val)

                # Detalhe vinculado à SECUENCIA corrente
                seq = row["SECUENCIA"]
                det_rows = df_det[df_det["SECUENCIA_CABECERA"] == seq]

                linhas = []
                for _, d in det_rows.iterrows():
                    linhas.append({
                        "SECUENCIA_CABECERA": int(d["SECUENCIA_CABECERA"]) if pd.notna(d["SECUENCIA_CABECERA"]) else None,
                        "AJ_ANTICIPO":        _clean_value(d.get("AJ_ANTICIPO")),
                        "ID_ITEM":            _clean_value(d.get("ID_ITEM")),
                        "IMPORTE":            float(d["IMPORTE"]) if pd.notna(d["IMPORTE"]) else None,
                    })

                cab_dict["AJ_POSCQ_L_DOC"] = linhas
                result.append(cab_dict)

        logger.info(f"Processamento concluído: {len(result)} cheque(s) retornados")
        return result

    except HTTPException:
        raise
    except Exception as exc:
        logger.exception("Erro ao processar o arquivo Excel")
        raise HTTPException(status_code=500, detail=str(exc))
