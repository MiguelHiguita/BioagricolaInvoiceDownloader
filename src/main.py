import os
import re
import sys
import time
import logging
import unicodedata
from pathlib import Path
from collections import Counter

import requests

sys.stdout.reconfigure(encoding='utf-8')

try:
    import truststore
    truststore.inject_into_ssl()
except ImportError:
    pass

LOGS = Path(__file__).resolve().parent.parent / "logs"
INPUT = Path(__file__).resolve().parent.parent / "input"
OUTPUT = Path(__file__).resolve().parent.parent / "output"
MAPPING = Path(__file__).resolve().parent.parent / "mapping"
LOGS_FILE_PATH = LOGS / "log_documentos_procesados.xlsx"
HISTORY_FOLDER_PATH = LOGS / "historico"
BACKUP_LOGS_FOLDER_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "BotFacturas" / "logs_respaldo" / "Bot Facturas Bioagricola del Llano"

BASE_URL = "https://facturacion.bioagricoladelllano.com.co/"
ORIGIN_URL = "https://facturacion.bioagricoladelllano.com.co"
QUERY_URL = "https://transactional.llanogas.com/kiosko/obtenerFacturas/{code}"
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36 Edg/124.0.0.0"

MAPPING_CONTRACT_COLUMN = "Contrato"
MAPPING_PROVIDER_COLUMN = "Comercializador"
MAPPING_COST_CENTER_COLUMN = "Centro de costo"
COMMERCIALIZER_KEYWORDS = ("BIO", "LLANO")
CONTRATOS = []
CONTRACT_PREFIX = "0"
CODE_LENGTH = 12
REQUEST_TIMEOUT_SECONDS = 120
REQUEST_RETRIES = 3
RETRY_WAIT_SECONDS = 5
CLEAN_OUTPUT_FOLDER = True

class UserFilter(logging.Filter):
    def __init__(self):
        import getpass
        super().__init__()
        try:
            self.username = getpass.getuser()
        except Exception:
            self.username = os.environ.get("USERNAME", "system")
    def filter(self, record):
        record.username = self.username
        return True

class InfoFilter(logging.Filter):
    def filter(self, record):
        return record.levelno < logging.ERROR

def clean_old_logs(logs_path, days=30):
    from datetime import datetime
    now = datetime.now()
    for subfolder in ("execution_info", "execution_errors"):
        folder = os.path.join(logs_path, subfolder)
        if not os.path.isdir(folder):
            continue
        for filename in os.listdir(folder):
            filepath = os.path.join(folder, filename)
            if not os.path.isfile(filepath):
                continue
            try:
                modified_time = datetime.fromtimestamp(os.path.getmtime(filepath))
                age_days = (now - modified_time).days
                if age_days > days:
                    os.remove(filepath)
            except OSError:
                continue

def setup_logging(logs_path, name="app"):
    from datetime import datetime
    logging.raiseExceptions = False
    LOG_DIR_INFO = os.path.join(logs_path, "execution_info")
    LOG_DIR_ERROR = os.path.join(logs_path, "execution_errors")
    os.makedirs(LOG_DIR_INFO, exist_ok=True)
    os.makedirs(LOG_DIR_ERROR, exist_ok=True)
    clean_old_logs(logs_path, days=30)
    timestamp = datetime.now().strftime("%d_%m_%Y_%H_%M_%S")
    logger = logging.getLogger(name)
    logger.propagate = False
    logger.setLevel(logging.INFO)
    if logger.hasHandlers():
        logger.handlers.clear()
    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | USER = %(username)s | SYS = %(name)s | MOD = %(module)s | FUNC = %(funcName)s | LN = %(lineno)d | MSG = %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )
    user_filter = UserFilter()
    info_handler = logging.FileHandler(
        os.path.join(LOG_DIR_INFO, f"log_info_{timestamp}.log"),
        encoding="utf-8"
    )
    info_handler.setLevel(logging.INFO)
    info_handler.setFormatter(formatter)
    info_handler.addFilter(InfoFilter())
    info_handler.addFilter(user_filter)
    error_handler = logging.FileHandler(
        os.path.join(LOG_DIR_ERROR, f"log_errores_{timestamp}.log"),
        encoding="utf-8"
    )
    error_handler.setLevel(logging.ERROR)
    error_handler.setFormatter(formatter)
    error_handler.addFilter(user_filter)
    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    console_handler.addFilter(user_filter)
    logger.addHandler(info_handler)
    logger.addHandler(error_handler)
    logger.addHandler(console_handler)
    return logger

try:
    logger = setup_logging(LOGS, name="Descarga facturas Bioagricola del Llano")
except Exception:
    logging.basicConfig(level=logging.INFO)
    logger = logging.getLogger("Descarga facturas Bioagricola del Llano")

def normalize_text(value):
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(char for char in text if not unicodedata.combining(char))
    return text.upper().strip()

def load_contracts():
    '''
    Lee los contratos de Bioagrícola del Llano del Excel de la carpeta mapping (columna 'Contrato', filtrando por Comercializador).
    Si CONTRATOS tiene valores, usa esos.
    Devuelve una lista de diccionarios con contrato, sede y centro_costo.
    '''
    from openpyxl import load_workbook
    if CONTRATOS:
        return [{"contrato": str(contract).strip(), "sede": None, "centro_costo": None} for contract in CONTRATOS]
    files = [path for path in MAPPING.glob("*.xlsx") if not path.name.startswith("~$")]
    if len(files) != 1:
        raise FileNotFoundError(f"Se esperaba un único Excel en {MAPPING} y hay {len(files)}.")
    logger.info(f"Leyendo contratos de: {files[0].name}")
    workbook = load_workbook(files[0], read_only=True, data_only=True)
    try:
        rows = workbook.active.iter_rows(values_only=True)
        raw_header = list(next(rows))
        header = [str(value).strip() if value is not None else "" for value in raw_header]
        for column in (MAPPING_CONTRACT_COLUMN, MAPPING_PROVIDER_COLUMN):
            if column not in header:
                raise ValueError(f"No se encontró la columna '{column}' en {files[0].name}.")
        contract_index = header.index(MAPPING_CONTRACT_COLUMN)
        provider_index = header.index(MAPPING_PROVIDER_COLUMN)
        cost_center_index = header.index(MAPPING_COST_CENTER_COLUMN) if MAPPING_COST_CENTER_COLUMN in header else None
        site_index = next((i for i, value in enumerate(raw_header) if value is not None and not str(value).strip()), None)
        contracts = []
        seen = set()
        for row in rows:
            provider = normalize_text(row[provider_index])
            value = row[contract_index]
            contract = str(int(value)) if isinstance(value, (int, float)) else str(value or "").strip()
            if not all(keyword in provider for keyword in COMMERCIALIZER_KEYWORDS) or not contract:
                continue
            if contract in seen:
                continue
            seen.add(contract)
            site = row[site_index] if site_index is not None else None
            cost_center = row[cost_center_index] if cost_center_index is not None else None
            contracts.append({"contrato": contract, "sede": site, "centro_costo": cost_center})
    finally:
        workbook.close()
    logger.info(f"Contratos a consultar (Bioagricola del Llano): {len(contracts)}.")
    return contracts

def create_session():
    session = requests.Session()
    session.headers.update({
        "User-Agent": USER_AGENT,
        "Referer": BASE_URL,
        "Origin": ORIGIN_URL,
        "Accept": "*/*",
    })
    return session

def query_invoices(session, code):
    last_error = ""
    for attempt in range(1, REQUEST_RETRIES + 1):
        try:
            response = session.get(QUERY_URL.format(code=code), timeout=REQUEST_TIMEOUT_SECONDS)
            if response.status_code != 200:
                raise RuntimeError(f"HTTP {response.status_code}")
            data = response.json()
            if not isinstance(data, list):
                raise RuntimeError("la respuesta no es una lista")
            return [item for item in data if item.get("codigo_aseo") in (None, code)]
        except Exception as e:
            last_error = str(e)
            logger.error(f"Consulta {code} intento {attempt}/{REQUEST_RETRIES} falló:\n\n {last_error} \n\n", exc_info=True)
            if attempt < REQUEST_RETRIES:
                time.sleep(RETRY_WAIT_SECONDS * attempt)
    raise RuntimeError(last_error)

def download_invoice(session, item):
    if item.get("segmento") == "GAS":
        request_args = {
            "data": {
                "POST_PR_INT_NUMERO_FACTURA": item.get("codigo_gas"),
                "POST_PR_STR_INT_EMPRESA": item.get("emp"),
            }
        }
    else:
        request_args = {
            "json": {
                "jndi": item.get("jndi"),
                "format": item.get("format"),
                "reportName": f"{item.get('path')}{item.get('reportname')}",
                "parameters": {
                    "PR_STR_CODIGO_USUARIO": item.get("nro_factura"),
                    "PR_STR_IMAGES_PATH": item.get("path"),
                },
            }
        }
    last_error = ""
    for attempt in range(1, REQUEST_RETRIES + 1):
        try:
            response = session.post(item["url"], timeout=REQUEST_TIMEOUT_SECONDS, **request_args)
            if response.status_code != 200:
                raise RuntimeError(f"HTTP {response.status_code}")
            content = response.content
            if content[:4] != b"%PDF":
                raise RuntimeError(f"la respuesta no es un PDF (content-type={response.headers.get('Content-Type')}, primeros bytes={content[:30]!r})")
            return content
        except Exception as e:
            last_error = str(e)
            logger.error(f"Descarga factura {item.get('nro_factura')} intento {attempt}/{REQUEST_RETRIES} falló:\n\n {last_error} \n\n", exc_info=True)
            if attempt < REQUEST_RETRIES:
                time.sleep(RETRY_WAIT_SECONDS * attempt)
    raise RuntimeError(last_error)

def process_contract(session, entry):
    contract = entry["contrato"]
    base = {"contrato": contract, "sede": entry["sede"], "centro_costo": entry["centro_costo"]}
    code = f"{CONTRACT_PREFIX}{contract}"
    base["codigo_consultado"] = code
    if len(code) != CODE_LENGTH:
        detail = f"El código '{code}' tiene {len(code)} caracteres y se esperaban {CODE_LENGTH}."
        logger.error(f"Contrato {contract}: {detail}")
        return [{**base, "estado": "CODIGO INVALIDO", "detalle": detail}]
    try:
        invoices = query_invoices(session, code)
    except Exception as e:
        logger.error(f"Contrato {contract}: no se pudo consultar:\n\n {str(e)} \n\n", exc_info=True)
        return [{**base, "estado": "ERROR", "detalle": f"Consulta: {e}"}]
    if not invoices:
        logger.info(f"Contrato {contract}: sin facturas.")
        return [{**base, "estado": "SIN FACTURAS", "detalle": "La consulta no devolvió facturas."}]
    results = []
    for item in invoices:
        number = item.get("nro_factura")
        row = {
            **base,
            "nro_factura": number,
            "periodo": item.get("periodo"),
            "valor": item.get("total_factura"),
            "vencimiento": item.get("limite_pago"),
        }
        try:
            content = download_invoice(session, item)
            filename = re.sub(r"[^\w\-.]", "_", f"factura_{code}_{number}.pdf")
            path = OUTPUT / filename
            path.write_bytes(content)
            logger.info(f"Contrato {contract}: factura {number} guardada en {path} ({len(content)} bytes).")
            results.append({**row, "estado": "OK", "archivo": str(path), "detalle": ""})
        except Exception as e:
            logger.error(f"Contrato {contract}: no se pudo descargar la factura {number}:\n\n {str(e)} \n\n", exc_info=True)
            results.append({**row, "estado": "ERROR", "detalle": f"Descarga: {e}"})
    return results

def clean_folder(folder_path):
    import shutil
    folder_path = Path(folder_path)
    items = list(folder_path.iterdir())
    if items:
        logger.info(f"Limpiando carpeta {folder_path.name}...")
        for item in items:
            try:
                if item.is_dir() and not item.is_symlink():
                    shutil.rmtree(item)
                else:
                    item.unlink()
            except Exception as e:
                logger.warning(f"No se pudo eliminar '{item.name}' de la carpeta {folder_path.name}: {e}")
    else:
        logger.info(f"La carpeta {folder_path.name} ya está vacía.")

def archive_processed_log(log_path=None, history_path=None):
    from datetime import datetime
    log_path = Path(log_path or LOGS_FILE_PATH)
    history_path = history_path or HISTORY_FOLDER_PATH
    try:
        os.makedirs(history_path, exist_ok=True)
        if os.path.isfile(log_path):
            stamp = datetime.fromtimestamp(os.path.getmtime(log_path)).strftime("%Y_%m_%d_%H_%M_%S")
            destination = os.path.join(history_path, f"log_documentos_procesados_{stamp}.xlsx")
            os.replace(log_path, destination)
            logger.info(f"Log de documentos anterior archivado en: {destination}")
        else:
            logger.info(f"No había log de documentos procesados anterior para archivar ({log_path.parent.name}).")
    except Exception as e:
        logger.warning(f"No se pudo archivar el log de documentos procesados ({log_path.parent.name}): {e}")

def append_log_rows(log_path, new_rows):
    import pandas as pd
    from datetime import datetime
    if new_rows is None or new_rows.empty:
        return True
    try:
        if os.path.exists(log_path):
            try:
                df_existente = pd.read_excel(log_path, dtype=str)
                df_actualizado = pd.concat([df_existente, new_rows], ignore_index=True)
            except Exception as e_lectura:
                backup_path = log_path.with_name(f"{log_path.stem}_ilegible_{datetime.now().strftime('%Y_%m_%d_%H_%M_%S')}.xlsx")
                os.replace(log_path, backup_path)
                logger.error(f"No se pudo leer el log '{log_path.name}' ({e_lectura}); se conserva como '{backup_path.name}' y se crea uno nuevo con estas filas.")
                df_actualizado = new_rows
        else:
            df_actualizado = new_rows
        os.makedirs(log_path.parent, exist_ok=True)
        df_actualizado.to_excel(log_path, index=False)
        logger.info(f"Registros guardados en {log_path.parent.name}/{log_path.name}: {len(new_rows)}")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al guardar {len(new_rows)} registro(s) en '{log_path}':\n\n {str(e)} \n\n", exc_info=True)
        try:
            backup_csv = BACKUP_LOGS_FOLDER_PATH / f"{log_path.parent.name}_{log_path.stem}_respaldo_{datetime.now().strftime('%Y_%m_%d')}.csv"
            backup_csv.parent.mkdir(parents=True, exist_ok=True)
            new_rows.to_csv(backup_csv, mode="a", header=not backup_csv.exists(), index=False, sep=";", encoding="utf-8-sig")
            logger.warning(f"Los registros se guardaron en el respaldo local: {backup_csv}")
        except Exception as e_respaldo:
            logger.error(f"Tampoco se pudieron guardar los registros en el respaldo local: {e_respaldo}")
        return False

def save_processed_rows(rows):
    import pandas as pd
    from datetime import datetime
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return append_log_rows(LOGS_FILE_PATH, pd.DataFrame({
        "Fecha y hora descarga": [timestamp] * len(rows),
        "Contrato": [row.get("contrato") for row in rows],
        "Código consultado": [row.get("codigo_consultado") for row in rows],
        "Sede": [row.get("sede") for row in rows],
        "Centro de costo": [row.get("centro_costo") for row in rows],
        "Número factura": [row.get("nro_factura") for row in rows],
        "Periodo": [row.get("periodo") for row in rows],
        "Valor": [row.get("valor") for row in rows],
        "Vencimiento": [row.get("vencimiento") for row in rows],
        "Archivo": [row.get("archivo") for row in rows],
        "Estado": [row.get("estado") for row in rows],
        "Detalle": [row.get("detalle") for row in rows],
    }))

def main():
    start = time.monotonic()
    OUTPUT.mkdir(parents=True, exist_ok=True)
    if CLEAN_OUTPUT_FOLDER:
        try:
            clean_folder(OUTPUT)
        except Exception as e:
            logger.warning(f"No se pudo limpiar la carpeta {OUTPUT.name}: {e}")
    archive_processed_log()
    try:
        contracts = load_contracts()
    except Exception as e:
        logger.error(f"No se pudieron cargar los contratos:\n\n {str(e)} \n\n", exc_info=True)
        return
    session = create_session()
    results = []
    for index, entry in enumerate(contracts, start=1):
        logger.info(f"Procesando contrato {entry['contrato']} ({index}/{len(contracts)}).")
        try:
            contract_rows = process_contract(session, entry)
        except Exception as e:
            logger.error(f"Contrato {entry['contrato']}: error inesperado:\n\n {str(e)} \n\n", exc_info=True)
            contract_rows = [{"contrato": entry["contrato"], "sede": entry["sede"], "centro_costo": entry["centro_costo"], "estado": "ERROR", "detalle": str(e)}]
        results.extend(contract_rows)
        save_processed_rows(contract_rows)
    counts = Counter(result["estado"] for result in results)
    for status, total in counts.items():
        logger.info(f"Estado {status}: {total}")
    logger.info(f"Ejecución finalizada en {time.monotonic() - start:.1f}s.")

if __name__ == "__main__":
    main()