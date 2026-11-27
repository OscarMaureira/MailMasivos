# pip install pandas openpyxl google-api-python-client google-auth google-auth-oauthlib google-auth-httplib2

import os
import time
import socket
import configparser
from datetime import date, datetime, timedelta
import base64
from email.message import EmailMessage

import pandas as pd

from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from google.auth.transport.requests import Request
from google.auth.exceptions import RefreshError
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow

# =========================
# CONFIG GENERAL
# =========================
PATH = r"BDMails.xlsx"              # Nombre de planilla con datos de correo
SHEET_NAME = "Mail-Correctos"       # Nombre de la hoja
IS_CSV = False                      # True si usas CSV

MAIL_ORIGEN = "contacto"                    # alias
DOMINIO = "rpvconstrucciones.com"
EMAIL_FROM = f"{MAIL_ORIGEN}@{DOMINIO}"
DISPLAY_NAME = f"RPV Construcciones"
SUBJECT_MAIL = ".:: Caldera para Tinajas ::."
MESSAGE_MAIL = "Calefacción Sustentable para su emprendimiento | "

LOGO_URL = "https://drive.google.com/open?id=189UNMpQDoerwqEZyNo2OX57b5Uls3ovK"
DELAY = 2  # segundos por envío

# =========================
# RUTAS (BASE)
# =========================
BASE_DIR = r"G://Mi unidad//Personal//Proyectos//RPV-Construcciones//MailMasivos//"

# OAuth files
CREDENTIALS_FILE = os.path.join(BASE_DIR, "credentials.json")
TOKEN_FILE = os.path.join(BASE_DIR, "token.json")

# HTML externo del cuerpo del correo
MAIL_BODY_FILE = os.path.join(BASE_DIR, "mailBody_calderas_092026.html")

# INI conteos diarios
CONFIG_DIR = os.path.join(BASE_DIR, "config")
COUNTS_INI = os.path.join(CONFIG_DIR, "countsMails.ini")

MAX_PER_DAY = 1000
INI_SECTION = "COUNTS"

# Logs
LOGS_DIR = os.path.join(BASE_DIR, "logs")
RUN_TS = datetime.now().strftime("%Y%m%d_%H%M%S")
LOG_FILE = os.path.join(LOGS_DIR, f"envios_{RUN_TS}.txt")

# =========================
# LOCK DE EJECUCIÓN
# =========================
LOCK_FILE = os.path.join(BASE_DIR, "mailer.lock")
LOCK_STALE_MINUTES = 180
LOCK_ACQUIRE_RETRIES = 3
LOCK_ACQUIRE_WAIT_SEC = 10

# =========================
# REINTENTO SEGURO (ENVÍO)
# =========================
SEND_MAX_RETRIES = 3
SEND_RETRY_BASE_WAIT = 3.0  # 3, 6, 12...
RETRY_ON_HTTP_CODES = {429, 500, 502, 503, 504}  # típicos transitorios

# =========================
# OAuth SCOPES
# - gmail.send: enviar correos
# - gmail.settings.basic: (opcional) validar alias "Send mail as"
# =========================
SCOPES = [
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.settings.basic",
]


# =========================
# UTILIDADES
# =========================
def ensure_dir_exists(file_path: str) -> None:
    directory = os.path.dirname(file_path)
    if directory and not os.path.exists(directory):
        os.makedirs(directory, exist_ok=True)


def write_log_line(line: str) -> None:
    ensure_dir_exists(LOG_FILE)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line.rstrip("\n") + "\n")


# =========================
# LOCK
# =========================
def _read_lock_info(lock_path: str) -> str:
    try:
        with open(lock_path, "r", encoding="utf-8") as f:
            return f.read().strip()
    except Exception:
        return ""


def _is_lock_stale(lock_path: str, stale_minutes: int) -> bool:
    try:
        mtime = datetime.fromtimestamp(os.path.getmtime(lock_path))
        return (datetime.now() - mtime) > timedelta(minutes=stale_minutes)
    except Exception:
        return False


def acquire_lock(lock_path: str, retries: int, wait_sec: int, stale_minutes: int) -> None:
    ensure_dir_exists(lock_path)

    for attempt in range(1, retries + 1):
        if os.path.exists(lock_path):
            if _is_lock_stale(lock_path, stale_minutes):
                info = _read_lock_info(lock_path)
                write_log_line(f"[LOCK] Lock huérfano detectado (>{stale_minutes} min). Eliminando. Info: {info}")
                try:
                    os.remove(lock_path)
                except Exception as e:
                    raise RuntimeError(f"No se pudo eliminar lock huérfano: {lock_path} -> {e}")
            else:
                info = _read_lock_info(lock_path)
                msg = f"[LOCK] Proceso ya en ejecución (intento {attempt}/{retries}). Lock: {lock_path}. Info: {info}"
                print(msg)
                write_log_line(msg)
                if attempt < retries:
                    time.sleep(wait_sec)
                    continue
                raise RuntimeError(f"Proceso ya en ejecución. Lock activo: {lock_path}. Info: {info}")

        try:
            fd = os.open(lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                f.write(f"pid={os.getpid()}\n")
                f.write(f"start={datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"log={LOG_FILE}\n")
            write_log_line(f"[LOCK] Lock adquirido: {lock_path}")
            return
        except FileExistsError:
            if attempt < retries:
                time.sleep(wait_sec)
                continue
            info = _read_lock_info(lock_path)
            raise RuntimeError(f"No se pudo adquirir lock. Ya existe: {lock_path}. Info: {info}")
        except Exception as e:
            raise RuntimeError(f"Error creando lock {lock_path}: {e}")


def release_lock(lock_path: str) -> None:
    try:
        if os.path.exists(lock_path):
            os.remove(lock_path)
            write_log_line(f"[LOCK] Lock liberado: {lock_path}")
    except Exception as e:
        write_log_line(f"[LOCK][WARN] No se pudo liberar lock {lock_path}: {e}")


# =========================
# INI CONTROL DIARIO
# =========================
def _ensure_counts_ini(path_ini: str) -> configparser.ConfigParser:
    ensure_dir_exists(path_ini)
    cfg = configparser.ConfigParser()
    if os.path.exists(path_ini):
        cfg.read(path_ini, encoding="utf-8")
    if INI_SECTION not in cfg:
        cfg[INI_SECTION] = {}
    return cfg


def get_sent_today(path_ini: str) -> int:
    cfg = _ensure_counts_ini(path_ini)
    today = date.today().isoformat()
    raw = cfg[INI_SECTION].get(today, "0").strip()
    try:
        return int(raw)
    except ValueError:
        return 0


def increment_sent_today(path_ini: str, delta: int = 1) -> int:
    cfg = _ensure_counts_ini(path_ini)
    today = date.today().isoformat()
    current_raw = cfg[INI_SECTION].get(today, "0").strip()
    try:
        current = int(current_raw)
    except ValueError:
        current = 0
    new_value = current + delta
    cfg[INI_SECTION][today] = str(new_value)
    ensure_dir_exists(path_ini)
    with open(path_ini, "w", encoding="utf-8") as f:
        cfg.write(f)
    return new_value


# =========================
# LECTURA DE PLANILLA
# =========================
def load_contacts(path: str) -> pd.DataFrame:
    if IS_CSV:
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path, sheet_name=SHEET_NAME)

    cols = {c.lower().strip(): c for c in df.columns}

    if "email" not in cols and "mail" not in cols:
        raise ValueError("La planilla debe tener una columna 'Email' (o 'Mail').")
    if "nombre" not in cols and "name" not in cols:
        raise ValueError("La planilla debe tener una columna 'Nombre' (o 'Name').")

    email_col = cols.get("email", cols.get("mail"))
    name_col = cols.get("nombre", cols.get("name"))
    estado_col = cols.get("estado")  # opcional

    rename_map = {email_col: "Email", name_col: "Nombre"}
    if estado_col:
        rename_map[estado_col] = "Estado"

    df = df.rename(columns=rename_map)

    if "Estado" not in df.columns:
        df["Estado"] = ""

    return df


# =========================
# HTML TEMPLATE EXTERNO
# =========================
def load_html_template() -> str:
    if not os.path.exists(MAIL_BODY_FILE):
        raise FileNotFoundError(f"No existe el archivo HTML: {MAIL_BODY_FILE}")
    with open(MAIL_BODY_FILE, "r", encoding="utf-8") as f:
        return f.read()


def render_html(template: str, nombre: str) -> str:
    return (
        template
        .replace("{{NOMBRE}}", nombre)
        .replace("{{EMAIL_FROM}}", EMAIL_FROM)
        .replace("{{DOMINIO}}", DOMINIO)
        .replace("{{LOGO_URL}}", LOGO_URL)
        .replace("{{MESSAGE_MAIL}}", MESSAGE_MAIL)
    )


def build_text_fallback(nombre: str) -> str:
    return (
        f"Hola {nombre},\n\n"
        f"Este es un correo enviado desde {EMAIL_FROM}.\n\n"
        f"Saludos,\nEquipo {DOMINIO}\n"
    )


# =========================
# GMAIL API (OAuth2)
# =========================
def gmail_service():
    """
    Crea el servicio Gmail API usando OAuth2.
    - credentials.json: OAuth Client (Desktop)
    - token.json: se crea en el primer run
    """
    if not os.path.exists(CREDENTIALS_FILE):
        raise FileNotFoundError(f"No existe {CREDENTIALS_FILE}. Descarga OAuth Client (Desktop) y guárdalo ahí.")

    creds = None
    if os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except RefreshError as e:
                # invalid_grant suele indicar token revocado/expirado en Google.
                # Eliminamos token local para forzar reautenticación limpia.
                write_log_line(f"[AUTH][WARN] Refresh token inválido. Se regenerará token OAuth. Detalle: {e}")
                if os.path.exists(TOKEN_FILE):
                    os.remove(TOKEN_FILE)
                flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
                creds = flow.run_local_server(port=0)  # abre navegador para autorizar
        else:
            flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
            creds = flow.run_local_server(port=0)  # abre navegador para autorizar
        ensure_dir_exists(TOKEN_FILE)
        with open(TOKEN_FILE, "w", encoding="utf-8") as token:
            token.write(creds.to_json())

    return build("gmail", "v1", credentials=creds)


def ensure_alias_exists(service, alias_email: str) -> None:
    """
    Valida que el alias exista como 'Send mail as'. Si no existe, lanza error claro.
    (Requiere scope gmail.settings.basic)
    """
    try:
        result = service.users().settings().sendAs().list(userId="me").execute()
        aliases = [x.get("sendAsEmail", "").lower() for x in result.get("sendAs", [])]
        if alias_email.lower() not in aliases:
            raise RuntimeError(
                f"El alias '{alias_email}' no aparece en Gmail 'Enviar correo como'. "
                f"Agrega/verifica el alias en la cuenta y vuelve a ejecutar."
            )
    except HttpError as e:
        # Si fallara por permisos, lo informamos
        raise RuntimeError(f"No se pudo validar alias vía API (HttpError): {e}")


def create_mime_message(to_email: str, subject: str, html_body: str, text_body: str, from_email: str = "") -> str:
    msg = EmailMessage()

    # From con alias (si no está configurado en Gmail, se omite y Gmail usa la cuenta autenticada)
    if from_email:
        msg["From"] = f"{DISPLAY_NAME} <{from_email}>"
    msg["To"] = to_email
    msg["Subject"] = subject

    msg.set_content(text_body)
    msg.add_alternative(html_body, subtype="html")

    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")
    return raw


def gmail_send_message(service, raw_message: str) -> dict:
    return service.users().messages().send(userId="me", body={"raw": raw_message}).execute()


def send_with_retry(service, raw_message: str, to_email: str) -> dict:
    last_exc = None
    for attempt in range(1, SEND_MAX_RETRIES + 1):
        try:
            return gmail_send_message(service, raw_message)
        except HttpError as e:
            last_exc = e
            status = getattr(e.resp, "status", None)
            wait_s = SEND_RETRY_BASE_WAIT * (2 ** (attempt - 1))
            if status in RETRY_ON_HTTP_CODES and attempt < SEND_MAX_RETRIES:
                write_log_line(f"[RETRY] {to_email} intento {attempt}/{SEND_MAX_RETRIES} HttpError {status}: {e}. Esperando {wait_s:.1f}s")
                time.sleep(wait_s)
                continue
            raise
        except (socket.timeout, OSError) as e:
            last_exc = e
            wait_s = SEND_RETRY_BASE_WAIT * (2 ** (attempt - 1))
            if attempt < SEND_MAX_RETRIES:
                write_log_line(f"[RETRY] {to_email} intento {attempt}/{SEND_MAX_RETRIES} error: {e}. Esperando {wait_s:.1f}s")
                time.sleep(wait_s)
                continue
            raise
    raise last_exc if last_exc else RuntimeError("Fallo desconocido en send_with_retry")


# =========================
# MAIN
# =========================
def main():
    start_dt = datetime.now()
    start_ts = start_dt.strftime("%Y-%m-%d %H:%M:%S")

    ensure_dir_exists(LOG_FILE)
    write_log_line("=== LOG DE ENVÍOS MASIVOS (GMAIL API OAuth2) ===")
    write_log_line(f"Inicio: {start_ts}")
    write_log_line(f"Planilla: {PATH}")
    write_log_line(f"Remitente (alias): {EMAIL_FROM}")
    write_log_line(f"HTML: {MAIL_BODY_FILE}")
    write_log_line(f"OAuth credentials: {CREDENTIALS_FILE}")
    write_log_line(f"OAuth token: {TOKEN_FILE}")
    write_log_line(f"Archivo conteo: {COUNTS_INI}")
    write_log_line(f"Máximo diario: {MAX_PER_DAY}")
    write_log_line(f"Lock: {LOCK_FILE}")
    write_log_line("------------------------------------------------------------")
    write_log_line("Nombre Cliente | Correo | Estado | FechaHoraEnvio")
    write_log_line("------------------------------------------------------------")

    acquire_lock(
        lock_path=LOCK_FILE,
        retries=LOCK_ACQUIRE_RETRIES,
        wait_sec=LOCK_ACQUIRE_WAIT_SEC,
        stale_minutes=LOCK_STALE_MINUTES
    )

    sent_ok = 0
    failed = 0
    out_path = None

    try:
        sent_today = get_sent_today(COUNTS_INI)
        if sent_today >= MAX_PER_DAY:
            msg = f"[BLOQUEADO] Ya se enviaron {sent_today}/{MAX_PER_DAY} correos hoy ({date.today().isoformat()})."
            print(msg)
            write_log_line(msg)
            write_log_line(f"Fin: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            return

        remaining = MAX_PER_DAY - sent_today
        info = f"[INFO] Enviados hoy: {sent_today}/{MAX_PER_DAY}. Restantes disponibles: {remaining}."
        print(info)
        write_log_line(info)

        df = load_contacts(PATH)
        template = load_html_template()

        # Servicio Gmail API
        service = gmail_service()

        # Validar alias (si no existe, seguimos con cuenta autenticada para no frenar el envío masivo)
        use_alias = True
        try:
            ensure_alias_exists(service, EMAIL_FROM)
        except RuntimeError as e:
            use_alias = False
            warn = f"[WARN] {e} Se enviará usando la cuenta autenticada."
            print(warn)
            write_log_line(warn)

        for idx, row in df.iterrows():
            if sent_ok >= remaining:
                stop_msg = f"[STOP] Se alcanzó el límite diario. Enviados en esta ejecución: {sent_ok}."
                print(stop_msg)
                write_log_line(stop_msg)
                break

            to_email = str(row.get("Email", "")).strip()
            nombre = str(row.get("Nombre", "")).strip() or "cliente"
            estado = str(row.get("Estado", "")).strip().upper()

            if not to_email or estado == "ENVIADO":
                continue

            send_dt = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            #subject = f"Hola {nombre}"
            subject = SUBJECT_MAIL
            html_body = render_html(template, nombre)
            text_body = build_text_fallback(nombre)

            try:
                raw = create_mime_message(
                    to_email,
                    subject,
                    html_body,
                    text_body,
                    EMAIL_FROM if use_alias else ""
                )
                send_with_retry(service, raw, to_email)

                df.at[idx, "Estado"] = "ENVIADO"
                sent_ok += 1
                new_total = increment_sent_today(COUNTS_INI, 1)

                print(f"[OK] Enviado a {to_email} | Hoy: {new_total}/{MAX_PER_DAY}")
                write_log_line(f"{nombre} | {to_email} | ENVIADO | {send_dt}")

            except Exception as e:
                failed += 1
                err_txt = str(e)
                df.at[idx, "Estado"] = f"ERROR: {err_txt}"
                print(f"[ERROR] {to_email} -> {err_txt}")
                write_log_line(f"{nombre} | {to_email} | ERROR: {err_txt} | {send_dt}")

            time.sleep(DELAY)

        out_path = PATH.rsplit(".", 1)[0] + "_resultado.xlsx"
        df.to_excel(out_path, index=False)

    finally:
        release_lock(LOCK_FILE)

    end_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total_today = get_sent_today(COUNTS_INI)

    write_log_line("------------------------------------------------------------")
    write_log_line("=== RESUMEN FINAL ===")
    write_log_line(f"Inicio proceso: {start_ts}")
    write_log_line(f"Fin proceso: {end_ts}")
    write_log_line(f"Correctos (ENVIADO): {sent_ok}")
    write_log_line(f"Con error: {failed}")
    write_log_line(f"Total procesados (OK+ERROR): {sent_ok + failed}")
    write_log_line(f"Total enviados hoy (INI): {total_today}/{MAX_PER_DAY} ({date.today().isoformat()})")
    if out_path:
        write_log_line(f"Archivo resultado planilla: {out_path}")
    write_log_line("=== FIN ===")

    print ("")
    print("----------------------------------------------------")
    print("\nRESUMEN")
    print("----------------------------------------------------")
    print(f"Inicio              : {start_ts}")
    print(f"Fin                 : {end_ts}")
    print(f"Enviados OK         : {sent_ok}")
    print(f"Fallidos            : {failed}")
    print(f"Total procesados    : {sent_ok + failed}")
    print(f"Total enviados hoy  : {total_today}/{MAX_PER_DAY} ({date.today().isoformat()})")
    if out_path:
        print(f"Archivo resultado   : {out_path}")
    print(f"Log plano           : {LOG_FILE}")
    print("")
    print("")

if __name__ == "__main__":
    print("Procesado...")
    print("")
    main()
