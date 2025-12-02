#!/usr/bin/env python
"""
process_roar.py
Versión modular y robusta para:
 - Leer adjunto (xlsx/csv) desde Outlook (carpeta específica)
 - Limpiar y validar DataFrame
 - Guardar resultado en Excel
 - Enviar mail a sí mismo si no hay adjunto o hay error crítico

Dependencias:
 - pandas, numpy, python-dotenv, pywin32
"""

import os
import tempfile
import logging
import datetime
from typing import Optional

import numpy as np
import pandas as pd
import win32com.client as win32
from dotenv import load_dotenv

# -------------------------
# Configuración (ajusta si hace falta)
# -------------------------
load_dotenv()  # carga variables desde .env si existe

EMAIL_USER = os.getenv("email_user")  # debe existir en .env o entorno
FOLDER_1 = os.getenv("OUTLOOK_FOLDER_1", "Clients assigned")
FOLDER_2 = os.getenv("OUTLOOK_FOLDER_2", "ROAR")
SUBJECT_FILTER = os.getenv("SUBJECT_FILTER", "LeanDailyTraceLogforYesterday")
VALID_EXTENSIONS = {".xlsx", ".xls", ".csv"}
DEST_FOLDER = os.getenv(
    "DEST_FOLDER",
    r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Python\Transitory_Folder\ROAR\LFY"
)

# Qué fecha usar para el nombre del archivo (enter_date = ayer)
ENTER_DATE = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()

# Columnas requeridas mínimas para procesar
REQUIRED_COLUMNS = [
    "Booked By User", "Shipment Status", "Shipment ID", "Customer",
    "Trace Enter User", "Trace Type", "Trace City", "Trace State",
    "Enter Date", "Trace Date", "Trace Comment"
]

# Nuevo orden de columnas (usar con nombres normalizados abajo)
NEW_ORDER = [
    'SHIPMENT_STATUS',
    'SHIPMENT_ID',
    'CUSTOMER',
    'TRACE_ENTER_USER',
    'TRACE_TYPE',
    'TRACE_CITY',
    'TRACE_STATE',
    'ENTER_DATE',
    'TRACE_DATE',
    'TRACE_COMMENT'
]

# Logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s"
)
logger = logging.getLogger(__name__)


# -------------------------
# Funciones
# -------------------------
def get_outlook_folder(email_user: str, folder1: str, folder2: str):
    """
    Devuelve el objeto Folder de Outlook indicado.
    Lanza RuntimeError si no se encuentra.
    """
    try:
        ns = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
        mailbox = ns.Folders[email_user]
        main_folder = mailbox.Folders[folder1]
        subfolder = main_folder.Folders[folder2]
        logger.info("Conectado a Outlook y carpeta encontrada.")
        return subfolder
    except Exception as e:
        logger.exception("No fue posible acceder a la carpeta de Outlook.")
        raise RuntimeError(f"Error al obtener carpeta de Outlook: {e}") from e


def get_attachment_as_dataframe(folder, subject_filter: str, date_received: Optional[datetime.date] = None) -> Optional[pd.DataFrame]:
    """
    Busca en los mensajes de la carpeta el primer adjunto con subject_filter y
    extensión válida en la fecha date_received (si se pasa).
    Devuelve DataFrame o None si no se encontró.
    """
    try:
        messages = folder.Items
        messages.Sort("[ReceivedTime]", True)  # Descendente
    except Exception as e:
        logger.exception("No se pudieron obtener mensajes del folder.")
        return None

    for mail in messages:
        # MailItem class check
        try:
            if mail.Class != 43:
                continue
        except Exception:
            # elemento no esperado
            continue

        try:
            mail_date = mail.ReceivedTime.date()
        except Exception:
            continue

        if date_received and mail_date != date_received:
            continue

        try:
            subject = str(mail.Subject or "")
        except Exception:
            subject = ""

        if subject_filter not in subject:
            continue

        attachments = mail.Attachments
        for att in attachments:
            att_name = att.FileName
            _, ext = os.path.splitext(att_name)
            if ext.lower() not in VALID_EXTENSIONS:
                continue

            # Guardar en tmp y leer
            with tempfile.TemporaryDirectory() as tmpdirname:
                temp_path = os.path.join(tmpdirname, att_name)
                try:
                    att.SaveAsFile(temp_path)
                except Exception:
                    logger.exception("Error guardando adjunto temporalmente.")
                    continue

                try:
                    if ext.lower() in (".xlsx", ".xls"):
                        df = pd.read_excel(temp_path)
                    else:
                        df = pd.read_csv(temp_path)
                    logger.info(f"DataFrame cargado desde adjunto: {att_name}")
                    return df
                except Exception:
                    logger.exception(f"Error leyendo el adjunto {att_name}.")
                    continue

    logger.warning("No se encontró ningún adjunto válido en la carpeta con el filtro dado.")
    return None


def validate_required_columns(df: pd.DataFrame, required_columns: list) -> list:
    """
    Retorna la lista de columnas faltantes (puede ser vacía).
    """
    missing = [c for c in required_columns if c not in df.columns]
    return missing


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """
    Realiza limpieza y normalización:
     - Reemplaza '-' por NaN
     - Elimina filas 'Subtotal'/'Totals' en 'Booked By User'
     - Elimina columnas innecesarias (si existen)
     - Filtra Shipment Status
     - Normaliza nombres de columnas a mayúsculas y _ en vez de espacio
     - Reordena columnas según NEW_ORDER
    """
    # Reemplazo seguro
    df = df.replace("-", np.nan)

    # Evitar KeyError: usar errors='ignore' en drop
    cols_to_drop = ['Booked By User', 'PU Sched Fr Dt', 'Current ETA', 'Ops Office']
    df = df.drop(columns=cols_to_drop, errors="ignore")

    # Filtrado seguro por Shipment Status si existe
    if "Shipment Status" in df.columns:
        df = df[df["Shipment Status"].notna() & (df["Shipment Status"] != "-")]

    # Eliminar filas donde Booked By User (si existe) sea Subtotal/Totals
    if "Booked By User" in df.columns:
        df = df[~df["Booked By User"].isin(["Subtotal", "Totals"])]

    # Resetear índice
    df = df.reset_index(drop=True)

    # Normalizar nombres de columnas
    df.columns = df.columns.str.upper().str.replace(" ", "_")

    # Intentar seleccionar el nuevo orden, pero hacerlo de forma segura
    available = [c for c in NEW_ORDER if c in df.columns]
    df_final = df[available].copy()

    logger.info("Limpieza y normalización completadas.")
    return df_final


def save_dataframe_to_excel(df: pd.DataFrame, dest_folder: str, base_name: str) -> str:
    """
    Guarda df a Excel en dest_folder con nombre basado en base_name y fecha ENTER_DATE.
    Devuelve la ruta completa del archivo guardado.
    """
    os.makedirs(dest_folder, exist_ok=True)
    file_name = f"{base_name}_{ENTER_DATE}.xlsx"
    destination = os.path.join(dest_folder, file_name)
    df.to_excel(destination, index=False)
    logger.info(f"Archivo guardado en: {destination}")
    return destination


def send_failure_email(email_to: str, subject: str, body: str):
    """
    Envía un correo simple a email_to mediante Outlook con subject y body.
    """
    try:
        outlook = win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # 0 = olMailItem
        mail.To = email_to
        mail.Subject = subject
        mail.Body = body
        mail.Send()
        logger.info(f"Correo de notificación enviado a {email_to}.")
    except Exception:
        logger.exception("Fallo el envío del correo de notificación.")


# -------------------------
# Main
# -------------------------
def main():
    if not EMAIL_USER:
        logger.error("La variable de entorno 'email_user' no está definida. Abortando.")
        return

    # Conectar carpeta
    try:
        subfolder = get_outlook_folder(EMAIL_USER, FOLDER_1, FOLDER_2)
    except RuntimeError as e:
        logger.error("No se pudo conectar a la carpeta de Outlook. Enviando notificación.")
        send_failure_email(
            EMAIL_USER,
            "No se pudo procesar el correo de ROAR LeanDailyTraceLogforYesterday",
            "No se pudo acceder a la carpeta de Outlook necesaria para procesar ROAR."
        )
        return

    # Obtener adjunto (filtrado por fecha de recepción = hoy)
    # Si prefieres otra fecha, modifica aquí. Actualmente usa hoy (igual que tu versión original).
    date_received = datetime.date.today()  # puedes cambiar a yesterday si quieres
    df = get_attachment_as_dataframe(subfolder, SUBJECT_FILTER, date_received=date_received)

    if df is None:
        # No se encontró adjunto válido -> notificar y salir
        send_failure_email(
            EMAIL_USER,
            "No se pudo procesar el correo de ROAR LeanDailyTraceLogforYesterday",
            "No se pudo procesar el correo de ROAR LeanDailyTraceLogforYesterday"
        )
        return

    # Validar columnas requeridas (antes de limpiar)
    missing = validate_required_columns(df, REQUIRED_COLUMNS)
    if missing:
        logger.error(f"Faltan columnas requeridas: {missing}. Enviando notificación.")
        send_failure_email(
            EMAIL_USER,
            "No se pudo procesar el correo de ROAR LeanDailyTraceLogforYesterday",
            f"No se pudo procesar el correo de ROAR LeanDailyTraceLogforYesterday. Faltan columnas: {missing}"
        )
        return

    # Limpiar y normalizar
    try:
        df_clean = clean_dataframe(df)
    except Exception:
        logger.exception("Error durante la limpieza del DataFrame. Enviando notificación.")
        send_failure_email(
            EMAIL_USER,
            "No se pudo procesar el correo de ROAR LeanDailyTraceLogforYesterday",
            "Ocurrió un error al limpiar el DataFrame adjunto."
        )
        return

    # Guardar
    try:
        base_name = "ROAR_LeanDailyTraceLogforYesterday"
        save_dataframe_to_excel(df_clean, DEST_FOLDER, base_name)
    except Exception:
        logger.exception("Error guardando el archivo final.")
        send_failure_email(
            EMAIL_USER,
            "No se pudo procesar el correo de ROAR LeanDailyTraceLogforYesterday",
            "Ocurrió un error al guardar el archivo Excel final."
        )
        return

    logger.info("Proceso completado con éxito.")


if __name__ == "__main__":
    main()
