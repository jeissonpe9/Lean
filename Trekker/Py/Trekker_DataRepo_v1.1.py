import os
import pandas as pd
import re
from io import StringIO
import win32com.client as win32
from bs4 import BeautifulSoup

# Constante que se usará como referencia en los correos
SUBJECT_NEEDLE = "end of shift"

def get_folder_by_path(mailbox, path_list):
    """
    Navega dentro de un buzón de correo siguiendo una ruta de carpetas.

    Args:
        mailbox: objeto raíz del buzón (ej. Outlook).
        path_list: lista con los nombres de las carpetas en orden jerárquico.

    Returns:
        Carpeta final encontrada según la ruta.
    """
    f = mailbox
    for p in path_list:
        f = f.Folders[p]  # Baja un nivel en la jerarquía
    return f


def normalize(s: str) -> str:
    """
    Normaliza un string:
      - Reemplaza múltiples espacios por uno solo.
      - Elimina espacios al inicio y final.
      - Convierte a minúsculas.
    """
    return re.sub(r"\s+", " ", (s or "")).strip().lower()


def first_int(s: str):
    """
    Busca el primer número entero dentro de un string.

    Args:
        s: texto donde buscar (puede incluir comas o caracteres).

    Returns:
        El número entero encontrado o None si no hay.
    """
    if s is None:
        return None
    m = re.search(r"-?\d+", str(s).replace(",", ""))  # Soporta números negativos
    return int(m.group(0)) if m else None


def extract_task_loads_from_html(html, email_date, sender):
    """
    Extrae información de 'tareas' y 'cargas' desde tablas en HTML.

    Args:
        html: contenido HTML del correo.
        email_date: fecha del correo (datetime).
        sender: nombre del remitente.

    Returns:
        DataFrame con columnas: DATE, TASK, LOADS, NAME
    """
    soup = BeautifulSoup(html, "html.parser")
    out_rows = []

    # Recorre todas las tablas del HTML
    for t in soup.find_all("table"):
        rows = []
        # Convierte cada fila de la tabla en una lista de celdas de texto
        for tr in t.find_all("tr"):
            cells = [c.get_text(strip=True) for c in tr.find_all(["th", "td"])]
            if any(cells):  # Evita filas vacías
                rows.append(cells)
        if not rows:
            continue

        # Identifica en qué columna están 'task' y 'loads'
        header_idx = None
        col_task = col_loads = None

        # Revisa las primeras 6 filas para detectar encabezados
        for i, r in enumerate(rows[:6]):
            norm = [normalize(x) for x in r]  # Normaliza texto para comparar
            for j, c in enumerate(norm):
                if col_task is None and c in ("task", "tasks"):
                    col_task = j
                if col_loads is None and c in ("loads", "load", "load(s)"):
                    col_loads = j
            if col_task is not None and col_loads is not None:
                header_idx = i
                break

        if header_idx is None:
            continue  # Si no encuentra columnas relevantes, salta tabla

        # Procesa filas debajo del encabezado
        for r in rows[header_idx + 1:]:
            # Verifica que la fila tenga suficientes columnas
            if max(col_task, col_loads) >= len(r):
                continue

            task = (r[col_task] or "").strip()
            loads_raw = (r[col_loads] or "").strip()

            # Ignora filas con encabezados repetidos o sin tarea
            if not task or normalize(task) in ("task", "tasks"):
                continue

            # Convierte el valor de cargas a entero (default 0 si no hay número)
            loads = first_int(loads_raw)
            if loads is None:
                loads = 0

            # Agrega fila procesada al resultado
            out_rows.append({
                "DATE": email_date.strftime("%Y-%m-%d"),
                "TASK": task,
                "LOADS": loads,
                "NAME": sender
            })

    # Convierte a DataFrame para análisis posterior
    return pd.DataFrame(out_rows)


def get_end_of_shift_from_trekker():
    """
    Obtiene los reportes de fin de turno (end of shift) desde la carpeta "Trekker" en Outlook
    y los procesa para extraer tareas y cargas.

    Returns:
        tuple: (DataFrame con columnas DATE, TASK, LOADS, NAME, 
                lista de correos procesados que cumplen la condición)
    """
    # Conectamos con Outlook a través de MAPI
    ns = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = ns.Folders["jpenac@leangroup.com"]

    # Carpeta de trabajo
    trekker = get_folder_by_path(mailbox, ["Clients assigned", "Trekker"])

    # Obtenemos correos de Trekker ordenados por fecha de recepción (más recientes primero)
    items = trekker.Items
    items.Sort("[ReceivedTime]", True)

    dfs = []         # lista donde acumularemos los DataFrames procesados
    processed_items = []  # lista de correos que cumplen la condición

    # Iteramos sobre los correos
    for it in list(items):  # se hace copia para evitar problemas al mover
        if getattr(it, "Class", None) != 43:  
            # Solo procesamos correos (Class 43 corresponde a MailItem en Outlook)
            continue

        subj = normalize(getattr(it, "Subject", ""))
        if SUBJECT_NEEDLE in subj:  # Filtramos por correos que contengan "end of shift"
            # Extraemos información de tareas y cargas desde el cuerpo del correo
            df = extract_task_loads_from_html(it.HTMLBody, it.ReceivedTime, it.SenderName)
            if not df.empty:
                dfs.append(df)
                processed_items.append(it)  # Guardamos el correo para moverlo después

    # Si no se encontró nada, devolvemos un DataFrame vacío
    if not dfs:
        return pd.DataFrame(columns=["DATE", "TASK", "LOADS", "NAME"]), []

    # Concatenamos todos los resultados
    df_final = pd.concat(dfs, ignore_index=True)

    # Normalizamos la columna "NAME":
    df_final["NAME"] = df_final["NAME"].str.replace(".", " ", regex=False).str.title()

    # Reordenamos las columnas
    df_final = df_final[["DATE", "TASK", "LOADS", "NAME"]]

    return df_final, processed_items

if __name__ == "__main__":
    # Ejecutamos la función y desempaquetamos los resultados
    df_final, processed_items = get_end_of_shift_from_trekker()


# Ruta de destino (ejemplo: carpeta Documents)
export_dir = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\_TEST"
today_date = pd.Timestamp.today().strftime("%Y-%m-%d")
file_name = f"Trekker_DataRepo_Auto_{today_date}.xlsx"
export_path = os.path.join(export_dir, file_name)

df_final.to_excel(export_path, index=False)
print(f"Archivo exportado en: {export_path}")

def move_to_trekker_old(items):
    """
    Mueve los correos procesados a la carpeta 'Trekker Old'.

    Args:
        items (list): lista de correos Outlook MailItem a mover
    """
    if not items:
        print("ℹ️ No hay correos para mover.")
        return

    ns = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = ns.Folders["jpenac@leangroup.com"]
    trekker_old = get_folder_by_path(mailbox, ["Clients assigned", "Trekker Old"])

    for it in items:
        try:
            it.Move(trekker_old)
            print(f"📨 Correo movido a Trekker Old: {it.Subject}")
        except Exception as e:
            print(f"⚠️ Error al mover correo '{it.Subject}': {e}")


if __name__ == "__main__":
    df_final, processed_items = get_end_of_shift_from_trekker()

    # Si quieres mover los correos después de procesar:
    move_to_trekker_old(processed_items)
