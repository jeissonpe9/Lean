import os
import re
import pandas as pd
import win32com.client as win32
from dotenv import load_dotenv

# ========= CONFIGURACIÓN ==========
load_dotenv()
REMITENTE_FILTRADO = "carlos.arias@gotrekker.com"
email = os.getenv("email_user")

EXPORT_DIR = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Python\Transitory_Folder\Trekker\Mover"
TODAY = pd.Timestamp.today().strftime("%Y-%m-%d")
EXPORT_PATH = os.path.join(EXPORT_DIR, f"Trekker_Mover_{TODAY}.xlsx")

# ========= FUNCIONES AUXILIARES ==========

def safe_float(value):
    """Convierte string numérico a float de forma segura."""
    try:
        return float(value.replace(',', ''))
    except Exception:
        return 0.0

def get_folder_by_path(mailbox, path_list):
    """Navega por subcarpetas de Outlook según una lista de nombres."""
    folder = mailbox
    for p in path_list:
        try:
            folder = folder.Folders[p]
        except Exception:
            print(f"⚠️ No se encontró la subcarpeta '{p}' en '{folder.Name}'.")
            return None
    return folder

# ========= CONEXIÓN A OUTLOOK ==========

outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")

mailbox = None
for folder in outlook.Folders:
    if (
        folder.Name.lower() == email.lower()
        or email.split("@")[0].lower() in folder.Name.lower()
    ):
        mailbox = folder
        break

if mailbox is None:
    print(f"❌ No se encontró un buzón que coincida con: {email}")
    print("👉 Carpetas detectadas:")
    for f in outlook.Folders:
        print(" -", f.Name)
    raise SystemExit()

print(f"✅ Conectado al buzón: {mailbox.Name}")

# Carpeta origen y destino
trekker_folder = get_folder_by_path(mailbox, ["Clients assigned", "Trekker"])
trekker_old = get_folder_by_path(mailbox, ["Clients assigned", "Trekker Old"])

if not trekker_folder or not trekker_old:
    raise SystemExit("❌ No se encontraron las carpetas requeridas.")

# ========= FILTRAR Y ORDENAR CORREOS ==========
items = trekker_folder.Items
items.Sort("[ReceivedTime]", True)
mensajes = items.Restrict(f"[SenderEmailAddress] = '{REMITENTE_FILTRADO}'")

# ========= PATRONES REGEX ==========
patron_loads = re.compile(r'LOADS COVERED:\s*(\d+)', re.IGNORECASE)
patron_revenue = re.compile(r'REVENUE\s*:\s*\$?\s*([\d,]+(?:\.\d{1,2})?)', re.IGNORECASE)
patron_margin = re.compile(r'MARGIN\s*:\s*\$?\s*([\d,]+(?:\.\d{1,2})?)', re.IGNORECASE)
patron_pod = re.compile(r'POD:\s*(\d+)', re.IGNORECASE)
patron_built_won = re.compile(r'BUILT:\s*(\d+)\s*/\s*WON:\s*(\d+)', re.IGNORECASE)

# ========= PROCESAR CORREOS ==========
resultados = []

for mensaje in mensajes:
    try:
        cuerpo = mensaje.Body or mensaje.HTMLBody

        loads = patron_loads.search(cuerpo)
        revenue = patron_revenue.search(cuerpo)
        margin = patron_margin.search(cuerpo)
        pod = patron_pod.search(cuerpo)
        built_won = patron_built_won.search(cuerpo)

        resultados.append({
            "SUBJECT": mensaje.Subject,
            "DATE": mensaje.ReceivedTime.strftime("%Y-%m-%d %H:%M:%S"),
            "LOADS_COVERED": int(loads.group(1)) if loads else 0,
            "REVENUE": safe_float(revenue.group(1)) if revenue else 0,
            "MARGIN": safe_float(margin.group(1)) if margin else 0,
            "POD": int(pod.group(1)) if pod else 0,
            "BUILT": int(built_won.group(1)) if built_won else 0,
            "WON": int(built_won.group(2)) if built_won else 0,
            "mail_item": mensaje
        })

    except Exception as e:
        print(f"⚠️ Error procesando '{mensaje.Subject}': {e}")

# ========= CREAR Y EXPORTAR DATAFRAME ==========
df = pd.DataFrame([{k:v for k,v in r.items() if k != "mail_item"} for r in resultados])
df.to_excel(EXPORT_PATH, index=False)
print(f"✅ Archivo exportado en: {EXPORT_PATH}")

# ========= MOVER CORREOS PROCESADOS ==========
for it in resultados:
    try:
        mail = it["mail_item"]
        mail.Move(trekker_old)
        print(f"📨 Correo movido a Trekker Old: {mail.Subject}")
    except Exception as e:
        print(f"⚠️ Error al mover correo '{it.get('SUBJECT', 'Sin asunto')}': {e}")