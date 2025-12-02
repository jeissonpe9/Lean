import os
import re
import pandas as pd
import win32com.client as win32
from dotenv import load_dotenv

REMITENTE_FILTRADO = "carlos.arias@gotrekker.com"  # Cambia por el remitente que quieres filtrar

# ========= CONFIGURACIÓN ==========
email = os.getenv("email_user")
path_list = ["inbox", "Clients assigned", "Trekker_Old"]  
export_dir = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Python\Transitory_Folder\Trekker\Mover"
today_date = pd.Timestamp.today().strftime("%Y-%m-%d")
file_name = f"Trekker_Mover_{today_date}.xlsx"
export_path = os.path.join(export_dir, file_name)


# ========= CONEXIÓN A OUTLOOK ==========
load_dotenv()

email = os.getenv("email_user")

outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")

# Busca el buzón que coincida con la dirección o parte del correo
mailbox = None
for folder in outlook.Folders:
    # Compara con nombre visible y también con posibles variantes
    if (
        folder.Name.lower() == email.lower() or
        email.split("@")[0].lower() in folder.Name.lower()
    ):
        mailbox = folder
        break

if mailbox is None:
    print("❌ No se encontró un buzón que coincida con:", email)
    print("👉 Carpetas detectadas:")
    for f in outlook.Folders:
        print(" -", f.Name)
    raise SystemExit()

print("✅ Conectado al buzón:", mailbox.Name)
trekker_folder = mailbox.Folders["Clients assigned"].Folders["Trekker"]

# Forzar que Outlook cargue los correos ordenándolos
items = trekker_folder.Items
items.Sort("[ReceivedTime]", True)  # Más recientes primero
mensajes = items.Restrict(f"[SenderEmailAddress] = '{REMITENTE_FILTRADO}'")

# ========= PATRONES REGEX ==========
patron_loads = re.compile(r'LOADS COVERED:\s*(\d+)', re.IGNORECASE)
patron_revenue = re.compile(r'REVENUE:\s*\$([\d,]+\.\d{2})', re.IGNORECASE)
patron_margin = re.compile(r'MARGIN:\s*\$([\d,]+\.\d{2})', re.IGNORECASE)
patron_pod = re.compile(r'POD:\s*(\d+)', re.IGNORECASE)
patron_built_won = re.compile(r'BUILT:\s*(\d+)\s*/\s*WON:\s*(\d+)', re.IGNORECASE)

# ========= PROCESAR CORREOS ==========
resultados = []

for mensaje in mensajes:
    try:
        cuerpo = mensaje.Body

        loads = patron_loads.search(cuerpo)
        revenue = patron_revenue.search(cuerpo)
        margin = patron_margin.search(cuerpo)
        pod = patron_pod.search(cuerpo)
        built_won = patron_built_won.search(cuerpo)

        resultado = {
            "SUBJECT": mensaje.Subject,
            "DATE": mensaje.ReceivedTime.strftime("%Y-%m-%d %H:%M:%S"),
            "LOADS_COVERED": int(loads.group(1)) if loads else None,
            "REVENUE": float(revenue.group(1).replace(',', '')) if revenue else None,
            "MARGIN": float(margin.group(1).replace(',', '')) if margin else None,
            "POD": int(pod.group(1)) if pod else None,
            "BUILT": int(built_won.group(1)) if built_won else None,
            "WON": int(built_won.group(2)) if built_won else None,
            "mail_item": mensaje  # 👈 Guardamos el objeto real
        }

        resultados.append(resultado)

    except Exception as e:
        print(f"Error al procesar un correo: {e}")

# ========= CREAR DATAFRAME (sin mail_item) ==========
df = pd.DataFrame([{k:v for k,v in r.items() if k != "mail_item"} for r in resultados])
df_final = df.fillna(0, inplace=False)
df_final.to_excel(export_path, index=False)
print(f"Archivo exportado en: {export_path}")

# ========= FUNCIÓN PARA OBTENER CARPETA ==========
def get_folder_by_path(mailbox, path_list):
    f = mailbox
    for p in path_list:
        f = f.Folders[p]
    return f

# ========= MOVER CORREOS ==========
def move_to_trekker_old(items):
    if not items:
        print("ℹ️ No hay correos para mover.")
        return

    ns = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = ns.Folders[email]
    trekker_old = get_folder_by_path(mailbox, ["Clients assigned", "Trekker Old"])

    for it in items:
        try:
            mail = it["mail_item"]  # 👈 Recuperamos el objeto real
            mail.Move(trekker_old)
            print(f"📨 Correo movido a Trekker Old: {mail.Subject}")
        except Exception as e:
            print(f"⚠️ Error al mover correo '{it.get('SUBJECT', 'Sin asunto')}': {e}")

# Mover los correos ya procesados
move_to_trekker_old(resultados)