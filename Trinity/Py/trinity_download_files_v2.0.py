import os
import win32com.client as win32
import datetime
from dotenv import load_dotenv
load_dotenv()


destination_folder = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Python\Transitory_Folder\Trinity"
email = os.getenv("email_user")
subject_prefix = "Trinity Daily Report for Lean Staffing Solutions"


def send_alert_email(to_address, subject, body):
    """
    Envía un correo de alerta usando Outlook.
    """
    outlook = win32.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = to_address
    mail.Subject = subject
    mail.Body = body
    mail.Send()
    print(f"📧 Alerta enviada a {to_address}")


try:
    # Conectar a Outlook
    outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = outlook.Folders[email]
    clients_folder = mailbox.Folders["Clients assigned"]
    trinity_folder = clients_folder.Folders["Trinity"]
    messages = trinity_folder.Items

    # Ordenar por fecha descendente
    messages.Sort("[ReceivedTime]", True)

except Exception as e:
    msg = f"❌ Error conectando a Outlook: {e}"
    print(msg)
    send_alert_email(email, "ALERTA Trinity: Error conectando a Outlook", msg)
    raise


# ----------------------------------------------------------------------
# BUSCAR EL ÚLTIMO CORREO CON EL ASUNTO CORRECTO
# ----------------------------------------------------------------------

latest_valid_mail = None

try:
    for mail in messages:
        if mail.Class != 43:  # Validar MailItem
            continue

        if mail.Subject.startswith(subject_prefix):
            latest_valid_mail = mail
            break  # este es el último correcto

except Exception as e:
    msg = f"❌ Error leyendo correos: {e}"
    print(msg)
    send_alert_email(email, "ALERTA Trinity: Error leyendo correos", msg)
    raise


if latest_valid_mail is None:
    msg = "⚠️ No se encontró ningún correo con el asunto requerido."
    print(msg)
    send_alert_email(email, "ALERTA Trinity: No se encontró correo válido", msg)
    exit()


# ----------------------------------------------------------------------
# DESCARGAR SOLO EL ADJUNTO CON 'Time_And_Attendance'
# ----------------------------------------------------------------------

attachments = latest_valid_mail.Attachments
saved = False

try:
    for att in attachments:
        att_name = att.FileName

        if "Time_And_Attendance" not in att_name:
            continue  # ignorar otros adjuntos

        save_path = os.path.join(destination_folder, att_name)

        # Evitar sobrescritura
        base, ext = os.path.splitext(save_path)
        i = 1
        while os.path.exists(save_path):
            save_path = f"{base}_{i}{ext}"
            i += 1

        att.SaveAsFile(save_path)
        print(f"📎 Archivo guardado: {save_path}")
        saved = True
        break  # solo necesitamos uno

except Exception as e:
    msg = f"❌ Error al guardar el adjunto: {e}"
    print(msg)
    send_alert_email(email, "ALERTA Trinity: Error guardando adjunto", msg)
    raise


if not saved:
    msg = "⚠️ El último correo válido NO contiene adjuntos con 'Time_And_Attendance'."
    print(msg)
    send_alert_email(email, "ALERTA Trinity: No se encontró el adjunto requerido", msg)

else:
    print("✅ Proceso completado correctamente.")

import os
print(os.getenv("email_user"))

