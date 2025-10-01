import win32com.client
import os

destination_folder = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Python\Transitory_Folder\EFW\Truckload"
VALID_EXTENSIONS = ['.xlsx', '.xls']
subject_filter = "Previous Day TruckLoad Shipment Count Report"

# Conectarse a Outlook y acceder al correo y la carpeta especifica
try:
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = outlook.Folders["jpenac@leangroup.com"]
    clients_folder = mailbox.Folders["Clients assigned"]
    fitzmark_folder = clients_folder.Folders["EFW"]
    messages = fitzmark_folder.Items
    messages.Sort("[ReceivedTime]", True)  # Organizar los mensajes por hora recibida (descendiente)
except Exception as e:
    print(f"Error connecting to Outlook: {e}")
    exit()

def save_attachments_from_folder(folder, SAVE_FOLDER=destination_folder, VALID_EXTENSIONS=VALID_EXTENSIONS):
    """
    Save attachments only from the most recent email in the specified Outlook folder.
    Only files with allowed extensions (e.g., .xlsx, .csv) will be saved.
    """
    messages = folder.Items
    messages.Sort("[ReceivedTime]", True)  # Ordenar por fecha (True = descendente)
    count = 0

    # Tomar solo el último correo recibido (el primero después de ordenar)
    if messages.Count > 0:
        mail = messages.GetFirst()
        
        if mail.Class == 43:  # Asegurarse de que es un MailItem
            if subject_filter not in mail.Subject:
                print("⚠️ El último correo no coincide con el filtro de asunto.")
                return
            
            attachments = mail.Attachments
            for att in attachments:
                att_name = att.FileName
                _, ext = os.path.splitext(att_name)

                # Verificar extensión válida
                if ext.lower() in VALID_EXTENSIONS:
                    save_path = os.path.join(SAVE_FOLDER, att_name)

                    # Evitar sobreescribir archivos
                    base, ext = os.path.splitext(save_path)
                    i = 1
                    while os.path.exists(save_path):
                        save_path = f"{base}_{i}{ext}"
                        i += 1

                    # Guardar adjunto
                    att.SaveAsFile(save_path)
                    print(f"📎 Saved: {save_path}")
                    count += 1

    print(f"\n✅ Total attachments saved: {count}")


save_attachments_from_folder(fitzmark_folder)
print("Process completed.")