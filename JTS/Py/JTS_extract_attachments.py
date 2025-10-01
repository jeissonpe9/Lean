import win32com.client
import os

destination_folder = r'C:\Users\JeissonPeñaChaves\Documents\Python\JTS\Downloaded_Data'
VALID_EXTENSIONS = ['.xlsx', '.xls', '.csv']

# Connect to Outlook and access the specific mailbox and folder
try:
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = outlook.Folders["jpenac@leangroup.com"]
    clients_folder = mailbox.Folders["Clients assigned"]
    fitzmark_folder = clients_folder.Folders["JTS"]
    messages = fitzmark_folder.Items
    messages.Sort("[ReceivedTime]", True)  # Sort messages by received time (descending)
except Exception as e:
    print(f"Error connecting to Outlook: {e}")
    exit()


def save_attachments_from_folder(folder, SAVE_FOLDER=destination_folder, VALID_EXTENSIONS=VALID_EXTENSIONS):
    """
    Save all valid attachments from the specified Outlook folder.
    Only files with allowed extensions (e.g., .xlsx, .csv) will be saved.
    """
    messages = folder.Items
    count = 0

    for mail in messages:
        if mail.Class == 43:  # Ensure the item is a MailItem (email object)
            attachments = mail.Attachments
            for att in attachments:
                att_name = att.FileName
                _, ext = os.path.splitext(att_name)

                # Check if the attachment has a valid extension
                if ext.lower() in VALID_EXTENSIONS:
                    save_path = os.path.join(SAVE_FOLDER, att_name)

                    # Avoid overwriting files with the same name
                    base, ext = os.path.splitext(save_path)
                    i = 1
                    while os.path.exists(save_path):
                        save_path = f"{base}_{i}{ext}"
                        i += 1

                    # Save the attachment to the destination folder
                    att.SaveAsFile(save_path)
                    print(f"📎 Saved: {save_path}")
                    count += 1

    print(f"\n✅ Total attachments saved: {count}")


save_attachments_from_folder(fitzmark_folder)
