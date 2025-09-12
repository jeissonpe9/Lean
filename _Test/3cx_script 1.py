import time
import os
import requests

INPUT_FOLDER = r"C:\Users\FernandoAndresMejiaC\OneDrive - Lean Solutions Group\GoHighway\3CX Outbound\INPUT"
PROCESSED_FOLDER = r"C:\Users\FernandoAndresMejiaC\OneDrive - Lean Solutions Group\GoHighway\3CX Outbound\OUTPUT"
SAVE_FOLDER = r"C:\Users\FernandoAndresMejiaC\OneDrive - Lean Solutions Group\GoHighway\3CX Outbound\DOWNLOADS"

def download_csv(link, filename):
    response = requests.get(link)
    if response.status_code == 200:
        with open(os.path.join(SAVE_FOLDER, filename), 'wb') as f:
            f.write(response.content)
        print(f"Downloaded: {filename}")
    else:
        print(f"Failed to download {link}")

def monitor_folder():
    while True:
        for fname in os.listdir(INPUT_FOLDER):
            if fname.endswith(".txt"):
                filepath = os.path.join(INPUT_FOLDER, fname)
                with open(filepath, "r") as f:
                    url = f.read().strip()
                    filename = f"{os.path.splitext(fname)[0]}.csv"
                    download_csv(url, filename)
                os.rename(filepath, os.path.join(PROCESSED_FOLDER, fname))
        time.sleep(10)  # Wait before checking again

if __name__ == "__main__":
    monitor_folder()