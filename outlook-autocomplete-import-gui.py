import locale
import os
import shutil
import string
import tkinter as tk
from tkinter import filedialog, messagebox
import ctypes
import psutil
from tkinter import ttk
import subprocess
import time

def cancella_autocomplete(percorso_locale, log):
    files = trova_file_autocomplete(percorso_locale)
    if not files:
        log(T['no_file_to_delete'])
        return

    conferma = messagebox.askyesno(T['delete'], T['confirm_delete'])
    if not conferma:
        log(T['delete_cancelled'])
        return

    file_da_cancellare = files[0]
    try:
        os.remove(file_da_cancellare)
        log(f"{T['deleted']}{os.path.basename(file_da_cancellare)}")
    except Exception as e:
        log(f"{T['file_error']}{e}")
        return

    try:
        subprocess.Popen(["outlook.exe"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        log(T['outlook_started'])
        time.sleep(5)  # Attendi 5 secondi per dare tempo ad Outlook di ricreare il file
        for proc in psutil.process_iter(['pid', 'name']):
            if proc.info['name'] and "OUTLOOK.EXE" in proc.info['name'].upper():
                psutil.Process(proc.info['pid']).terminate()
                log(T['outlook_closed'])
                break
    except Exception as e:
        log(f"{T['file_error']}{e}")


def get_system_language():
    lang = locale.getdefaultlocale()[0]
    if lang and lang.startswith('it'):
        return 'it'
    return 'en'

LANG = get_system_language()

TEXTS = {
    'it': {
        'title': "Outlook Autocomplete - Gestione Backup",
        'backup': "1 - Backup su Chiavetta USB",
        'restore': "2 - Ripristina da Chiavetta USB",
        'export': "3 - Esporta Autocomplete da Outlook",
        'import_file': "4 - Importa Autocomplete da File",
        'info': "ℹ️ Informazioni",
        'info_message': (
            "Questo programma permette di gestire i file Autocomplete di Outlook.\n\n"
            "1. Salva il file Autocomplete su una chiavetta USB.\n"
            "2. Ripristina il file dalla chiavetta su Outlook.\n"
            "3. Esporta il file Autocomplete in una cartella a scelta.\n"
            "4. Importa un file Autocomplete da un file .dat esterno.\n\n"
            "⚠️ Outlook deve essere chiuso durante l'importazione."
        ),
        'no_usb': "❌ Nessuna chiavetta USB rilevata.",
        'no_file': "❌ Nessun file Autocomplete trovato.",
        'copied': "✅ Copiato su USB: ",
        'imported': "✅ Importato su: ",
        'outlook_open': "❌ Outlook è in esecuzione. Chiudilo prima.",
        'select_folder': "Seleziona cartella di destinazione",
        'select_file': "Seleziona un file Autocomplete .dat",
        'cancelled': "⚠️ Operazione annullata.",
        'read_error': "❌ Errore lettura file origine: ",
        'write_error': "❌ Impossibile scrivere su: ",
        'exported': "✅ Esportato in: ",
        'file_error': "❌ Errore: ",
        'no_selection': "⚠️ Nessun file selezionato.",
        'no_target': "❌ Nessun file di destinazione trovato.",
        'footer': "Outlook Autocomplete 1.1.0 by Bytehub Naples, Italy © 2025",
                'delete': "5 - Cancella Attuale",
        'confirm_delete': "⚠️ Sei sicuro di voler continuare nella cancellazione?\nL'azione è irreversibile.",
        'deleted': "✅ File cancellato: ",
        'no_file_to_delete': "❌ Nessun file da cancellare trovato.",
        'outlook_started': "🔄 Outlook avviato...",
        'outlook_closed': "✅ Outlook chiuso.",
        'delete_cancelled': "❌ Cancellazione annullata."

    },
    'en': {
        'title': "Outlook Autocomplete - Backup Manager",
        'backup': "1 - Backup to USB Drive",
        'restore': "2 - Restore from USB Drive",
        'export': "3 - Export Autocomplete from Outlook",
        'import_file': "4 - Import Autocomplete from File",
        'info': "ℹ️ Info",
        'info_message': (
            "This program manages Outlook Autocomplete files.\n\n"
            "1. Save the Autocomplete file to a USB drive.\n"
            "2. Restore the file from USB to Outlook.\n"
            "3. Export the Autocomplete file to a chosen folder.\n"
            "4. Import an Autocomplete file from any .dat file.\n\n"
            "⚠️ Outlook must be closed during import."
        ),
        'no_usb': "❌ No USB drive detected.",
        'no_file': "❌ No Autocomplete file found.",
        'copied': "✅ Copied to USB: ",
        'imported': "✅ Imported to: ",
        'outlook_open': "❌ Outlook is running. Please close it.",
        'select_folder': "Select destination folder",
        'select_file': "Select an Autocomplete .dat file",
        'cancelled': "⚠️ Operation cancelled.",
        'read_error': "❌ Error reading source file: ",
        'write_error': "❌ Unable to write to: ",
        'exported': "✅ Exported to: ",
        'file_error': "❌ Error: ",
        'no_selection': "⚠️ No file selected.",
        'no_target': "❌ No destination file found.",
        'footer': "Outlook Autocomplete 1.1.0 by Bytehub Naples, Italy © 2025",
               'delete': "5 - Delete Current",
        'confirm_delete': "⚠️ Are you sure you want to delete the autocomplete file?\nThis action is irreversible.",
        'deleted': "✅ File deleted: ",
        'no_file_to_delete': "❌ No file found to delete.",
        'outlook_started': "🔄 Outlook started...",
        'outlook_closed': "✅ Outlook closed.",
        'delete_cancelled': "❌ Deletion cancelled."

    }
}

T = TEXTS[LANG]

def is_removable(drive_letter):
    return ctypes.windll.kernel32.GetDriveTypeW(f"{drive_letter}:\\") == 2

def get_usb_drives():
    return [f"{l}:\\"
            for l in string.ascii_uppercase
            if is_removable(l)]

def trova_file_autocomplete(percorso):
    try:
        files = [f for f in os.listdir(percorso)
                 if f.startswith("Stream_Autocomplete_") and f.endswith(".dat")]
        return sorted([os.path.join(percorso, f) for f in files],
                      key=lambda x: os.path.getsize(x),
                      reverse=True)
    except FileNotFoundError:
        return []

def outlook_attivo():
    for proc in psutil.process_iter(['name']):
        try:
            if "OUTLOOK.EXE" in proc.info['name'].upper():
                return True
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    return False

def sincronizza(sorgente, percorso_locale, log):
    if outlook_attivo():
        log(T['outlook_open'])
        return
    files_dest = trova_file_autocomplete(percorso_locale)
    if not files_dest:
        log(T['no_target'])
        return
    try:
        with open(sorgente, 'rb') as f:
            contenuto = f.read()
        for f_out in files_dest:
            try:
                with open(f_out, 'wb') as out:
                    out.write(contenuto)
                log(f"{T['imported']}{os.path.basename(f_out)}")
            except PermissionError:
                log(f"{T['write_error']}{os.path.basename(f_out)}")
    except Exception as e:
        log(f"{T['read_error']}{e}")

def copia_su_usb(percorso_locale, log):
    usb = get_usb_drives()
    if not usb:
        log(T['no_usb'])
        return
    files = trova_file_autocomplete(percorso_locale)
    if not files:
        log(T['no_file'])
        return
    sorgente = files[0]
    try:
        shutil.copy2(sorgente, os.path.join(usb[0], os.path.basename(sorgente)))
        log(f"{T['copied']}{os.path.basename(sorgente)}")
    except Exception as e:
        log(f"{T['file_error']}{e}")

def importa_da_usb(percorso_locale, log):
    usb = get_usb_drives()
    if not usb:
        log(T['no_usb'])
        return
    try:
        file_usb = [f for f in os.listdir(usb[0])
                    if f.startswith("Stream_Autocomplete_") and f.endswith(".dat")]
        if not file_usb:
            log(T['no_file'])
            return
        sorgente = os.path.join(usb[0], file_usb[0])
        sincronizza(sorgente, percorso_locale, log)
    except Exception as e:
        log(f"{T['file_error']}{e}")

def esporta_autocomplete(percorso_locale, log):
    if outlook_attivo():
        log(T['outlook_open'])
        return
    files = trova_file_autocomplete(percorso_locale)
    if not files:
        log(T['no_file'])
        return
    sorgente = files[0]
    cartella = filedialog.askdirectory(title=T['select_folder'])
    if not cartella:
        log(T['cancelled'])
        return
    try:
        shutil.copy2(sorgente, os.path.join(cartella, os.path.basename(sorgente)))
        log(f"{T['exported']}{cartella}")
    except Exception as e:
        log(f"{T['file_error']}{e}")

def importa_da_file(percorso_locale, log):
    file_path = filedialog.askopenfilename(title=T['select_file'],
                                           filetypes=[("DAT files", "*.dat")])
    if not file_path:
        log(T['no_selection'])
        return
    sincronizza(file_path, percorso_locale, log)

def mostra_info():
    messagebox.showinfo("Info", T['info_message'])

def crea_gui():
    root = tk.Tk()
    root.title(T['title'])
    root.geometry("720x500")
    root.resizable(False, False)

    style = ttk.Style()
    style.configure("TButton", font=("Segoe UI", 10), padding=6)

    percorso_locale = os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Outlook\RoamCache")

    log_box = tk.Text(root, height=14, bg="#f9f9f9", font=("Consolas", 10))
    log_box.pack(padx=10, pady=10, fill=tk.BOTH, expand=False)

    def log(msg):
        log_box.insert(tk.END, msg + "\n")
        log_box.see(tk.END)

    btn_frame = tk.Frame(root)
    btn_frame.pack(pady=5)

    buttons = [
        (T['backup'], lambda: copia_su_usb(percorso_locale, log)),
        (T['restore'], lambda: importa_da_usb(percorso_locale, log)),
        (T['export'], lambda: esporta_autocomplete(percorso_locale, log)),
        (T['import_file'], lambda: importa_da_file(percorso_locale, log)),
        (T['delete'], lambda: cancella_autocomplete(percorso_locale, log)),

        (T['info'], mostra_info)
    ]

    for i, (label, cmd) in enumerate(buttons):
        ttk.Button(btn_frame, text=label, command=cmd, width=40).grid(row=i//2, column=i % 2, padx=10, pady=5)

    copyright_label = tk.Label(root, text=T['footer'], font=("Segoe UI", 9), fg="#666")
    copyright_label.pack(side=tk.BOTTOM, pady=8)

    root.mainloop()

if __name__ == "__main__":
    crea_gui()

