[200~# Outlook Autocomplete Backup Manager

## 🇮🇹 Italiano

### 📌 Descrizione
Questa utility consente di gestire i file **Autocomplete** di Microsoft Outlook.  
È utile quando si cambia PC o account Outlook, per esportare, importare, fare backup o cancellare i file `Stream_Autocomplete_*.dat`.  

👉 Si consiglia anche l’uso del programma **NK2Edit** di Nirsoft per un controllo più avanzato dei file Autocomplete.

---

### ⚙️ Funzionalità
- **Backup su chiavetta USB**
- **Ripristino da chiavetta USB**
- **Esportazione su cartella locale**
- **Importazione da file esterno `.dat`**
- **Cancellazione del file Autocomplete corrente**
- **Supporto multilingua** (Italiano / Inglese, rilevato automaticamente)

---

### 🚀 Istruzioni (Windows)

#### Avviare il programma

`python outlook_autocomplete_backup.py`

Creare l’eseguibile .exe (opzionale, senza Python installato)
Installare PyInstaller:


`pip install pyinstaller`
Generare l’eseguibile:


`pyinstaller --onefile --noconsole outlook_autocomplete_backup.py`

L’eseguibile sarà disponibile in:

`dist/outlook_autocomplete_backup.exe`

(Facoltativo) Creare un .exe con icona personalizzata:


`pyinstaller --onefile --noconsole --icon=icona.ico outlook_autocomplete_backup.py`

Automazione con .bat (facoltativa)
Crea un file build.bat con il seguente contenuto:

`@echo off
echo Creazione eseguibile Outlook Autocomplete Backup...
pyinstaller --onefile --noconsole --icon=icona.ico outlook_autocomplete_backup.py
pause`
➝ Doppio click su build.bat e l’eseguibile verrà generato automaticamente nella cartella dist/.

## 🇬🇧 English
### 📌 Description
This utility allows you to manage Microsoft Outlook Autocomplete files.
It’s useful when migrating to another PC or Outlook account to export, import, back up, or delete the Stream_Autocomplete_*.dat files.

👉 It is recommended to also use NK2Edit from Nirsoft for more advanced Autocomplete management.

### ⚙️ Features
-  Backup to USB drive

- Restore from USB drive

- Export to local folder

- Import from external .dat file

- Delete current Autocomplete file

- Multilingual support (Italian / English, detected automatically)

### 🚀 Instructions (Windows)
Run the program

`python outlook_autocomplete_backup.py`

Build .exe (optional, for systems without Python)
Install PyInstaller:


`pip install pyinstaller`

Generate the executable:


`pyinstaller --onefile --noconsole outlook_autocomplete_backup.py`

The .exe will be available in:


`dist/outlook_autocomplete_backup.exe`

(Optional) Build with a custom icon:


`pyinstaller --onefile --noconsole --icon=icon.ico outlook_autocomplete_backup.py`

Automate with .bat (optional)
Create a build.bat file with:

`@echo off
echo Building Outlook Autocomplete Backup executable...
pyinstaller --onefile --noconsole --icon=icon.ico outlook_autocomplete_backup.py
pause`

➝ Double click build.bat and the .exe will be generated inside dist/.

### 📜 License
MIT License © 2025 Bytehub Naples, Italy
