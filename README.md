# Accurate 3 Journal Extractor

A Python script to extract General Ledger (GL) journal data directly from Accurate 3 (Indonesian accounting software) database and output it to `.xlsx` file. 

Available in command line and GUI flavors for you convenience.

## The Problem It Solved
Used to reconcile 200,000+ historical journal entries spanning 16 years of unreconciled accounts, restoring ledger integrity for audit readiness. Data is then fed into an Excel macro to simplify reconciliation.

## Why this is necessary
This was created out of necessity. The native Accurate 3 Excel export is notoriously slow on large databases, frequently crashes (i think because of memory it requires for large Excel reports), and outputs bloated files with empty rows and columns that require manual cleanup. This script bypasses the native UI to extract the data quickly and cleanly.

Feel free to modify this code or integrate it into your own ETL pipelines.

## ⚠️ Important Safety Warning
**Do not run this script on a live production database.** 
The `fdb` driver opens the database connection with write access. To prevent accidental corruption or file locking, **always** operate on a copied `.fdb` backup file.

## Requirements & Environment
* **Python 3.6.8**: This specific (older) version is required because it is the maximum version supported by the `fdb` library needed to open the database.
* **WinPython**: If you don't want to install an older version of Python system-wide, I recommend using a portable installation like WinPython. 
* *Note: I developed and tested this using 32-bit WinPython. 64-bit has not been explicitly tested.*

## Usage

### Command Line (CLI)
Run the script using the following arguments:
`python GlDetail.py <database> <glaccount> <start_date> <end_date> [filename]`

*Note: `[filename]` is optional. If left empty, the script will name the output file automatically based on the parameters.*

### GUI
Simply run the executable/GUI script and follow the interface prompts to select your copied `.fdb` file, set your parameters, and generate the Excel file.

### Compiled EXE file release
There is a compiled EXE available in the releases section, It is bundled with all necessary Firebird 2.1.7 DLLs and the Python environment so you can run it on Windows without installing Python.

⚠️ Note on Antivirus & Security
Because this tool is compiled into a single executable using PyInstaller, it extracts temporary files at runtime to operate. Windows Defender or corporate endpoint security (like CrowdStrike) will likely flag it as an "unrecognized app" or a false positive.

If you are in doubt, or if you are restricted by corporate IT policies, simply ignore this .exe and run the raw Python script provided in the main repository instead.

## 🔧 Firebird Database Drivers (Required)
Accurate 3 runs on an old firebird database. To allow Python's `fdb` library to read the `.fdb` file without installing a full Firebird SQL Server, you must use the embedded drivers.

**Setup Instructions:**
1. Download **Firebird 2.1.7 Embedded** (`Firebird-2.1.7.18553-0_Win32_embed.zip`) from the [official FirebirdSQL archive](https://www.firebirdsql.org/en/firebird-2-1/).
2. Locate the following three files and extract them to the exact same directory as this Python script:
   - `icuuc30.dll`
   - `icudt30.dll`
   - `fbembed.dll`
3. **Crucial Step:** Rename `fbembed.dll` to `fbclient.dll`.
