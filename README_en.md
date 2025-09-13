# 📄 Collect Metadata

A script for automated extraction and saving of document metadata (PDF, DOC, DOCX, PNG, JPG, JPEG) from both local folders and Google Drive.
The result is saved into an Excel file with the `.xlsx` extension.

---

## ✨ Features

* Supported formats: **PDF, DOC, DOCX, PNG, JPG, JPEG**
* Extracts key metadata:

  * Creation, save, and modification dates (internal + from Google Drive)
  * Document author
  * Email headers: **Email From, To, CC, BCC, Subject**
  * The application used to create the file
* Works with **local folders** and **Google Drive** (via API).
* Recursive traversal of subfolders.
* Processing and merging metadata from file contents and Google Drive properties.
* Flexible Excel formatting:

  * Automatic column width
  * Line wrapping (`wrap text`)
  * Centered headers
  * For email columns, width is set by the longest email address
* Output filenames are generated using the template:

  ```
  DD.MM.YYYY_HH.MM_metadata_{FileName}.xlsx
  ```

  (time is always converted to the **Europe/London** timezone).

---

## 📦 Requirements

* Python **3.9+**
* Installed libraries (via `pip install -r requirements.txt`):

```txt
pandas
openpyxl
XlsxWriter
pypdf
python-docx
olefile
Pillow
textract
google-api-python-client
google-auth-httplib2
google-auth-oauthlib
```

---

## ⚙️ Installation

1. Clone the repository or copy the script.
2. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```
3. For Google Drive support:

   * Download `credentials.json` from Google Cloud Console.
   * On the first run, you will be prompted to authenticate (a browser window will open).
   * After successful authentication, a `token.json` file will be created and reused automatically.

---

## ▶️ Usage

### 1. Local folder mode

```bash
python collect_metadata.py <local_folder_path> FileName
```

**Example:**

```bash
python collect_metadata.py ./docs Reports
```

👉 Result:

```
05.09.2025_17.45_metadata_Reports.xlsx
```

---

### 2. Google Drive mode

```bash
python collect_metadata.py --drive-folder <GoogleDriveFolderID> FileName
```

**Example:**

```bash
python collect_metadata.py --drive-folder 1x1x1xx1x1x1x1x1x1x1x1x1x1 Olha_folder
```

👉 Result:

```
05.09.2025_17.45_metadata_Olha_folder.xlsx
```

* `<GoogleDriveFolderID>` is the ID taken from the folder’s URL.
  Example:

  ```
  https://drive.google.com/drive/folders/1x1x1xx1x1x1x1x1x1x1x1x1x1
  ```

  → ID: `1x1x1xx1x1x1x1x1x1x1x1x1x1`

* You can provide multiple IDs separated by commas:

  ```bash
  python collect_metadata.py --drive-folder ID1,ID2,ID3 Merged
  ```

---

## 📊 Output file structure

The generated Excel file contains the following columns:

* **Document Date** — earliest creation date (from file metadata + Drive)
* **Document Type** — file type (PDF, DOCX, JPG…)
* **Creation App** — application used to create the document
* **File Extension** — file extension
* **Email Subject** — email subject (if file contains a message)
* **Filename** — file name
* **Author** — document author
* **Email From / To / CC / BCC** — email addresses (from headers only, not from body text)
* **Date of Created on Drive / Modify on Drive** — creation and modification dates from Google Drive
* **Name of the Last Person to Modify on Drive** — last editor in Google Drive
* **Date of Last Save / Modification** — save and modification dates from the file
* **Name of the Last Person to Edit / Modify / Save** — last editor (from file metadata)

---

## ⚙️ Installing dependencies

Before the first run, install the required Python libraries.

### Option 1. Using `requirements.txt` (recommended)

Use the provided **requirements.txt** file:

```bash
pip install -r requirements.txt
```

This command installs all required libraries.

### Option 2. One-liner (without `requirements.txt`)

Install everything directly:

```bash
pip install pandas openpyxl XlsxWriter pypdf python-docx olefile Pillow textract google-api-python-client google-auth-httplib2 google-auth-oauthlib
```

---

## 📚 What each library does

* **pandas** — table handling and Excel generation.
* **openpyxl** — basic `.xlsx` support in `pandas`.
* **XlsxWriter** — advanced Excel formatting (column widths, wrap text, header alignment).
* **pypdf** — reading PDFs and extracting metadata.
* **python-docx** — handling `.docx` (Word documents).
* **olefile** — reading metadata from legacy `.doc` (OLE files).
* **Pillow** — handling images (`.png`, `.jpg`) and extracting embedded properties.
* **textract** — fallback for extracting text from documents.
* **google-api-python-client** — access to Google Drive API.
* **google-auth-httplib2** and **google-auth-oauthlib** — authentication mechanisms for Google API (OAuth2).

⚠️ Dependencies only need to be installed **once** per environment (e.g., on a new machine).

---

## 📝 Notes

* Unsupported formats (e.g., TXT, CSV) are **ignored**.
* The timestamp in the filename is always converted to **Europe/London timezone**, regardless of where the script is run (Ukraine, Japan, USA).
* If multiple email addresses are present, they are stored in one column as separate lines.
* Column widths are automatically adjusted:

  * for emails — by the longest address,
  * for others — by the header length + small padding.

---

## 📌 License

This script is intended for internal company use. No external license applies.

---