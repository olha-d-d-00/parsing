# 📄 Collect Metadata

Скрипт для автоматизированного извлечения и сохранения метаданных документов (PDF, DOC, DOCX, PNG, JPG, JPEG) как из локальных папок, так и из Google.
Результат сохраняется в Excel-файл с расширением `.xlsx`.

---

## ✨ Возможности

* Поддерживаемые форматы: **PDF, DOC, DOCX, PNG, JPG, JPEG**
* Извлекает ключевые метаданные:

  * Даты создания, сохранения, изменения (внутренние + из Google Drive)
  * Автора документа
  * Почтовые заголовки: **Email From, To, CC, BCC, Subject**
  * Приложение, в котором был создан файл
* Работа как с **локальными папками**, так и с **Google Drive** (через API).
* Рекурсивный обход подпапок.
* Обработка и объединение данных из содержимого файла и метаданных Google Drive.
* Гибкое форматирование Excel:

  * Автоматическая ширина колонок
  * Перенос строк (`wrap text`)
  * Центрирование заголовков
  * Для e-mail-колонок ширина задаётся по самому длинному адресу
* Имена выходных файлов формируются по шаблону:

  ```
  DD.MM.YYYY_HH.MM_metadata_{FileName}.xlsx
  ```

  (время всегда приводится к **Europe/London** timezone).

---

## 📦 Требования

* Python **3.9+**
* Установленные библиотеки (можно через `pip install -r requirements.txt`):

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

## ⚙️ Установка

1. Склонировать репозиторий или скопировать скрипт.
2. Установить зависимости:

   ```bash
   pip install -r requirements.txt
   ```
3. Для работы с Google Drive:

   * Скачать `credentials.json` из Google Cloud Console.
   * При первом запуске потребуется пройти авторизацию (откроется окно в браузере).
   * После успешной авторизации создастся `token.json`, который будет использоваться повторно.

---

## ▶️ Использование

### 1. Работа с локальной папкой

```bash
python collect_metadata.py <local_folder_path> FileName
```

**Пример:**

```bash
python collect_metadata.py ./docs Reports
```

👉 результат:

```
05.09.2025_17.45_metadata_Reports.xlsx
```

---

### 2. Работа с Google Drive

```bash
python collect_metadata.py --drive-folder <GoogleDriveFolderID> FileName
```

**Пример:**

```bash
python collect_metadata.py --drive-folder 1x1x1xx1x1x1x1x1x1x1x1x1x1 Olha_folder
```

👉 результат:

```
05.09.2025_17.45_metadata_Olha_folder.xlsx
```

* `<GoogleDriveFolderID>` — это ID папки из её URL.
  Например:

  ```
  https://drive.google.com/drive/folders/1x1x1xx1x1x1x1x1x1x1x1x1x1
  ```

  → ID: `1x1x1xx1x1x1x1x1x1x1x1x1x1`

* Можно передать несколько ID через запятую:

  ```bash
  python collect_metadata.py --drive-folder ID1,ID2,ID3 Merged
  ```

---

## 📊 Структура выходного файла

Excel-файл содержит следующие колонки:

* **Document Date** — минимальная дата создания (из метаданных + Drive)
* **Document Type** — тип документа (PDF, DOCX, JPG…)
* **Creation App** — приложение, в котором создан документ
* **File Extension** — расширение файла
* **Email Subject** — тема письма (если файл — переписка)
* **Filename** — имя файла
* **Author** — автор документа
* **Email From / To / CC / BCC** — e-mail адреса (по заголовкам, строго без текста из тела письма)
* **Date of Created on Drive / Modify on Drive** — даты создания и изменения в Google Drive
* **Name of the Last Person to Modify on Drive** — последний редактор в Google Drive
* **Date of Last Save / Modification** — даты сохранения и изменения по файлу
* **Name of the Last Person to Edit / Modify / Save** — последний редактор (по метаданным файлов)

---

## ⚙️ Установка зависимостей

Перед первым запуском необходимо установить Python-библиотеки, которые использует скрипт.

### Вариант 1. Через `requirements.txt` (рекомендуется)

В проекте есть файл **requirements.txt**. Чтобы установить все зависимости, выполните:

```bash
pip install -r requirements.txt
```

Эта команда автоматически установит все нужные библиотеки.

### Вариант 2. Одной строкой (если нет `requirements.txt`)

Можно поставить всё напрямую:

```bash
pip install pandas openpyxl XlsxWriter pypdf python-docx olefile Pillow textract google-api-python-client google-auth-httplib2 google-auth-oauthlib
```

---

## 📚 Что делает каждая библиотека

* **pandas** — работа с таблицами и формирование Excel.
* **openpyxl** — базовая поддержка `.xlsx` в `pandas`.
* **XlsxWriter** — расширенное форматирование Excel (ширина колонок, wrap text, выравнивание заголовков).
* **pypdf** — чтение PDF и извлечение их метаданных.
* **python-docx** — работа с документами `.docx` (Word).
* **olefile** — чтение метаданных старых `.doc` (OLE-файлы).
* **Pillow** — обработка изображений `.png` и `.jpg`, извлечение встроенных свойств.
* **textract** — fallback для извлечения текста из документов.
* **google-api-python-client** — доступ к Google Drive API.
* **google-auth-httplib2** и **google-auth-oauthlib** — механизмы авторизации в Google API (OAuth2).

---

⚠️ Устанавливать зависимости нужно **один раз** для новой среды (например, на новом компьютере). После этого скрипт готов к работе.

---

## 📝 Примечания

* Если встречаются неподдерживаемые форматы (например, TXT, CSV), они **игнорируются**.
* Время в имени файла всегда приводится к **Europe/London timezone**, независимо от того, где запущен скрипт (Украина, Япония, США).
* Если в колонках e-mail несколько адресов — они записываются в столбик (перенос строк).
* Ширина колонок автоматически подстраивается:

  * для e-mail — по самому длинному адресу,
  * для остальных — по длине заголовка + небольшой запас.

---

## 📌 Лицензия

Скрипт используется внутри компании. Внешние лицензии не применяются.

---