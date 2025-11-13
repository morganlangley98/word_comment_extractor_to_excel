# 📄➡️📊 Word Comment Exporter

Extracts all comments and replies from a Word doc and saves them to an Excel file.

## Features

* Exports all comments (including replies).
* Saves author, date, comment text, and highlighted text.
* Creates a formatted `.xlsx` file.

## Requirements

* Windows OS + Microsoft Word
* Python 3
* Packages: `pip install -r requirements.txt`

## How to Use

1. **Clone** or download the files.
2. **Install dependencies:** `pip install -r requirements.txt`
3. **Move your Word Doc:**
   * **IMPORTANT:** Do not use a file in your `Downloads` folder. Office "Protected View" will block the script.
   * Move your `.docx` file to a trusted location (like the same folder as the script).
4. **Edit the script's configuration:**
   * Open the `.py` file.
   * Set the `WORD_FILE_PATH` to your document's location.
5. **Run:**
   * `python your_script_name.py`

The script will create an Excel file in the same folder as your Word doc.