import os
import subprocess
import pandas as pd
import win32com.client as win32
import xlsxwriter
import pythoncom

# --- CONFIGURATION ---
# MAKE SURE NOT in your Downloads folder
WORD_FILE_PATH = r"C:\Users\MorganLangley\Documents\word_comment_extraction\20251106_BESAP_vKB_Initial Review.docx"
EXCEL_FILE_NAME = "comment_data_export.xlsx"

# ---------------------

def get_comments_from_doc(activeDoc):
    """
    Extracts all comments and replies from an open Word document object.
    """
    comment_data = []
    
    print(f"Found {activeDoc.Comments.Count} total comments. Processing...")
    
    try:
        for c in activeDoc.Comments:
            if c.Ancestor is None:  # This is a top-level comment
                comment_data.append({
                    'Author': c.Author,
                    'Date': c.Date.strftime('%Y-%m-%d %H:%M'),
                    'Comment': c.Range.Text.strip(),
                    'Highlighted': c.Scope.Text.strip(),
                    'Is Reply': False,
                    'Resolved': c.Done
                })
                if len(c.Replies) > 0:
                    for r in c.Replies:
                        comment_data.append({
                            'Author': r.Author,
                            'Date': r.Date.strftime('%Y-%m-%d %H:%M'),
                            'Comment': r.Range.Text.strip(),
                            'Highlighted': "N/A (Reply to comment above)",
                            'Is Reply': True,
                            'Resolved': r.Done
                        })
    except Exception as e:
        print(f"An error occurred while processing comments: {e}")
    
    print(f"Successfully extracted {len(comment_data)} comments and replies.")
    return pd.DataFrame(comment_data, columns=['Author', 'Date', 'Comment', 'Highlighted', 'Is Reply', 'Resolved'])

def main():
    pythoncom.CoInitialize()
    word = None
    doc = None

    if not os.path.exists(WORD_FILE_PATH):
        print(f"Error: File not found at path:\n{WORD_FILE_PATH}")
        print("Please check the WORD_FILE_PATH variable at the top of the script.")
        return

    try:
        word = win32.Dispatch('Word.Application')
        word.Visible = False
        print(f"Opening document: {WORD_FILE_PATH}")
        doc = word.Documents.Open(WORD_FILE_PATH, ReadOnly=True)
        df = get_comments_from_doc(doc)

        if df.empty:
            print("No comments were extracted. Exiting.")
            return

        # Get the directory of the Word file
        word_file_directory = os.path.dirname(WORD_FILE_PATH)
        # Set the full Excel save path
        excel_file_path = os.path.join(word_file_directory, EXCEL_FILE_NAME)

        # Create the Excel file
        writer = pd.ExcelWriter(excel_file_path, engine='xlsxwriter')
        df.to_excel(writer, sheet_name='Comments', index=False)
        workbook = writer.book
        worksheet = writer.sheets['Comments']

        # Set formatting
        wrap_format = workbook.add_format({'text_wrap': True, 'valign': 'top'})
        worksheet.set_column('A:A', 20, wrap_format)  # Author
        worksheet.set_column('B:B', 18, wrap_format)  # Date
        worksheet.set_column('C:D', 65, wrap_format)  # Comment & Highlighted
        worksheet.set_column('E:F', 10, wrap_format) # Is Reply & Resolved
        writer.close()

        print(f"\n--- Success! ---")
        print(f"Data saved to {excel_file_path}")

        # Open the new Excel file
        subprocess.Popen([excel_file_path], shell=True)

    except pythoncom.com_error as e:
        print(f"A COM Error occurred: {e}")
    except Exception as e:
        print(f"An unexpected error occurred: {e}")
    finally:
        if doc:
            doc.Close(False)
        if word:
            word.Quit()
        pythoncom.CoUninitialize()
        print("Word application closed.")

if __name__ == "__main__":
    main()