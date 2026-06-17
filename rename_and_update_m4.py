import os
import sys
from openpyxl import load_workbook


TARGET_FILENAME_BASE = "2026年　7月　"
M4_TEXT = "令和　　　　　　　年　　　　　　　月　　　　　　　２０日"


def process_folder(folder_path: str):
    if not os.path.isdir(folder_path):
        print(f"Not a directory: {folder_path}")
        return

    files = sorted(os.listdir(folder_path))
    counter = 1
    for name in files:
        src = os.path.join(folder_path, name)
        if not os.path.isfile(src):
            continue

        root, ext = os.path.splitext(name)
        ext_low = ext.lower()
        if ext_low not in ('.xlsx', '.xlsm', '.xltx', '.xltm'):
            # skip non-Excel files
            continue

        try:
            wb = load_workbook(src, keep_vba=(ext_low == '.xlsm'))
        except Exception as e:
            print(f"Failed to open {src}: {e}")
            continue

        if not wb.worksheets:
            print(f"No worksheets in {src}")
            wb.close()
            continue

        ws = wb.worksheets[0]
        ws['M4'] = M4_TEXT

        new_name = f"{TARGET_FILENAME_BASE}{counter}{ext}"
        dst = os.path.join(folder_path, new_name)

        try:
            wb.save(dst)
            wb.close()
            os.remove(src)
            print(f"Processed: {src} -> {dst}")
            counter += 1
        except Exception as e:
            print(f"Failed to save {dst}: {e}")


if __name__ == '__main__':
    if len(sys.argv) > 1:
        target = sys.argv[1]
    else:
        target = 'test'

    process_folder(target)
