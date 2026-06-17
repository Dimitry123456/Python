import os
import re
import shutil
import sys
from pathlib import Path

try:
    import openpyxl
except ImportError:
    print('openpyxl not installed')
    raise

def remove_trailing_digits(name):
    # remove trailing separators and digits (e.g., 'name 123' or 'name_123' or 'name(1)')
    # also handle patterns like 'name(1)'
    # first remove parentheses with a single number
    name = re.sub(r"\(\d+\)$", "", name).rstrip()
    # then remove trailing separators + digits
    name = re.sub(r"[-_ ]*\d+$", "", name).rstrip()
    return name


def process(search_root, target_dir):
    search_root = Path(search_root)
    target_dir = Path(target_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    for root, dirs, files in os.walk(search_root):
        for f in files:
            # match filenames that start with the Japanese string including full-width space
            if f.startswith('2026年') and '5月' in f[:10]:
                src = Path(root) / f
                base, ext = os.path.splitext(f)
                newbase = remove_trailing_digits(base)
                newname = newbase + ext
                dest = target_dir / newname
                # skip if source is already in the target directory
                try:
                    if Path(root).resolve() == target_dir.resolve():
                        continue
                except Exception:
                    pass

                try:
                    shutil.copy2(src, dest)
                except Exception as e:
                    print(f'Failed to copy {src} -> {dest}: {e}')
                    continue

                if ext.lower() in ('.xlsx', '.xlsm'):
                    try:
                        wb = openpyxl.load_workbook(dest)
                        ws = wb.active
                        # Unmerge any merged regions that intersect the target area
                        for mr in list(ws.merged_cells.ranges):
                            try:
                                if not (mr.min_row > 20 or mr.max_row < 12 or mr.min_col > 16 or mr.max_col < 2):
                                    ws.unmerge_cells(str(mr))
                            except Exception:
                                # ignore issues unmerging
                                pass

                        for row in range(12, 21):
                            for col in range(2, 17):  # B=2, P=16
                                ws.cell(row=row, column=col).value = None
                        wb.save(dest)
                    except Exception as e:
                        print(f'Failed to edit {dest}: {e}')
                else:
                    print(f'Skipped non-xlsx file: {dest}')

if __name__ == '__main__':
    if len(sys.argv) < 3:
        print('Usage: python duplicate_and_clear.py <search_root> <target_dir>')
        sys.exit(1)
    process(sys.argv[1], sys.argv[2])
