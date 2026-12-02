"""Dumps every cell value openpyxl reads from the .xlsx files under a folder, as JSON, for comparison with Ingot's reader.

Usage: python scripts/dump_openpyxl.py corpus > corpus/openpyxl.jsonl   (needs openpyxl)
One JSON line per file. Each file is cut at 5,000 cells, and text over 500 characters is skipped.
Values are the cached ones a spreadsheet app saved (data_only); dates become Excel serial numbers.
"""
import datetime, json, os, signal, sys, warnings
import openpyxl
from openpyxl.utils.datetime import to_excel

warnings.filterwarnings("ignore")


class Timeout(Exception):
    pass


def on_alarm(*_):
    raise Timeout("timed out")


# Some test files are deliberately huge (zip and XML bombs); give each file 20 seconds.
signal.signal(signal.SIGALRM, on_alarm)
root = sys.argv[1]
MAX_CELLS = 5000
MAX_TEXT = 500
for dirpath, dirnames, files in os.walk(root):
    dirnames[:] = [d for d in dirnames if d not in (".git", "node_modules") and not d.startswith("_")]
    for name in files:
        if not name.lower().endswith(".xlsx"):
            continue
        path = os.path.join(dirpath, name)
        if os.path.islink(path):
            continue
        signal.alarm(20)
        try:
            wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
            sheets = {}
            total = 0
            for ws in wb.worksheets:
                cells = {}
                for row in ws.iter_rows():
                    if total >= MAX_CELLS:
                        break
                    for c in row:
                        v = getattr(c, "value", None)
                        if v is None or not hasattr(c, "coordinate"):
                            continue
                        if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
                            try:
                                v = to_excel(v, epoch=wb.epoch)
                            except Exception:
                                v = str(v)
                        elif isinstance(v, datetime.timedelta):
                            v = v.total_seconds() / 86400
                        elif not isinstance(v, (int, float, str, bool)):
                            v = str(v)
                        if isinstance(v, str) and len(v) > MAX_TEXT:
                            continue  # stress-test text; too big to compare usefully
                        cells[c.coordinate] = v
                        total += 1
                sheets[ws.title] = cells
            wb.close()
            result = {"file": os.path.relpath(path, root), "sheets": sheets, "truncated": total >= MAX_CELLS}
        except Exception as e:
            result = {"file": os.path.relpath(path, root), "error": str(e)[:160]}
        finally:
            signal.alarm(0)
        print(json.dumps(result), flush=True)
