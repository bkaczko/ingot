# A LibreOffice macro (run inside soffice, which macOS allows to start its own Python). Reads a JSON list of jobs from
# the file named in $INGOT_JOBS; for each, opens a workbook, optionally inserts or deletes rows or columns the way
# LibreOffice does, recalculates everything, and saves it as .xlsx. Writes one JSON line per job to $INGOT_RESULTS,
# then quits. Used by scripts/structure-check.ts, which installs it in a throwaway LibreOffice profile.
import json
import os

import uno
from com.sun.star.beans import PropertyValue


def prop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def run(*args):
    desktop = XSCRIPTCONTEXT.getDesktop()  # noqa: F821 (provided by LibreOffice)
    jobs = json.load(open(os.environ["INGOT_JOBS"]))
    out = open(os.environ["INGOT_RESULTS"], "a")
    for job in jobs:
        doc = None
        try:
            doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(job["in"]), "_blank", 0, (prop("Hidden", True),))
            if doc is None:
                raise Exception("couldn't open")
            if job.get("axis"):
                sheet = doc.Sheets.getByName(job["sheet"])
                coll = sheet.Rows if job["axis"] == "row" else sheet.Columns
                if job["count"] > 0:
                    coll.insertByIndex(job["at"] - 1, job["count"])
                else:
                    coll.removeByIndex(job["at"] - 1, -job["count"])
            doc.calculateAll()
            doc.storeToURL(uno.systemPathToFileUrl(job["out"]), (prop("FilterName", "Calc MS Excel 2007 XML"),))
            out.write(json.dumps({"id": job["id"], "ok": True}) + "\n")
        except Exception as e:
            out.write(json.dumps({"id": job["id"], "ok": False, "error": str(e)[:200]}) + "\n")
        finally:
            out.flush()
            if doc is not None:
                try:
                    doc.close(True)
                except Exception:
                    pass
    out.close()
    desktop.terminate()


g_exportedScripts = (run,)
