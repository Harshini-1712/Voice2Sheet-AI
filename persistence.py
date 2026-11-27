"""Single local workspace, atomic workbook snapshots."""
import json
import os
from pathlib import Path
from openpyxl import load_workbook
from config import Config
PATH=Path(Config.OUTPUT_FOLDER)/'autosaved_workspace.xlsx'
def restore(excel):
    if PATH.exists():
        excel.workbook=load_workbook(PATH)
        excel.active_sheet=excel.workbook.active
        excel.file_path=str(PATH)
    return excel

def persist(excel):
    excel.workbook.active=excel.workbook.index(excel.active_sheet)
    temp=PATH.with_suffix('.tmp.xlsx')
    try:
        excel.workbook.save(temp)
        os.replace(temp,PATH)
    finally:
        if temp.exists(): temp.unlink()


def load_history():
    path = PATH.with_name('command_history.json')
    try:
        history = json.loads(path.read_text(encoding='utf-8'))
        return history if isinstance(history, list) else []
    except (OSError, ValueError):
        return []


def record_history(entry):
    history = [entry, *load_history()][:500]
    path = PATH.with_name('command_history.json')
    temp = path.with_suffix('.tmp')
    try:
        temp.write_text(json.dumps(history, ensure_ascii=False), encoding='utf-8')
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)
