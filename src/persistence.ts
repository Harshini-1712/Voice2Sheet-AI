import fs from 'fs';
import path from 'path';
import ExcelJS from 'exceljs';
import { ExcelAutomation } from './excelAutomation.js';

const OUTPUT_DIR = path.join(process.cwd(), 'output');
const WORKBOOK_PATH = path.join(OUTPUT_DIR, 'autosaved_workspace.xlsx');
const HISTORY_PATH = path.join(OUTPUT_DIR, 'command_history.json');

export async function restore(excel: ExcelAutomation): Promise<ExcelAutomation> {
  if (fs.existsSync(WORKBOOK_PATH)) {
    try {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(WORKBOOK_PATH);
      if (wb.worksheets.length > 0) {
        excel.workbook = wb;
        const activeIdx = wb.views?.[0]?.activeTab ?? 0;
        excel.activeSheet = wb.worksheets[activeIdx] || wb.worksheets[0];
        excel.filePath = WORKBOOK_PATH;
      }
    } catch (err) {
      console.warn('Could not restore autosaved workbook:', err);
    }
  }
  return excel;
}

export async function persist(excel: ExcelAutomation): Promise<void> {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  excel.syncActiveTab();
  const tempPath = path.join(OUTPUT_DIR, 'autosaved_workspace.tmp.xlsx');
  try {
    await excel.workbook.xlsx.writeFile(tempPath);
    fs.renameSync(tempPath, WORKBOOK_PATH);
  } finally {
    if (fs.existsSync(tempPath)) {
      try { fs.unlinkSync(tempPath); } catch {}
    }
  }
}

export function loadHistory(): Array<Record<string, any>> {
  try {
    if (!fs.existsSync(HISTORY_PATH)) return [];
    const data = JSON.parse(fs.readFileSync(HISTORY_PATH, 'utf-8'));
    return Array.isArray(data) ? data : [];
  } catch {
    return [];
  }
}

export function recordHistory(entry: Record<string, any>): void {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  const history = [entry, ...loadHistory()].slice(0, 500);
  const tempPath = path.join(OUTPUT_DIR, 'command_history.tmp.json');
  try {
    fs.writeFileSync(tempPath, JSON.stringify(history), 'utf-8');
    fs.renameSync(tempPath, HISTORY_PATH);
  } finally {
    if (fs.existsSync(tempPath)) {
      try { fs.unlinkSync(tempPath); } catch {}
    }
  }
}
