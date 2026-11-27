import 'dotenv/config';
import express from 'express';
import cors from 'cors';
import multer from 'multer';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';

import { ExcelAutomation, getMaxCol, getMaxRow, unwrapCellValue } from './src/excelAutomation.js';
import { NLPEngine } from './src/nlpEngine.js';
import { AccessibleReader } from './src/accessibility.js';
import { cleanText, extract, validate as validateV2s } from './src/voice2sheetPipeline.js';
import { appendRecord, csvBytes } from './src/structuredData.js';
import { answer, shortcut } from './src/conversation.js';
import { snapshot, restoreSnapshot, remember, undoRedo, extra, query as extraQuery, chartData } from './src/upgrade.js';
import { restore, persist, loadHistory, recordHistory } from './src/persistence.js';
import * as gemini from './src/geminiEngine.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const UPLOAD_FOLDER = path.join(__dirname, 'uploads');
const OUTPUT_FOLDER = path.join(__dirname, 'output');
fs.mkdirSync(UPLOAD_FOLDER, { recursive: true });
fs.mkdirSync(OUTPUT_FOLDER, { recursive: true });

const ALLOWED_EXTENSIONS = new Set(['xlsx', 'xls', 'csv']);

const app = express();
app.use(cors());
app.use(express.json({ limit: '16mb' }));
app.use('/static', express.static(path.join(__dirname, 'static')));

const upload = multer({
  dest: UPLOAD_FOLDER,
  limits: { fileSize: 16 * 1024 * 1024 },
});

const audioUpload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 16 * 1024 * 1024 },
});

const excelInstances = new Map<string, ExcelAutomation>();
const nlpEngine = new NLPEngine();

// Simple async mutex to serialize workspace mutations
let lockChain: Promise<void> = Promise.resolve();
function withLock<T>(fn: () => Promise<T>): Promise<T> {
  const next = lockChain.then(fn, fn);
  lockChain = next.then(() => undefined, () => undefined);
  return next;
}

async function getExcelInstance(): Promise<ExcelAutomation> {
  const sessionId = 'local-workspace';
  let excel = excelInstances.get(sessionId);
  if (!excel) {
    excel = new ExcelAutomation(OUTPUT_FOLDER);
    await restore(excel);
    excel.geminiHistory = loadHistory()
      .slice(0, 8)
      .reverse()
      .filter((item) => item && typeof item === 'object')
      .map((item) => ({
        user: String(item.command || ''),
        assistant: String(item.response || ''),
      }));
    excelInstances.set(sessionId, excel);
  }
  return excel;
}

function getReader(excel: ExcelAutomation): AccessibleReader {
  if (!excel._reader) {
    excel._reader = new AccessibleReader(excel);
  }
  return excel._reader;
}

function addResultValue(excel: ExcelAutomation, message: string): string {
  const m = /\b(?:in|at)(?: cell)? ([A-Z]{1,2}\d+)\b/.exec(message);
  if (!m || !message.toLowerCase().includes('formula')) return message;
  try {
    let value = unwrapCellValue(excel.activeSheet.getCell(m[1]).value);
    if (typeof value === 'string' && value.startsWith('=')) {
      value = excel.calculateFormula(value);
    }
    if (value === null || value === undefined) return message;
    if (typeof value === 'number' && !Number.isInteger(value)) {
      value = value.toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
    }
    return `${message}. The result is ${value}`;
  } catch {
    return message;
  }
}

function worksheetPage(excel: ExcelAutomation, page = 1) {
  const total = getMaxRow(excel.activeSheet);
  const columns = getMaxCol(excel.activeSheet);
  const pageSize = Math.max(1, Math.min(100, Math.floor(10000 / columns)));
  const pages = Math.max(1, Math.ceil(total / pageSize));
  const safePage = Math.max(1, Math.min(page, pages));
  const start = (safePage - 1) * pageSize + 1;
  let rows = excel.getDataPreview(pageSize, start);
  rows = rows.map((row) =>
    row.map((val) => (typeof val === 'number' && !Number.isFinite(val) ? null : val))
  );
  return {
    data_preview: rows,
    page: safePage,
    pages,
    start_row: start,
    total_rows: total,
    total_columns: columns,
  };
}

function allowedFile(filename: string): boolean {
  const ext = path.extname(filename).replace('.', '').toLowerCase();
  return ALLOWED_EXTENSIONS.has(ext);
}

function sanitizeFilename(name: string): string {
  return path.basename(name).replace(/[^A-Za-z0-9._-]/g, '_') || 'workbook.xlsx';
}

async function executeAction(excel: ExcelAutomation, action: string, params: Record<string, any>): Promise<{ success: boolean; message: string }> {
  try {
    let message = '';
    let success = true;

    if (action === 'write_cell') {
      const cell = params.cell || 'A1';
      let value: any = params.value ?? '';
      const str = String(value).trim();
      if (str !== '' && /^-?\d+(?:\.\d+)?$/.test(str)) {
        value = str.includes('.') ? parseFloat(str) : parseInt(str, 10);
      }
      message = excel.writeCell(cell, value);
    } else if (action === 'read_cell') {
      message = excel.readCell(params.cell || 'A1');
    } else if (action === 'clear_range') {
      message = excel.clearRange(params.start, params.end);
    } else if (action === 'clear_cell') {
      if ('start_cell' in params) {
        message = excel.clearRange(params.start_cell, params.end_cell);
      } else {
        message = excel.clearCell(params.cell || 'A1');
      }
    } else if (action === 'format_bold') {
      if ('start_cell' in params) {
        message = excel.formatRange(params.start_cell, params.end_cell, { bold: true });
      } else {
        message = excel.formatCell(params.cell || 'A1', { bold: true });
      }
    } else if (action === 'format_italic') {
      message = excel.formatCell(params.cell || 'A1', { italic: true });
    } else if (action === 'format_color') {
      message = excel.formatCell(params.cell || 'A1', { bg_color: params.bg_color || 'FFFF00' });
    } else if (action === 'format_currency') {
      if ('start_cell' in params) {
        message = excel.formatRange(params.start_cell, params.end_cell);
        const start = params.start_cell;
        const end = params.end_cell;
        excel.formatAsCurrency(start);
        void end;
        message = 'Formatted range as currency';
      } else {
        message = excel.formatAsCurrency(params.cell || 'A1');
      }
    } else if (action === 'insert_row') {
      message = excel.insertRow(params.row || 1, params.count || 1);
    } else if (action === 'delete_row') {
      message = excel.deleteRow(params.row || 1, params.count || 1);
    } else if (action === 'insert_column') {
      message = excel.insertColumn(params.column || 'A', params.count || 1);
    } else if (action === 'delete_column') {
      message = excel.deleteColumn(params.column || 'A', params.count || 1);
    } else if (['sum', 'average', 'max', 'min'].includes(action)) {
      const start = params.start || 'A1';
      const end = params.end || 'A10';
      let resultCell = params.result || params.result_cell;
      if (!resultCell) {
        const endRow = parseInt((/\d+/.exec(end) || ['10'])[0], 10);
        const col = (/[A-Za-z]+/.exec(end) || ['A'])[0];
        resultCell = `${col}${endRow + 1}`;
      }
      if (action === 'sum') message = excel.sumRange(resultCell, start, end);
      else if (action === 'average') message = excel.averageRange(resultCell, start, end);
      else if (action === 'max') message = excel.maxRange(resultCell, start, end);
      else message = excel.minRange(resultCell, start, end);
    } else if (action === 'sum_row') {
      message = excel.sumRow(params.row || 1);
    } else if (action === 'sum_column') {
      message = excel.sumColumn(params.column || 'A');
    } else if (action === 'average_row') {
      message = excel.averageRow(params.row || 1);
    } else if (action === 'average_column') {
      message = excel.averageColumn(params.column || 'A');
    } else if (action === 'format_column') {
      const column = params.column || 'A';
      if (params.bg_color) message = excel.formatColumn(column, { bg_color: params.bg_color });
      else if (params.bold) message = excel.formatColumn(column, { bold: true });
      else message = excel.formatColumn(column);
    } else if (action === 'formula') {
      message = excel.insertFormula(params.cell || 'A1', params.formula || '');
    } else if (action === 'chart_bar' || action === 'chart_pie' || action === 'chart_line') {
      const dataRange = params.data_range || `${params.start || 'A1'}:${params.end || 'B10'}`;
      if (action === 'chart_bar') message = excel.createBarChart(dataRange, params.title || 'Bar Chart');
      else if (action === 'chart_pie') message = excel.createPieChart(dataRange, params.title || 'Pie Chart');
      else message = excel.createLineChart(dataRange, params.title || 'Line Chart');
    } else if (action === 'sort') {
      message = excel.sortColumn(params.column || 'A', params.ascending !== false);
    } else if (action === 'filter') {
      message = excel.filterData(params.column || 'A', params.value || '');
    } else if (action === 'create_sheet') {
      message = excel.createSheet(params.name || 'NewSheet');
    } else if (action === 'delete_sheet') {
      message = excel.deleteSheet(params.name || '');
    } else if (action === 'rename_sheet') {
      message = excel.renameSheet(params.old_name || '', params.new_name || '');
    } else if (action === 'switch_sheet') {
      message = excel.switchSheet(params.name || '');
    } else if (action === 'list_sheets') {
      message = excel.listSheets();
    } else if (action === 'merge_cells') {
      message = excel.mergeCells(params.start || 'A1', params.end || 'A2');
    } else if (action === 'border') {
      if ('start' in params) message = excel.addBorderRange(params.start, params.end);
      else message = excel.addBorder(params.cell || 'A1');
    } else if (action === 'sample_data') {
      const dataType = params.type || 'sales';
      const ws = excel.activeSheet;
      let hasData = false;
      const mRow = ws.actualRowCount || 0;
      const mCol = ws.actualColumnCount || 0;
      for (let r = 1; r <= mRow && !hasData; r++) {
        for (let c = 1; c <= mCol && !hasData; c++) {
          if (unwrapCellValue(ws.getCell(r, c).value) !== null) hasData = true;
        }
      }
      if (hasData) {
        const base = `Sample ${dataType}`;
        let name = base;
        let i = 2;
        while (excel.workbook.worksheets.some((s) => s.name === name)) {
          name = `${base} ${i++}`;
        }
        excel.createSheet(name);
        excel.switchSheet(name);
      }
      message = excel.createSampleData(dataType);
    } else if (action === 'save') {
      if (params.filename) {
        let savePath = path.join(OUTPUT_FOLDER, sanitizeFilename(params.filename));
        if (!savePath.endsWith('.xlsx')) savePath += '.xlsx';
        message = await excel.saveWorkbook(savePath);
      } else {
        await persist(excel);
        message = 'Saved the current workbook.';
      }
    } else if (action === 'new_workbook') {
      message = excel.createNewWorkbook();
    } else if (action === 'help') {
      message = nlpEngine.getHelpText();
    } else if (action === 'copy_cell') {
      message = excel.copyCell(params.source || 'A1', params.destination || 'B1');
    } else if (action === 'find') {
      message = excel.findValue(params.value || '');
    } else if (action === 'replace') {
      message = excel.replaceValue(params.search || '', params.replace || '');
    } else if (action === 'count_column') {
      message = excel.countColumn(params.column || 'A');
    } else if (action === 'max_column') {
      message = excel.maxColumn(params.column || 'A');
    } else if (action === 'min_column') {
      message = excel.minColumn(params.column || 'A');
    } else if (action === 'auto_fit') {
      message = excel.autoFitColumns();
    } else if (action === 'clear_sheet') {
      message = excel.clearSheet();
    } else if (action === 'freeze') {
      const row = params.row || 2;
      message = excel.freezePanes(row ? `A${row}` : 'A2');
    } else if (action === 'unfreeze') {
      message = excel.unfreezePanes();
    } else if (action === 'unknown') {
      message = params.message || "I couldn't understand that command. Say 'help' for available commands.";
      success = false;
    } else {
      message = `Action '${action}' is not yet implemented.`;
      success = false;
    }

    return { success: success && !message.toLowerCase().startsWith('error'), message };
  } catch (e: any) {
    return { success: false, message: `Error executing action: ${e?.message || String(e)}` };
  }
}

app.get('/', (_req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.post('/api/session', (_req, res) =>
  withLock(async () => {
    await getExcelInstance();
    res.json({
      success: true,
      session_id: 'local-workspace',
      history: loadHistory(),
      ai_configured: gemini.enabled(),
      message: 'Session created successfully',
    });
  })
);

app.post('/api/command', (req, res) =>
  withLock(async () => {
    try {
      const data = req.body || {};
      const command = String(data.command || '').trim();
      if (!command) {
        return res.json({ success: false, message: 'No command provided' });
      }

      const excel = await getExcelInstance();
      const low = command.toLowerCase().replace(/^[ .!?]+|[ .!?]+$/g, '');
      const pending = excel.pendingAction;
      excel.pendingAction = null;

      let chartRows: any[][] | null = null;
      let result: any = null;
      let engine = 'offline';
      let aiNotice = '';
      let interpretation: any = null;

      const yesWords = new Set(['yes', 'confirm', 'go ahead', 'do it', 'okay', 'ok']);
      const noWords = new Set(['no', 'cancel', 'stop', 'never mind']);

      if (pending && yesWords.has(low)) {
        interpretation = pending;
      } else if (pending && noWords.has(low)) {
        result = { success: true, message: 'Cancelled. Nothing changed.', query_only: true };
      }

      let action = 'query';
      let params: Record<string, any> = {};

      if (!pending || (!yesWords.has(low) && !noWords.has(low))) {
        if (['undo', 'undo last change', 'go back one step', 'redo', 'redo last change'].includes(low)) {
          result = await undoRedo(excel, low.startsWith('redo'));
          await persist(excel);
        } else {
          if (gemini.enabled()) {
            let rawPlan: any = null;
            let plannerOk = false;
            try {
              rawPlan = await gemini.planner(excel, command);
              plannerOk = true;
            } catch (err: any) {
              console.warn('Gemini planner unavailable:', err?.message || err);
              aiNotice = 'AI connection unavailable. Trying a built-in command. ';
              engine = 'offline';
            }

            if (plannerOk) {
              try {
                const plan = gemini.validate(excel, rawPlan);
                engine = 'gemini';
                if (plan.action === 'undo' || plan.action === 'redo') {
                  result = await undoRedo(excel, plan.action === 'redo');
                  await persist(excel);
                } else if (plan.action === 'offline') {
                  result = {
                    success: false,
                    message: 'Please describe the sheet, cells, and result you want so I can choose a supported operation.',
                    query_only: true,
                  };
                } else {
                  result = gemini.resolve(excel, plan);
                  if (result === null) {
                    interpretation = plan;
                  }
                }
              } catch (err: any) {
                console.warn('Gemini plan validation error:', err?.message || err);
                engine = 'gemini';
                result = {
                  success: false,
                  message: 'I could not safely interpret that request. Which cells or columns should I use, and what result do you want?',
                  query_only: true,
                };
              }
            }
          } else {
            aiNotice = 'Flexible English understanding needs GEMINI_API_KEY in .env. ';
          }

          if (result === null && !interpretation) {
            interpretation = extra(excel, command);
          }
          if (result === null && !interpretation) {
            result = extraQuery(excel, command) || answer(excel, command);
            if (!result) {
              const spoken = getReader(excel).tryHandle(command);
              if (spoken !== null) {
                result = { success: true, message: spoken, query_only: true };
              } else {
                interpretation = shortcut(command) || nlpEngine.interpretCommand(command);
              }
            }
          }
        }
      }

      if (interpretation) {
        action = interpretation.action;
        params = interpretation.params || {};
        const destructiveGemini = new Set(['write_cell', 'copy_cell', 'sum', 'average', 'max', 'min', 'clear_range']);
        const destructiveAll = new Set(['clear_cell', 'clear_sheet', 'delete_sheet', 'delete_row', 'delete_column', 'new_workbook', 'replace', 'sample_data', 'merge_cells', 'filter']);
        const destructive = (engine === 'gemini' && destructiveGemini.has(action)) || destructiveAll.has(action);

        if (destructive && interpretation !== pending) {
          excel.pendingAction = interpretation;
          result = {
            success: true,
            message: `You requested ${command}. This may replace or remove data. Proposed operation: ${action}, ${JSON.stringify(params)}. Say or type yes to confirm, or no to cancel.`,
            query_only: true,
          };
          action = 'confirmation';
        } else {
          const readonlyActions = new Set(['read_cell', 'read_range', 'find', 'list_sheets', 'help', 'unknown', 'count_column', 'max_column', 'min_column', 'save', 'switch_sheet']);
          const readonly = readonlyActions.has(action);
          const before = readonly ? null : await snapshot(excel);
          result = await executeAction(excel, action, params);
          if (result.success) {
            try {
              if (before !== null || action === 'switch_sheet') {
                await persist(excel);
              }
            } catch (err) {
              if (before !== null) await restoreSnapshot(excel, before);
              throw err;
            }
            if (before !== null) remember(excel, before);
            excel.searchContext = null;
            if (['switch_sheet', 'rename_sheet', 'new_workbook', 'delete_sheet'].includes(action)) {
              excel._reader = null;
            }
            if (action.startsWith('chart_')) {
              chartRows = chartData(excel, params);
              result.message += '. ' + excel.chartSummary;
            }
          } else if (before !== null) {
            await restoreSnapshot(excel, before);
          }
        }
      }

      if (data.accessible && result?.success) {
        result.message = addResultValue(excel, result.message);
      }

      result.message = aiNotice + result.message;
      excel.geminiHistory.push({ user: command.slice(0, 1000), assistant: result.message.slice(0, 1000) });
      excel.geminiHistory = excel.geminiHistory.slice(-8);

      try {
        recordHistory({
          command: command.slice(0, 1000),
          response: result.message.slice(0, 2000),
          success: result.success,
          timestamp: new Date().toISOString(),
        });
      } catch (err) {
        console.error('Could not save command history', err);
      }

      const page = parseInt(String(req.query.page || '1'), 10) || 1;
      const preview = worksheetPage(excel, page);
      if (result.query_data !== undefined && result.query_data !== null) {
        preview.data_preview = result.query_data;
      }

      return res.json({
        success: result.success,
        message: result.message,
        action,
        engine,
        params,
        ...preview,
        query_only: Boolean(result.query_only),
        query_data: result.query_data ?? null,
        sheet_info: excel.getSheetInfo(),
        audio: null,
        chart_data: chartRows,
        file_path: excel.getFilePath(),
      });
    } catch (e: any) {
      return res.json({ success: false, message: `Error processing command: ${e?.message || String(e)}` });
    }
  })
);

app.post('/api/upload', upload.single('file'), (req, res) =>
  withLock(async () => {
    try {
      const file = req.file;
      if (!file) {
        return res.json({ success: false, message: 'No file provided' });
      }
      if (!file.originalname) {
        return res.json({ success: false, message: 'No file selected' });
      }
      if (!allowedFile(file.originalname)) {
        try { fs.unlinkSync(file.path); } catch {}
        return res.json({ success: false, message: 'Invalid file type' });
      }

      const targetName = sanitizeFilename(file.originalname);
      const targetPath = path.join(UPLOAD_FOLDER, targetName);
      fs.renameSync(file.path, targetPath);

      const excel = await getExcelInstance();
      const before = await snapshot(excel);
      const result = await excel.loadWorkbook(targetPath);
      if (result.startsWith('Error')) {
        return res.json({ success: false, message: result });
      }
      excel.searchContext = null;
      excel._reader = null;
      excel.pendingAction = null;
      excel.geminiHistory = [];
      try {
        await persist(excel);
      } catch (err) {
        await restoreSnapshot(excel, before);
        throw err;
      }
      remember(excel, before);

      return res.json({
        success: true,
        message: result,
        ...worksheetPage(excel),
        sheet_info: excel.getSheetInfo(),
      });
    } catch (e: any) {
      return res.json({ success: false, message: e?.message || String(e) });
    }
  })
);

app.get('/api/download', (_req, res) =>
  withLock(async () => {
    try {
      const excel = await getExcelInstance();
      const snap = await snapshot(excel);
      const downloadName = path.basename(excel.getFilePath() || 'workbook.xlsx');
      res.setHeader('Content-Disposition', `attachment; filename="${downloadName}"`);
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      res.send(snap.buffer);
    } catch (e: any) {
      res.json({ success: false, message: e?.message || String(e) });
    }
  })
);

app.get('/api/preview', (req, res) =>
  withLock(async () => {
    try {
      const excel = await getExcelInstance();
      const page = parseInt(String(req.query.page || '1'), 10) || 1;
      res.json({
        success: true,
        ...worksheetPage(excel, page),
        sheet_info: excel.getSheetInfo(),
      });
    } catch (e: any) {
      res.json({ success: false, message: e?.message || String(e) });
    }
  })
);

app.post('/api/speak', (_req, res) => {
  res.json({ success: false, message: 'Text-to-speech handled by browser speech synthesis' });
});

app.post('/api/v2s/transcribe', audioUpload.single('audio'), async (req, res) => {
  const audio = req.file;
  if (!audio) {
    return res.status(400).json({ success: false, message: 'Please provide an audio recording.' });
  }
  try {
    const transcript = await gemini.transcribeAudioBuffer(audio.buffer, audio.mimetype);
    return res.json({ success: true, transcript, record: extract(transcript) });
  } catch (exc: any) {
    return res.status(422).json({ success: false, message: exc?.message || String(exc) });
  }
});

app.post('/api/v2s/extract', (req, res) => {
  const transcript = cleanText(req.body?.text || '');
  if (!transcript) {
    return res.status(400).json({ success: false, message: 'Enter or dictate some text.' });
  }
  return res.json({ success: true, transcript, record: extract(transcript) });
});

app.post('/api/v2s/save', (req, res) =>
  withLock(async () => {
    const [record, errors] = validateV2s(req.body?.record || {});
    if (Object.keys(errors).length > 0) {
      return res.status(422).json({
        success: false,
        message: 'Correct the highlighted fields before saving.',
        errors,
      });
    }
    try {
      const excel = await getExcelInstance();
      const before = await snapshot(excel);
      let row: number;
      try {
        row = appendRecord(excel, record);
        await persist(excel);
      } catch (err) {
        await restoreSnapshot(excel, before);
        throw err;
      }
      excel.searchContext = null;
      remember(excel, before);
      return res.json({
        success: true,
        row,
        message: `Record saved to Voice2Sheet Records, row ${row}.`,
        record,
      });
    } catch (err) {
      console.error('Could not save record', err);
      return res.status(500).json({ success: false, message: 'Could not save record. Check server logs.' });
    }
  })
);

app.get('/api/v2s/export.csv', (_req, res) =>
  withLock(async () => {
    const excel = await getExcelInstance();
    const buf = csvBytes(excel);
    res.setHeader('Content-Type', 'text/csv; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="voice2sheet_powerbi.csv"');
    res.send(buf);
  })
);

app.get('/api/v2s/summary', (_req, res) =>
  withLock(async () => {
    const excel = await getExcelInstance();
    const sheet = excel.workbook.worksheets.find((s) => s.name === 'Voice2Sheet Records');
    if (!sheet) {
      return res.json({ success: true, message: 'There are no saved Voice2Sheet records yet.', count: 0 });
    }
    const count = Math.max(0, getMaxRow(sheet) - 1);
    return res.json({
      success: true,
      count,
      message: `The Voice2Sheet Records sheet contains ${count} saved records.`,
    });
  })
);

app.get('/api/health', (_req, res) => {
  res.json({
    status: 'healthy',
    gemini_configured: gemini.enabled(),
    message: 'Voice-Controlled Excel Assistant is running',
  });
});

const PORT = Number(process.env.PORT) || 3000;
app.listen(PORT, '0.0.0.0', () => {
  console.log(`Voice2Sheet AI server running on http://0.0.0.0:${PORT}`);
});
