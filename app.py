"""
Voice-Controlled Excel Assistant
Main Flask Application
"""
import os
import re
import json
import base64
import tempfile
from datetime import datetime, timezone
from flask import Flask, render_template, request, jsonify, send_file, session
from flask_cors import CORS
from werkzeug.utils import secure_filename

from config import Config
from excel_automation import ExcelAutomation
from nlp_engine import NLPEngine
from speech_handler import get_speech_handler
from accessibility import AccessibleReader
from voice2sheet_pipeline import clean_text, extract, validate
from whisper_handler import transcribe_audio
from structured_data import append_record
from powerbi_integration import csv_bytes
from io import BytesIO
from conversation import answer, shortcut
from upgrade import snapshot, restore_snapshot, remember, undo_redo, extra, query as extra_query, chart_data
from persistence import restore, persist, load_history, record_history
import gemini_engine as gemini
from threading import RLock
from functools import wraps
workspace_lock = RLock()
def serialized(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        with workspace_lock: return fn(*args, **kwargs)
    return wrapped

# Initialize Flask app
app = Flask(__name__)
app.config['SECRET_KEY'] = Config.SECRET_KEY
app.config['UPLOAD_FOLDER'] = Config.UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = Config.MAX_CONTENT_LENGTH
CORS(app)

# Initialize folders
Config.init_folders()

# Store active Excel instances (in production, use Redis or similar)
excel_instances = {}
nlp_engine = NLPEngine()
speech_handler = get_speech_handler()


def get_excel_instance(session_id: str) -> ExcelAutomation:
    """Get or create Excel instance for a session."""
    session_id = "local-workspace"
    if session_id not in excel_instances:
        excel = restore(ExcelAutomation())
        excel.gemini_history = [
            {'user': item.get('command', ''), 'assistant': item.get('response', '')}
            for item in reversed(load_history()[:8]) if isinstance(item, dict)
        ]
        excel_instances[session_id] = excel
    return excel_instances[session_id]


def get_reader(excel: ExcelAutomation) -> AccessibleReader:
    """Get the screen-reader style helper bound to this Excel instance."""
    reader = getattr(excel, '_reader', None)
    if reader is None:
        reader = AccessibleReader(excel)
        excel._reader = reader
    return reader


def add_result_value(excel: ExcelAutomation, message: str) -> str:
    """For blind users: when a formula was written to a cell, also say its value.

    Backend messages such as "Added SUM formula in B7 ..." describe what was
    done but not the answer, which is what a person who cannot see the sheet
    actually needs to hear.
    """
    import re
    m = re.search(r'\b(?:in|at)(?: cell)? ([A-Z]{1,2}\d+)\b', message)
    if not m or 'formula' not in message.lower():
        return message
    try:
        value = excel.active_sheet[m.group(1)].value
        if isinstance(value, str) and value.startswith('='):
            value = excel._calculate_formula(value)
        if value is None:
            return message
        if isinstance(value, float):
            value = f'{value:.2f}'.rstrip('0').rstrip('.')
        return f"{message}. The result is {value}"
    except Exception:
        return message


def worksheet_page(excel, page=1):
    total = excel.active_sheet.max_row
    columns = excel.active_sheet.max_column
    page_size = max(1, min(100, 10000 // columns))
    pages = max(1, (total + page_size - 1) // page_size)
    page = max(1, min(page, pages))
    start = (page - 1) * page_size + 1
    rows = excel.get_data_preview(page_size, start)
    import math
    rows = [[None if isinstance(value, float) and not math.isfinite(value) else value
             for value in row] for row in rows]
    return {'data_preview': rows, 'page': page, 'pages': pages,
            'start_row': start, 'total_rows': total, 'total_columns': columns}


def allowed_file(filename: str) -> bool:
    """Check if file extension is allowed."""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in Config.ALLOWED_EXTENSIONS


@app.route('/')
def index():
    """Render the main application page."""
    return render_template('index.html')


@app.route('/api/session', methods=['POST'])
@serialized
def create_session():
    """Create a new session and return session ID."""
    session_id = "local-workspace"
    get_excel_instance(session_id)
    
    return jsonify({
        'success': True,
        'session_id': session_id,
        'history': load_history(),
        'ai_configured': gemini.enabled(),
        'message': 'Session created successfully'
    })


@app.route('/api/command', methods=['POST'])
@serialized
def process_command():
    """Process a voice/text command."""
    try:
        data = request.get_json()
        command = data.get('command', '').strip()
        session_id = data.get('session_id', 'default')
        
        if not command:
            return jsonify({
                'success': False,
                'message': 'No command provided'
            })
        
        # Get Excel instance
        excel = get_excel_instance(session_id)
        
        # Keep explicit confirmation replies tied to the pending operation.
        low = command.casefold().strip(' .!?')
        pending = getattr(excel, 'pending_action', None)
        excel.pending_action = None
        chart_rows = None
        result = None
        engine = "offline"
        ai_notice = ""
        if pending and low in ('yes','confirm','go ahead','do it','okay','ok'):
            interpretation = pending
        elif pending and low in ('no','cancel','stop','never mind'):
            interpretation = None
            result = {'success':True,'message':'Cancelled. Nothing changed.','query_only':True}
        else:
            interpretation = None
            result = None
        action, params = 'query', {}
        if not pending or low not in ('yes','confirm','go ahead','do it','okay','ok','no','cancel','stop','never mind'):
            if low in ('undo','undo last change','go back one step','redo','redo last change'):
                result = undo_redo(excel, low.startswith('redo'))
                persist(excel)
            else:
                if gemini.enabled():
                    try:
                        # Interpret the complete request before any keyword-based handler.
                        plan = gemini.validate(excel, gemini.planner(excel, command))
                        engine = "gemini"
                        if plan['action'] in ('undo', 'redo'):
                            result = undo_redo(excel, plan['action'] == 'redo')
                            persist(excel)
                        elif plan['action'] == 'offline':
                            result = {
                                'success': False,
                                'message': 'Please describe the sheet, cells, and result you want so I can choose a supported operation.',
                                'query_only': True,
                            }
                        else:
                            result = gemini.resolve(excel, plan)
                            if result is None:
                                interpretation = plan
                    except (OSError, TimeoutError):
                        ai_notice = "AI connection unavailable. Trying a built-in command. "
                        engine = "offline"
                    except (ValueError, KeyError, IndexError, TypeError):
                        engine = "gemini"
                        result = {
                            'success': False,
                            'message': 'I could not safely interpret that request. Which cells or columns should I use, and what result do you want?',
                            'query_only': True,
                        }
                else:
                    ai_notice = "Flexible English understanding needs GEMINI_API_KEY in .env. "
                if result is None and not interpretation:
                    interpretation = extra(excel, command)
                if result is None and not interpretation:
                    result = extra_query(excel, command) or answer(excel, command)
                    if not result:
                        spoken = get_reader(excel).try_handle(command)
                        if spoken is not None: result = {'success':True,'message':spoken,'query_only':True}
                        else: interpretation = shortcut(command) or nlp_engine.interpret_command(command)
        if interpretation:
            action, params = interpretation.get('action'), interpretation.get('params', {})
            destructive = (engine == 'gemini' and action in {'write_cell','copy_cell','sum','average','max','min','clear_range'}) or action in {'clear_cell','clear_sheet','delete_sheet','delete_row','delete_column','new_workbook','replace','sample_data','merge_cells','filter'}
            if destructive and interpretation is not pending:
                excel.pending_action = interpretation
                result = {'success':True,'message':f'You requested {command}. This may replace or remove data. Proposed operation: {action}, {params}. Say or type yes to confirm, or no to cancel.','query_only':True}
                action = 'confirmation'
            else:
                readonly = action in {'read_cell','read_range','find','list_sheets','help','unknown','count_column','max_column','min_column','save','switch_sheet'}
                before = None if readonly else snapshot(excel)
                result = execute_action(excel, action, params)
                if result['success']:
                    try:
                        if before is not None or action == 'switch_sheet':
                            persist(excel)
                    except Exception:
                        if before is not None:
                            restore_snapshot(excel, before)
                        raise
                    if before is not None:
                        remember(excel, before)
                    excel.search_context = None
                    if action in ("switch_sheet", "rename_sheet", "new_workbook", "delete_sheet"):
                        excel._reader = None
                    if action.startswith('chart_'):
                        chart_rows = chart_data(excel,params)
                        result['message'] += '. '+excel.chart_summary
                elif before is not None: restore_snapshot(excel,before)
        # Blind users need the computed answer spoken, not just "formula added"
        if data.get('accessible') and result['success']:
            result['message'] = add_result_value(excel, result['message'])

        result['message'] = ai_notice + result['message']
        history = getattr(excel, 'gemini_history', [])
        history.append({'user':command[:1000], 'assistant':result['message'][:1000]})
        excel.gemini_history = history[-8:]
        try:
            record_history({'command': command[:1000], 'response': result['message'][:2000],
                            'success': result['success'], 'timestamp': datetime.now(timezone.utc).isoformat()})
        except OSError:
            app.logger.exception('Could not save command history')
        # Generate audio feedback if requested
        audio_data = None
        if data.get('voice_feedback', False):
            audio_data = speech_handler.text_to_speech_base64(result['message'])
        
        preview = worksheet_page(excel, request.args.get('page', 1, type=int))
        if result.get('query_data') is not None:
            preview['data_preview'] = result['query_data']
        sheet_info = excel.get_sheet_info()

        return jsonify({
            'success': result['success'],
            'message': result['message'],
            'action': action,
            'engine': engine,
            'params': params,
            **preview,
            'query_only': result.get('query_only', False),
            'query_data': result.get('query_data'),
            'sheet_info': sheet_info,
            'audio': audio_data,
            'chart_data': chart_rows,
            'file_path': excel.get_file_path()
        })
    
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'Error processing command: {str(e)}'
        })


def execute_action(excel: ExcelAutomation, action: str, params: dict) -> dict:
    """Execute an Excel action based on interpreted command."""
    try:
        message = ""
        success = True
        
        if action == 'write_cell':
            cell = params.get('cell', 'A1')
            value = params.get('value', '')
            # Try to convert to number if possible
            try:
                if '.' in str(value):
                    value = float(value)
                else:
                    value = int(value)
            except (ValueError, TypeError):
                pass
            message = excel.write_cell(cell, value)
        
        elif action == 'read_cell':
            cell = params.get('cell', 'A1')
            message = excel.read_cell(cell)
        
        elif action == 'clear_range':
            message = excel.clear_range(params['start'], params['end'])

        elif action == 'clear_cell':
            if 'start_cell' in params:
                message = excel.clear_range(params['start_cell'], params['end_cell'])
            else:
                message = excel.clear_cell(params.get('cell', 'A1'))
        
        elif action == 'format_bold':
            if 'start_cell' in params:
                message = excel.format_range(params['start_cell'], params['end_cell'], bold=True)
            else:
                message = excel.format_cell(params.get('cell', 'A1'), bold=True)
        
        elif action == 'format_italic':
            message = excel.format_cell(params.get('cell', 'A1'), italic=True)
        
        elif action == 'format_color':
            cell = params.get('cell', 'A1')
            color = params.get('bg_color', 'FFFF00')
            message = excel.format_cell(cell, bg_color=color)
        
        elif action == 'format_currency':
            if 'start_cell' in params:
                for row in excel.active_sheet[params['start_cell']:params['end_cell']]:
                    for cell in row:
                        excel.format_as_currency(cell.coordinate)
                message = f"Formatted range as currency"
            else:
                message = excel.format_as_currency(params.get('cell', 'A1'))
        
        elif action == 'insert_row':
            row = params.get('row', 1)
            count = params.get('count', 1)
            message = excel.insert_row(row, count)
        
        elif action == 'delete_row':
            row = params.get('row', 1)
            count = params.get('count', 1)
            message = excel.delete_row(row, count)
        
        elif action == 'insert_column':
            column = params.get('column', 'A')
            count = params.get('count', 1)
            message = excel.insert_column(column, count)
        
        elif action == 'delete_column':
            column = params.get('column', 'A')
            count = params.get('count', 1)
            message = excel.delete_column(column, count)
        
        elif action == 'sum':
            start = params.get('start', 'A1')
            end = params.get('end', 'A10')
            result_cell = params.get('result', params.get('result_cell'))
            
            # Auto-determine result cell if not provided
            if not result_cell:
                import re
                end_row = int(re.findall(r'\d+', end)[0])
                col = re.findall(r'[A-Za-z]+', end)[0]
                result_cell = f"{col}{end_row + 1}"
            
            message = excel.sum_range(result_cell, start, end)
        
        elif action == 'sum_row':
            row = params.get('row', 1)
            message = excel.sum_row(row)
        
        elif action == 'sum_column':
            column = params.get('column', 'A')
            message = excel.sum_column(column)
        
        elif action == 'average_row':
            row = params.get('row', 1)
            message = excel.average_row(row)
        
        elif action == 'average_column':
            column = params.get('column', 'A')
            message = excel.average_column(column)
        
        elif action == 'format_column':
            column = params.get('column', 'A')
            bg_color = params.get('bg_color')
            bold = params.get('bold', False)
            if bg_color:
                message = excel.format_column(column, bg_color=bg_color)
            elif bold:
                message = excel.format_column(column, bold=True)
            else:
                message = excel.format_column(column)
        
        elif action == 'average':
            start = params.get('start', 'A1')
            end = params.get('end', 'A10')
            result_cell = params.get('result', params.get('result_cell'))
            
            if not result_cell:
                import re
                end_row = int(re.findall(r'\d+', end)[0])
                col = re.findall(r'[A-Za-z]+', end)[0]
                result_cell = f"{col}{end_row + 1}"
            
            message = excel.average_range(result_cell, start, end)
        
        elif action == 'max':
            start = params.get('start', 'A1')
            end = params.get('end', 'A10')
            result_cell = params.get('result', params.get('result_cell'))
            
            if not result_cell:
                import re
                end_row = int(re.findall(r'\d+', end)[0])
                col = re.findall(r'[A-Za-z]+', end)[0]
                result_cell = f"{col}{end_row + 1}"
            
            message = excel.max_range(result_cell, start, end)
        
        elif action == 'min':
            start = params.get('start', 'A1')
            end = params.get('end', 'A10')
            result_cell = params.get('result', params.get('result_cell'))
            
            if not result_cell:
                import re
                end_row = int(re.findall(r'\d+', end)[0])
                col = re.findall(r'[A-Za-z]+', end)[0]
                result_cell = f"{col}{end_row + 1}"
            
            message = excel.min_range(result_cell, start, end)
        
        elif action == 'formula':
            cell = params.get('cell', 'A1')
            formula = params.get('formula', '')
            message = excel.insert_formula(cell, formula)
        
        elif action == 'chart_bar':
            data_range = f"{params.get('start', 'A1')}:{params.get('end', 'B10')}"
            if 'data_range' in params:
                data_range = params['data_range']
            title = params.get('title', 'Bar Chart')
            message = excel.create_bar_chart(data_range, title)
        
        elif action == 'chart_pie':
            data_range = f"{params.get('start', 'A1')}:{params.get('end', 'B10')}"
            if 'data_range' in params:
                data_range = params['data_range']
            title = params.get('title', 'Pie Chart')
            message = excel.create_pie_chart(data_range, title)
        
        elif action == 'chart_line':
            data_range = f"{params.get('start', 'A1')}:{params.get('end', 'B10')}"
            if 'data_range' in params:
                data_range = params['data_range']
            title = params.get('title', 'Line Chart')
            message = excel.create_line_chart(data_range, title)
        
        elif action == 'sort':
            column = params.get('column', 'A')
            ascending = params.get('ascending', True)
            message = excel.sort_column(column, ascending)
        
        elif action == 'filter':
            column = params.get('column', 'A')
            value = params.get('value', '')
            message = excel.filter_data(column, value)
        
        elif action == 'create_sheet':
            name = params.get('name', 'NewSheet')
            message = excel.create_sheet(name)
        
        elif action == 'delete_sheet':
            name = params.get('name', '')
            message = 'Error: cannot delete the last sheet' if len(excel.workbook.sheetnames)==1 else excel.delete_sheet(name)
        
        elif action == 'rename_sheet':
            old_name = params.get('old_name', '')
            new_name = params.get('new_name', '')
            message = excel.rename_sheet(old_name, new_name)
        
        elif action == 'switch_sheet':
            name = params.get('name', '')
            message = excel.switch_sheet(name)
        
        elif action == 'list_sheets':
            message = excel.list_sheets()
        
        elif action == 'merge_cells':
            start = params.get('start', 'A1')
            end = params.get('end', 'A2')
            message = excel.merge_cells(start, end)
        
        elif action == 'border':
            if 'start' in params:
                message = excel.add_border_range(params['start'], params['end'])
            else:
                message = excel.add_border(params.get('cell', 'A1'))
        
        elif action == 'sample_data':
            data_type = params.get('type', 'sales')
            if any(c.value is not None for row in excel.active_sheet.iter_rows() for c in row):
                base = 'Sample '+data_type
                name = base
                i = 2
                while name in excel.workbook.sheetnames:
                    name = f'{base} {i}'; i += 1
                excel.create_sheet(name)
                excel.switch_sheet(name)
            message = excel.create_sample_data(data_type)
        
        elif action == 'save':
            filename = params.get('filename')
            if filename:
                save_path = os.path.join(Config.OUTPUT_FOLDER, secure_filename(filename))
                if not save_path.endswith('.xlsx'):
                    save_path += '.xlsx'
                message = excel.save_workbook(save_path)
            else:
                persist(excel)
                message = 'Saved the current workbook.'
        
        elif action == 'new_workbook':
            message = excel.create_new_workbook()
        
        elif action == 'help':
            message = nlp_engine.get_help_text()
        
        elif action == 'copy_cell':
            source = params.get('source', 'A1')
            destination = params.get('destination', 'B1')
            message = excel.copy_cell(source, destination)
        
        elif action == 'find':
            value = params.get('value', '')
            message = excel.find_value(value)
        
        elif action == 'replace':
            search = params.get('search', '')
            replace = params.get('replace', '')
            message = excel.replace_value(search, replace)
        
        elif action == 'count_column':
            column = params.get('column', 'A')
            message = excel.count_column(column)
        
        elif action == 'max_column':
            column = params.get('column', 'A')
            message = excel.max_column(column)
        
        elif action == 'min_column':
            column = params.get('column', 'A')
            message = excel.min_column(column)
        
        elif action == 'auto_fit':
            message = excel.auto_fit_columns()
        
        elif action == 'clear_sheet':
            message = excel.clear_sheet()
        
        elif action == 'freeze':
            row = params.get('row', 2)
            cell = f"A{row}" if row else "A2"
            message = excel.freeze_panes(cell)
        
        elif action == 'unfreeze':
            message = excel.unfreeze_panes()
        
        elif action == 'unknown':
            message = params.get('message', "I couldn't understand that command. Say 'help' for available commands.")
            success = False
        
        else:
            message = f"Action '{action}' is not yet implemented."
            success = False
        
        return {'success': success and not message.lower().startswith('error'), 'message': message}
    
    except Exception as e:
        return {'success': False, 'message': f'Error executing action: {str(e)}'}


@app.route('/api/upload', methods=['POST'])
@serialized
def upload_file():
    """Handle file upload."""
    try:
        if 'file' not in request.files:
            return jsonify({'success': False, 'message': 'No file provided'})
        
        file = request.files['file']
        session_id = request.form.get('session_id', 'default')
        
        if file.filename == '':
            return jsonify({'success': False, 'message': 'No file selected'})
        
        if file and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            filepath = os.path.join(Config.UPLOAD_FOLDER, filename)
            file.save(filepath)
            
            # Load the file into Excel instance
            excel = get_excel_instance(session_id)
            before = snapshot(excel)
            result = excel.load_workbook(filepath)
            if result.startswith("Error"):
                return jsonify(success=False, message=result)
            excel.search_context = None
            excel._reader = None
            excel.pending_action = None
            excel.gemini_history = []
            try:
                persist(excel)
            except Exception:
                restore_snapshot(excel, before)
                raise
            remember(excel, before)
            
            return jsonify({
                'success': True,
                'message': result,
                **worksheet_page(excel),
                'sheet_info': excel.get_sheet_info()
            })
        
        return jsonify({'success': False, 'message': 'Invalid file type'})
    
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})


@app.route('/api/download', methods=['GET'])
@serialized
def download_file():
    """Download the current workbook."""
    try:
        session_id = request.args.get('session_id', 'default')
        excel = get_excel_instance(session_id)
        
        # Save the current workbook
        content = BytesIO(snapshot(excel))
        file_path = excel.get_file_path() or 'workbook.xlsx'
        
        return send_file(content, as_attachment=True,
                         download_name=os.path.basename(file_path))
    
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})


@app.route('/api/preview', methods=['GET'])
@serialized
def get_preview():
    """Get current data preview."""
    try:
        session_id = request.args.get('session_id', 'default')
        excel = get_excel_instance(session_id)
        
        return jsonify({
            'success': True,
            **worksheet_page(excel, request.args.get('page', 1, type=int)),
            'sheet_info': excel.get_sheet_info()
        })
    
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})


@app.route('/api/speak', methods=['POST'])
def text_to_speech():
    """Convert text to speech."""
    try:
        data = request.get_json()
        text = data.get('text', '')
        
        if not text:
            return jsonify({'success': False, 'message': 'No text provided'})
        
        audio_base64 = speech_handler.text_to_speech_base64(text)
        
        if audio_base64:
            return jsonify({
                'success': True,
                'audio': audio_base64
            })
        else:
            return jsonify({
                'success': False,
                'message': 'Text-to-speech not available'
            })
    
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})



# Voice2Sheet: independent endpoints; existing command and accessibility routes stay intact.
@app.route('/api/v2s/transcribe', methods=['POST'])
def v2s_transcribe():
    audio = request.files.get('audio')
    if audio is None:
        return jsonify(success=False, message='Please provide an audio recording.'), 400
    try:
        transcript = transcribe_audio(audio)
        return jsonify(success=True, transcript=transcript, record=extract(transcript))
    except (RuntimeError, ValueError, OSError) as exc:
        return jsonify(success=False, message=str(exc)), 422

@app.route('/api/v2s/extract', methods=['POST'])
def v2s_extract():
    data = request.get_json(silent=True) or {}
    transcript = clean_text(data.get('text', ''))
    if not transcript:
        return jsonify(success=False, message='Enter or dictate some text.'), 400
    return jsonify(success=True, transcript=transcript, record=extract(transcript))

@app.route('/api/v2s/save', methods=['POST'])
@serialized
def v2s_save():
    data = request.get_json(silent=True) or {}
    record, errors = validate(data.get('record') or {})
    if errors:
        return jsonify(success=False, message='Correct the highlighted fields before saving.', errors=errors), 422
    session_id = str(data.get('session_id') or 'default')[:100]
    try:
        excel = get_excel_instance(session_id)
        before = snapshot(excel)
        try:
            row = append_record(excel, record)
            persist(excel)
        except Exception:
            restore_snapshot(excel, before)
            raise
        excel.search_context = None
        remember(excel, before)
        return jsonify(success=True, row=row, message=f'Record saved to Voice2Sheet Records, row {row}.', record=record)
    except Exception:
        app.logger.exception('Could not save record')
        return jsonify(success=False, message='Could not save record. Check server logs.'), 500

@app.route('/api/v2s/export.csv', methods=['GET'])
@serialized
def v2s_export():
    excel = get_excel_instance(str(request.args.get('session_id') or 'default')[:100])
    return send_file(BytesIO(csv_bytes(excel)), mimetype='text/csv', as_attachment=True, download_name='voice2sheet_powerbi.csv')

@app.route('/api/v2s/summary', methods=['GET'])
@serialized
def v2s_summary():
    excel = get_excel_instance(str(request.args.get('session_id') or 'default')[:100])
    if 'Voice2Sheet Records' not in excel.workbook:
        return jsonify(success=True, message='There are no saved Voice2Sheet records yet.', count=0)
    sheet = excel.workbook['Voice2Sheet Records']
    count = max(0, sheet.max_row-1)
    return jsonify(success=True, count=count, message=f'The Voice2Sheet Records sheet contains {count} saved records.')

@app.route('/api/health', methods=['GET'])
def health_check():
    """Health check endpoint."""
    return jsonify({
        'status': 'healthy',
        'gemini_configured': gemini.enabled(),
        'message': 'Voice-Controlled Excel Assistant is running'
    })


if __name__ == '__main__':
    print("\n" + "="*60)
    print("🎤 Voice-Controlled Excel Assistant")
    print("="*60)
    print("Starting server on http://localhost:5000")
    print("Open your browser and navigate to the URL above")
    print("="*60 + "\n")
    
    app.run(debug=Config.DEBUG, host='127.0.0.1', port=5000)

