import hashlib
import json
import math
import os
import sqlite3
import tempfile
import uuid
from datetime import date, datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path

import gradio as gr
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import fundlens_app as ai
import fundlens_exit_v2 as exit_ai

FOLDER = Path(__file__).resolve().parent
DB_FILE = FOLDER / 'fundlens.db'
BACKUP_FILE = FOLDER / 'fundlens_before_db_app.db'
REPORT_FILE = FOLDER / 'fundlens_database_report.xlsx'
COLUMNS = ['ID', 'Position', 'Option', 'Asset', 'Strike', 'Expiry', 'Entry', 'Quantity', 'Status', 'Exit']


def database(readonly=False):
    if not DB_FILE.exists():
        raise ValueError('Database not found. Run fundlens_db_setup.py first.')
    mode = 'ro' if readonly else 'rw'
    connection = sqlite3.connect(DB_FILE.resolve().as_uri() + '?mode=' + mode, uri=True, timeout=10)
    connection.row_factory = sqlite3.Row
    return connection


def backup_once():
    if BACKUP_FILE.exists():
        return
    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(dir=FOLDER, suffix='.db', delete=False) as tmp:
            tmp_path = tmp.name
        source = database(readonly=True)
        destination = sqlite3.connect(tmp_path)
        try:
            source.backup(destination)
        finally:
            destination.close()
            source.close()
        os.replace(tmp_path, BACKUP_FILE)
        tmp_path = None
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.unlink(tmp_path)


def setup_tables(connection):
    connection.execute('CREATE TABLE IF NOT EXISTS fundlens_requests (token TEXT PRIMARY KEY, trade_id INTEGER NOT NULL)')
    connection.execute('''CREATE TABLE IF NOT EXISTS fundlens_events (
        id INTEGER PRIMARY KEY, trade_id INTEGER NOT NULL,
        event TEXT NOT NULL, at_utc TEXT NOT NULL)''')


def now_utc():
    return datetime.now(timezone.utc).isoformat(timespec='seconds')


def decimal_number(value, label, allow_zero=False, optional=False):
    if value is None or str(value).strip() == '':
        if optional:
            return None
        raise ValueError(f'{label} is required.')
    try:
        result = Decimal(str(value).strip())
        if not result.is_finite() or result < 0 or (not allow_zero and result == 0):
            raise ValueError
        if not math.isfinite(float(result)):
            raise ValueError
        return result
    except (InvalidOperation, ValueError, OverflowError):
        raise ValueError(f'{label} must be a valid non-negative number.' if allow_zero else f'{label} must be a valid positive number.')


def quantity_number(value):
    value = decimal_number(value, 'Quantity', optional=True)
    if value is None:
        return None
    if value != value.to_integral_value() or value > 9223372036854775807:
        raise ValueError('Quantity must be a whole number within the allowed range.')
    return int(value)


def load_trades(status_filter):
    try:
        conn = database(readonly=True)
        try:
            sql = 'SELECT id, position, option_type, asset, strike, expiry, entry_premium, quantity, status, exit_premium FROM trades'
            if status_filter in ('open', 'closed', 'unverified'):
                rows = conn.execute(sql + ' WHERE status = ? ORDER BY id', (status_filter,)).fetchall()
            else:
                rows = conn.execute(sql + ' ORDER BY id').fetchall()
            return [[str(v) if v is not None else '' for v in row] for row in rows], f'{len(rows)} trade(s) shown from the database.'
        finally:
            conn.close()
    except Exception as error:
        return [], f'Could not read the database: {error}'


def read_entry(sentence):
    result = ai.interpret_trade(sentence)
    token = str(uuid.uuid4()) if result[-1] else None
    return (*result, token)


def save_entry(sentence, position, option, asset, strike, expiry, premium, quantity, review, token):
    if not review or not token or (sentence or '').strip() != review:
        return 'Read and review the current entry first.', review, token
    try:
        if position not in ('long', 'short') or option not in ('call', 'put'):
            raise ValueError('Select a position and option type.')
        asset = (asset or '').strip()
        if not asset:
            raise ValueError('Enter the company or index.')
        strike_num = decimal_number(strike, 'Strike')
        premium_num = decimal_number(premium, 'Entry premium')
        qty = quantity_number(quantity)
        expiry_text = (expiry or '').strip()
        if expiry_text:
            try:
                expiry_text = date.fromisoformat(expiry_text).isoformat()
            except ValueError:
                raise ValueError('Enter expiry as YYYY-MM-DD.')
        backup_once()
        conn = database()
        try:
            conn.execute('BEGIN IMMEDIATE')
            setup_tables(conn)
            prior = conn.execute('SELECT trade_id FROM fundlens_requests WHERE token = ?', (token,)).fetchone()
            if prior:
                conn.rollback()
                return f'This entry was already saved as ID {prior[0]}.', None, None
            source_row = conn.execute("SELECT COALESCE(MAX(source_row), 0) + 1 FROM trades WHERE source_sheet = ?", ('App entries',)).fetchone()[0]
            cur = conn.execute('''INSERT INTO trades
                (position, option_type, asset, strike, expiry, entry_premium, quantity, status, exit_premium, original_sentence, source_status, source_sheet, source_row)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)''',
                (position, option, asset, str(strike_num), expiry_text or None, str(premium_num), qty, 'open', None, review, None, 'App entries', source_row))
            trade_id = cur.lastrowid
            conn.execute('INSERT INTO fundlens_requests(token, trade_id) VALUES (?, ?)', (token, trade_id))
            conn.execute('INSERT INTO fundlens_events(trade_id, event, at_utc) VALUES (?, ?, ?)', (trade_id, 'entry', now_utc()))
            conn.commit()
            return f'Entry saved to database as ID {trade_id}. Refresh the table to see it.', None, None
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()
    except Exception as error:
        return f'Entry was not saved: {error}', review, token


def signature(row):
    return hashlib.sha256(json.dumps(dict(row), sort_keys=True, default=str).encode('utf-8')).hexdigest()


def list_candidates():
    try:
        conn = database(readonly=True)
        try:
            rows = conn.execute("SELECT id, position, option_type, asset, strike, expiry, entry_premium, quantity, status, exit_premium FROM trades WHERE status IN ('open','unverified') ORDER BY id").fetchall()
            choices, snapshots = [], {}
            for row in rows:
                key = str(row['id'])
                qty = row['quantity'] if row['quantity'] is not None else 'not given'
                label = f"ID {key} | {row['status']} | {row['position']} {row['asset']} {row['strike']} {row['option_type']} | entry {row['entry_premium']} | expiry {row['expiry'] or 'not given'} | qty {qty}"
                choices.append((label, key))
                snapshots[key] = signature(row)
            return gr.update(choices=choices, value=None), snapshots, f'{len(choices)} candidate(s). Unverified entries require checking.'
        finally:
            conn.close()
    except Exception as error:
        return gr.update(choices=[], value=None), {}, f'Could not load trades: {error}'


def close_trade(key, price, confirm, snapshots):
    if not key or not snapshots or key not in snapshots:
        return 'Refresh and select a trade first.', snapshots, gr.update()
    if not confirm:
        return 'Confirm the correct trade and full exit first.', snapshots, gr.update()
    try:
        exit_num = decimal_number(price, 'Exit premium', allow_zero=True)
        backup_once()
        conn = database()
        try:
            conn.execute('BEGIN IMMEDIATE')
            setup_tables(conn)
            row = conn.execute('SELECT id, position, option_type, asset, strike, expiry, entry_premium, quantity, status, exit_premium FROM trades WHERE id = ?', (key,)).fetchone()
            if row is None or signature(row) != snapshots[key] or row['status'] not in ('open', 'unverified'):
                conn.rollback()
                return 'Trade changed or is closed. Refresh and choose again.', {}, gr.update(choices=[], value=None)
            if row['position'] not in ('long', 'short'):
                raise ValueError('Position is invalid.')
            entry_price = decimal_number(row['entry_premium'], 'Entry premium')
            qty = quantity_number(row['quantity'])
            conn.execute("UPDATE trades SET status = 'closed', exit_premium = ? WHERE id = ?", (str(exit_num), key))
            conn.execute('INSERT INTO fundlens_events(trade_id, event, at_utc) VALUES (?, ?, ?)', (key, 'full exit', now_utc()))
            conn.commit()
            if qty is None:
                message = 'Exit saved. Quantity is missing, so P&L is unavailable.'
            else:
                pnl = (exit_num - entry_price) * qty if row['position'] == 'long' else (entry_price - exit_num) * qty
                message = f'Exit saved. Gross P&L: {pnl} (before costs).'
            return message, {}, gr.update(choices=[], value=None)
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()
    except Exception as error:
        return f'Exit was not saved: {error}', snapshots, gr.update()


def read_exit_message(message):
    price, status = exit_ai.read_exit(message)
    return price, status, False, gr.update(value=None)


EDIT_BACKUP_FILE = FOLDER / 'fundlens_before_first_edit.db'
EDIT_COLUMNS = 'id, position, option_type, asset, strike, expiry, entry_premium, quantity, status, exit_premium'


def backup_before_first_edit():
    """Preserve a snapshot before the first correction in this version."""
    if EDIT_BACKUP_FILE.exists():
        return
    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(dir=FOLDER, suffix='.db', delete=False) as tmp:
            tmp_path = tmp.name
        source = database(readonly=True)
        destination = sqlite3.connect(tmp_path)
        try:
            source.backup(destination)
        finally:
            destination.close()
            source.close()
        os.replace(tmp_path, EDIT_BACKUP_FILE)
        tmp_path = None
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.unlink(tmp_path)


def list_edit_trades():
    try:
        conn = database(readonly=True)
        try:
            rows = conn.execute('SELECT ' + EDIT_COLUMNS + ' FROM trades ORDER BY id').fetchall()
            choices, snapshots = [], {}
            for row in rows:
                key = str(row['id'])
                qty = row['quantity'] if row['quantity'] is not None else 'not given'
                label = (f"ID {key} | {row['status']} | {row['position']} "
                         f"{row['asset']} {row['strike']} {row['option_type']} | "
                         f"entry {row['entry_premium']} | qty {qty}")
                choices.append((label, key))
                snapshots[key] = signature(row)
            return gr.update(choices=choices, value=None), snapshots, f'{len(choices)} trade(s) available. Select one and load it.'
        finally:
            conn.close()
    except Exception as error:
        return gr.update(choices=[], value=None), {}, f'Could not load trades: {error}'


def blank_edit(message):
    return (None, None, '', '', '', '', '', '', None, False, message)


def load_edit_trade(key, snapshots):
    if not key or not snapshots or key not in snapshots:
        return blank_edit('Refresh and select a trade first.')
    try:
        conn = database(readonly=True)
        try:
            row = conn.execute('SELECT ' + EDIT_COLUMNS + ' FROM trades WHERE id = ?', (key,)).fetchone()
            if row is None or signature(row) != snapshots[key]:
                return blank_edit('Trade changed since refresh. Refresh and select it again.')
            exit_value = row['exit_premium'] if row['exit_premium'] is not None else 'not provided'
            summary = f"Current status: {row['status']} | Exit premium: {exit_value}. These do not change here."
            quantity = '' if row['quantity'] is None else str(row['quantity'])
            return (row['position'], row['option_type'], row['asset'], row['strike'],
                    row['expiry'] or '', row['entry_premium'], quantity, summary,
                    snapshots[key], False, 'Loaded. Make corrections and confirm before saving.')
        finally:
            conn.close()
    except Exception as error:
        return blank_edit(f'Could not load trade: {error}')


def save_edit_trade(key, position, option, asset, strike, expiry, premium, quantity, confirm, reviewed_signature):
    if not key or not reviewed_signature:
        return 'Refresh, select and load a trade first.', reviewed_signature, gr.update(), confirm
    if not confirm:
        return 'Confirm that you reviewed this correction.', reviewed_signature, gr.update(), False
    try:
        if position not in ('long', 'short') or option not in ('call', 'put'):
            raise ValueError('Select a position and option type.')
        asset = (asset or '').strip()
        if not asset:
            raise ValueError('Enter the company or index.')
        strike_num = decimal_number(strike, 'Strike')
        premium_num = decimal_number(premium, 'Entry premium')
        qty = quantity_number(quantity)
        expiry_text = (expiry or '').strip()
        if expiry_text:
            try:
                expiry_text = date.fromisoformat(expiry_text).isoformat()
            except ValueError:
                raise ValueError('Enter expiry as YYYY-MM-DD.')
        backup_before_first_edit()
        conn = database()
        try:
            conn.execute('BEGIN IMMEDIATE')
            setup_tables(conn)
            row = conn.execute('SELECT ' + EDIT_COLUMNS + ' FROM trades WHERE id = ?', (key,)).fetchone()
            if row is None or signature(row) != reviewed_signature:
                conn.rollback()
                return 'Trade changed since loading. Refresh and load it again.', None, gr.update(value=None), False
            before = dict(row)
            conn.execute("""UPDATE trades SET position = ?, option_type = ?, asset = ?, strike = ?,
                            expiry = ?, entry_premium = ?, quantity = ? WHERE id = ?""",
                         (position, option, asset, str(strike_num), expiry_text or None,
                          str(premium_num), qty, key))
            after = dict(conn.execute('SELECT ' + EDIT_COLUMNS + ' FROM trades WHERE id = ?', (key,)).fetchone())
            conn.execute("""CREATE TABLE IF NOT EXISTS fundlens_edits (
                id INTEGER PRIMARY KEY, trade_id INTEGER NOT NULL, at_utc TEXT NOT NULL,
                before_json TEXT NOT NULL, after_json TEXT NOT NULL)""")
            timestamp = now_utc()
            conn.execute('INSERT INTO fundlens_edits(trade_id, at_utc, before_json, after_json) VALUES (?, ?, ?, ?)',
                         (key, timestamp, json.dumps(before, default=str), json.dumps(after, default=str)))
            conn.execute('INSERT INTO fundlens_events(trade_id, event, at_utc) VALUES (?, ?, ?)',
                         (key, 'entry details corrected', timestamp))
            conn.commit()
            return f'Trade ID {key} corrected. Refresh the database table and export a new Excel report if needed.', None, gr.update(value=None), False
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()
    except Exception as error:
        return f'Correction was not saved: {error}', reviewed_signature, gr.update(), False


def safe_text(value):
    text = str(value)
    return "'" + text if text.lstrip().startswith(('=', '+', '-', '@')) else text


def export_report():
    tmp_path = None
    try:
        conn = database(readonly=True)
        try:
            rows = conn.execute('SELECT id, position, option_type, asset, strike, expiry, entry_premium, quantity, status, exit_premium, original_sentence FROM trades ORDER BY id').fetchall()
        finally:
            conn.close()
        wb = Workbook()
        sheet = wb.active
        sheet.title = 'Trades'
        sheet.append(['ID', 'Position', 'Option', 'Asset', 'Strike', 'Expiry', 'Entry Premium', 'Quantity', 'Status', 'Exit Premium', 'Gross P&L', 'Original Message'])
        for i, row in enumerate(rows, 2):
            strike = decimal_number(row['strike'], 'Strike')
            premium = decimal_number(row['entry_premium'], 'Entry premium')
            qty = quantity_number(row['quantity'])
            exit_value = decimal_number(row['exit_premium'], 'Exit premium', allow_zero=True, optional=True)
            sheet.append([row['id'], row['position'], row['option_type'], safe_text(row['asset']), float(strike), row['expiry'], float(premium), qty, row['status'], float(exit_value) if exit_value is not None else None,
                f'=IF(OR(G{i}="",H{i}="",J{i}="",I{i}<>"closed"),"",IF(B{i}="long",(J{i}-G{i})*H{i},IF(B{i}="short",(G{i}-J{i})*H{i},"")))', safe_text(row['original_sentence'] or '')])
        for cell in sheet[1]:
            cell.fill = PatternFill('solid', fgColor='17365D')
            cell.font = Font(bold=True, color='FFFFFF')
        for col, width in enumerate([8, 13, 12, 18, 14, 16, 18, 14, 15, 18, 18, 45], 1):
            sheet.column_dimensions[get_column_letter(col)].width = width
        sheet.freeze_panes = 'A2'
        sheet.auto_filter.ref = f'A1:L{max(2, len(rows)+1)}'
        green = PatternFill('solid', fgColor='C6EFCE')
        red = PatternFill('solid', fgColor='FFC7CE')
        yellow = PatternFill('solid', fgColor='FFF2CC')
        sheet.conditional_formatting.add('K2:K1048576', CellIsRule(operator='greaterThan', formula=['0'], fill=green))
        sheet.conditional_formatting.add('K2:K1048576', CellIsRule(operator='lessThan', formula=['0'], fill=red))
        sheet.conditional_formatting.add('F2:F1048576', FormulaRule(formula=['AND($D2<>"",F2="")'], fill=yellow))
        sheet.conditional_formatting.add('H2:H1048576', FormulaRule(formula=['AND($D2<>"",H2="")'], fill=yellow))
        if hasattr(wb, 'calculation'):
            wb.calculation.fullCalcOnLoad = True
            wb.calculation.forceFullCalc = True
        with tempfile.NamedTemporaryFile(dir=FOLDER, suffix='.xlsx', delete=False) as temp:
            tmp_path = temp.name
        wb.save(tmp_path)
        wb.close()
        os.replace(tmp_path, REPORT_FILE)
        tmp_path = None
        return f'Excel report saved: {REPORT_FILE}. It is a separate export and does not sync back.'
    except Exception as error:
        return f'Could not export the report: {error}'
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.unlink(tmp_path)


def build_app():
    with gr.Blocks(title='FundLens Database App') as app:
        gr.Markdown('# FundLens Database App\nTest-data version. SQLite is the main record; the Excel report is a separate export. Verify AI results. Full exits only.')
        gr.Markdown('### 1. Read and save an entry')
        review = gr.State(value=None)
        token = gr.State(value=None)
        sentence = gr.Textbox(label='Entry message', lines=2, placeholder='long Nifty 25000 call 120')
        read_btn = gr.Button('Read entry', variant='primary')
        with gr.Row():
            position = gr.Dropdown(['long','short'], label='Position')
            option = gr.Dropdown(['call','put'], label='Option type')
        asset = gr.Textbox(label='Company or index')
        with gr.Row():
            strike = gr.Textbox(label='Strike')
            expiry = gr.Textbox(label='Expiry (optional)', placeholder='YYYY-MM-DD')
        with gr.Row():
            premium = gr.Textbox(label='Entry premium per unit')
            quantity = gr.Textbox(label='Quantity in units (optional)')
        total = gr.Textbox(label='Total premium', value='Total premium: waiting for quantity.', interactive=False)
        save_btn = gr.Button('Save reviewed entry to database')
        entry_status = gr.Textbox(label='Entry status', interactive=False)
        read_btn.click(read_entry, [sentence], [position, option, asset, strike, expiry, premium, quantity, entry_status, review, token])
        premium.change(ai.calculate_total, [premium, quantity], [total])
        quantity.change(ai.calculate_total, [premium, quantity], [total])
        save_btn.click(save_entry, [sentence, position, option, asset, strike, expiry, premium, quantity, review, token], [entry_status, review, token])
        gr.Markdown('### 2. View database')
        status_filter = gr.Dropdown(['all','open','closed','unverified'], value='all', label='Filter')
        view_btn = gr.Button('Show database trades')
        table = gr.Dataframe(headers=COLUMNS, datatype=['str'] * len(COLUMNS), interactive=False, label='Trades')
        table_status = gr.Textbox(label='Database status', interactive=False)
        view_btn.click(load_trades, [status_filter], [table, table_status])
        gr.Markdown('### 3. Record a full exit\nSelect the correct trade and verify the exit premium. Unverified imports are not automatically confirmed open.')
        exit_message = gr.Textbox(label='Exit message (optional)', lines=2, placeholder='out Nifty 25000 call at 140')
        read_exit_btn = gr.Button('Read exit message')
        interpretation = gr.Textbox(label='AI interpretation — verify', interactive=False)
        snapshots = gr.State(value={})
        refresh = gr.Button('Refresh trades available for exit')
        selected = gr.Dropdown(choices=[], label='Trade to close')
        exit_price = gr.Textbox(label='Exit premium per unit')
        confirm = gr.Checkbox(label='I checked the correct trade and price and confirm a full exit')
        close_btn = gr.Button('Save exit to database')
        exit_status = gr.Textbox(label='Exit status', interactive=False)
        read_exit_btn.click(read_exit_message, [exit_message], [exit_price, interpretation, confirm, selected])
        exit_message.change(lambda: False, inputs=[], outputs=[confirm])
        refresh.click(list_candidates, inputs=[], outputs=[selected, snapshots, exit_status])
        selected.change(lambda: False, inputs=[], outputs=[confirm])
        exit_price.change(lambda: False, inputs=[], outputs=[confirm])
        close_btn.click(close_trade, [selected, exit_price, confirm, snapshots], [exit_status, snapshots, selected])
        gr.Markdown('### 4. Export a formatted Excel report\nExport overwrites only fundlens_database_report.xlsx. Edits to the report do not update the database.')
        export_btn = gr.Button('Export database to Excel')
        export_status = gr.Textbox(label='Export status', interactive=False)
        export_btn.click(export_report, inputs=[], outputs=[export_status])

        gr.Markdown('### 5. Correct a saved trade')
        gr.Markdown('Refresh, select and load a trade. Change the entry details and confirm. Status and exit premium are not changed here; a new report is needed to reflect the correction.')
        edit_snapshots = gr.State(value={})
        edit_signature = gr.State(value=None)
        edit_refresh = gr.Button('Refresh trades for correction')
        edit_selected = gr.Dropdown(choices=[], label='Select trade to correct')
        edit_load = gr.Button('Load selected trade')
        with gr.Row():
            edit_position = gr.Dropdown(['long', 'short'], label='Position')
            edit_option = gr.Dropdown(['call', 'put'], label='Option type')
        edit_asset = gr.Textbox(label='Company or index')
        with gr.Row():
            edit_strike = gr.Textbox(label='Strike')
            edit_expiry = gr.Textbox(label='Expiry (optional)', placeholder='YYYY-MM-DD')
        with gr.Row():
            edit_premium = gr.Textbox(label='Entry premium per unit')
            edit_quantity = gr.Textbox(label='Quantity in units (optional)')
        edit_info = gr.Textbox(label='Current status and exit', interactive=False)
        edit_confirm = gr.Checkbox(label='I reviewed these corrections for the selected trade')
        edit_save = gr.Button('Save correction to database')
        edit_status = gr.Textbox(label='Correction status', interactive=False)
        edit_refresh.click(list_edit_trades, inputs=[], outputs=[edit_selected, edit_snapshots, edit_status])
        edit_load.click(load_edit_trade, inputs=[edit_selected, edit_snapshots], outputs=[edit_position, edit_option, edit_asset, edit_strike, edit_expiry, edit_premium, edit_quantity, edit_info, edit_signature, edit_confirm, edit_status])
        for component in (edit_selected, edit_position, edit_option, edit_asset, edit_strike, edit_expiry, edit_premium, edit_quantity):
            component.change(lambda: False, inputs=[], outputs=[edit_confirm])
        edit_save.click(save_edit_trade, inputs=[edit_selected, edit_position, edit_option, edit_asset, edit_strike, edit_expiry, edit_premium, edit_quantity, edit_confirm, edit_signature], outputs=[edit_status, edit_signature, edit_selected, edit_confirm])
    return app

if __name__ == '__main__':
    build_app().launch()
