"""Allan Aircraft RePt report. Python 3.10+; pip install -r requirements.txt."""
from __future__ import annotations

import argparse
import json
import math
import os
from pathlib import Path
import queue
import re
import ctypes
import smtplib
import ssl
from email.message import EmailMessage
import tempfile
import threading
import time
from collections import deque
from datetime import date, datetime

HEADERS = ['Part Number', 'Stock', 'Order', 'Dmnd', 'Last Tx', 'Net Inv',
           'RePt', 'KC', 'hyperlink', 'Pending Date', 'Notes', 'Comp Cost',
           'Comp Cost Total']
RUN_LIMIT = 5
HEADERS += [f'Run {run}\n{field}'
            for run in range(1, RUN_LIMIT + 1)
            for field in ('Date', 'Quantity', 'Piece Cost')]
APP_DIR = Path(__file__).resolve().parent
CONFIG = APP_DIR / 'config.json'
EMAIL_FILE = Path(os.environ['LOCALAPPDATA']) / 'Allan Aircraft' / 'RePt' / 'email.dat'


def validate_email(enabled, recipients):
    if type(enabled) is not bool or not isinstance(recipients, dict):
        raise ValueError('Invalid email settings.')
    seen = set()
    for address, active in recipients.items():
        if (type(active) is not bool or len(address) > 254 or
                not re.fullmatch(r"[A-Za-z0-9_+'%-]+(?:\.[A-Za-z0-9_+'%-]+)*@(?:[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?\.)+[A-Za-z]{2,63}", address)):
            raise ValueError(f'Check the email address: {address}')
        if address.lower() in seen:
            raise ValueError(f'Already listed: {address}')
        seen.add(address.lower())


def windows_crypto(data, protect):
    """Use Windows DPAPI for the current Windows user."""
    class Blob(ctypes.Structure):
        _fields_ = [('size', ctypes.c_uint32), ('pointer', ctypes.c_void_p)]

    buffer = ctypes.create_string_buffer(data)
    source = Blob(len(data), ctypes.addressof(buffer))
    result = Blob()
    api = ctypes.windll.crypt32
    transform = api.CryptProtectData if protect else api.CryptUnprotectData
    if not transform(ctypes.byref(source), None, None, None, None, 1, ctypes.byref(result)):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(result.pointer, result.size)
    finally:
        ctypes.windll.kernel32.LocalFree(ctypes.c_void_p(result.pointer))


def check_settings(enabled, recipients, sender, password):
    validate_email(enabled, recipients)
    if sender:
        validate_email(False, {sender: True})
    if password and (not sender or not re.fullmatch('[A-Za-z0-9]{16}', password)):
        raise ValueError('Enter a Gmail address and a 16-character Google app password.')
    if enabled and not password:
        raise ValueError('Set up your Gmail address and Google app password first.')


def load_email():
    if not EMAIL_FILE.exists():
        return False, {}, '', ''
    data = json.loads(windows_crypto(EMAIL_FILE.read_bytes(), False))
    values = data['enabled'], data['recipients'], data['sender'], data['password']
    check_settings(*values)
    return values


def save_email(enabled, recipients, sender, password):
    check_settings(enabled, recipients, sender, password)
    data = dict(enabled=enabled, recipients=recipients, sender=sender, password=password)
    encrypted = windows_crypto(json.dumps(data).encode(), True)
    EMAIL_FILE.parent.mkdir(parents=True, exist_ok=True)
    fd, name = tempfile.mkstemp(dir=EMAIL_FILE.parent)
    try:
        with os.fdopen(fd, 'wb') as tmp:
            tmp.write(encrypted)
        os.replace(name, EMAIL_FILE)
    finally:
        Path(name).unlink(missing_ok=True)


def email_report(output, summary, enabled, recipients, sender, password):
    if not enabled:
        return 'Automatic email is off.'
    addresses = [address for address, active in recipients.items() if active]
    if not addresses:
        return 'Email skipped. No active recipients.'
    message = EmailMessage()
    message['From'] = sender
    message['To'] = ', '.join(addresses)
    message['Subject'] = re.sub(r' (\d\d)-(\d\d)(?= |$)', r' \1:\2', output.stem)
    message.set_content(f'The reorder point report is attached.\n\n{summary}\nPlease verify incomplete quantities before ordering.')
    message.add_attachment(output.read_bytes(), maintype='application',
                           subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                           filename=output.name)
    send_gmail(message, sender, password, addresses)
    return f'Gmail accepted the report for {len(addresses)} recipient(s).'


def send_test_email(sender, password):
    check_settings(True, {}, sender, password)
    message = EmailMessage()
    message['From'] = message['To'] = sender
    message['Subject'] = 'RePt Report - Gmail test'
    message.set_content('Your RePt Report Gmail settings worked. This test went only to your sender address.')
    send_gmail(message, sender, password, [sender])


def send_gmail(message, sender, password, addresses):
    try:
        with smtplib.SMTP_SSL('smtp.gmail.com', 465, context=ssl.create_default_context(), timeout=60) as smtp:
            smtp.login(sender, password)
            refused = smtp.send_message(message, from_addr=sender, to_addrs=addresses)
    except smtplib.SMTPAuthenticationError:
        raise ValueError('Gmail rejected the sign-in. Check the address and Google app password.') from None
    if refused:
        raise RuntimeError(f'Gmail accepted {len(addresses)-len(refused)} recipient(s). Rejected: {", ".join(refused)}')


def number(value):
    # Numeric Excel cells only: exclude booleans, dates, numeric-looking text.
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return value if math.isfinite(value) else None
    return None


def valid_date(value, epoch):
    from openpyxl.utils.datetime import from_excel
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if number(value) is not None and value > 0:
        try:
            converted = from_excel(value, epoch)
            return converted.date() if isinstance(converted, datetime) else None
        except (ValueError, OverflowError):
            return None
    if isinstance(value, str):
        value = value.strip()
        try:
            return datetime.fromisoformat(value).date()
        except ValueError:
            pass
        for fmt in ('%m/%d/%Y', '%m/%d/%y', '%m-%d-%Y', '%m-%d-%y',
                    '%Y/%m/%d', '%d-%b-%Y', '%d-%b-%y'):
            try:
                return datetime.strptime(value, fmt).date()
            except ValueError:
                pass
    return None


def trailing_cost(value):
    if number(value) is not None:
        return value
    if not isinstance(value, str):
        return None
    match = re.search(r'(?<![\d.,])([-+]?(?:\d{1,3}(?:,\d{3})+|\d+)?\.\d+)\s*$', value)
    return number(float(match.group(1).replace(',', ''))) if match else None


def read_card(path, settings, issues):
    """One inventory card per file; first worksheet unless configured otherwise."""
    import openpyxl
    from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900
    book = None
    try:
        if path.suffix.lower() == '.xls':
            import xlrd
            book = xlrd.open_workbook(str(path), on_demand=True)
            sheet = (book.sheet_by_name(settings['sheet_name']) if settings.get('sheet_name')
                     else book.sheet_by_index(0))
            epoch = CALENDAR_MAC_1904 if book.datemode else CALENDAR_WINDOWS_1900

            def get(r, c):
                if r > sheet.nrows or c > sheet.ncols:
                    return None
                cell = sheet.cell(r - 1, c - 1)
                if cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    return bool(cell.value)
                if cell.ctype == xlrd.XL_CELL_ERROR:
                    return '#EXCEL_ERROR'
                return cell.value

            rows = lambda: ([get(r, c) for c in range(1, 13)]
                            for r in range(1, sheet.nrows + 1))
            rept = number(get(3, 11))
            order_raw, demand_raw = get(5, 11), get(4, 11)
            cost = trailing_cost(get(2, 1))
        else:
            book = openpyxl.load_workbook(path, read_only=True, data_only=True)
            sheet = book[settings['sheet_name']] if settings.get('sheet_name') else book.worksheets[0]
            epoch = book.epoch
            rept = number(sheet['K3'].value)
            order_raw, demand_raw = sheet['K5'].value, sheet['K4'].value
            cost = trailing_cost(sheet['A2'].value)
            rows = lambda: sheet.iter_rows(min_col=1, max_col=12, values_only=True)
        if not settings.get('include_all', False) and (rept is None or rept < 0):
            issues.append((str(path), 'SKIPPED', 'K3 is blank, negative, nonnumeric, or has no cached formula result.'))
            return None
        order, demand = number(order_raw), number(demand_raw)
        stock = last_date = pending_date = None
        runs = deque(maxlen=RUN_LIMIT)
        history_enabled = rept is not None and rept >= 0
        preceding_date = preceding_qty = None
        pending_found = False
        for row_number, row in enumerate(rows(), 1):
            stock_value = number(row[8])
            if stock_value is not None:
                stock = stock_value
            row_date = valid_date(row[0], epoch)
            if row_date is not None:
                last_date = row_date
            if history_enabled and isinstance(row[9], str) and re.search(r'\bTOTAL\b', row[9], re.I):
                runs.append(dict(cost=number(row[11]), date=preceding_date,
                                 qty=preceding_qty, row=row_number))
            # Anchor each TOTAL to the nearest numeric D quantity strictly above it.
            # Its A date must come from that same row, even when blank/invalid.
            row_qty = number(row[3])
            if row_qty is not None:
                preceding_date, preceding_qty = row_date, row_qty
            if order is not None and order >= 900000 and isinstance(row[1], str) and re.search(r'\bPENDING\b', row[1], re.I):
                pending_found = True
                pending_date = row_date  # Bottommost match wins even if its date is invalid.
        missing = [label for label, value in [('Stock (column I)', stock), ('Order (K5)', order), ('Dmnd (K4)', demand)] if value is None]
        if missing:
            issues.append((str(path), 'WARNING', 'Missing/invalid numeric value: ' + ', '.join(missing) + '. Net Inv left blank; review this card.'))
        if last_date is None:
            issues.append((str(path), 'WARNING', 'No valid date in column A.'))
        if cost is None:
            issues.append((str(path), 'WARNING', 'No trailing decimal cost found in A2.'))
        runs = list(reversed(runs))
        if history_enabled and not runs:
            issues.append((str(path), 'WARNING', 'No TOTAL row found in column J.'))
        for index, run in enumerate(runs, 1):
            prefix = f'Run {index} (TOTAL row {run["row"]}): '
            for field, message in (
                ('cost', 'Missing/invalid numeric piece cost in column L.'),
                ('date', 'Missing/invalid date in column A on the associated quantity row, or no quantity row found.'),
                ('qty', 'No numeric quantity found in column D above TOTAL.'),
            ):
                if run[field] is None:
                    issues.append((str(path), 'WARNING', prefix + message))
        latest = runs[0] if runs else dict(cost=None, date=None)
        if order is not None and order >= 900000 and (not pending_found or pending_date is None):
            issues.append((str(path), 'WARNING', 'No PENDING row found.' if not pending_found else 'Bottommost PENDING row has no valid date in A.'))
        part = path.stem
        net = None if missing else stock + order - demand
        group = 0 if net is not None and rept is not None and rept >= 0 and net <= rept else (1 if order is not None and order >= 900000 else 2)
        return dict(part=part, stock=stock, order=order, demand=demand, last_date=last_date,
                    net=net, rept=rept, kc='KC' if part.upper().startswith('KC') else '',
                    path=path.resolve(), pending=pending_date, group=group,
                    cost=cost, total=latest['cost'], total_date=latest['date'], runs=runs)
    finally:
        if book is not None:
            if hasattr(book, 'close'):
                book.close()
            elif hasattr(book, 'release_resources'):
                book.release_resources()


def build_report(directory, settings=None, progress=lambda message: None):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    settings = settings or {}
    directory = Path(directory).expanduser().resolve()
    if not directory.is_dir():
        raise ValueError('Select an existing directory.')
    output_dir = APP_DIR
    issues, records, candidates = [], [], []
    def walk_error(error):
        issues.append((str(error.filename), 'ERROR', str(error)))
    for root, dirs, files in os.walk(directory, onerror=walk_error, followlinks=False):
        dirs[:] = sorted(d for d in dirs if d.casefold() != 'rept reports' and not Path(root, d).is_symlink())
        for name in sorted(files):
            path = Path(root, name)
            if name.lower().startswith(('~$', 'rept_report_')) or re.fullmatch(
                    r'RePt Report \d{2}-\d{2}-\d{4} \d{2}-\d{2}(?: \(\d+\))?\.xlsx', name, re.I):
                continue
            if path.suffix.lower() in ('.xls', '.xlsx'):
                candidates.append(path)
    for count, path in enumerate(candidates, 1):
        progress(f'Reading {count:,} of {len(candidates):,}: {path.name}')
        try:
            record = read_card(path, settings, issues)
            if record:
                records.append(record)
        except Exception as error:
            issues.append((str(path), 'ERROR', f'{type(error).__name__}: {error}'))
    records.sort(key=lambda item: (item['group'], item['part'].casefold(), str(item['path']).casefold()))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'RePt Report'
    ws.append(HEADERS)
    for item in records:
        comp_total = (item['cost'] * item['stock']
                      if number(item['cost']) is not None and item['stock'] is not None else None)
        runs = item['runs'] + [dict(cost=None, qty=None, date=None)] * (RUN_LIMIT - len(item['runs']))
        history = [run[field] for run in runs for field in ('date', 'qty', 'cost')]
        ws.append([item['part'], item['stock'], item['order'], item['demand'], item['last_date'],
                   item['net'], item['rept'], item['kc'], item['path'].name, item['pending'], None,
                   item['cost'], comp_total] + history)
        r = ws.max_row
        for cell in ws[r]:
            cell.font = Font(name='Arial', size=10)
            if isinstance(cell.value, str):
                cell.data_type = 's'  # Filenames cannot become spreadsheet formulas.
            if item['group'] < 2:
                cell.fill = PatternFill('solid', fgColor='FFFF00' if item['group'] == 0 else '9DC3E6')
        ws.cell(r, 9).hyperlink = item['path'].as_uri()
        ws.cell(r, 9).font = Font(name='Arial', size=10, color='0563C1', underline='single')
        for c in (2, 3, 4, 6, 7, *range(15, len(HEADERS) + 1, 3)):
            ws.cell(r, c).number_format = '#,##0'
        for c in (12, 13, *range(16, len(HEADERS) + 1, 3)):
            ws.cell(r, c).number_format = '#,##0.00########'
        for c in (5, 10, *range(14, len(HEADERS) + 1, 3)):
            ws.cell(r, c).number_format = 'mm/dd/yy'
    for cell in ws[1]:
        cell.font = Font(name='Arial', size=10, bold=True)
        cell.fill = PatternFill('solid', fgColor='D9E1F2')
        cell.alignment = Alignment(vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 32
    widths = (30, 14, 14, 14, 14, 16, 14, 7, 38, 17, 32, 18, 22) + (12.33,) * (3 * RUN_LIMIT)
    for c, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = width
    run_border = Border(left=Side(style='thick', color='000000'))
    for row in ws.iter_rows(min_col=10, max_col=len(HEADERS)):
        for cell in row:
            cell.alignment = Alignment(horizontal='center', vertical='center',
                                       wrap_text=cell.row == 1)
            if cell.column in range(14, len(HEADERS) + 1, 3):
                cell.border = run_border
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(HEADERS))}{max(1, ws.max_row)}'
    ws.print_title_rows = '1:1'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    output_dir.mkdir(exist_ok=True)
    wb.properties.title = datetime.now().strftime('RePt Report %m-%d-%Y %H:%M')
    stem = wb.properties.title.replace(':', '-')
    summary = f'Files found: {len(candidates)} | Included: {len(records)} | Issues: {len(issues)}'
    # Write log first; no successful report is delivered without its diagnostics.
    index = 1
    while True:
        suffix = '' if index == 1 else f' ({index})'
        output = output_dir / f'{stem}{suffix}.xlsx'
        log = output.with_suffix('.log.txt')
        index += 1
        if output.exists():
            continue
        try:
            with log.open('x', encoding='utf-8') as review:
                review.write(summary + '\n\n' + '\n'.join(f'{level}\t{path}\t{message}' for path, level, message in issues))
            break
        except FileExistsError:
            continue
    fd, tmp = tempfile.mkstemp(suffix='.xlsx', dir=output_dir)
    os.close(fd)
    try:
        wb.save(tmp)
        os.replace(tmp, output)
    finally:
        wb.close()
        if os.path.exists(tmp):
            os.unlink(tmp)
    return output, log, summary


def load_settings():
    if not CONFIG.exists():
        return {}
    settings = json.loads(CONFIG.read_text(encoding='utf-8-sig'))
    if not isinstance(settings, dict):
        raise ValueError('config.json must contain a JSON object.')
    for key in ('default_directory', 'sheet_name'):
        if key in settings and not isinstance(settings[key], str):
            raise ValueError(f'{key} must be text in config.json.')
    return settings


def gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    root = tk.Tk()
    root.title('Allan Aircraft — RePt Report')
    root.geometry('740x390')
    try:
        settings = load_settings()
    except Exception as error:
        messagebox.showerror('Configuration error', str(error))
        root.destroy()
        return
    selected = tk.StringVar(value=os.path.expandvars(settings.get('default_directory') or 'J:\\'))
    try:
        enabled, recipients, sender, password = load_email()
    except Exception as error:
        enabled, recipients, sender, password = False, {}, '', ''
        messagebox.showwarning('Email disabled', f'Check {EMAIL_FILE} before saving new settings.\n{error}')
    status = tk.StringVar(value='Choose the inventory directory. All subfolders will be searched.')
    timing = tk.StringVar(value='Started: —   |   Elapsed: 00:00:00')
    frame = ttk.Frame(root, padding=18)
    frame.pack(fill='both', expand=True)
    ttk.Label(frame, text='Inventory directory').pack(anchor='w')
    entry = ttk.Entry(frame, textvariable=selected)
    entry.pack(fill='x', pady=8)
    include_all = tk.BooleanVar(value=False)
    include_all_box = ttk.Checkbutton(frame, text='Include all records', variable=include_all)
    include_all_box.pack(anchor='w', pady=(0, 10))
    email_row = ttk.Frame(frame)
    email_row.pack(fill='x', pady=(0, 14))
    email_status = tk.StringVar()
    def refresh_email():
        email_status.set(f"Automatic email {'ON' if enabled else 'off'}   |   {sum(recipients.values())} of {len(recipients)} active")

    def edit_email():
        nonlocal enabled, recipients, sender, password
        dialog = tk.Toplevel(root)
        dialog.title('Email recipients')
        dialog.transient(root)
        dialog.grab_set()
        panel = ttk.Frame(dialog, padding=16)
        panel.pack(fill='both', expand=True)
        ttk.Label(panel, text='Gmail sender address').pack(anchor='w')
        account = ttk.Entry(panel)
        account.insert(0, sender)
        account.pack(fill='x', pady=(2, 8))
        hint = ' (leave blank to keep saved password)' if password else ' (16 characters)'
        ttk.Label(panel, text='Google app password' + hint).pack(anchor='w')
        secret = ttk.Entry(panel, show='*')
        secret.pack(fill='x', pady=(2, 8))
        def open_passwords():
            import webbrowser
            webbrowser.open('https://myaccount.google.com/apppasswords')
        ttk.Button(panel, text='Create app password at Google…', command=open_passwords).pack(anchor='w', pady=(0, 12))
        auto = tk.BooleanVar(value=enabled)
        ttk.Checkbutton(panel, text='Automatically email each completed workbook', variable=auto).pack(anchor='w')
        ttk.Label(panel, text='Checked recipients appear in To. Uncheck to pause delivery.').pack(anchor='w', pady=(4, 14))
        row = ttk.Frame(panel)
        row.pack(fill='x')
        address = ttk.Entry(row)
        address.pack(side='left', fill='x', expand=True)
        canvas = tk.Canvas(panel, height=220, highlightthickness=0)
        scroll = ttk.Scrollbar(panel, command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        listing = ttk.Frame(canvas)
        window = canvas.create_window(0, 0, anchor='nw', window=listing)
        listing.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>', lambda e: canvas.itemconfigure(window, width=e.width))
        choices = {}
        def add_item(name, active):
            line = ttk.Frame(listing)
            line.pack(fill='x', pady=2)
            choices[name] = tk.BooleanVar(value=active)
            def remove():
                del choices[name]
                line.destroy()
            ttk.Button(line, text='Remove', command=remove).pack(side='right')
            ttk.Checkbutton(line, text=name, variable=choices[name]).pack(side='left')
        for name, active in recipients.items():
            add_item(name, active)
        def add(event=None):
            name = address.get().strip()
            try:
                if name in choices:
                    raise ValueError(f'Already listed: {name}')
                validate_email(False, dict.fromkeys([*choices, name], True))
            except ValueError as error:
                messagebox.showerror('Recipient', str(error), parent=dialog)
                return
            add_item(name, True)
            address.delete(0, 'end')
            dialog.update_idletasks()
            canvas.yview_moveto(1)
        address.bind('<Return>', add)
        ttk.Button(row, text='Add', command=add).pack(side='right')
        def credentials():
            current = account.get().strip()
            entered = ''.join(secret.get().split())
            if not entered and current.lower() == sender.lower():
                entered = password
            return current, entered

        def test_email():
            current, entered = credentials()
            results = queue.Queue()
            test_button.configure(state='disabled', text='Sending...')
            def worker():
                try:
                    send_test_email(current, entered)
                    results.put(None)
                except Exception as error:
                    results.put(str(error))
            def finish():
                if results.empty():
                    dialog.after(100, finish)
                    return
                error = results.get()
                test_button.configure(state='normal', text='Send Test Email')
                if error is not None:
                    messagebox.showerror('Gmail test failed', error, parent=dialog)
                else:
                    messagebox.showinfo('Gmail test', f'Gmail accepted the test. Check {current}.\nClick Save to keep any changes.', parent=dialog)
            threading.Thread(target=worker, daemon=True).start()
            dialog.after(100, finish)

        def save():
            nonlocal enabled, recipients, sender, password
            if address.get().strip():
                add()
                if address.get().strip():
                    return
            updated = {name: flag.get() for name, flag in choices.items()}
            try:
                new_sender, new_password = credentials()
                save_email(auto.get(), updated, new_sender, new_password)
            except Exception as error:
                messagebox.showerror('Could not save', str(error), parent=dialog)
                return
            enabled, recipients, sender, password = auto.get(), updated, new_sender, new_password
            refresh_email()
            dialog.destroy()
        actions = ttk.Frame(panel)
        actions.pack(side='bottom', fill='x', pady=(12, 0))
        test_button = ttk.Button(actions, text='Send Test Email', command=test_email)
        test_button.pack(side='left')
        ttk.Label(actions, text='To sender only').pack(side='left', padx=6)
        ttk.Button(actions, text='Save', command=save).pack(side='right')
        ttk.Button(actions, text='Cancel', command=dialog.destroy).pack(side='right')
        scroll.pack(side='right', fill='y')
        canvas.pack(fill='both', expand=True, pady=6)
        address.focus_set()
    email_button = ttk.Button(email_row, text='Gmail & recipients…', command=edit_email)
    email_button.pack(side='left')
    refresh_email()
    ttk.Label(email_row, textvariable=email_status).pack(side='left', padx=12)
    controls = ttk.Frame(frame)
    controls.pack(fill='x')
    def browse():
        folder = filedialog.askdirectory(initialdir=selected.get() if Path(selected.get()).is_dir() else str(Path.home()), mustexist=True)
        if folder:
            selected.set(folder)
    browse_button = ttk.Button(controls, text='Browse…', command=browse)
    browse_button.pack(side='left')
    events = queue.Queue()
    busy = False
    started_at = None
    started_tick = None

    def update_timing(finished_tick=None):
        if started_tick is None:
            return
        seconds = max(0, int((finished_tick if finished_tick is not None else time.monotonic()) - started_tick))
        hours, remainder = divmod(seconds, 3600)
        minutes, seconds = divmod(remainder, 60)
        timing.set(f'Started: {started_at:%Y-%m-%d %H:%M:%S %Z}   |   Elapsed: {hours:02d}:{minutes:02d}:{seconds:02d}')

    def run():
        nonlocal busy, started_at, started_tick
        folder = selected.get().strip()
        if not folder or not Path(folder).is_dir():
            messagebox.showerror('Directory unavailable', 'Select an existing directory.')
            return
        busy = True
        started_at = datetime.now().astimezone()
        started_tick = time.monotonic()
        update_timing()
        status.set('Finding inventory files…')
        run_settings = dict(settings, include_all=include_all.get())
        for widget in (entry, browse_button, run_button, include_all_box, email_button):
            widget.configure(state='disabled')
        def worker():
            try:
                result = build_report(folder, run_settings, lambda value: events.put(('progress', value)))
                if enabled and any(recipients.values()):
                    events.put(('progress', 'Submitting workbook to Gmail…'))
                try:
                    notice = email_report(result[0], result[2], enabled, recipients, sender, password)
                    kind = 'done'
                except Exception as error:
                    notice = f'Email unconfirmed. Check Gmail Sent before retrying.\n{error}'
                    kind = 'warning'
                events.put((kind, ((*result, notice), time.monotonic())))
            except Exception as error:
                events.put(('error', (f'{type(error).__name__}: {error}', time.monotonic())))
        threading.Thread(target=worker, daemon=True).start()
    run_button = ttk.Button(controls, text='Create Report', command=run)
    run_button.pack(side='right')
    ttk.Label(frame, textvariable=status, wraplength=675).pack(anchor='w', pady=(16, 6))
    ttk.Label(frame, textvariable=timing, wraplength=675).pack(anchor='w')
    def poll():
        nonlocal busy
        for _ in range(200):
            try:
                kind, value = events.get_nowait()
            except queue.Empty:
                break
            if kind == 'progress':
                status.set(value)
            else:
                value, finished_tick = value
                update_timing(finished_tick)
                busy = False
                for widget in (entry, browse_button, run_button, include_all_box, email_button):
                    widget.configure(state='normal')
                if kind == 'error':
                    status.set('Report could not be created.')
                    messagebox.showerror('Report error', value)
                else:
                    output, log, summary, notice = value
                    status.set(summary)
                    show = messagebox.showwarning if kind == 'warning' else messagebox.showinfo
                    show('Report saved — review the log', f'{summary}\n{notice}\n\nReport:\n{output}\n\nReview log:\n{log}')
        if busy:
            update_timing()
        root.after(100, poll)
    root.protocol('WM_DELETE_WINDOW', lambda: messagebox.showinfo('Report running', 'Please wait for the report to finish.') if busy else root.destroy())
    root.after(100, poll)
    root.mainloop()


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Allan Aircraft RePt Reorder Point Report')
    parser.add_argument('--directory', help='Run without a popup against this directory')
    parser.add_argument('--include-all', action='store_true', help='Include cards regardless of K3 (with --directory)')
    args = parser.parse_args()
    if args.directory:
        try:
            report, log, summary = build_report(args.directory, dict(load_settings(), include_all=args.include_all), print)
            print(f'{summary}\nReport: {report}\nLog: {log}')
        except Exception as error:
            parser.exit(1, f'Report failed: {error}\n')
    else:
        gui()
