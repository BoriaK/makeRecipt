#!/usr/bin/env python3
"""
Receipt Generator — GUI front-end
Launch with:  python gui.py
"""

import calendar
import os
import re
import sys
import threading
import traceback
from datetime import date, datetime

# Force this process to be per-monitor DPI-aware BEFORE any window is created.
# Without this, Windows may virtualize/scale coordinates reported by raw win32
# APIs (GetWindowRect, SetCursorPos, PIL ImageGrab) inconsistently between
# process launches, while pywinauto's UIA backend always reports true
# physical pixels — causing click-coordinate math in place_sig_once.py to
# silently mismatch the live screen. Must be set once, as early as possible.
import ctypes
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)  # PER_MONITOR_AWARE_V2
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox

# ── Import shared config + helpers from main.py ──────────────────────────────
_HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, _HERE)

from main import (
    TEMPLATE_PATH, OUTPUT_FOLDER, FOXIT_PATH, EXCEL_PATH,
    RECEIPT_NUM_LABEL, DATE_LABEL, MONTH_LABEL, SUM_LABEL,
    HEBREW_MONTHS, SUM_LABEL_ALTERNATIVES,
    _word_replace_all, _find_label_sep_value, _update_field,
    _get_amount_from_excel,
)

# NEW FLOW imports (direct PDF generation — no Word, no Foxit). Kept separate
# from the current-flow imports above; nothing above this is touched.
from main import generate_receipt_pdf, get_next_receipt_number

from checkin import (
    add_checkin, get_last_checkin, get_month_attendance, workbook_path_for_year,
    HEBREW_WEEKDAYS,
    DEFAULT_TIME_OF_DAY, TIME_OF_DAY_OPTIONS,
)

from version import __version__

CHECKIN_YEARS = (2025, 2027)


# ── Helpers ───────────────────────────────────────────────────────────────────

def _read_next_receipt_num() -> int:
    """Read the current receipt number from the Word template and return N+1."""
    try:
        from docx import Document
    except ImportError:
        raise RuntimeError("python-docx not installed.  Run:  pip install python-docx")

    doc = Document(TEMPLATE_PATH)
    parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                parts.append(cell.text)
    full = '\n'.join(parts)
    _, num_str = _find_label_sep_value(full, RECEIPT_NUM_LABEL, r'\d+')
    return int(num_str) + 1 if num_str else 1


def _produce_receipt(month_he: str, amount: str, new_num: int, log_fn):
    """
    Full receipt flow: update Word → export PDF → run place_sig_once.py.
    log_fn(msg) is called with progress messages (safe to call from any thread).
    """
    import win32com.client

    month_en = HEBREW_MONTHS[month_he]
    today    = datetime.now()
    date_str = today.strftime('%d/%m/%Y')
    year     = today.year

    word = win32com.client.Dispatch('Word.Application')
    word.Visible = False
    abs_template = os.path.abspath(TEMPLATE_PATH)

    try:
        doc      = word.Documents.Open(abs_template)
        doc_text = doc.Content.Text
        content  = doc.Content

        log_fn('Updating document fields...')

        # Receipt number — replace old value with the one the user confirmed
        sep_r, old_num_str = _find_label_sep_value(doc_text, RECEIPT_NUM_LABEL, r'\d+')
        if not old_num_str:
            raise RuntimeError(f"'{RECEIPT_NUM_LABEL}' not found in template.")
        _word_replace_all(
            content,
            RECEIPT_NUM_LABEL + sep_r + old_num_str,
            RECEIPT_NUM_LABEL + sep_r + str(new_num),
        )
        log_fn(f'  ✓  Receipt #: {old_num_str} → {new_num}')

        _update_field(content, doc_text, DATE_LABEL, date_str,
                      r'\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4}')
        _update_field(content, doc_text, MONTH_LABEL, month_he,
                      '|'.join(re.escape(m) for m in HEBREW_MONTHS))
        _update_field(content, doc_text, SUM_LABEL, amount,
                      r'[\d,\.]+',
                      label_alternatives=SUM_LABEL_ALTERNATIVES[1:])

        doc.Save()
        log_fn('✓  Document saved')

        os.makedirs(OUTPUT_FOLDER, exist_ok=True)
        pdf_filename = f'recipt_{new_num}_{month_en}_{year}.pdf'
        pdf_path     = os.path.abspath(os.path.join(OUTPUT_FOLDER, pdf_filename))
        doc.ExportAsFixedFormat(pdf_path, 17)
        log_fn(f'✓  PDF saved: {pdf_filename}')
        doc.Close(False)

    finally:
        try:
            word.Quit()
        except Exception:
            pass

    if not os.path.exists(FOXIT_PATH):
        raise RuntimeError(f'Foxit not found:\n  {FOXIT_PATH}')

    from place_sig_once import apply_signature
    log_fn('Applying signature in Foxit...')
    apply_signature(pdf_path, log_fn=log_fn)
    log_fn('✓  All done!')


# ═══════════════════════════════════════════════════════════════════════════
# NEW FLOW — direct PDF generation, no Word, no Foxit, no UI automation.
# Separate functions; the current-flow ones above are left untouched.
# ═══════════════════════════════════════════════════════════════════════════

def _refresh_receipt_num_new() -> int:
    """NEW FLOW: next receipt # from scanning OUTPUT_FOLDER, not the .docx."""
    return get_next_receipt_number()


def _produce_receipt_new(month_he: str, amount: str, new_num: int, log_fn):
    """
    NEW FLOW: generate the fully filled-in and signed PDF directly.
    log_fn(msg) is called with progress messages (safe to call from any thread).
    """
    month_en = HEBREW_MONTHS[month_he]
    year = datetime.now().year

    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    pdf_filename = f'recipt_{new_num}_{month_en}_{year}.pdf'
    pdf_path = os.path.abspath(os.path.join(OUTPUT_FOLDER, pdf_filename))

    log_fn('Generating receipt PDF (direct, no Word/Foxit)...')
    generate_receipt_pdf(new_num, month_he, amount, pdf_path)
    log_fn(f'✓  PDF saved: {pdf_filename}')
    log_fn('✓  All done!')


# ── GUI ───────────────────────────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f'Receipt Generator v{__version__}')
        icon_path = os.path.join(getattr(sys, '_MEIPASS', _HERE), 'assets', 'app.ico')
        try:
            self.iconbitmap(icon_path)
        except tk.TclError:
            pass
        self.resizable(False, False)
        self._build_ui()
        # Pre-fill receipt number and the amount for the pre-selected month
        self._refresh_receipt_num()
        self._on_month_change()

    def _build_ui(self):
        main = ttk.Frame(self)
        main.pack(fill='both', expand=True)
        self._build_checkin_section(main)
        ttk.Separator(main, orient='horizontal').grid(
            row=9, column=0, columnspan=2, sticky='ew', padx=14, pady=4)
        self._build_receipt_section(main, first_row=10)

    def _build_receipt_section(self, parent, first_row: int):
        """Receipt widgets; the month comes from the check-in Month selector."""
        pad = {'padx': 14, 'pady': 7}
        r = first_row

        # ── Flow mode toggle (NEW) ───────────────────────────────────────────
        # Lets you pick between the current flow (Word + Foxit) and the new
        # flow (direct PDF generation, no Word/Foxit). Both remain fully
        # available; nothing about the current flow is removed.
        tk.Label(parent, text='Flow:', anchor='w', width=14).grid(
            row=r, column=0, sticky='w', **pad)
        self.mode_var = tk.StringVar(value='new')
        mode_frame = tk.Frame(parent)
        mode_frame.grid(row=r, column=1, sticky='w', **pad)
        tk.Radiobutton(mode_frame, text='New (direct PDF)', variable=self.mode_var,
                        value='new', command=self._refresh_receipt_num).pack(side='left')
        tk.Radiobutton(mode_frame, text='Current (Word + Foxit)', variable=self.mode_var,
                        value='current', command=self._refresh_receipt_num).pack(side='left')

        # ── Receipt # ──────────────────────────────────────────────────────
        tk.Label(parent, text='Receipt #:', anchor='w', width=14).grid(
            row=r + 1, column=0, sticky='w', **pad)
        self.num_var = tk.StringVar()
        tk.Entry(parent, textvariable=self.num_var, width=24).grid(
            row=r + 1, column=1, sticky='ew', **pad)

        # ── Amount ─────────────────────────────────────────────────────────
        tk.Label(parent, text='Amount:', anchor='w', width=14).grid(
            row=r + 2, column=0, sticky='w', **pad)
        self.amount_var = tk.StringVar()
        tk.Entry(parent, textvariable=self.amount_var, width=24).grid(
            row=r + 2, column=1, sticky='ew', **pad)

        # ── Button ─────────────────────────────────────────────────────────
        self.btn = tk.Button(
            parent, text='  Produce Receipt  ',
            command=self._run,
            bg='#2e7d32', fg='white',
            font=('Segoe UI', 11, 'bold'),
            relief='flat', padx=8, pady=8,
            cursor='hand2',
        )
        self.btn.grid(row=r + 3, column=0, columnspan=2, pady=12)

        # ── Log ────────────────────────────────────────────────────────────
        self.log = scrolledtext.ScrolledText(
            parent, height=8, width=58,
            state='disabled', font=('Consolas', 9),
            bg='#1e1e1e', fg='#d4d4d4',
            insertbackground='white',
        )
        self.log.grid(row=r + 4, column=0, columnspan=2, padx=14, pady=(0, 14))

    def _build_checkin_section(self, parent):
        pad = {'padx': 14, 'pady': 7}
        today = datetime.now()
        months = list(HEBREW_MONTHS.keys())

        self.ci_year_var = tk.StringVar(value=str(today.year))
        self.ci_month_var = tk.StringVar(value=months[today.month - 1])
        self.ci_day_var = tk.StringVar(value=str(today.day))
        self.ci_time_var = tk.StringVar(value=DEFAULT_TIME_OF_DAY)

        rows = [
            ('Year:', self.ci_year_var,
             [str(y) for y in range(CHECKIN_YEARS[0], CHECKIN_YEARS[1] + 1)]),
            ('Month:', self.ci_month_var, months),
            ('Date:', self.ci_day_var, []),
            ('Time of day:', self.ci_time_var, TIME_OF_DAY_OPTIONS),
        ]
        self.ci_boxes = {}
        for i, (label, var, values) in enumerate(rows):
            # The weekday label sits between Date and Time of day.
            row = i + 1 if i >= 3 else i
            tk.Label(parent, text=label, anchor='w', width=14).grid(
                row=row, column=0, sticky='w', **pad)
            cb = ttk.Combobox(parent, textvariable=var, values=values,
                              state='readonly', width=22)
            cb.grid(row=row, column=1, sticky='ew', **pad)
            self.ci_boxes[label] = cb

        self.ci_weekday = tk.Label(parent, text='', anchor='w', fg='#1565c0',
                                   font=('Segoe UI', 10, 'bold'))
        self.ci_weekday.grid(row=3, column=1, sticky='w', padx=14, pady=(0, 4))

        for label in ('Year:', 'Month:'):
            self.ci_boxes[label].bind(
                '<<ComboboxSelected>>', lambda e: self._update_checkin_days())
        self.ci_boxes['Month:'].bind(
            '<<ComboboxSelected>>', lambda e: self._on_month_change(), add='+')
        self.ci_boxes['Date:'].bind(
            '<<ComboboxSelected>>', lambda e: self._update_weekday())
        self._update_checkin_days()

        self.ci_btn = tk.Button(
            parent, text='  Check in  ',
            command=self._run_checkin,
            bg='#1565c0', fg='white',
            font=('Segoe UI', 11, 'bold'),
            relief='flat', padx=8, pady=8,
            cursor='hand2',
        )
        self.ci_btn.grid(row=5, column=0, columnspan=2, pady=(12, 4))

        tk.Button(
            parent, text='  Month\'s attendance  ',
            command=self._show_month_attendance,
            font=('Segoe UI', 10),
            relief='groove', padx=8, pady=4,
            cursor='hand2',
        ).grid(row=6, column=0, columnspan=2, pady=(0, 8))

        self.ci_status = tk.Label(parent, text='', wraplength=380, justify='left')
        self.ci_status.grid(row=7, column=0, columnspan=2, padx=14, pady=(0, 7))

        self.ci_last = tk.Label(parent, text='', fg='#555555', wraplength=380, justify='left')
        self.ci_last.grid(row=8, column=0, columnspan=2, padx=14, pady=(0, 14))
        self._refresh_last_checkin()

    def _refresh_last_checkin(self):
        try:
            last = get_last_checkin()
        except Exception as exc:
            self.ci_last.config(text=f'Last check-in: unavailable ({exc})')
            return
        if last is None:
            self.ci_last.config(text='Last check-in: none found')
            return
        d, time_of_day = last
        text = f'Last check-in: {d:%d/%m/%Y} ({HEBREW_WEEKDAYS[d.weekday()]}'
        text += f', {time_of_day})' if time_of_day else ')'
        self.ci_last.config(text=text)

    # ── Check-in handlers ─────────────────────────────────────────────────────

    def _update_checkin_days(self):
        year = int(self.ci_year_var.get())
        month = list(HEBREW_MONTHS).index(self.ci_month_var.get()) + 1
        n_days = calendar.monthrange(year, month)[1]
        self.ci_boxes['Date:'].config(values=[str(d) for d in range(1, n_days + 1)])
        if int(self.ci_day_var.get()) > n_days:
            self.ci_day_var.set(str(n_days))
        self._update_weekday()

    def _update_weekday(self):
        d = date(int(self.ci_year_var.get()),
                 list(HEBREW_MONTHS).index(self.ci_month_var.get()) + 1,
                 int(self.ci_day_var.get()))
        self.ci_weekday.config(text=HEBREW_WEEKDAYS[d.weekday()])

    def _set_checkin_status(self, msg: str, ok: bool):
        self.after(0, lambda: self.ci_status.config(
            text=msg, fg='#2e7d32' if ok else '#c62828'))

    def _run_checkin(self):
        year = int(self.ci_year_var.get())
        month = list(HEBREW_MONTHS).index(self.ci_month_var.get()) + 1
        day = date(year, month, int(self.ci_day_var.get()))
        time_of_day = self.ci_time_var.get()

        self.ci_btn.config(state='disabled')
        self.ci_status.config(text='Checking in...', fg='black')

        def job():
            try:
                msg = add_checkin(day, time_of_day)
                self._set_checkin_status('✓  ' + msg, True)
                self.after(0, lambda: self._after_checkin(year))
                self.after(0, self._refresh_last_checkin)
            except Exception as exc:
                report = f'{exc}\n\n{traceback.format_exc()}'
                self._set_checkin_status(f'ERROR: {exc}', False)
                self.after(0, lambda: self._show_error('Check in failed', report))
            finally:
                self.after(0, lambda: self.ci_btn.config(state='normal'))

        threading.Thread(target=job, daemon=True).start()

    def _show_month_attendance(self):
        year = int(self.ci_year_var.get())
        month_he = self.ci_month_var.get()
        month = list(HEBREW_MONTHS).index(month_he) + 1
        try:
            entries, estimated = get_month_attendance(year, month)
        except Exception as exc:
            self._show_error('Attendance unavailable', f'{exc}\n\n{traceback.format_exc()}')
            return

        win = tk.Toplevel(self)
        win.title(f'Attendance — {month_he} {year}')
        win.transient(self)

        tree = ttk.Treeview(win, columns=('n', 'date', 'day', 'time'),
                            show='headings', height=min(max(len(entries), 3), 20))
        for col, text, width in (('n', '#', 40), ('date', 'Date', 110),
                                 ('day', 'Day', 90), ('time', 'Time of day', 100)):
            tree.heading(col, text=text)
            tree.column(col, width=width, anchor='center')
        for i, (d, time_of_day) in enumerate(entries, start=1):
            tree.insert('', 'end', values=(i, f'{d:%d/%m/%Y}', HEBREW_WEEKDAYS[d.weekday()], time_of_day))
        tree.pack(fill='both', expand=True, padx=10, pady=(10, 5))

        summary = f'Total: {len(entries)} session(s)'
        if isinstance(estimated, (int, float)):
            summary += f'\nEstimated sub total: ₪{estimated:,.0f}'
        tk.Label(win, text=summary, font=('Segoe UI', 10, 'bold')).pack(pady=(0, 5))
        tk.Button(win, text='Close', command=win.destroy, padx=8).pack(pady=(0, 10))
        win.focus_set()

    def _show_error(self, title: str, text: str):
        """Error window with selectable text and a copy button."""
        win = tk.Toplevel(self)
        win.title(title)
        win.transient(self)

        box = scrolledtext.ScrolledText(win, width=80, height=18, font=('Consolas', 9), wrap='word')
        box.insert('1.0', text.strip())
        box.pack(fill='both', expand=True, padx=10, pady=(10, 5))
        # Stays selectable/copyable but not editable.
        box.bind('<Key>', lambda e: None if (e.state & 0x4 and e.keysym.lower() in ('c', 'a')) else 'break')

        def copy():
            self.clipboard_clear()
            self.clipboard_append(text.strip())
            copy_btn.config(text='Copied ✓')

        buttons = tk.Frame(win)
        buttons.pack(pady=(0, 10))
        copy_btn = tk.Button(buttons, text='Copy to clipboard', command=copy, padx=8)
        copy_btn.pack(side='left', padx=5)
        tk.Button(buttons, text='Close', command=win.destroy, padx=8).pack(side='left', padx=5)
        win.focus_set()

    def report_callback_exception(self, exc_type, exc_value, exc_tb):
        details = ''.join(traceback.format_exception(exc_type, exc_value, exc_tb))
        self._show_error('Unexpected error', details)

    def _after_checkin(self, year: int):
        """Refresh the receipt tab's amount if it shows the month just changed."""
        same_file = (os.path.normcase(workbook_path_for_year(year))
                     == os.path.normcase(EXCEL_PATH))
        if same_file:
            self._on_month_change()

    # ── Event handlers ────────────────────────────────────────────────────────

    def _refresh_receipt_num(self):
        try:
            if self.mode_var.get() == 'new':
                n = _refresh_receipt_num_new()
            else:
                n = _read_next_receipt_num()
            self.num_var.set(str(n))
        except Exception as e:
            self._log(f'(Could not read receipt #: {e})')

    def _on_month_change(self):
        month_he = self.ci_month_var.get()
        if not month_he:
            return
        month_en = HEBREW_MONTHS[month_he]
        try:
            amt = _get_amount_from_excel(month_en)
            self.amount_var.set(amt)
        except Exception as e:
            self.amount_var.set('')
            self._log(f'(Could not read amount from Excel: {e})')

    def _log(self, msg: str):
        """Thread-safe log append."""
        def _append():
            self.log.config(state='normal')
            self.log.insert('end', msg + '\n')
            self.log.see('end')
            self.log.config(state='disabled')
        self.after(0, _append)

    def _run(self):
        month_he = self.ci_month_var.get()
        if not month_he:
            messagebox.showwarning('Missing input', 'Please select a month.')
            return
        amount = self.amount_var.get().strip()
        if not amount:
            messagebox.showwarning('Missing input', 'Please enter an amount.')
            return
        try:
            new_num = int(self.num_var.get().strip())
        except ValueError:
            messagebox.showwarning('Invalid input', 'Receipt # must be a whole number.')
            return

        mode = self.mode_var.get()
        self.btn.config(state='disabled')
        self._log(f'\n── [{mode}] Receipt #{new_num} | {month_he} | ₪{amount} ──')

        def job():
            try:
                if mode == 'new':
                    _produce_receipt_new(month_he, amount, new_num, self._log)
                else:
                    _produce_receipt(month_he, amount, new_num, self._log)
            except Exception as exc:
                report = f'{exc}\n\n{traceback.format_exc()}'
                self._log(f'ERROR: {exc}')
                self.after(0, lambda: self._show_error('Receipt failed', report))
            finally:
                self.after(0, lambda: self.btn.config(state='normal'))
                # Refresh receipt number for the next run
                self.after(500, self._refresh_receipt_num)

        threading.Thread(target=job, daemon=True).start()


# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == '__main__':
    App().mainloop()

