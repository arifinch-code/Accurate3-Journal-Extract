import fdb
import sys
import os
import threading
import queue
import xlsxwriter
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext


def get_gl_name(cur, glacc):
    try:
        cur.execute("SELECT ACCOUNTNAME FROM GLACCNT WHERE GLACCOUNT = ?", (glacc,))
        row = cur.fetchone()
        name = row[0] if row and row[0] else ''
    except Exception:
        name = ''
    name = safe_str(name).strip()
    if not name:
        return ''
    safe = ''.join(c for c in name if c not in r'\/:*?"<>|')
    return safe.strip()


def safe_str(value):
    return '' if value is None else str(value)


def calc_debit_credit(baseamount):
    if baseamount is None:
        return '0', '0'
    try:
        amt = float(baseamount)
        return (str(amt), '0') if amt >= 0 else ('0', str(abs(amt)))
    except:
        return '0', '0'


def connect_db(db_path):
    con = fdb.connect(dsn=db_path, user='CPS#1', password='123456', charset='NONE')
    try:
        con.set_client_encoding('cp1252')
    except:
        pass
    return con


BASE_QUERY = """SELECT A.GLHISTID, A.SEQ, A.GLACCOUNT, A.SOURCE, A.TRANSTYPE, A.TRANSDATE, A.TRANSDESCRIPTION, A.BASEAMOUNT, A.INVOICEID, A.PERSONID, B.ACCOUNTTYPE, B.ACCOUNTNAME, A.FASSETID, A.PROJECTID, A.DEPTID, D.DEPTNO, D.DEPTNAME, P.PROJECTNO, P.PROJECTNAME,
CASE WHEN A.SOURCE = 'AP' AND A.TRANSTYPE IN ('INV', 'RCV') THEN APINV.SEQUENCENO WHEN A.SOURCE = 'AP' AND A.TRANSTYPE = 'CHQ' THEN COALESCE(NULLIF(APCHEQ.CHEQUENO, ''), APCHEQ.SEQUENCENO) WHEN A.SOURCE = 'AP' AND A.TRANSTYPE = 'RTR' THEN APRET.INVOICENO WHEN A.SOURCE = 'AP' AND A.TRANSTYPE = 'ORD' THEN PO.PONO WHEN A.SOURCE = 'AR' AND A.TRANSTYPE IN ('INV', 'DLV') THEN ARINV.INVOICENO WHEN A.SOURCE = 'AR' AND A.TRANSTYPE = 'PMT' THEN COALESCE(NULLIF(ARPMT.CHEQUENO, ''), ARPMT.SEQUENCENO) WHEN A.SOURCE = 'AR' AND A.TRANSTYPE = 'RTR' THEN ARREF.INVOICENO WHEN A.SOURCE = 'AR' AND A.TRANSTYPE = 'ORD' THEN SO.SONO WHEN A.SOURCE = 'CH' AND A.TRANSTYPE = 'SLS' THEN ARINVCH.INVOICENO WHEN A.SOURCE = 'CH' AND A.TRANSTYPE = 'PUR' THEN APINVCH.INVOICENO WHEN A.SOURCE = 'PD' AND A.TRANSTYPE = 'DER' THEN PORDER.PORDERNO WHEN A.SOURCE = 'PD' THEN '~Null~' WHEN A.SOURCE = 'GL' THEN JV.JVNUMBER WHEN A.SOURCE = 'IT' AND A.TRANSTYPE = 'ADJ' THEN ITEMADJ.ADJNO WHEN A.SOURCE = 'PR' AND A.TRANSTYPE = 'JOB' THEN MFSHT.MFNO WHEN A.SOURCE = 'FA' THEN FIXASSET.ASSETCODE ELSE '' END AS REFNO, PR.NAME AS PERSONNAME
FROM GLHIST A JOIN GLACCNT B ON A.GLACCOUNT = B.GLACCOUNT LEFT JOIN DEPARTMENT D ON A.DEPTID = D.DEPTID LEFT JOIN PROJECT P ON A.PROJECTID = P.PROJECTID LEFT JOIN PERSONDATA PR ON A.PERSONID = PR.ID LEFT JOIN APINV ON A.SOURCE = 'AP' AND A.TRANSTYPE IN ('INV', 'RCV') AND A.INVOICEID = APINV.APINVOICEID LEFT JOIN APCHEQ ON A.SOURCE = 'AP' AND A.TRANSTYPE = 'CHQ' AND A.INVOICEID = APCHEQ.CHEQUEID LEFT JOIN APRETURN APRET ON A.SOURCE = 'AP' AND A.TRANSTYPE = 'RTR' AND A.INVOICEID = APRET.APRETURNID LEFT JOIN PO ON A.SOURCE = 'AP' AND A.TRANSTYPE = 'ORD' AND A.INVOICEID = PO.POID LEFT JOIN ARINV ON A.SOURCE = 'AR' AND A.TRANSTYPE IN ('INV', 'DLV') AND A.INVOICEID = ARINV.ARINVOICEID LEFT JOIN ARPMT ON A.SOURCE = 'AR' AND A.TRANSTYPE = 'PMT' AND A.INVOICEID = ARPMT.PAYMENTID LEFT JOIN ARREFUND ARREF ON A.SOURCE = 'AR' AND A.TRANSTYPE = 'RTR' AND A.INVOICEID = ARREF.ARREFUNDID LEFT JOIN SO ON A.SOURCE = 'AR' AND A.TRANSTYPE = 'ORD' AND A.INVOICEID = SO.SOID LEFT JOIN ARINV ARINVCH ON A.SOURCE = 'CH' AND A.TRANSTYPE = 'SLS' AND A.INVOICEID = ARINVCH.ARINVOICEID LEFT JOIN APINV APINVCH ON A.SOURCE = 'CH' AND A.TRANSTYPE = 'PUR' AND A.INVOICEID = APINVCH.APINVOICEID LEFT JOIN PORDER ON A.SOURCE = 'PD' AND A.TRANSTYPE = 'DER' AND A.INVOICEID = PORDER.PORDERID LEFT JOIN JV ON A.SOURCE = 'GL' AND A.INVOICEID = JV.JVID LEFT JOIN ITEMADJ ON A.SOURCE = 'IT' AND A.TRANSTYPE = 'ADJ' AND A.INVOICEID = ITEMADJ.ITEMADJID LEFT JOIN MFSHT ON A.SOURCE = 'PR' AND A.TRANSTYPE = 'JOB' AND A.INVOICEID = MFSHT.MFID LEFT JOIN FIXASSET ON A.SOURCE = 'FA' AND A.FASSETID = FIXASSET.ASSETID"""


def create_workbook(filename):
    wb = xlsxwriter.Workbook(filename, {'constant_memory': True})
    formats = {
        'header': wb.add_format({'bold': True, 'bg_color': '#D3D3D3', 'align': 'center', 'valign': 'vcenter'}),
        'date': wb.add_format({'num_format': 'yyyy-mm-dd'}),
        'text': wb.add_format(),
        'number': wb.add_format({'num_format': '#,##0.00'})
    }
    return wb, formats


def write_excel_row(sheet, row_num, data_row, formats, show_line_num, line_num=0):
    sheet.write(row_num, 0, line_num if show_line_num else '', formats['text'])
    if data_row[0]:
        sheet.write_datetime(row_num, 1, data_row[0], formats['date'])
    else:
        sheet.write(row_num, 1, '', formats['date'])
    for i, val in enumerate(data_row[1:4], 2):
        sheet.write_string(row_num, i, val, formats['text'])
    sheet.write(row_num, 5, float(data_row[4]) if data_row[4] != '0' else 0, formats['number'])
    sheet.write(row_num, 6, float(data_row[5]) if data_row[5] != '0' else 0, formats['number'])
    for i, val in enumerate(data_row[6:], 7):
        sheet.write_string(row_num, i, val, formats['text'])


class ProcessCancelled(Exception):
    pass


def process_bygl(db_path, glacc, start_date, end_date, out_filename, log_q, cancel_event):
    """Same logic as the original CLI version, but reports progress/errors
    through a queue instead of print()/sys.exit(), so it's safe to run
    on a background thread."""

    def log(msg):
        log_q.put(('log', msg))

    def status(msg):
        log_q.put(('status', msg))

    con = None
    try:
        con = connect_db(db_path)
        cur = con.cursor()

        query = BASE_QUERY + (
            " WHERE A.TRANSDATE BETWEEN ? AND ? ORDER BY A.GLACCOUNT, A.TRANSDATE, A.GLHISTID"
            if glacc == '0' else
            " WHERE A.GLACCOUNT = ? AND A.TRANSDATE BETWEEN ? AND ? ORDER BY A.GLACCOUNT, A.TRANSDATE, A.GLHISTID"
        )
        query_params = (start_date, end_date) if glacc == '0' else (glacc, start_date, end_date)

        gl_name = get_gl_name(cur, glacc)
        name_part = ('_' + gl_name) if gl_name else ''
        default_name = 'gldetail_' + glacc + name_part + '_' + start_date + '_' + end_date
        xlsx_file = (out_filename if out_filename else default_name) + '.xlsx'

        log("Connecting and querying data...")
        cur.execute(query, query_params)
        data_rows, row_count = [], 0

        for row in cur:
            if cancel_event.is_set():
                raise ProcessCancelled()

            txtype = safe_str(row[3]) + ' ' + safe_str(row[4])
            transdate = row[5] if row[5] else None
            debit, credit = calc_debit_credit(row[7])
            transdesc = safe_str(row[6])

            if txtype in ('AR INV', 'AP INV') and row[20]:
                person_name = str(row[20]).strip()
                if person_name:
                    transdesc = "(" + person_name + ") " + transdesc

            data_rows.append([transdate, safe_str(row[19]).strip(), safe_str(row[2]), safe_str(row[11]),
                               debit, credit, transdesc, safe_str(row[15]), safe_str(row[17]), safe_str(row[16]),
                               safe_str(row[18]), safe_str(row[1]), txtype, safe_str(row[0]), safe_str(row[10]),
                               safe_str(row[9])])
            row_count += 1
            if row_count % 100 == 0:
                status("Processing data: " + str(row_count) + " rows...")

        log("Processing complete: " + str(row_count) + " rows")

        wb, fmts = create_workbook(xlsx_file)
        max_rows, sheet_num, row_in_sheet = 800000, 1, 0
        sheet = wb.add_worksheet('Sheet_' + str(sheet_num))

        headers = ['No', 'TRANSDATE', 'REFNO', 'GLACC', 'ACCOUNTNAME', 'DEBIT', 'CREDIT', 'TRANSDESCRIPTION',
                   'DEPTNO', 'PROJECTNO', 'DEPTNAME', 'PROJECTNAME', 'SEQ', 'TXTYPE', 'GLHISTID', 'ACCTYP', 'PERSONID']
        widths = [6, 11, 10, 8, 35, 15, 15, 50, 10, 10, 25, 25, 3, 12, 8, 6, 10]

        for col, width in enumerate(widths):
            sheet.set_column(col, col, width)
        for col, header in enumerate(headers):
            sheet.write(row_in_sheet, col, header, fmts['header'])
        row_in_sheet += 1

        write_count, line_number = 0, 1

        for data_row in data_rows:
            if cancel_event.is_set():
                raise ProcessCancelled()

            if row_in_sheet >= max_rows:
                sheet_num += 1
                sheet = wb.add_worksheet('Sheet_' + str(sheet_num))
                row_in_sheet = 0
                for col, width in enumerate(widths):
                    sheet.set_column(col, col, width)
                for col, header in enumerate(headers):
                    sheet.write(row_in_sheet, col, header, fmts['header'])
                row_in_sheet += 1

            write_excel_row(sheet, row_in_sheet, data_row, fmts, True, line_number)
            row_in_sheet += 1
            write_count += 1
            line_number += 1

            if write_count % 100 == 0:
                status("Writing Excel: " + str(write_count) + " rows...")

        log("Finalizing Excel file (compressing and saving)...")
        wb.close()
        log("Done! " + str(write_count) + " rows written to " + xlsx_file)
        log_q.put(('done', xlsx_file))

    except ProcessCancelled:
        log_q.put(('cancelled', None))
    except Exception as e:
        log_q.put(('error', str(e)))
    finally:
        if con:
            con.close()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Accurate 3 GL Detail Export")
        self.geometry("640x520")
        self.resizable(False, False)

        self.log_queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.worker_thread = None

        self._build_widgets()
        self.after(100, self._poll_queue)

    def _build_widgets(self):
        pad = {'padx': 8, 'pady': 6}

        frm = ttk.Frame(self)
        frm.pack(fill='x', **pad)

        ttk.Label(frm, text="Database file:").grid(row=0, column=0, sticky='w')
        self.db_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.db_var, width=50).grid(row=0, column=1, sticky='we')
        ttk.Button(frm, text="Browse...", command=self._browse_db).grid(row=0, column=2, padx=4)

        ttk.Label(frm, text="GL Account (0 = all):").grid(row=1, column=0, sticky='w')
        self.glacc_var = tk.StringVar(value='0')
        ttk.Entry(frm, textvariable=self.glacc_var, width=20).grid(row=1, column=1, sticky='w')

        ttk.Label(frm, text="Start date (YYYY-MM-DD):").grid(row=2, column=0, sticky='w')
        self.start_var = tk.StringVar(value=datetime.now().strftime('%Y-01-01'))
        ttk.Entry(frm, textvariable=self.start_var, width=20).grid(row=2, column=1, sticky='w')

        ttk.Label(frm, text="End date (YYYY-MM-DD):").grid(row=3, column=0, sticky='w')
        self.end_var = tk.StringVar(value=datetime.now().strftime('%Y-12-31'))
        ttk.Entry(frm, textvariable=self.end_var, width=20).grid(row=3, column=1, sticky='w')

        ttk.Label(frm, text="Output filename (optional):").grid(row=4, column=0, sticky='w')
        self.out_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.out_var, width=50).grid(row=4, column=1, sticky='we')
        ttk.Button(frm, text="Save as...", command=self._browse_out).grid(row=4, column=2, padx=4)

        frm.columnconfigure(1, weight=1)

        btn_frm = ttk.Frame(self)
        btn_frm.pack(fill='x', **pad)
        self.run_btn = ttk.Button(btn_frm, text="Run", command=self._on_run)
        self.run_btn.pack(side='left')
        self.cancel_btn = ttk.Button(btn_frm, text="Cancel", command=self._on_cancel, state='disabled')
        self.cancel_btn.pack(side='left', padx=6)

        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(self, textvariable=self.status_var).pack(fill='x', padx=8)

        log_frm = ttk.Frame(self)
        log_frm.pack(fill='both', expand=True, padx=8, pady=6)
        ttk.Label(log_frm, text="Log:").pack(anchor='w')
        self.log_text = scrolledtext.ScrolledText(log_frm, height=15, state='disabled')
        self.log_text.pack(fill='both', expand=True)

    def _browse_db(self):
        path = filedialog.askopenfilename(
            title="Select database file",
            filetypes=[("Firebird DB", "*.gdb *.fdb"), ("All files", "*.*")]
        )
        if path:
            self.db_var.set(path)

    def _browse_out(self):
        path = filedialog.asksaveasfilename(
            title="Save Excel file as",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")]
        )
        if path:
            if path.lower().endswith('.xlsx'):
                path = path[:-5]
            self.out_var.set(path)

    def _append_log(self, msg):
        self.log_text.configure(state='normal')
        self.log_text.insert('end', msg + '\n')
        self.log_text.see('end')
        self.log_text.configure(state='disabled')

    def _on_run(self):
        db_path = self.db_var.get().strip()
        glacc = self.glacc_var.get().strip()
        start_date = self.start_var.get().strip()
        end_date = self.end_var.get().strip()
        out_filename = self.out_var.get().strip() or None

        if not db_path:
            messagebox.showerror("Error", "Please select a database file.")
            return
        if not os.path.isfile(db_path):
            messagebox.showerror("Error", "Database file not found:\n" + db_path)
            return
        if not glacc:
            messagebox.showerror("Error", "Please enter a GL account (use 0 for all).")
            return
        try:
            datetime.strptime(start_date, '%Y-%m-%d')
            datetime.strptime(end_date, '%Y-%m-%d')
        except ValueError:
            messagebox.showerror("Error", "Dates must be in YYYY-MM-DD format.")
            return

        self.log_text.configure(state='normal')
        self.log_text.delete('1.0', 'end')
        self.log_text.configure(state='disabled')
        self.status_var.set("Starting...")
        self.run_btn.configure(state='disabled')
        self.cancel_btn.configure(state='normal')

        self.cancel_event.clear()
        self.worker_thread = threading.Thread(
            target=process_bygl,
            args=(db_path, glacc, start_date, end_date, out_filename, self.log_queue, self.cancel_event),
            daemon=True
        )
        self.worker_thread.start()

    def _on_cancel(self):
        if self.worker_thread and self.worker_thread.is_alive():
            self.cancel_event.set()
            self.status_var.set("Cancelling...")

    def _poll_queue(self):
        try:
            while True:
                kind, data = self.log_queue.get_nowait()
                if kind == 'log':
                    self._append_log(data)
                elif kind == 'status':
                    self.status_var.set(data)
                elif kind == 'done':
                    self._append_log("Saved to: " + data)
                    self.status_var.set("Done")
                    self.run_btn.configure(state='normal')
                    self.cancel_btn.configure(state='disabled')
                    messagebox.showinfo("Done", "Export complete:\n" + data)
                elif kind == 'cancelled':
                    self.status_var.set("Cancelled")
                    self._append_log("Cancelled by user.")
                    self.run_btn.configure(state='normal')
                    self.cancel_btn.configure(state='disabled')
                elif kind == 'error':
                    self.status_var.set("Error")
                    self._append_log("Error: " + data)
                    self.run_btn.configure(state='normal')
                    self.cancel_btn.configure(state='disabled')
                    messagebox.showerror("Error", data)
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)


def main():
    app = App()
    app.mainloop()


if __name__ == '__main__':
    main()