import fdb
import sys
import xlsxwriter
from datetime import datetime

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

def show_usage():
    print("Usage:\n  Get.py <database> <glaccount> <start_date> <end_date> [filename]\n\nExamples:\n  Get.py ytcb.gdb 0 2024-01-01 2024-12-31\n  Get.py ytcb.gdb 0 2024-01-01 2024-12-31 my_report\n  Get.py ytcb.gdb 1-1000 2024-01-01 2024-12-31\n  Get.py ytcb.gdb 1-1000 2024-01-01 2024-12-31 my_report")
    sys.exit(1)

def connect_db(db_path):
    try:
        con = fdb.connect(dsn=db_path, user='CPS#1', password='123456', charset='NONE')
        try:
            con.set_client_encoding('cp1252')
        except:
            pass
        return con
    except Exception as e:
        print("Error connecting to database: " + str(e))
        sys.exit(1)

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

def process_bygl(db_path, glacc, start_date, end_date, out_filename=None):
    try:
        datetime.strptime(start_date, '%Y-%m-%d')
        datetime.strptime(end_date, '%Y-%m-%d')
    except ValueError:
        print("Error: Invalid date format. Use YYYY-MM-DD")
        sys.exit(1)

    con = connect_db(db_path)
    cur = con.cursor()

    query = BASE_QUERY + (" WHERE A.TRANSDATE BETWEEN ? AND ? ORDER BY A.GLACCOUNT, A.TRANSDATE, A.GLHISTID" if glacc == '0' else " WHERE A.GLACCOUNT = ? AND A.TRANSDATE BETWEEN ? AND ? ORDER BY A.GLACCOUNT, A.TRANSDATE, A.GLHISTID")
    query_params = (start_date, end_date) if glacc == '0' else (glacc, start_date, end_date)

    gl_name = get_gl_name(cur, glacc)
    name_part = ('_' + gl_name) if gl_name else ''
    default_name = 'gldetail_' + glacc + name_part + '_' + start_date + '_' + end_date
    xlsx_file = (out_filename if out_filename else default_name) + '.xlsx'

    try:
        cur.execute(query, query_params)
        data_rows, row_count = [], 0

        for row in cur:
            txtype = safe_str(row[3]) + ' ' + safe_str(row[4])
            transdate = row[5] if row[5] else None
            debit, credit = calc_debit_credit(row[7])
            transdesc = safe_str(row[6])

            if txtype in ('AR INV', 'AP INV') and row[20]:
                person_name = str(row[20]).strip()
                if person_name:
                    transdesc = f"({person_name}) {transdesc}"

            data_rows.append([transdate, safe_str(row[19]).strip(), safe_str(row[2]), safe_str(row[11]), debit, credit, transdesc, safe_str(row[15]), safe_str(row[17]), safe_str(row[16]), safe_str(row[18]), safe_str(row[1]), txtype, safe_str(row[0]), safe_str(row[10]), safe_str(row[9])])
            row_count += 1
            if row_count % 100 == 0:
                sys.stdout.write("\rProcessing data: " + str(row_count) + " rows...")
                sys.stdout.flush()

        print("\nProcessing complete: " + str(row_count) + " rows")

        wb, fmts = create_workbook(xlsx_file)
        max_rows, sheet_num, row_in_sheet = 800000, 1, 0
        sheet = wb.add_worksheet('Sheet_' + str(sheet_num))

        headers = ['No', 'TRANSDATE', 'REFNO', 'GLACC', 'ACCOUNTNAME', 'DEBIT', 'CREDIT', 'TRANSDESCRIPTION', 'DEPTNO', 'PROJECTNO', 'DEPTNAME', 'PROJECTNAME', 'SEQ', 'TXTYPE', 'GLHISTID', 'ACCTYP', 'PERSONID']
        widths = [6, 11, 10, 8, 35, 15, 15, 50, 10, 10, 25, 25, 3, 12, 8, 6, 10]

        for col, width in enumerate(widths):
            sheet.set_column(col, col, width)
        for col, header in enumerate(headers):
            sheet.write(row_in_sheet, col, header, fmts['header'])
        row_in_sheet += 1

        write_count, line_number = 0, 1

        for data_row in data_rows:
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
                sys.stdout.write("\rWriting Excel: " + str(write_count) + " rows...")
                sys.stdout.flush()

        print("\nFinalizing Excel file (compressing and saving)...")
        wb.close()
        print("Done! " + str(write_count) + " rows written to " + xlsx_file)

    except Exception as e:
        print("Error processing data: " + str(e))
        sys.exit(1)
    finally:
        con.close()

def main():
    if len(sys.argv) not in (5, 6):
        show_usage()

    db_path, glacc, start_date, end_date = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]
    out_filename = sys.argv[5] if len(sys.argv) == 6 else None

    process_bygl(db_path, glacc, start_date, end_date, out_filename)

if __name__ == '__main__':
    main()