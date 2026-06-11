# -*- coding: utf-8 -*-
"""
835 EDI to Excel Converter - Desktop GUI
Double-click to run. Select your .835 file and click Convert.
Requires: pip install openpyxl  (tkinter is built into Python)
To build EXE: pyinstaller --onefile --windowed --name "835 to Excel" 835_to_excel.py
"""

import os, sys, re, threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# =====================================================================
#  PARSER
# =====================================================================

CLP_STATUS = {
    '1':'Processed as Primary','2':'Processed as Secondary','3':'Processed as Tertiary',
    '4':'Denied','19':'Processed as Primary, Forwarded','20':'Processed as Secondary, Forwarded',
    '21':'Processed as Tertiary, Forwarded','22':'Reversal of Previous Payment','23':'Not Our Claim',
}
ADJ_GROUP  = {'CO':'Contractual Obligation','OA':'Other Adjustment',
               'PI':'Payer Initiated Reductions','PR':'Patient Responsibility'}
ADJ_REASON = {
    '1':'Deductible Amount','2':'Coinsurance Amount','3':'Co-payment Amount',
    '22':'This care may be covered by another payer','26':'Expenses incurred prior to coverage',
    '27':'Expenses incurred after coverage terminated','29':'Time limit for filing has expired',
    '45':'Charge exceeds fee schedule/maximum allowable','50':'Non-covered services',
    '96':'Non-covered charge(s)','97':'Benefit for this service included in payment',
    '109':'Claim not covered by this payer','119':'Benefit maximum reached',
    '147':'Provider contracted/negotiated rate expired or not on file',
    '176':'Patient has not met the required spending threshold',
    '253':'Sequestration - reduction in federal payment',
}
PAY_METHOD = {'ACH':'ACH','BOP':'Financial Institution Option','CHK':'Check',
               'FWT':'Federal Reserve Wire Transfer','NON':'Non-Payment',
               'SWT':'State/Local Government Wire Transfer'}
PROC_QUAL  = {'HC':'HCPCS','IV':'ICD Procedure','ZZ':'Mutually Defined'}

def fmt_date(d):
    d = d.strip()
    return f"{d[4:6]}/{d[6:8]}/{d[:4]}" if len(d) == 8 else d

def safe_float(v):
    try: return float(v.strip())
    except: return 0.0

def detect_and_split(raw):
    if '~' in raw:
        segs = re.split(r'~\s*', raw)
    else:
        segs = re.split(r'\s+(?=[A-Z][A-Z0-9]{1,2}\*)', raw.strip())
    return [s.strip() for s in segs if s.strip()]

def parse_835(raw_text):
    raw_text = raw_text.replace('\r\n', '\n').replace('\r', '\n')
    segments = detect_and_split(raw_text)
    transactions, current_tx, current_clp = [], None, None

    for seg in segments:
        els = seg.split('*')
        sid = els[0].strip()

        if sid == 'ST':
            current_tx = {'tx_id': els[2].strip() if len(els)>2 else '',
                          'bpr':{}, 'trn':{}, 'dtm':{}, 'payer':{}, 'payee':{}, 'claims':[]}
            current_clp = None
        elif sid == 'BPR' and current_tx is not None:
            current_tx['bpr'] = {
                'amount':         safe_float(els[2]) if len(els)>2 else 0,
                'payment_method': els[4].strip() if len(els)>4 else '',
                'check_date':     fmt_date(els[16]) if len(els)>16 and len(els[16].strip())==8 else '',
            }
        elif sid == 'TRN' and current_tx is not None:
            current_tx['trn'] = {
                'check_eft': els[2].strip() if len(els)>2 else '',
                'payer_id':  els[3].strip() if len(els)>3 else '',
            }
        elif sid == 'DTM' and current_tx is not None:
            qual = els[1].strip() if len(els)>1 else ''
            dval = fmt_date(els[2]) if len(els)>2 else ''
            if qual == '405': current_tx['dtm']['production_date'] = dval
            elif current_clp is not None:
                if qual == '232': current_clp['service_from'] = dval
                elif qual == '233': current_clp['service_to'] = dval
        elif sid == 'N1' and current_tx is not None:
            qual = els[1].strip() if len(els)>1 else ''
            name = els[2].strip() if len(els)>2 else ''
            npi  = els[4].strip() if len(els)>4 else ''
            if qual == 'PR': current_tx['payer']['name'] = name
            elif qual == 'PE': current_tx['payee'].update({'name': name, 'npi': npi})
        elif sid == 'N3' and current_tx is not None:
            current_tx['payer']['address'] = els[1].strip() if len(els)>1 else ''
        elif sid == 'N4' and current_tx is not None:
            city  = els[1].strip() if len(els)>1 else ''
            state = els[2].strip() if len(els)>2 else ''
            zip_  = els[3].strip() if len(els)>3 else ''
            current_tx['payer']['city_state_zip'] = f"{city}, {state} {zip_}".strip(', ')
        elif sid == 'REF' and current_tx is not None:
            qual = els[1].strip() if len(els)>1 else ''
            val  = els[2].strip() if len(els)>2 else ''
            if current_clp is None:
                if qual == 'TJ': current_tx['payee']['tax_id'] = val
            else:
                if qual == 'EA': current_clp['ref_ea'] = val
        elif sid == 'CLP' and current_tx is not None:
            current_clp = {
                'patient_control': els[1].strip() if len(els)>1 else '',
                'status_code':     els[2].strip() if len(els)>2 else '',
                'status_desc':     CLP_STATUS.get(els[2].strip() if len(els)>2 else '', ''),
                'charge_amount':   safe_float(els[3]) if len(els)>3 else 0,
                'paid_amount':     safe_float(els[4]) if len(els)>4 else 0,
                'patient_resp':    safe_float(els[5]) if len(els)>5 else 0,
                'claim_filing':    els[6].strip() if len(els)>6 else '',
                'payer_claim_id':  els[7].strip() if len(els)>7 else '',
                'adjustments':[], 'service_lines':[],
                'patient':{}, 'rendering':{}, 'payer_nm1':{}, 'subscriber':{},
                'service_from':'', 'service_to':'', 'ref_ea':'',
            }
            current_tx['claims'].append(current_clp)
        elif sid == 'CAS' and current_clp is not None:
            group = els[1].strip() if len(els)>1 else ''
            i = 2
            while i+1 < len(els):
                c = els[i].strip(); a = els[i+1].strip() if i+1 < len(els) else ''
                q = els[i+2].strip() if i+2 < len(els) else ''
                if c:
                    current_clp['adjustments'].append({
                        'group': group, 'group_desc': ADJ_GROUP.get(group, group),
                        'reason_code': c, 'reason_desc': ADJ_REASON.get(c, ''),
                        'amount': safe_float(a), 'quantity': q,
                    })
                i += 3
        elif sid == 'SVC' and current_clp is not None:
            svc_composite = els[1].strip() if len(els)>1 else ''
            parts = svc_composite.split(':')
            proc_qual = parts[0] if parts else ''
            proc_code = parts[1] if len(parts)>1 else svc_composite
            current_clp['service_lines'].append({
                'proc_qualifier':      proc_qual,
                'proc_qualifier_desc': PROC_QUAL.get(proc_qual, proc_qual),
                'proc_code':           proc_code,
                'submitted':           safe_float(els[2]) if len(els)>2 else 0,
                'paid':                safe_float(els[3]) if len(els)>3 else 0,
                'revenue_code':        els[4].strip() if len(els)>4 else '',
                'units':               safe_float(els[7]) if len(els)>7 else 0,
            })
        elif sid == 'NM1' and current_clp is not None:
            qual       = els[1].strip() if len(els)>1 else ''
            last_name  = els[3].strip() if len(els)>3 else ''
            first_name = els[4].strip() if len(els)>4 else ''
            id_qual    = els[8].strip() if len(els)>8 else ''
            id_val     = els[9].strip() if len(els)>9 else ''
            full_name  = f"{first_name} {last_name}".strip()
            if qual == 'QC':   current_clp['patient']    = {'name': full_name, 'id_qual': id_qual, 'id': id_val}
            elif qual == '74': current_clp['rendering']  = {'name': full_name, 'id_qual': id_qual, 'id': id_val}
            elif qual == 'PR': current_clp['payer_nm1']  = {'name': last_name,  'id_qual': id_qual, 'id': id_val}
            elif qual == 'GB': current_clp['subscriber'] = {'name': full_name, 'id_qual': id_qual, 'id': id_val}
        elif sid == 'SE' and current_tx is not None:
            transactions.append(current_tx)
            current_tx = None
            current_clp = None

    if current_tx is not None:
        transactions.append(current_tx)
    return transactions

# =====================================================================
#  EXCEL BUILDER
# =====================================================================

_s = Side(style='thin', color='AAAAAA')
BORDER = Border(left=_s, right=_s, top=_s, bottom=_s)
LEFT   = Alignment(horizontal='left',   vertical='center')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
MONEY  = '$#,##0.00'

SEC_COLORS = {
    'transaction': ('1F4E79', 'FFFFFF'),
    'claim':       ('2E75B6', 'FFFFFF'),
    'adjustment':  ('5BA3D9', 'FFFFFF'),
    'service':     ('9DC3E6', '1F3864'),
}
ALT_FILLS = {
    'transaction': 'D6E4F0',
    'claim':       'DDEEFF',
    'adjustment':  'EBF3FB',
    'service':     'F2F8FD',
}

def make_fill(hex_color):
    return PatternFill("solid", start_color=hex_color)

def cell_style(cell, bg, fg='000000', bold=False, money=False, center=False):
    cell.fill      = make_fill(bg)
    cell.font      = Font(name='Arial', size=10, bold=bold, color=fg)
    cell.border    = BORDER
    cell.alignment = CENTER if center else LEFT
    if money:
        cell.number_format = MONEY

COLUMNS = [
    ('Transaction #',       14, 'transaction'),
    ('Check/EFT #',         18, 'transaction'),
    ('Production Date',     15, 'transaction'),
    ('Payment Method',      16, 'transaction'),
    ('Payment Amount',      16, 'transaction'),
    ('Check Date',          13, 'transaction'),
    ('Payer Name',          28, 'transaction'),
    ('Payee Name',          22, 'transaction'),
    ('Payee NPI',           15, 'transaction'),
    ('Tax ID',              13, 'transaction'),
    ('Patient Control #',   18, 'claim'),
    ('Claim Status',        30, 'claim'),
    ('Patient Name',        20, 'claim'),
    ('Patient ID',          16, 'claim'),
    ('Rendering Provider',  20, 'claim'),
    ('Subscriber',          18, 'claim'),
    ('Payer (NM1)',          18, 'claim'),
    ('Payer Claim ID',      18, 'claim'),
    ('Charge Amount',       14, 'claim'),
    ('Paid Amount',         14, 'claim'),
    ('Patient Resp',        14, 'claim'),
    ('Service From',        13, 'claim'),
    ('Service To',          13, 'claim'),
    ('Claim Filing',        13, 'claim'),
    ('Ref EA',              12, 'claim'),
    ('Adj Group',           12, 'adjustment'),
    ('Adj Group Desc',      24, 'adjustment'),
    ('Reason Code',         13, 'adjustment'),
    ('Reason Description',  40, 'adjustment'),
    ('Adj Amount',          14, 'adjustment'),
    ('Proc Qualifier',      14, 'service'),
    ('Proc Code',           12, 'service'),
    ('Proc Type',           14, 'service'),
    ('Svc Submitted',       14, 'service'),
    ('Svc Paid',            13, 'service'),
    ('Revenue Code',        13, 'service'),
    ('Units',               10, 'service'),
]

MONEY_COLS = {'Payment Amount','Charge Amount','Paid Amount','Patient Resp',
              'Adj Amount','Svc Submitted','Svc Paid'}

def build_excel(txs, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "835 Remittance"
    ncols = len(COLUMNS)

    # Title
    ws.row_dimensions[1].height = 26
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    tc = ws.cell(1, 1, "835 Medical Remittance Advice - Full Detail")
    tc.font      = Font(name='Arial', bold=True, size=14, color='1F4E79')
    tc.fill      = make_fill('EBF3FB')
    tc.alignment = CENTER
    tc.border    = BORDER

    # Section band
    ws.row_dimensions[2].height = 18
    sections = ['transaction','claim','adjustment','service']
    labels   = ['TRANSACTION INFO','CLAIM INFO','ADJUSTMENTS (CAS)','SERVICE LINES (SVC)']
    current_sec = None
    sec_start_col = 1
    for ci, (hdr, w, sec) in enumerate(COLUMNS, 1):
        if sec != current_sec:
            if current_sec is not None:
                ws.merge_cells(start_row=2, start_column=sec_start_col, end_row=2, end_column=ci-1)
                bg, fg = SEC_COLORS[current_sec]
                c = ws.cell(2, sec_start_col)
                c.value = labels[sections.index(current_sec)]
                cell_style(c, bg, fg, bold=True, center=True)
                for fc in range(sec_start_col+1, ci):
                    ws.cell(2, fc).fill = make_fill(bg)
                    ws.cell(2, fc).border = BORDER
            current_sec = sec
            sec_start_col = ci
    ws.merge_cells(start_row=2, start_column=sec_start_col, end_row=2, end_column=ncols)
    bg, fg = SEC_COLORS[current_sec]
    c = ws.cell(2, sec_start_col)
    c.value = labels[sections.index(current_sec)]
    cell_style(c, bg, fg, bold=True, center=True)
    for fc in range(sec_start_col+1, ncols+1):
        ws.cell(2, fc).fill = make_fill(bg)
        ws.cell(2, fc).border = BORDER

    # Column headers
    ws.row_dimensions[3].height = 32
    for ci, (hdr, w, sec) in enumerate(COLUMNS, 1):
        bg, fg = SEC_COLORS[sec]
        c = ws.cell(3, ci, hdr)
        cell_style(c, bg, fg, bold=True, center=True)
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.freeze_panes = "A4"

    # Data
    data_row = 4
    for tx in txs:
        pm = tx['bpr'].get('payment_method', '')
        tx_vals = {
            'Transaction #':   tx['tx_id'],
            'Check/EFT #':     tx['trn'].get('check_eft', ''),
            'Production Date': tx['dtm'].get('production_date', ''),
            'Payment Method':  PAY_METHOD.get(pm, pm),
            'Payment Amount':  tx['bpr'].get('amount', 0),
            'Check Date':      tx['bpr'].get('check_date', ''),
            'Payer Name':      tx['payer'].get('name', ''),
            'Payee Name':      tx['payee'].get('name', ''),
            'Payee NPI':       tx['payee'].get('npi', ''),
            'Tax ID':          tx['payee'].get('tax_id', ''),
        }
        for clp in tx['claims']:
            clp_vals = {
                'Patient Control #':  clp['patient_control'],
                'Claim Status':       f"{clp['status_code']} - {clp['status_desc']}",
                'Patient Name':       clp['patient'].get('name', ''),
                'Patient ID':         clp['patient'].get('id', ''),
                'Rendering Provider': clp['rendering'].get('name', ''),
                'Subscriber':         clp['subscriber'].get('name', ''),
                'Payer (NM1)':        clp['payer_nm1'].get('name', ''),
                'Payer Claim ID':     clp['payer_claim_id'],
                'Charge Amount':      clp['charge_amount'],
                'Paid Amount':        clp['paid_amount'],
                'Patient Resp':       clp['patient_resp'],
                'Service From':       clp['service_from'],
                'Service To':         clp['service_to'],
                'Claim Filing':       clp['claim_filing'],
                'Ref EA':             clp['ref_ea'],
            }
            adj_rows = clp['adjustments'] if clp['adjustments'] else [{}]
            svc_rows = clp['service_lines'] if clp['service_lines'] else [{}]
            n_rows   = max(len(adj_rows), len(svc_rows))
            for ri in range(n_rows):
                alt = (data_row % 2 == 0)
                adj = adj_rows[ri] if ri < len(adj_rows) else {}
                svc = svc_rows[ri] if ri < len(svc_rows) else {}
                adj_vals = {
                    'Adj Group':          adj.get('group', ''),
                    'Adj Group Desc':     adj.get('group_desc', ''),
                    'Reason Code':        adj.get('reason_code', ''),
                    'Reason Description': adj.get('reason_desc', ''),
                    'Adj Amount':         adj.get('amount', '') if adj else '',
                }
                svc_vals = {
                    'Proc Qualifier': svc.get('proc_qualifier', ''),
                    'Proc Code':      svc.get('proc_code', ''),
                    'Proc Type':      svc.get('proc_qualifier_desc', ''),
                    'Svc Submitted':  svc.get('submitted', '') if svc else '',
                    'Svc Paid':       svc.get('paid', '') if svc else '',
                    'Revenue Code':   svc.get('revenue_code', ''),
                    'Units':          svc.get('units', '') if svc else '',
                }
                all_vals = {**tx_vals, **clp_vals, **adj_vals, **svc_vals}
                for ci, (hdr, w, sec) in enumerate(COLUMNS, 1):
                    val = all_vals.get(hdr, '')
                    c   = ws.cell(data_row, ci, val if val != 0 or hdr in MONEY_COLS else '')
                    bg_alt  = ALT_FILLS[sec] if alt else 'FFFFFF'
                    is_money = hdr in MONEY_COLS and isinstance(val, (int, float))
                    cell_style(c, bg_alt, money=is_money)
                data_row += 1

    # Totals
    money_col_indices = {ci for ci, (hdr, _, _s) in enumerate(COLUMNS, 1) if hdr in MONEY_COLS}
    for ci, (hdr, w, sec) in enumerate(COLUMNS, 1):
        c = ws.cell(data_row, ci)
        c.border = BORDER
        bg, fg = SEC_COLORS[sec]
        if ci == 1:
            c.value = "TOTAL"
            cell_style(c, bg, fg, bold=True, center=True)
        elif ci in money_col_indices:
            col_letter = get_column_letter(ci)
            c.value = f"=SUM({col_letter}4:{col_letter}{data_row-1})"
            c.number_format = MONEY
            c.font  = Font(name='Arial', size=10, bold=True)
            c.fill  = make_fill('BDD7EE')
            c.alignment = LEFT
        else:
            c.fill = make_fill(bg)

    wb.save(output_path)

    total_claims = sum(len(tx['claims']) for tx in txs)
    total_svc    = sum(len(clp.get('service_lines', [])) for tx in txs for clp in tx['claims'])
    total_adj    = sum(len(clp['adjustments']) for tx in txs for clp in tx['claims'])
    total_paid   = sum(tx['bpr'].get('amount', 0) for tx in txs)
    return {
        'transactions': len(txs),
        'claims':       total_claims,
        'service_lines': total_svc,
        'adjustments':  total_adj,
        'total_paid':   total_paid,
    }

# =====================================================================
#  GUI
# =====================================================================

BLUE_DARK  = '#1F4E79'
BLUE_MID   = '#2E75B6'
BLUE_LIGHT = '#EBF3FB'
WHITE      = '#FFFFFF'
GREEN      = '#1A7A4A'
RED        = '#C0392B'
GRAY       = '#F0F4F8'

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("835 EDI to Excel Converter")
        self.resizable(False, False)
        self.configure(bg=GRAY)
        self._center(520, 420)
        self._build_ui()

    def _center(self, w, h):
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        # Header banner
        header = tk.Frame(self, bg=BLUE_DARK, height=70)
        header.pack(fill='x')
        header.pack_propagate(False)
        tk.Label(header, text="835 EDI To Excel Converter",
                 font=('Arial', 18, 'bold'), bg=BLUE_DARK, fg=WHITE).pack(side='left', padx=20, pady=15)
        tk.Label(header, text="Medical Remittance Advice",
                 font=('Arial', 9), bg=BLUE_DARK, fg='#9DC3E6').pack(padx=5, pady=15)
        
        # Body
        body = tk.Frame(self, bg=GRAY, padx=30, pady=20)
        body.pack(fill='both', expand=True)

        # Input file
        tk.Label(body, text="Input File (.835 or .txt)",
                 font=('Arial', 10, 'bold'), bg=GRAY, fg=BLUE_DARK).pack(anchor='w')

        input_row = tk.Frame(body, bg=GRAY)
        input_row.pack(fill='x', pady=(4, 14))

        self.input_var = tk.StringVar()
        input_entry = tk.Entry(input_row, textvariable=self.input_var,
                               font=('Arial', 10), relief='solid', bd=1)
        input_entry.pack(side='left', fill='x', expand=True, ipady=6, padx=(0, 8))

        tk.Button(input_row, text="Browse...", command=self._browse_input,
                  font=('Arial', 10), bg=WHITE, fg=BLUE_DARK, relief='flat',
                  padx=12, cursor='hand2').pack(side='left', ipady=6)

        # Output file
        tk.Label(body, text="Output File (.xlsx)",
                 font=('Arial', 10, 'bold'), bg=GRAY, fg=BLUE_DARK).pack(anchor='w')

        out_row = tk.Frame(body, bg=GRAY)
        out_row.pack(fill='x', pady=(4, 20))

        self.output_var = tk.StringVar()
        out_entry = tk.Entry(out_row, textvariable=self.output_var,
                             font=('Arial', 10), relief='solid', bd=1, fg="#181414")
        out_entry.pack(side='left', fill='x', expand=True, ipady=6, padx=(0, 8))

        tk.Button(out_row, text="Browse...", command=self._browse_output,
                  font=('Arial', 10), bg=WHITE, fg=BLUE_DARK, relief='flat',
                  padx=12, cursor='hand2').pack(side='left', ipady=6)

        # Progress bar
        self.progress = ttk.Progressbar(body, mode='determinate', length=460 , maximum=100) 
        self.progress.pack(fill='x', pady=(0, 10))

        # Status label
        self.status_var = tk.StringVar(value="Select an 835 file to get started.")
        self.status_lbl = tk.Label(body, textvariable=self.status_var,
                                   font=('Arial', 9), bg=GRAY, fg='#444444',
                                   wraplength=440, justify='left')
        self.status_lbl.pack(anchor='w', pady=(0, 16))

        # Convert button
        self.convert_btn = tk.Button(body, text="  Convert to Excel  ",
                                     command=self._start_convert,
                                     font=('Arial', 13, 'bold'),
                                     bg=BLUE_DARK, fg=WHITE, relief='flat',
                                     padx=20, pady=10, cursor='hand2',
                                     activebackground=BLUE_DARK, activeforeground=WHITE)
        self.convert_btn.pack()

        # Open output button (hidden until conversion done)
        self.open_btn = tk.Button(body, text="  Open Excel File  ",
                                  command=self._open_output,
                                  font=('Arial', 11),
                                  bg=GREEN, fg=BLUE_DARK, relief='flat',
                                  padx=20, pady=8, cursor='hand2')
        self._output_path = None
        tk.Label(body, text="© 2026 Henry Hieu Nguyen. All rights reserved.",
                 font=('Arial', 7), bg=GRAY, fg="#03101D").pack(anchor='w')
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select 835 EDI File",
            filetypes=[("835 EDI Files", "*.835 *.txt *.edi *.dat"), ("All Files", "*.*")])
        if path:
            self.input_var.set(path)
            default_out = os.path.splitext(path)[0] + ".xlsx"
            self.output_var.set(default_out)
            self._set_status("File selected. Click 'Convert to Excel' to begin.", 'normal')
            self.open_btn.pack_forget()

    def _browse_output(self):
        path = filedialog.asksaveasfilename(
            title="Save Excel File As",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")])
        if path:
            self.output_var.set(path)

    def _set_status(self, msg, state='normal'):
        colors = {'normal': '#444444', 'success': GREEN, 'error': RED, 'working': BLUE_MID}
        self.status_var.set(msg)
        self.status_lbl.configure(fg=colors.get(state, '#444444'))

    def _start_convert(self):
        input_path  = self.input_var.get().strip()
        output_path = self.output_var.get().strip()

        if not input_path:
            messagebox.showwarning("No File", "Please select an 835 input file first.")
            return
        if not os.path.exists(input_path):
            messagebox.showerror("File Not Found", f"Cannot find:\n{input_path}")
            return
        if not output_path:
            output_path = os.path.splitext(input_path)[0] + ".xlsx"
            self.output_var.set(output_path)

        self.convert_btn.configure(state='disabled', text="Converting...")
        self.open_btn.pack_forget()
        self.progress.start(10)
        self._set_status("Converting, please wait...", 'working')
        threading.Thread(target=self._run_convert,
                         args=(input_path, output_path), daemon=True).start()

    def _run_convert(self, input_path, output_path):
        try:
            with open(input_path, 'r', encoding='utf-8', errors='replace') as f:
                raw = f.read()
            txs = parse_835(raw)
            if not txs:
                raise ValueError("No 835 transactions found in the file.")
            stats = build_excel(txs, output_path)
            self._output_path = output_path
            self.after(0, self._on_success, stats)
        except Exception as e:
            self.after(0, self._on_error, str(e))

    def _on_success(self, stats):
        self.progress.stop()
        self.progress['value'] = 100
        self.convert_btn.configure(state='normal', text="  Convert to Excel  ")
        msg = (f"Done!  {stats['transactions']} transaction(s)  |  "
               f"{stats['claims']} claim(s)  |  "
               f"{stats['service_lines']} service line(s)  |  "
               f"{stats['adjustments']} adjustment(s)  |  "
               f"Total Paid: ${stats['total_paid']:,.2f}")
        self._set_status(msg, 'success')
        self.open_btn.pack(pady=(12, 0))

    def _on_error(self, err):
        self.progress.stop()
        self.convert_btn.configure(state='normal', text="  Convert to Excel  ")
        self._set_status(f"Error: {err}", 'error')
        messagebox.showerror("Conversion Failed", err)

    def _open_output(self):
        if self._output_path and os.path.exists(self._output_path):
            import subprocess, platform
            if platform.system() == 'Windows':
                os.startfile(self._output_path)
            elif platform.system() == 'Darwin':
                subprocess.call(['open', self._output_path])
            else:
                subprocess.call(['xdg-open', self._output_path])


if __name__ == "__main__":
    app = App()
    app.mainloop()
