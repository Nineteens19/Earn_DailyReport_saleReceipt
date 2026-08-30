#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Receipt to ExcelGLJNL / GLJNL Converter
Converts daily sales receipt text files (CP874 Thai) into GL Journal format (ExcelGLJNL.xlsx and GLJNL.TXT)
"""

import os
import sys
import glob
import re
import argparse
import openpyxl

# Box drawing bytes for CP874 / Thai DOS reporting
BOX_TOP_LEFT = 0x80      # ┌
BOX_TOP_RIGHT = 0x81     # ┐
BOX_BOT_LEFT = 0x82      # └
BOX_BOT_RIGHT = 0x83     # ┘
BOX_V = 0x84             # │
BOX_H = 0x85             # ─
BOX_T_LEFT = 0x86        # ├
BOX_T_RIGHT = 0x87       # ┤
BOX_T_BOT = 0x88         # ┴
BOX_T_TOP = 0x89         # ┬
BOX_CROSS = 0x8A         # ┼


def number_to_words_thai_baht(amount: float) -> str:
    """Convert a numeric amount in Thai Baht to English words."""
    units = ['', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE']
    teens = ['TEN', 'ELEVEN', 'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN', 'SEVENTEEN', 'EIGHTEEN', 'NINETEEN']
    tens = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY']
    
    def convert_hundreds(n: int) -> str:
        res = []
        if n >= 100:
            res.append(units[n // 100] + ' HUNDRED')
            n %= 100
        if 10 <= n <= 19:
            res.append(teens[n - 10])
        elif n >= 20:
            t = tens[n // 10]
            u = units[n % 10]
            if u:
                res.append(f'{t} {u}')
            else:
                res.append(t)
        elif n > 0:
            res.append(units[n])
        return ' '.join(res)

    def convert_integer(n: int) -> str:
        if n == 0:
            return 'ZERO'
        chunks = []
        scales = ['', 'THOUSAND', 'MILLION', 'BILLION']
        scale_idx = 0
        while n > 0:
            chunk = n % 1000
            if chunk > 0:
                c_str = convert_hundreds(chunk)
                if scales[scale_idx]:
                    chunks.append(f'{c_str} {scales[scale_idx]}')
                else:
                    chunks.append(c_str)
            n //= 1000
            scale_idx += 1
        return ' '.join(reversed(chunks))

    baht = int(amount)
    satang = int(round((amount - baht) * 100))
    
    baht_words = convert_integer(baht)
    if satang > 0:
        satang_words = convert_integer(satang)
        return f'({baht_words} BAHT AND {satang_words} SATANG ONLY).'
    else:
        return f'({baht_words} BAHT ONLY).'


def load_master_ref(ref_file: str) -> dict:
    """Load Reference Type to Account Code mapping from MasterRef.xlsx"""
    ref_map = {}
    if not os.path.exists(ref_file):
        print(f"[WARN] MasterRef file not found at {ref_file}, using defaults.")
        return {
            'credit card': {'ac_code': '01000B#TTB', 'ac_desc': 'TTB-GISB(C/C)#838-2-00367-4'},
            't/f': {'ac_code': '01001TTB09', 'ac_desc': 'TTB-GISB(S/A)#838-2-00367-4'},
            'cash': {'ac_code': '01001TTB09', 'ac_desc': 'TTB-GISB(S/A)#838-2-00367-4'}
        }

    wb = openpyxl.load_workbook(ref_file)
    ws = wb.active
    
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        ref_type = str(row[0]).strip().lower()
        ac_code = str(row[1]).strip() if len(row) > 1 and row[1] else ''
        ac_desc = str(row[2]).strip() if len(row) > 2 and row[2] else ''
        
        # Default fallback account description if not specified in 3rd column
        if not ac_desc:
            if '01001TTB' in ac_code:
                ac_desc = 'TTB-GISB(S/A)#838-2-00367-4'
            elif '01000B#' in ac_code:
                ac_desc = 'TTB-GISB(C/C)#838-2-00367-4'
            else:
                ac_desc = 'TTB-GISB(S/A)#838-2-00367-4'

        ref_map[ref_type] = {
            'ac_code': ac_code,
            'ac_desc': ac_desc
        }

    return ref_map


def parse_receipt_file(fpath: str, ref_map: dict) -> dict:
    """Parse a single receipt text file encoded in CP874."""
    with open(fpath, 'rb') as f:
        raw = f.read()

    # Decode using cp874 with replace for safety
    text = raw.decode('cp874', errors='replace')
    
    # 1. Receipt No
    rcpt_match = re.search(r'RECEIPT NO\.:\s*([A-Za-z0-9]+)', text)
    rcpt_no = rcpt_match.group(1) if rcpt_match else ''
    
    # 2. Date
    date_match = re.search(r'DATE\s*:\s*(\d{2}/\d{2}/\d{2})', text)
    date_val = date_match.group(1) if date_match else ''
    
    # 3. Customer / Student Name & Reference & Total
    lines = text.splitlines()
    cust_name = ''
    ref_val = ''
    total_val = 0.0
    
    for i, line in enumerate(lines):
        if 'Customer No.:' in line or 'RECEIPT NO.:' in line:
            if i + 1 < len(lines):
                next_line = lines[i+1].replace('"', '').strip()
                if 'DATE' in next_line:
                    raw_cust = next_line.split('DATE')[0].strip()
                else:
                    raw_cust = next_line
                # Remove leading non-alphanumeric/special bytes (e.g. \xa0, \x86)
                raw_cust = re.sub(r'^[^\w]+', '', raw_cust)
                cust_name = raw_cust
        if 'Reference:' in line:
            m = re.search(r'Reference:\s*([^"]*)', line)
            if m:
                ref_val = m.group(1).strip()
        if 'Total' in line:
            m = re.search(r'Total[^\d]*([\d,]+\.\d{2})', line)
            if m:
                total_val = float(m.group(1).replace(',', ''))
                
    # Parse nickname & year for short description
    # e.g. 'OKAFOR Joanna Ekenechukwu (JoJo) Y.6B' -> 'JoJo Y.6B'
    nick_match = re.search(r'\(([^)]+)\)\s*(Y\.[^\s]+|Rec\.[^\s]+|Year\s*\d+|[A-Za-z0-9\.]+)?', cust_name)
    if nick_match:
        nick = nick_match.group(1).strip()
        yr = nick_match.group(2).strip() if nick_match.group(2) else ''
        short_desc = f'{nick} {yr}'.strip()
    else:
        # If no nickname, extract first name and class/year if any
        short_desc = cust_name[:20].strip()

    # Extract short receipt number for line item (e.g. HSB2608239 -> HSB239)
    prefix_match = re.match(r'^([A-Za-z]+)', rcpt_no)
    prefix = prefix_match.group(1) if prefix_match else 'HSB'
    # Last 3 digits or number
    digits_match = re.search(r'(\d{3,})$', rcpt_no)
    if digits_match:
        # Take last 3 digits
        last_digits = digits_match.group(1)[-3:]
        short_rcpt = f"{prefix}{last_digits}"
    else:
        short_rcpt = rcpt_no

    # Map Reference
    ref_info = ref_map.get(ref_val.lower(), {
        'ac_code': '01001TTB09',
        'ac_desc': 'TTB-GISB(S/A)#838-2-00367-4'
    })

    return {
        'file': fpath,
        'rcpt_no': rcpt_no,
        'short_rcpt': short_rcpt,
        'date': date_val,
        'cust_name': cust_name,
        'short_desc': short_desc,
        'ref_val': ref_val,
        'ac_code': ref_info['ac_code'],
        'ac_desc': ref_info['ac_desc'],
        'total': total_val
    }


def format_debit_row(ac_code: str, dept_bytes: bytes, desc: str, amt: float) -> bytes:
    """Format debit line matching GLJNL.TXT exact byte positions."""
    part1 = f'\"  {ac_code:<16}'.encode('latin1')
    part2 = b' ' + dept_bytes + b' '
    part3 = f'  {desc:<37}'.encode('latin1')
    part4 = f'{amt:>13.2f}\"'.encode('latin1')
    return part1 + part2 + part3 + part4


def format_credit_row(ac_code: str, dept_bytes: bytes, desc: str, amt: float) -> bytes:
    """Format credit line matching GLJNL.TXT exact byte positions."""
    part1 = f'\"  {ac_code:<16}'.encode('latin1')
    part2 = b' ' + dept_bytes + b' '
    part3 = f'  {desc:<37}'.encode('latin1')
    part4 = f'                {amt:>13.2f}\"'.encode('latin1')
    return part1 + part2 + part3 + part4


def format_desc_row(short_desc: str, short_rcpt: str) -> bytes:
    """Format second description line e.g. REV/JoJo Y.6B (HSB239)"""
    s = f'\"                            REV/{short_desc} ({short_rcpt})\"'
    return s.encode('latin1')


def decode_byte_line_for_excel(raw_line: bytes) -> str:
    """
    Decode raw line bytes for Excel cell:
    - Bytes 0x80..0x9F are converted to chr(b)
    - Bytes 0xA0..0xFF are decoded as CP874 (Thai Unicode)
    - ASCII bytes are converted to chr(b)
    """
    out = []
    for b in raw_line:
        if b in (0x0D, 0x0A):
            continue
        if 0x80 <= b <= 0x9F:
            out.append(chr(b))
        elif b >= 0xA0:
            out.append(bytes([b]).decode('cp874', errors='replace'))
        else:
            out.append(chr(b))
    return ''.join(out)


def generate_gl_journal(receipts: list, output_txt: str, output_xlsx: str, rv_no: str = None, rv_date: str = None):
    """Generate both GLJNL.TXT and ExcelGLJNL.xlsx."""
    if not receipts:
        print("[WARN] No receipts provided to generate GL journal.")
        return

    # Sort receipts by receipt number
    receipts = sorted(receipts, key=lambda r: r['rcpt_no'])

    # Determine date
    if not rv_date:
        rv_date = receipts[-1]['date'] if receipts[-1]['date'] else '28/08/26'

    # Determine RV number
    if not rv_no:
        date_parts = rv_date.split('/')
        if len(date_parts) == 3:
            # DD/MM/YY -> RVB + YY + MM + '045'
            rv_no = f"RVB{date_parts[2]}{date_parts[1]}045"
        else:
            rv_no = "RVB2608045"

    # Determine receipt number range for Description header
    # e.g. HSB222-224 or HSB239-247
    first_short = receipts[0]['short_rcpt']
    last_short = receipts[-1]['short_rcpt']
    
    m_last_digits = re.search(r'(\d+)$', last_short)
    if first_short == last_short:
        rcpt_range_str = first_short
    elif m_last_digits and first_short.startswith(last_short[:re.search(r'\d', last_short).start()]):
        rcpt_range_str = f"{first_short}-{m_last_digits.group(1)}"
    else:
        rcpt_range_str = f"{first_short}-{last_short}"

    # Department code in Thai CP874: ขาย2 -> \xa2\xd2\xc22
    dept_bytes = 'ขาย2'.encode('cp874')

    # Total amounts
    total_amount = sum(r['total'] for r in receipts)
    amount_words = number_to_words_thai_baht(total_amount)

    raw_lines = []

    # 1. Header (lines 1..9)
    raw_lines.append(b'\x1b!\x01\r\n')
    raw_lines.append(b'\r\n')
    raw_lines.append(b'\r\n')
    raw_lines.append(b'"  MBf TAYLORS LIMITED"\r\n')
    raw_lines.append(b'"2/1 Yen Akart Soi 2, Yen Akart Rd.,\xa0Chongnontri, Yannawa, Bangkok 10120"\r\n')
    raw_lines.append(f'"                                                               RV.NO.   {rv_no}"\r\n'.encode('latin1'))
    raw_lines.append(f'"                                                               DATE   {rv_date}"\r\n'.encode('latin1'))
    raw_lines.append(b'"RECEIPT VOUCHER"\r\n')
    raw_lines.append(f'"Description          Reverse/Students pay uniform ({rcpt_range_str})"\r\n'.encode('latin1'))

    # 2. Table Box Header (lines 10..12)
    # Line 10: Top border
    line10 = bytes([BOX_TOP_LEFT]) + bytes([BOX_H]*16) + bytes([BOX_T_TOP]) + bytes([BOX_H]*6) + bytes([BOX_T_TOP]) + bytes([BOX_H]*36) + bytes([BOX_T_TOP]) + bytes([BOX_H]*15) + bytes([BOX_T_TOP]) + bytes([BOX_H]*15) + bytes([BOX_TOP_RIGHT])
    raw_lines.append(b'"' + line10 + b'"\r\n')

    # Line 11: Column titles
    line11 = bytes([BOX_V]) + b'    A/C Code    ' + bytes([BOX_V]) + b' Dept ' + bytes([BOX_V]) + b'            Description             ' + bytes([BOX_V]) + b'     Debit     ' + bytes([BOX_V]) + b'     Credit    ' + bytes([BOX_V])
    raw_lines.append(b'"' + line11 + b'"\r\n')

    # Line 12: Middle header separator
    line12 = bytes([BOX_T_LEFT]) + bytes([BOX_H]*16) + bytes([BOX_CROSS]) + bytes([BOX_H]*6) + bytes([BOX_CROSS]) + bytes([BOX_H]*36) + bytes([BOX_CROSS]) + bytes([BOX_H]*15) + bytes([BOX_CROSS]) + bytes([BOX_H]*15) + bytes([BOX_T_RIGHT])
    raw_lines.append(b'"' + line12 + b'"\r\n')

    # 3. Data Rows: Debit entries
    for r in receipts:
        raw_lines.append(format_debit_row(r['ac_code'], dept_bytes, r['ac_desc'], r['total']) + b'\r\n')
        raw_lines.append(format_desc_row(r['short_desc'], r['short_rcpt']) + b'\r\n')

    # 4. Data Rows: Credit entries (02004Q ACCRUED PETTY CASH)
    for r in receipts:
        raw_lines.append(format_credit_row('02004Q', dept_bytes, 'ACCRUED PETTY CASH', r['total']) + b'\r\n')
        raw_lines.append(format_desc_row(r['short_desc'], r['short_rcpt']) + b'\r\n')

    # 5. Padding to maintain standard 52-line voucher height
    data_lines_count = len(receipts) * 4
    required_empty_lines = max(0, 31 - data_lines_count)
    for _ in range(required_empty_lines):
        raw_lines.append(b'\r\n')

    # 6. Table Footer / Total summary
    # Line 44: Pre-total separator
    line44 = bytes([BOX_T_LEFT]) + bytes([BOX_H]*16) + bytes([BOX_T_BOT]) + bytes([BOX_H]*6) + bytes([BOX_T_BOT]) + bytes([BOX_H]*36) + bytes([BOX_CROSS]) + bytes([BOX_H]*15) + bytes([BOX_CROSS]) + bytes([BOX_H]*15) + bytes([BOX_T_RIGHT])
    raw_lines.append(b'"' + line44 + b'"\r\n')

    # Line 45: Summary Total
    words_field = f"{amount_words:<60}"
    line45 = f'\"\x84{words_field}\x84{total_amount:>14.2f} \x84{total_amount:>14.2f} \x84\"'.encode('latin1')
    raw_lines.append(line45 + b'\r\n')

    # Line 46: Post-total separator
    line46 = bytes([BOX_T_LEFT]) + bytes([BOX_H]*32) + bytes([BOX_T_TOP]) + bytes([BOX_H]*27) + bytes([BOX_CROSS]) + bytes([BOX_H]*15) + bytes([BOX_T_BOT]) + bytes([BOX_H]*15) + bytes([BOX_T_RIGHT])
    raw_lines.append(b'"' + line46 + b'"\r\n')

    # Line 47: Prepared By / Check By row 1
    line47 = f'\"\x84                                \x84                           \x84                               \x84\"'.encode('latin1')
    raw_lines.append(line47 + b'\r\n')

    # Line 48: Prepared By / Check By titles
    line48 = f'\"\x84 Prepared By:  _____________    \x84 Check By:  ______________ \x84                               \x84\"'.encode('latin1')
    raw_lines.append(line48 + b'\r\n')

    # Line 49: Sign separator & Received line
    line49 = bytes([BOX_T_LEFT]) + bytes([BOX_H]*32) + bytes([BOX_CROSS]) + bytes([BOX_H]*27) + bytes([BOX_T_RIGHT]) + b' ___________________________   ' + bytes([BOX_V])
    raw_lines.append(b'"' + line49 + b'"\r\n')

    # Line 50: Date underline
    line50 = f'\"\x84                                \x84                           \x84       ____/___/_____          \x84\"'.encode('latin1')
    raw_lines.append(line50 + b'\r\n')

    # Line 51: Sign names
    line51 = b'"\x84 K.Amorn T. : \xa0_____________    \x84 K.Somboon S.: ___________ \x84         Received By           \x84"\r\n'
    raw_lines.append(line51)

    # Line 52: Bottom border
    line52 = bytes([BOX_BOT_LEFT]) + bytes([BOX_H]*32) + bytes([BOX_T_BOT]) + bytes([BOX_H]*27) + bytes([BOX_T_BOT]) + bytes([BOX_H]*31) + bytes([BOX_BOT_RIGHT])
    raw_lines.append(b'"' + line52 + b'"\r\n')

    # Save to TXT file
    os.makedirs(os.path.dirname(os.path.abspath(output_txt)), exist_ok=True)
    with open(output_txt, 'wb') as f:
        for l in raw_lines:
            f.write(l)
    print(f"[OK] Saved text journal report to: {output_txt}")

    # Save to Excel file
    os.makedirs(os.path.dirname(os.path.abspath(output_xlsx)), exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GLJNL (2)"

    # Row 1: Header
    ws.cell(row=1, column=1, value="Column1")

    # Rows 2..N: Decode each line
    for idx, r_line in enumerate(raw_lines, start=2):
        if idx == 2:
            # Control character for printer escape
            ws.cell(row=idx, column=1, value="_x001B_!_x0001_")
        else:
            decoded_val = decode_byte_line_for_excel(r_line)
            ws.cell(row=idx, column=1, value=decoded_val)

    wb.save(output_xlsx)
    print(f"[OK] Saved Excel journal to: {output_xlsx}")


def main():
    parser = argparse.ArgumentParser(description="Convert Thai CP874 Receipts to ExcelGLJNL format.")
    parser.add_argument("--receipt-dir", default="./Receipt", help="Directory containing receipt .TXT files")
    parser.add_argument("--ref-file", default="./Ref/MasterRef.xlsx", help="Path to MasterRef.xlsx")
    parser.add_argument("--output-dir", default="./RV", help="Directory to save output files")
    parser.add_argument("--rv-no", default=None, help="Voucher Number (e.g. RVB2608045)")
    parser.add_argument("--rv-date", default=None, help="Voucher Date (e.g. 28/08/26)")
    args = parser.parse_args()

    # Determine base directory
    base_dir = os.path.dirname(os.path.abspath(__file__))
    receipt_dir = os.path.abspath(os.path.join(base_dir, args.receipt_dir))
    ref_file = os.path.abspath(os.path.join(base_dir, args.ref_file))
    output_dir = os.path.abspath(os.path.join(base_dir, args.output_dir))

    print("=" * 60)
    print(" Daily Sales Receipt to ExcelGLJNL Converter")
    print("=" * 60)
    print(f"Receipt Directory: {receipt_dir}")
    print(f"Master Ref File  : {ref_file}")
    print(f"Output Directory : {output_dir}")

    # Load master mapping
    ref_map = load_master_ref(ref_file)
    print(f"Loaded {len(ref_map)} Reference Mappings from MasterRef:")
    for k, v in ref_map.items():
        print(f"  - [{k}] -> A/C Code: {v['ac_code']}, Desc: {v['ac_desc']}")

    # Find receipt files without case-insensitive duplication (Windows/NTFS safe)
    receipt_files = []
    if os.path.exists(receipt_dir):
        seen_filenames = set()
        for fname in sorted(os.listdir(receipt_dir)):
            if fname.lower().endswith(".txt"):
                norm_name = fname.lower()
                if norm_name not in seen_filenames:
                    seen_filenames.add(norm_name)
                    receipt_files.append(os.path.join(receipt_dir, fname))

    if not receipt_files:
        print(f"\n[INFO] ไม่พบไฟล์ใบเสร็จ (.TXT) ในโฟลเดอร์: {receipt_dir}")
        print("  -> กรุณานำไฟล์ใบเสร็จ (.TXT) มาวางในโฟลเดอร์ Receipt แล้วกดรันใหม่อีกครั้งครับ")
        sys.exit(0)

    print(f"\nFound {len(receipt_files)} receipt files to process:")
    receipts = []
    seen_rcpt_numbers = set()
    for fpath in receipt_files:
        r = parse_receipt_file(fpath, ref_map)
        if not r['rcpt_no']:
            continue
        # Extra safety check: prevent duplicate receipt numbers
        if r['rcpt_no'] in seen_rcpt_numbers:
            print(f"  [WARN] ข้ามไฟล์ซ้ำ: {os.path.basename(fpath)} (เลขที่ใบเสร็จ {r['rcpt_no']} ถูกประมวลผลไปแล้ว)")
            continue
        seen_rcpt_numbers.add(r['rcpt_no'])
        receipts.append(r)
        print(f"  * {os.path.basename(fpath):<12} | No: {r['rcpt_no']:<12} | Date: {r['date']:<8} | Ref: {r['ref_val']:<11} | Total: {r['total']:>8.2f} | {r['short_desc']}")

    output_txt = os.path.join(output_dir, "GLJNL.TXT")
    output_xlsx = os.path.join(output_dir, "ExcelGLJNL.xlsx")

    print("\nGenerating Journal files...")
    generate_gl_journal(receipts, output_txt, output_xlsx, rv_no=args.rv_no, rv_date=args.rv_date)
    print("\n[SUCCESS] Conversion completed successfully!")


if __name__ == "__main__":
    main()
