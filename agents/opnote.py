"""
agents/opnote.py
OPNOTE OP備註員
─────────────────────────────────────────────
在 DBC Base 產生「op備註」分頁：
  • 列的順序、日期分隔列、團號歸類、旅館名稱、底色 ＝ 直接沿用「課程安排」（COURSE/CHECKIN 寫完後才跑）
  • 欄位：編號 項目 出發日期 泊數 天數 註記 訂編 中文姓名 英文姓名 備註 OP備註
  • 科威把整團的 OP備註寫在該團第一列、以「#訂編」分段 → 每張訂單只取自己的段落，放在該訂單第一列
  • 本分頁每次整頁重寫，請不要在這裡手動編輯（「備註」是從課程安排帶過來的）
"""

import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from shared.config import COLOR, COURSE_COLS, SHEET_COURSE
from shared.gsheet import (
    get_spreadsheet, get_or_create_sheet, batch_update,
    req_header_format, req_separator_format, req_row_color, req_cell_color,
    req_borders, req_col_width,
)

SHEET_OPNOTE = 'op備註'
KEEP_COLS    = ['編號', '項目', '出發日期', '泊數', '天數', '註記', '訂編', '中文姓名', '英文姓名', '備註']
HEADERS      = KEEP_COLS + ['OP備註']
WIDTHS       = [45, 90, 80, 40, 45, 55, 60, 80, 160, 140, 460]
WEEKDAYS     = ('一', '二', '三', '四', '五', '六', '日')


def _s(v):
    return '' if v is None else str(v).strip()


def _ono(v):
    return _s(v).lstrip('0')


def split_op(text):
    """OP備註 → (開頭的全團說明, [(訂編集合, 段落文字), ...])。
    段落從「#訂編」開頭的行起算；連續幾行只有訂編（多張訂單共用一段）併成同一段。"""
    pre, blocks = [], []
    for line in str(text).replace('\r', '').split('\n'):
        if re.match(r'\s*#\s*\d{4,}', line):
            ids = {n.lstrip('0') for n in re.findall(r'#\s*(\d{4,})', line)}
            header_only = not re.sub(r'#\s*\d{4,}|[\s,，、/&+]', '', line)
            if blocks and blocks[-1]['open']:
                blocks[-1]['ids'] |= ids
                blocks[-1]['lines'].append(line)
                blocks[-1]['open'] = header_only
            else:
                blocks.append({'ids': ids, 'lines': [line], 'open': header_only})
        elif blocks:
            blocks[-1]['lines'].append(line)
            if line.strip():
                blocks[-1]['open'] = False
        else:
            pre.append(line)
    preamble = '\n'.join(pre)
    preamble = re.sub(r'^\s*OP\s*備註\s*[:：]?', '', preamble).strip()
    return preamble, [(b['ids'], '\n'.join(b['lines']).strip()) for b in blocks]


def build_op_notes(df_records):
    """回傳 (旅客→(團號,訂編), (團號,訂編)→該訂單的 OP 文字)"""
    who, teams = {}, {}
    for r in df_records:
        team, ono = _s(r.get('團號')), _ono(r.get('訂單編號'))
        vid = _s(r.get('旅客編號')).lstrip('0')
        if vid and vid != 'nan':
            who[('v', vid, ono)] = (team, ono)
        who[('n', ono, _s(r.get('中文姓名')))] = (team, ono)
        t = teams.setdefault(team, {'orders': [], 'texts': []})
        if ono not in t['orders']:
            t['orders'].append(ono)
        op = r.get('OP備註')
        if isinstance(op, str) and op.strip():
            t['texts'].append(op)

    notes = {}
    for team, t in teams.items():
        if not t['texts']:
            continue
        pre, blocks = split_op('\n'.join(t['texts']))
        used = set()
        for ono in t['orders']:
            parts = [pre] if pre else []
            for i, (ids, body) in enumerate(blocks):
                if ono in ids:
                    parts.append(body)
                    used.add(i)
            if parts:
                notes[(team, ono)] = '\n'.join(parts)
        # 訂編對不到團內任何訂單的段落（打錯號碼、訂單已取消）→ 放在該團第一張訂單，避免資訊消失
        orphan = [body for i, (_, body) in enumerate(blocks) if i not in used]
        if orphan and t['orders']:
            key = (team, t['orders'][0])
            extra = '【團內其他備註】\n' + '\n'.join(orphan)
            notes[key] = f"{notes[key]}\n{extra}" if key in notes else extra
    return who, notes


def _is_sep(row):
    return len(row) > 2 and row[2] in WEEKDAYS


def build_rows(course_vals, who, notes):
    """course_vals = 課程安排全部內容（第1列篩選、第2列標題、第3列起資料）"""
    hdr = course_vals[1]
    col = {h.strip(): i for i, h in enumerate(hdr) if h.strip()}
    missing = [c for c in KEEP_COLS + ['旅客編號'] if c not in col]
    if missing:
        raise RuntimeError(f'課程安排找不到欄位：{missing}')

    out, placed = [HEADERS], set()
    for row in course_vals[2:]:
        row = row + [''] * (len(COURSE_COLS) - len(row))
        if _is_sep(row):
            out.append(row[:7] + [''] * (len(HEADERS) - 7))   # 分隔列前 7 格版面與課程安排相同
            continue
        rec = [row[col[c]] for c in KEEP_COLS]
        op = ''
        ono = _ono(row[col['訂編']])
        if ono:
            vid = _s(row[col['旅客編號']]).lstrip('0')
            key = who.get(('v', vid, ono)) or who.get(('n', ono, _s(row[col['中文姓名']])))
            if key and key not in placed and key in notes:
                op = notes[key]
                placed.add(key)
        out.append(rec + [op])
    return out, placed


def _format(sh, ws, rows):
    sid, n = ws.id, len(HEADERS)
    total = len(rows)
    reqs = [req_header_format(sid, 1, n)]
    for i, row in enumerate(rows[1:], 2):
        if _is_sep(row):
            reqs.append(req_separator_format(sid, i, n))
            continue
        item = row[1].strip()
        if not item:
            continue
        bg = (COLOR['row_blue'] if '斑尾' in item else COLOR['row_orange'] if '湯澤' in item
              else COLOR['row_brown'] if '龍平' in item else COLOR['white'])
        reqs.append(req_row_color(sid, i, n, bg))
        if '含' in row[4]:
            reqs.append(req_cell_color(sid, i, 5, COLOR['yellow_bright']))
        if row[5].strip().startswith('專屬'):
            reqs.append(req_cell_color(sid, i, 6, COLOR['yellow_bright']))

    reqs.append(req_borders(sid, 1, total, 0, n))
    for ci, px in enumerate(WIDTHS):
        reqs.append(req_col_width(sid, ci, px))

    rng = lambda c1, c2: {'sheetId': sid, 'startRowIndex': 1, 'endRowIndex': total,
                          'startColumnIndex': c1, 'endColumnIndex': c2}
    reqs += [
        {'repeatCell': {'range': rng(0, n),
                        'cell': {'userEnteredFormat': {'verticalAlignment': 'TOP'}},
                        'fields': 'userEnteredFormat.verticalAlignment'}},
        {'repeatCell': {'range': rng(0, 8),
                        'cell': {'userEnteredFormat': {'horizontalAlignment': 'CENTER'}},
                        'fields': 'userEnteredFormat.horizontalAlignment'}},
        {'repeatCell': {'range': rng(n - 1, n),
                        'cell': {'userEnteredFormat': {'wrapStrategy': 'WRAP'}},
                        'fields': 'userEnteredFormat.wrapStrategy'}},
        {'updateSheetProperties': {'properties': {'sheetId': sid, 'gridProperties': {'frozenRowCount': 1}},
                                   'fields': 'gridProperties.frozenRowCount'}},
        {'setBasicFilter': {'filter': {'range': {'sheetId': sid, 'startRowIndex': 0, 'endRowIndex': total,
                                                 'startColumnIndex': 0, 'endColumnIndex': n}}}},
        {'autoResizeDimensions': {'dimensions': {'sheetId': sid, 'dimension': 'ROWS',
                                                 'startIndex': 0, 'endIndex': total}}},
    ]
    batch_update(sh, reqs)


def run(cleaner_output=None):
    print("=" * 50)
    print("OPNOTE OP備註員 啟動")
    print("=" * 50)

    if cleaner_output is None:
        from agents.cleaner import load
        cleaner_output = load()

    sh = get_spreadsheet()
    course_vals = sh.worksheet(SHEET_COURSE).get_all_values()
    if len(course_vals) < 3:
        raise RuntimeError('課程安排沒有資料，不更新 op備註')

    who, notes = build_op_notes(cleaner_output['df_records'])
    rows, placed = build_rows(course_vals, who, notes)

    ws = get_or_create_sheet(sh, SHEET_OPNOTE, rows=len(rows), cols=len(HEADERS))
    # 整頁清空（內容＋格式＋舊篩選器）後重寫，列數依本次資料調整
    batch_update(sh, [{'clearBasicFilter': {'sheetId': ws.id}},
                      {'updateCells': {'range': {'sheetId': ws.id},
                                       'fields': 'userEnteredValue,userEnteredFormat'}}])
    ws.resize(rows=len(rows), cols=len(HEADERS))
    ws.update(values=rows, range_name='A1', value_input_option='RAW')
    _format(sh, ws, rows)

    print(f"  OK「{SHEET_OPNOTE}」已更新：{len(rows) - 1} 列，{len(placed)} 張訂單有 OP備註")
    lost = len(set(notes) - placed)
    if lost:
        print(f"  ⚠ 有 {lost} 張訂單的 OP備註在課程安排找不到對應旅客，未顯示")
    return {'rows': len(rows) - 1, 'orders_with_note': len(placed), 'unplaced': lost}


if __name__ == '__main__':
    run()
