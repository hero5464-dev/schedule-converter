#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
直播间排班表格式转换工具
功能：将横排排班表（行=直播间，列=日期，单元格="人名：时间"）
      转换为财务排班表纵排格式（每行一条记录：直播间+主播+助播+时间）
依赖：openpyxl（pip install openpyxl）
用法：python 排班表转换.py 输入文件.xlsx [月份sheet名] [输出文件名.xlsx]
示例：python 排班表转换.py 排班表.xlsx "6月份排班表" 6月财务排班表.xlsx
"""

import sys
import re
from datetime import datetime, timedelta
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
except ImportError:
    print("缺少依赖，请先安装：pip install openpyxl")
    sys.exit(1)


# ======================== 配置区 ========================
# 直播间号码映射（可按需修改）
# 键=原表A列文本，值=输出时的简写
ROOM_NUM_MAP = {
    "9号直播间": "9号",
    "2号直播间": "2号",
    "4号直播间": "4号",
    "3号直播间": "3号",
}

# 默认输出列宽
COLUMN_WIDTHS = {
    'A': 12, 'B': 35, 'C': 10, 'D': 20,
    'E': 20, 'F': 10, 'G': 20, 'H': 20
}
# ========================================================


def parse_excel_date(val):
    """将Excel日期值转为datetime"""
    if isinstance(val, (int, float)):
        return datetime(1899, 12, 30) + timedelta(days=int(val))
    elif isinstance(val, datetime):
        return val
    return None


def parse_cell_text(text, date):
    """
    解析单元格混合文本，提取人名和时间
    支持格式：
      - "张三：14:00-19:00"
      - "张三：14:00-19:00 李四：19:00-24:00"
      - "张三：14:00-19:00\n李四：19:00-24:00"（换行分隔）
      - 全角/半角冒号、全角/半角连字符
    """
    if not text or '休息' in str(text):
        return []

    text = str(text).strip()
    # 统一分隔符
    text = text.replace('\n', '  ')   # 换行→空格
    text = text.replace('：', ':')     # 全角冒号→半角

    # 正则匹配：人名(1-5个中文字) : 时间-时间
    pattern = r'([\u4e00-\u9fa5]{1,5})\s*[:：]\s*(\d{1,2}:\d{2})\s*[-~—–]\s*(\d{1,2}:\d{2})'
    matches = re.findall(pattern, text)

    results = []
    for name, start_str, end_str in matches:
        try:
            sh, sm = start_str.split(':')
            eh, em = end_str.split(':')
            start_dt = date.replace(hour=int(sh), minute=int(sm))
            if int(eh) == 24:
                # 24:00 = 次日0:00
                end_dt = date.replace(hour=0, minute=0) + timedelta(days=1)
            else:
                end_dt = date.replace(hour=int(eh), minute=int(em))
            results.append((name, start_dt, end_dt))
        except (ValueError, AttributeError):
            continue

    return results


def read_schedule_sheet(ws):
    """
    读取横排排班表，返回主播列表和助播列表
    返回：
      hosts: [{room_num, room_name, name, start, end}, ...]
      assistants: [{room_num, name, start, end}, ...]
    """
    # 1. 读取日期行（第1行，从C列开始）
    dates = {}
    for col in range(3, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        date = parse_excel_date(val)
        if date:
            dates[col] = date

    # 2. 识别行分组（直播间号码 + 子直播间名称/助播）
    current_room_num = None
    current_room_names = []
    row_info = []

    for row in range(2, ws.max_row + 1):
        a_val = ws.cell(row=row, column=1).value
        b_val = ws.cell(row=row, column=2).value

        if a_val:
            current_room_num = a_val
            current_room_names = []

        if not b_val or b_val in ('·', ):
            continue

        if b_val == '助播':
            row_info.append({
                'row': row,
                'room_num': current_room_num,
                'room_names': list(current_room_names),
                'role': '助播'
            })
        else:
            current_room_names.append(b_val)
            row_info.append({
                'row': row,
                'room_num': current_room_num,
                'room_name': b_val,
                'role': '主播'
            })

    # 3. 解析每个单元格
    hosts = []
    assistants = []

    for ri in row_info:
        row = ri['row']
        room_num = ri['room_num']

        for col, date in dates.items():
            cell_val = ws.cell(row=row, column=col).value
            if not cell_val:
                continue

            parsed = parse_cell_text(cell_val, date)
            for name, start, end in parsed:
                if ri['role'] == '主播':
                    hosts.append({
                        'room_num': room_num,
                        'room_name': ri['room_name'],
                        'name': name,
                        'start': start,
                        'end': end
                    })
                else:
                    assistants.append({
                        'room_num': room_num,
                        'name': name,
                        'start': start,
                        'end': end
                    })

    return hosts, assistants


def match_hosts_assistants(hosts, assistants):
    """
    智能配对：同一直播间同一天，按时间重叠度配对主播和助播
    返回：[{直播间号码, 直播间名称, 主播信息, 助播信息}, ...]
    """
    # 按 (直播间号码, 日期) 分组
    host_groups = defaultdict(list)
    for h in hosts:
        key = (h['room_num'], h['start'].date())
        host_groups[key].append(h)

    assistant_groups = defaultdict(list)
    for a in assistants:
        key = (a['room_num'], a['start'].date())
        assistant_groups[key].append(a)

    output_rows = []
    all_keys = set(host_groups.keys()) | set(assistant_groups.keys())

    for key in sorted(all_keys, key=lambda x: (str(x[0]), x[1])):
        room_num, date = key
        day_hosts = sorted(host_groups.get(key, []), key=lambda x: x['start'])
        day_assistants = sorted(assistant_groups.get(key, []), key=lambda x: x['start'])

        # 直播间号码简写
        room_num_short = ROOM_NUM_MAP.get(room_num, room_num)

        # 贪心配对：每个主播找时间重叠最大的未配对助播
        used = set()

        for h in day_hosts:
            best_idx = None
            best_overlap = 0

            for i, a in enumerate(day_assistants):
                if i in used:
                    continue
                overlap_start = max(h['start'], a['start'])
                overlap_end = min(h['end'], a['end'])
                if overlap_start < overlap_end:
                    overlap_sec = (overlap_end - overlap_start).total_seconds()
                    if overlap_sec > best_overlap:
                        best_overlap = overlap_sec
                        best_idx = i

            a = day_assistants[best_idx] if best_idx is not None else None
            if best_idx is not None:
                used.add(best_idx)

            output_rows.append({
                '直播间号码': room_num_short,
                '直播间名称': h['room_name'],
                '主播': h['name'],
                '开始时间': h['start'],
                '结束时间': h['end'],
                '助播': a['name'] if a else None,
                '助播开始时间': a['start'] if a else None,
                '助播结束时间': a['end'] if a else None
            })

        # 未配对的助播
        for i, a in enumerate(day_assistants):
            if i not in used:
                output_rows.append({
                    '直播间号码': room_num_short,
                    '直播间名称': '',
                    '主播': None,
                    '开始时间': None,
                    '结束时间': None,
                    '助播': a['name'],
                    '助播开始时间': a['start'],
                    '助播结束时间': a['end']
                })

    return output_rows


def write_output(rows, output_path):
    """写入财务排班表模板格式的xlsx文件"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '主播及助播排班表'

    headers = ['直播间号码', '直播间名称', '主播', '开始时间', '结束时间', '助播', '开始时间', '结束时间']
    ws.append(headers)

    for r in rows:
        ws.append([
            r['直播间号码'], r['直播间名称'],
            r['主播'], r['开始时间'], r['结束时间'],
            r['助播'], r['助播开始时间'], r['助播结束时间']
        ])

    # 样式
    header_font = Font(bold=True)
    header_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=8):
        for cell in row:
            cell.border = thin_border
            if cell.value and isinstance(cell.value, datetime):
                cell.number_format = 'YYYY-MM-DD HH:MM'

    for col_letter, width in COLUMN_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    wb.save(output_path)


def convert(input_path, sheet_name=None, output_path=None):
    """
    主转换函数
    input_path:  输入xlsx文件路径
    sheet_name:  要转换的sheet名（默认取第1个sheet）
    output_path: 输出xlsx文件路径（默认=输入文件名_转换结果.xlsx）
    """
    wb = openpyxl.load_workbook(input_path, data_only=True)

    if sheet_name:
        if sheet_name not in wb.sheetnames:
            print(f"错误：找不到Sheet「{sheet_name}」")
            print(f"可用的Sheet：{', '.join(wb.sheetnames)}")
            sys.exit(1)
        ws = wb[sheet_name]
    else:
        ws = wb.active
        print(f"使用默认Sheet：{ws.title}")

    # 读取数据
    hosts, assistants = read_schedule_sheet(ws)
    print(f"解析到 {len(hosts)} 条主播班次，{len(assistants)} 条助播班次")

    # 配对
    rows = match_hosts_assistants(hosts, assistants)
    print(f"生成 {len(rows)} 行纵排记录")

    # 输出文件名
    if not output_path:
        base = input_path.rsplit('.', 1)[0]
        output_path = f"{base}_财务排班表.xlsx"

    # 写入
    write_output(rows, output_path)
    print(f"✅ 已保存到：{output_path}")

    return output_path


def main():
    if len(sys.argv) < 2:
        print("直播间排班表格式转换工具")
        print("=" * 40)
        print("用法：python 排班表转换.py 输入文件.xlsx [sheet名] [输出文件名.xlsx]")
        print()
        print("示例：")
        print('  python 排班表转换.py 排班表.xlsx')
        print('  python 排班表转换.py 排班表.xlsx "6月份排班表"')
        print('  python 排班表转换.py 排班表.xlsx "6月份排班表" 输出.xlsx')
        sys.exit(0)

    input_path = sys.argv[1]
    sheet_name = sys.argv[2] if len(sys.argv) > 2 else None
    output_path = sys.argv[3] if len(sys.argv) > 3 else None

    convert(input_path, sheet_name, output_path)


if __name__ == '__main__':
    main()
