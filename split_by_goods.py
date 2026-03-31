#!/usr/bin/env python3
"""
按 box_no + goods_type_name 拆分物流预报 Excel
从第一列客户单号中解析：{日期时间}-{店铺简称}-{box_no}-{goods_type_name}-{序号}
相同 box_no+goods_type_name 的行归为一个文件
"""

import sys
import os
import re
from collections import defaultdict, OrderedDict

try:
    import openpyxl
except ImportError:
    print("请先安装依赖: pip3 install openpyxl")
    sys.exit(1)

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
    HAS_TK = True
except ImportError:
    HAS_TK = False


def parse_group_key(order_sn: str):
    """
    从客户单号解析 box_no 和 goods_type_name
    格式: {日期时间}-{店铺简称}-{box_no}-{goods_type_name}-{序号}
    例如: 03301138-RO-29-D1000ml-1  -> box_no=29, goods_type_name=D1000ml
    注意: 店铺简称可能含多段（如 RO），box_no 是纯数字段，goods_type_name 是字母数字混合段
    策略: 从末尾倒推，最后一段是序号，倒数第二段是 goods_type_name，倒数第三段是 box_no
    """
    parts = order_sn.strip().split('-')
    if len(parts) < 4:
        return None
    # 最后一段=序号, 倒数第二=goods_type_name, 倒数第三=box_no
    box_no = parts[-3]
    goods_type_name = parts[-2]
    return f"{box_no}-{goods_type_name}"


def split_excel(input_path: str, output_dir: str):
    wb = openpyxl.load_workbook(input_path)
    ws = wb.active

    # 读取表头
    header = [cell.value for cell in ws[1]]

    # 按 group_key 分组，保持插入顺序
    groups = OrderedDict()
    skipped = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        order_sn = row[0]
        if not order_sn:
            skipped += 1
            continue
        key = parse_group_key(str(order_sn))
        if key is None:
            print(f"  [警告] 无法解析单号: {order_sn}，已跳过")
            skipped += 1
            continue
        if key not in groups:
            groups[key] = []
        groups[key].append(row)

    if not groups:
        print("未找到有效数据行，请检查文件格式。")
        return

    os.makedirs(output_dir, exist_ok=True)

    print(f"\n共识别到 {len(groups)} 个分组：")
    total_rows = 0
    output_files = []

    for key, rows in groups.items():
        count = len(rows)
        total_rows += count
        print(f"  {key}  ->  {count} 行")

        # 创建新工作簿
        new_wb = openpyxl.Workbook()
        new_ws = new_wb.active
        new_ws.title = "Sheet1"

        # 写表头
        new_ws.append(header)

        # 写数据
        for row in rows:
            new_ws.append(list(row))

        # 文件名用 key（box_no-goods_type_name）
        safe_key = re.sub(r'[\\/:*?"<>|]', '_', key)
        out_filename = f"{safe_key}.xlsx"
        out_path = os.path.join(output_dir, out_filename)
        new_wb.save(out_path)
        output_files.append(out_path)

    print(f"\n总计: {total_rows} 行数据，拆分为 {len(groups)} 个文件")
    if skipped:
        print(f"跳过无效行: {skipped} 行")
    print(f"输出目录: {os.path.abspath(output_dir)}")
    return output_files


def select_file_gui():
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(
        title="选择物流预报 Excel 文件",
        filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
    )
    root.destroy()
    return path


def main():
    if len(sys.argv) >= 2:
        input_path = sys.argv[1]
    elif HAS_TK:
        print("请在弹出窗口中选择 Excel 文件...")
        input_path = select_file_gui()
        if not input_path:
            print("未选择文件，退出。")
            sys.exit(0)
    else:
        print("用法: python3 split_by_goods.py <excel文件路径>")
        sys.exit(1)

    if not os.path.exists(input_path):
        print(f"文件不存在: {input_path}")
        sys.exit(1)

    # 输出目录：与输入文件同目录，子文件夹名为原文件名（不含扩展名）
    base_name = os.path.splitext(os.path.basename(input_path))[0]
    output_dir = os.path.join(os.path.dirname(os.path.abspath(input_path)), f"{base_name}_split")

    print(f"输入文件: {input_path}")
    split_excel(input_path, output_dir)


if __name__ == "__main__":
    main()
