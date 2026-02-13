import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Border, Alignment, numbers
import re
from copy import copy as cell_copy


def get_column_index(col_letter):
    """将列字母转换为列索引"""
    return openpyxl.utils.column_index_from_string(col_letter)


def print_progress(current, total, prefix='', length=50):
    """打印进度条"""
    percent = current / total
    filled = int(length * percent)
    bar = '█' * filled + '░' * (length - filled)
    print(f'\r{prefix}[{bar}] {current}/{total} ({percent * 100:.1f}%)', end='', flush=True)
    if current == total:
        print()  # 换行


def copy_cell_style(source_cell, target_cell):
    """复制单元格的样式"""
    if source_cell.has_style:
        target_cell.font = cell_copy(source_cell.font)
        target_cell.border = cell_copy(source_cell.border)
        target_cell.fill = cell_copy(source_cell.fill)
        target_cell.number_format = cell_copy(source_cell.number_format)
        target_cell.protection = cell_copy(source_cell.protection)
        target_cell.alignment = cell_copy(source_cell.alignment)


def update_formula_row_reference(formula, row_offset):
    """根据行偏移量更新公式中的行号"""
    if not formula or not isinstance(formula, str) or not formula.startswith('='):
        return formula

    new_formula = formula

    # 找到所有行号引用
    pattern = r'(\$?[A-Z]+)\$?(\d+)'

    def replace_func(match):
        col_part = match.group(1)
        row_num = int(match.group(2))
        new_row = row_num + row_offset
        return f"{col_part}{new_row}"

    new_formula = re.sub(pattern, replace_func, new_formula)
    return new_formula


def main():
    # 文件路径
    export_file = r"C:\Users\User\Desktop\Try\EXPORT-3200SAP 20250812.xlsx"
    marked_file = r"C:\Users\User\Desktop\Try\marked_RAW MATERIAL unit and SAP check_modified_orange.xlsx"
    output_file = r"C:\Users\User\Desktop\Try\marked_RAW MATERIAL unit and SAP check_modified_orange_updated.xlsx"

    print("正在读取文件...")

    # 读取 EXPORT 文件的 M 列
    export_wb = openpyxl.load_workbook(export_file)
    export_ws = export_wb.active

    export_m_col = []
    for row in export_ws.iter_rows(min_row=2):
        cell_value = row[get_column_index('M') - 1].value
        if cell_value:
            export_m_col.append(str(cell_value).strip())

    print(f"EXPORT 文件 M 列总数据量: {len(export_m_col)}")

    # 读取 MARKED 文件
    marked_wb = openpyxl.load_workbook(marked_file)
    marked_ws = marked_wb.active

    # 找到数据开始行（跳过标题行）
    header_row = None
    data_start_row = None

    for row_idx in range(1, marked_ws.max_row + 1):
        cell_a = marked_ws.cell(row_idx, 1).value
        if cell_a and isinstance(cell_a, str) and 'Materials' in cell_a:
            header_row = row_idx
            data_start_row = row_idx + 1
            break

    if not header_row:
        header_row = 1
        data_start_row = 2

    print(f"标题行: {header_row}, 数据开始行: {data_start_row}")

    # 读取现有的 A 列数据
    marked_a_col = {}
    for row_idx in range(data_start_row, marked_ws.max_row + 1):
        cell_value = marked_ws.cell(row_idx, 1).value
        if cell_value:
            marked_a_col[str(cell_value).strip()] = row_idx

    print(f"MARKED 文件 A 列数据量: {len(marked_a_col)}")

    # 找出需要添加的项
    to_add = set(export_m_col) - set(marked_a_col.keys())
    print(f"总共需要添加的新项: {len(to_add)}")

    if not to_add:
        print("没有新项需要添加。")
        return

    # 排序需要添加的项
    sorted_to_add = sorted(list(to_add), key=lambda x: (x[0].lower(), x))

    print(f"将添加: {len(sorted_to_add)} 项\n")

    # 使用第一个数据行作为模板
    template_row = data_start_row
    print(f"使用模板行: {template_row}")
    print("模板行中的公式:")
    template_formulas = {}
    for col_idx in range(1, marked_ws.max_column + 1):
        cell = marked_ws.cell(template_row, col_idx)
        if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
            print(f"  列 {get_column_letter(col_idx)}: {cell.value}")
            template_formulas[col_idx] = cell.value

    # 黄色区域（数据插入点）
    insert_start_row = data_start_row

    # 逐个添加新项到最上面（在标题下）
    print(f"\n开始插入新行...")

    for idx, item in enumerate(sorted_to_add):
        # 在 insert_start_row 位置插入新行
        marked_ws.insert_rows(insert_start_row)

        # 填充 A 列和 B 列
        a_cell = marked_ws.cell(insert_start_row, 1)
        b_cell = marked_ws.cell(insert_start_row, 2)

        a_cell.value = item
        b_cell.value = item[:7]

        # 从模板复制公式
        for col_idx, formula in template_formulas.items():
            target_cell = marked_ws.cell(insert_start_row, col_idx)
            # 计算行偏移量（新行相对于模板的偏移）
            row_offset = insert_start_row - template_row
            new_formula = update_formula_row_reference(formula, row_offset)
            target_cell.value = new_formula

        # 复制模板行的样式（除了 A 和 B 列）
        for col_idx in range(3, marked_ws.max_column + 1):
            source_cell = marked_ws.cell(template_row, col_idx)
            target_cell = marked_ws.cell(insert_start_row, col_idx)
            copy_cell_style(source_cell, target_cell)

        insert_start_row += 1

        print_progress(idx + 1, len(sorted_to_add), prefix='插入数据: ')

    print(f"\n已完成插入: {len(sorted_to_add)} 项")
    print(f"新文件最大行数: {marked_ws.max_row}")

    # 更新所有其他行中的公式（行号需要加上插入的行数）
    print("\n正在更新其他行的公式...")
    rows_inserted = len(sorted_to_add)
    update_count = 0
    total_formulas = 0

    # 先数一遍有多少个公式
    for row_idx in range(insert_start_row, marked_ws.max_row + 1):
        for col_idx in range(1, marked_ws.max_column + 1):
            cell = marked_ws.cell(row_idx, col_idx)
            if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                total_formulas += 1

    print(f"找到 {total_formulas} 个公式需要更新")

    # 更新公式
    for row_idx in range(insert_start_row, marked_ws.max_row + 1):
        for col_idx in range(1, marked_ws.max_column + 1):
            cell = marked_ws.cell(row_idx, col_idx)
            if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                original_formula = cell.value
                # 所有原有的行都需要加上插入的行数
                new_formula = update_formula_row_reference(original_formula, rows_inserted)

                if new_formula != original_formula:
                    cell.value = new_formula

                update_count += 1
                print_progress(update_count, total_formulas, prefix='更新公式: ')

    print(f"\n已更新 {update_count} 个公式")

    # 保存文件
    print(f"\n正在保存文件到 {output_file}...")
    marked_wb.save(output_file)
    print("完成！")


if __name__ == "__main__":
    main()