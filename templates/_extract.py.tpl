"""
财务尽调 - 客户报表数据提取脚本（骨架模板）
用法：复制本文件为 _extract.py，按 # TODO 填充配置后执行 python _extract.py
依赖：pip install xlrd==1.2.0 openpyxl
"""
import json
import os

# ============ TODO 1: 配置 4 期文件路径与期间 ============
# 期间命名规范：年报用 "YYYY"，季报/月报用 "YYYY.M"
FILES = {
    '2026.4': {
        'BS': r'路径\资产负债表_2026年4月.xls',
        'PL': r'路径\利润表_2026年4月.xls',
        'CF': r'路径\现金流量表_2026年4月.xls',
    },
    '2025': {
        'BS': r'路径\资产负债表_2025年报.xls',
        'PL': r'路径\利润表_2025年报.xls',
        'CF': r'路径\现金流量表_2025年报.xls',
    },
    '2024': {
        'BS': r'路径\资产负债表_2024年报.xls',
        'PL': r'路径\利润表_2024年报.xls',
        'CF': r'路径\现金流量表_2024年报.xls',
    },
    '2023': {
        'BS': r'路径\资产负债表_2023年报.xls',
        'PL': r'路径\利润表_2023年报.xls',
        'CF': r'路径\现金流量表_2023年报.xls',
    },
}

# ============ TODO 2: 客户准则类型 ============
# 'xiao' = 小企业准则；'qi' = 企业准则
ACCOUNTING_STANDARD = 'xiao'

# ============ TODO 3: 输出路径 ============
OUTPUT_JSON = r'路径\_extracted.json'


def open_xls_or_xlsx(path):
    """根据扩展名选择 xlrd 或 openpyxl，返回 sheet 对象 + (max_row, max_col) + cell(r,c) 函数"""
    ext = os.path.splitext(path)[1].lower()
    if ext == '.xls':
        import xlrd
        wb = xlrd.open_workbook(path)
        sh = wb.sheet_by_index(0)
        return sh, (sh.nrows, sh.ncols), lambda r, c: sh.cell_value(r, c)
    else:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        sh = wb.worksheets[0]
        return sh, (sh.max_row, sh.max_column), lambda r, c: sh.cell(r + 1, c + 1).value


def extract_bs(path):
    """提取资产负债表 - 双侧布局
    左侧：A=科目名, C=期末, D=期初
    右侧：E=科目名, G=期末, H=期初
    实际列号需根据客户表样调整！
    """
    _, (nrows, ncols), cell = open_xls_or_xlsx(path)
    result = {}
    # TODO: 根据客户表样确认表头起始行（通常表头占 3-4 行）
    HEADER_ROWS = 4
    for r in range(HEADER_ROWS, nrows):
        # 左侧资产
        name_l = str(cell(r, 0) or '').strip()
        if name_l:
            end_l = cell(r, 2) or 0
            beg_l = cell(r, 3) or 0
            try:
                result[name_l] = {'end': float(end_l or 0), 'beg': float(beg_l or 0)}
            except (ValueError, TypeError):
                pass
        # 右侧负债权益
        name_r = str(cell(r, 4) or '').strip()
        if name_r:
            end_r = cell(r, 6) or 0
            beg_r = cell(r, 7) or 0
            try:
                result[name_r] = {'end': float(end_r or 0), 'beg': float(beg_r or 0)}
            except (ValueError, TypeError):
                pass
    return result


def extract_pl_cf(path):
    """提取利润表/现金流量表 - 单列布局
    A=项目, C=本期/本年累计金额（年报取年度数）
    """
    _, (nrows, ncols), cell = open_xls_or_xlsx(path)
    result = {}
    HEADER_ROWS = 4
    for r in range(HEADER_ROWS, nrows):
        name = str(cell(r, 0) or '').strip()
        if name:
            val = cell(r, 2) or 0
            try:
                result[name] = float(val or 0)
            except (ValueError, TypeError):
                pass
    return result


def main():
    data = {}
    for period, paths in FILES.items():
        print(f'处理 {period} ...')
        data[period] = {
            '资产负债表': extract_bs(paths['BS']),
            '利润表': extract_pl_cf(paths['PL']),
            '现金流量表': extract_pl_cf(paths['CF']),
        }
        # 单位核对（必须打印让用户肉眼检查）
        bs = data[period]['资产负债表']
        print(f'  [{period}] 货币资金期末: {bs.get("货币资金", {}).get("end", "N/A")}')
        print(f'  [{period}] 资产合计期末: {bs.get("资产总计", bs.get("资产合计", {})).get("end", "N/A")}')

    with open(OUTPUT_JSON, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f'\n已输出: {OUTPUT_JSON}')
    print('⚠️ 请肉眼核对上方金额单位是否为"元"（若为"万元"需在 _fill.py 中 × 10000）')


if __name__ == '__main__':
    main()
