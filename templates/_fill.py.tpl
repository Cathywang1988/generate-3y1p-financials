"""
财务尽调 - 模板填充脚本（骨架）
用法：复制为 _fill.py，按 # TODO 配置后执行
依赖：openpyxl
原则：
- 永远 copy 模板为 -汇总版.xlsx，不直接改原模板
- 跳过含公式的合计行
- 客户字段未在模板中找到 → 必须停下问用户
"""
import json
import shutil
import os
import openpyxl

# ============ TODO 1: 路径配置 ============
SRC_TEMPLATE = r'路径\审计年度财务报表-模板.xlsx'
DST_FILE = r'路径\审计年度财务报表-XXX-汇总版.xlsx'
EXTRACTED_JSON = r'路径\_extracted.json'

# ============ TODO 2: 编制单位 ============
COMPANY_NAME = 'XXX有限公司'

# ============ TODO 3: 期间 → 模板列映射 ============
# 资产负债表：资产侧 B-E，负债侧 G-J
# 利润表/现金流量表：B-E
PERIODS = {
    '2026.4': ('B', 'G'),
    '2025':   ('C', 'H'),
    '2024':   ('D', 'I'),
    '2023':   ('E', 'J'),
}

# ============ TODO 4: 映射表（参考 reference/映射表-*.md） ============
# 资产负债表 - 资产侧（行号 → 客户字段名）
BS_ASSET = {
    5:  '货币资金',
    8:  '应收票据',
    9:  '应收账款',
    11: '预付账款',           # 小准则名称
    12: '其他应收款',
    13: '应收利息',
    14: '应收股利',
    15: '存货',
    19: '其他流动资产',
    25: '长期股权投资',
    29: '固定资产账面价值',    # 小准则名称（净额）
    30: '在建工程',
    31: '生产性生物资产',
    34: '无形资产',
    35: '开发支出',
    37: '长期待摊费用',
    39: '其他非流动资产',
}

# 资产负债表 - 负债权益侧
BS_LIAB = {
    5:  '短期借款',
    8:  '应付票据',
    9:  '应付账款',
    10: '预收账款',           # 小准则名 → 模板"预收款项"
    12: '应付职工薪酬',
    13: '应交税费',
    14: '其他应付款',
    15: '应付利息',
    16: '应付利润',           # 小准则名 → 模板"应付股利"
    22: '长期借款',
    27: '长期应付款',
    30: '递延收益',
    32: '其他非流动负债',
    36: '实收资本（或股本）',
    40: '资本公积',
    44: '盈余公积',
    45: '未分配利润',
}

# 利润表
PL_MAP = {
    4:  '一、营业收入',
    5:  '减：营业成本',
    6:  '税金及附加',
    7:  '销售费用',
    8:  '管理费用',
    9:  '研究费用',           # 小准则 → 模板"研发费用"
    10: '财务费用',
    11: '其中：利息费用（收入以"-"号填列）',
    14: '加：投资收益（亏损以"-"号填列）',
    23: '加：营业外收入',
    24: '减：营业外支出',
    26: '减：所得税费用',
}

# 现金流量表
CF_MAP = {
    5:  '销售产成品、商品、提供劳务收到的现金',
    7:  '收到其他与经营活动有关的现金',
    9:  '购买原材料、商品、接受劳务支付的现金',
    10: '支付的职工薪酬',
    11: '支付的税费',
    12: '支付其他与经营活动有关的现金',
    16: '收回短期投资、长期债券投资和长期股权投资收到的现金',
    17: '取得投资收益收到的现金',
    18: '处置固定资产、无形资产和其他非流动资产收回的现金净额',
    22: '购建固定资产、无形资产和其他非流动资产支付的现金',
    23: '短期投资、长期债券投资和长期股权投资支付的现金',
    29: '吸收投资者投资收到的现金',
    30: '取得借款收到的现金',
    33: '偿还借款本金支付的现金',
    # 行 34 单独计算：偿还借款利息 + 分配利润
}

# 现金流量表小计行（模板若无公式则脚本计算）
CF_SUBTOTALS = [
    (8,  [5, 6, 7]),         # 经营流入小计
    (13, [9, 10, 11, 12]),   # 经营流出小计
    (21, [16, 17, 18, 19, 20]),  # 投资流入小计
    (26, [22, 23, 24, 25]),  # 投资流出小计
    (32, [29, 30, 31]),      # 筹资流入小计
    (36, [33, 34, 35]),      # 筹资流出小计
]


def is_formula(cell):
    """判断单元格是否为公式（公式不能覆盖）"""
    v = cell.value
    return isinstance(v, str) and v.startswith('=')


def safe_write(ws, addr, value):
    """安全写入：仅当目标单元格非公式时写入"""
    cell = ws[addr]
    if is_formula(cell):
        return False
    cell.value = value
    return True


def main():
    # 复制模板
    shutil.copy(SRC_TEMPLATE, DST_FILE)
    data = json.load(open(EXTRACTED_JSON, encoding='utf-8'))

    wb = openpyxl.load_workbook(DST_FILE)

    # 编制单位
    bs = wb['资产负债表']
    bs['A2'] = f'编制单位：{COMPANY_NAME}'

    # 资产负债表
    for period, (col_a, col_l) in PERIODS.items():
        pdata = data[period]['资产负债表']
        for row, src in BS_ASSET.items():
            if src in pdata:
                safe_write(bs, f'{col_a}{row}', pdata[src].get('end', 0))
        for row, src in BS_LIAB.items():
            if src in pdata:
                safe_write(bs, f'{col_l}{row}', pdata[src].get('end', 0))

    # 利润表
    pl = wb['利润表']
    for period, (col_a, _) in PERIODS.items():
        pdata = data[period]['利润表']
        for row, src in PL_MAP.items():
            if src in pdata:
                safe_write(pl, f'{col_a}{row}', pdata[src])

    # 现金流量表
    cf = wb['现金流量表']
    for period, (col_a, _) in PERIODS.items():
        pdata = data[period]['现金流量表']
        for row, src in CF_MAP.items():
            if src in pdata:
                safe_write(cf, f'{col_a}{row}', pdata[src])
        # 行 34 合并：偿还借款利息 + 分配利润
        v34 = (pdata.get('偿还借款利息支付的现金', 0) or 0) + \
              (pdata.get('分配利润支付的现金', 0) or 0)
        if v34:
            safe_write(cf, f'{col_a}34', v34)
        # 小计
        for tgt, rows in CF_SUBTOTALS:
            tot, has_v = 0, False
            for r in rows:
                v = cf[f'{col_a}{r}'].value
                if isinstance(v, (int, float)):
                    tot += v
                    has_v = True
            if has_v:
                safe_write(cf, f'{col_a}{tgt}', tot)

    wb.save(DST_FILE)
    print(f'已保存: {DST_FILE}')

    # 平衡性校验
    wb2 = openpyxl.load_workbook(DST_FILE, data_only=False)
    print('\n=== 资产负债表平衡校验（公式值需在 Excel 中打开后才显示） ===')
    print('请打开文件检查：行 47 资产总计 == 负债和所有者权益总计')

    # 未匹配科目提示
    print('\n=== 未匹配科目检查 ===')
    for period, pdata in data.items():
        all_mapped = set(BS_ASSET.values()) | set(BS_LIAB.values())
        client_bs = set(pdata['资产负债表'].keys())
        unmatched = client_bs - all_mapped - {
            '流动资产', '流动负债', '非流动资产', '非流动负债',
            '流动资产合计', '流动负债合计', '非流动资产合计', '非流动负债合计',
            '负债合计', '资产合计', '所有者权益（或股东权益）',
            '所有者权益（或股东权益）合计', '负债和所有者权益（或股东权益）',
            '其中：原材料', '在产品', '库存商品', '周转材料',
            '固定资产原价', '减：累计折旧', '工程物资', '固定资产清理',
            '长期债券投资',
        }
        # 过滤金额为 0 的科目
        unmatched_nonzero = [k for k in unmatched if pdata['资产负债表'][k].get('end', 0) != 0]
        if unmatched_nonzero:
            print(f'⚠️ [{period}] 客户报表中以下科目未在映射表中（金额非零）：')
            for k in unmatched_nonzero:
                print(f'   - {k}: {pdata["资产负债表"][k]}')
            print('   → 请停下询问用户如何处理（模板中是否有对应行）')


if __name__ == '__main__':
    main()
