import pandas as pd
from pathlib import Path
from datetime import datetime
import re
from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

INPUT_DIR = Path(r"/Users/yimingxu/Dev/archive/代码仓库/天猫优品核对/input")
OUTPUT_DIR = Path(r"/Users/yimingxu/Dev/archive/代码仓库/天猫优品核对/output")

# 空调寄售：从结算单1筛选寄售记录 + 结算单2筛选空调记录
SETTLEMENT_FILE1 = "优品系统结算单导出-空调-批量账单明细-经销户+寄售户（菜鸟仓） .xlsx"
SETTLEMENT_FILE2 = "优品系统结算单导出-空调+门锁-批量账单明细（寄售户（中山仓），多品类仓）.xlsx"
RECEIPT_FILE = "天猫优品-空调-寄售-2024-01-01至2026-03-23-离线销售签收表.xlsx"

SETTLEMENT_COLS = {
    'order_id': '交易主单',
    'amount': '含税金额',
    'product_name': '后端商品名称',
    'supplier': '供应商名称',
    'quantity': '商品数量',  # 结算单2使用商品数量
    'business_attr': '经营属性'  # 用于区分经销/寄售
}

RECEIPT_COLS = {
    'approval_no': '审批单号',
    'nc_order_no': 'NC订单号',
    'platform_no': '平台订单号',
    'model': '产品型号',
    'amount': '签收金额'
}
#配置SAP文件的地址
SAP_FILE = "SAP明细导出-空调-寄售.xlsx"
SAP_TEMPLATE_FILE = "SAP明细导入预制模板.xlsx"


def extract_nc_order_prefix(nc_order: str) -> str:
    """从NC订单号中提取井号前的数字前缀"""
    if pd.isna(nc_order):
        return ""
    nc_str = str(nc_order).strip()
    if '#' in nc_str:
        return nc_str.split('#')[0]
    return nc_str


def is_air_conditioner(product_name: str) -> bool:
    """判断是否为空调产品（型号包含KFR）"""
    if pd.isna(product_name):
        return False
    return 'KFR' in str(product_name).upper()


def load_settlement_data():
    """加载结算单数据（合并两个结算单，筛选寄售+空调）"""
    # 加载结算单1（菜鸟仓）
    file_path1 = INPUT_DIR / SETTLEMENT_FILE1
    df1 = pd.read_excel(file_path1)

    # 筛选寄售记录（经营属性 = '寄售'）
    df1 = df1[df1[SETTLEMENT_COLS['business_attr']] == '寄售']
    # 筛选空调产品
    df1 = df1[df1[SETTLEMENT_COLS['product_name']].apply(is_air_conditioner)]
    # 统一列名：计费数量 -> 商品数量
    if '计费数量' in df1.columns:
        df1 = df1.rename(columns={'计费数量': '商品数量'})

    print(f"结算单1（菜鸟仓寄售）: {len(df1)} 行")

    # 加载结算单2（中山仓）
    file_path2 = INPUT_DIR / SETTLEMENT_FILE2
    df2 = pd.read_excel(file_path2)

    # 筛选寄售记录（经营属性 = '寄售'）
    df2 = df2[df2[SETTLEMENT_COLS['business_attr']] == '寄售']
    # 筛选空调产品（去除CIoT门锁记录）
    df2 = df2[df2[SETTLEMENT_COLS['product_name']].apply(is_air_conditioner)]

    print(f"结算单2（中山仓寄售）: {len(df2)} 行")

    # 合并两个结算单
    # 确保列一致
    common_cols = list(set(df1.columns) & set(df2.columns))
    df1 = df1[common_cols]
    df2 = df2[common_cols]

    df = pd.concat([df1, df2], ignore_index=True)
    print(f"结算单合并完成: {len(df)} 行（已筛选寄售+空调）")
    return df


def load_receipt_data():
    """加载签收单数据"""
    file_path = INPUT_DIR / RECEIPT_FILE
    df = pd.read_excel(file_path)
    print(f"签收单加载完成: {len(df)} 行")
    return df


def load_sap_data():
    """加载SAP开票明细数据"""
    file_path = INPUT_DIR / SAP_FILE
    df = pd.read_excel(file_path)
    print(f"SAP开票明细加载完成: {len(df)} 行")
    return df


def summarize_sap(sap_df: pd.DataFrame) -> pd.DataFrame:
    """按规格型号+含税单价汇总SAP开票明细（只汇总数量>0的记录）"""
    sap_df = sap_df.copy()
    sap_df['数量'] = pd.to_numeric(sap_df['数量'], errors='coerce').fillna(0)
    sap_filtered = sap_df[sap_df['数量'] > 0]

    summary = sap_filtered.groupby(['规格型号', '含税单价'], as_index=False).agg({
        '含税金额': 'sum',
        '数量': 'sum'
    }).reset_index(drop=True)
    summary.columns = ['规格型号', '含税单价', 'SAP含税金额汇总', 'SAP数量汇总']
    print(f"SAP汇总完成: {len(summary)} 个规格型号+单价组合")
    return summary


def match_with_sap(invoice_df: pd.DataFrame, sap_summary: pd.DataFrame) -> pd.DataFrame:
    """将可开票清单与SAP汇总进行比对，生成最终可开票明细"""
    # 第一步：按规格型号+单价精确匹配
    merged = invoice_df.merge(
        sap_summary,
        left_on=['规格型号', '单价'],
        right_on=['规格型号', '含税单价'],
        how='left'
    )

    merged['SAP含税金额汇总'] = merged['SAP含税金额汇总'].fillna(0)
    merged['SAP数量汇总'] = merged['SAP数量汇总'].fillna(0)

    # 第二步：为未匹配的记录，检查型号是否存在（单价不一致的情况）
    unmatched = merged[merged['SAP含税金额汇总'] == 0].copy()
    if len(unmatched) > 0:
        # 按型号汇总SAP数据（不考虑单价）
        sap_by_model = sap_summary.groupby('规格型号', as_index=False).agg({
            'SAP含税金额汇总': 'sum',
            'SAP数量汇总': 'sum'
        })
        
        model_exists = set(sap_by_model['规格型号'])
        
        def check_model_exists(row):
            model = row['规格型号']
            if pd.isna(model) or model == '':
                return '无匹配信息'
            if model in model_exists:
                return '单价不一致'
            return '型号不存在'
        
        for idx in unmatched.index:
            merged.loc[idx, '是否可开票'] = check_model_exists(merged.loc[idx])

    # 第三步：处理已匹配的记录，判断数量和金额是否足够
    matched = merged[merged['SAP含税金额汇总'] > 0].copy()
    for idx in matched.index:
        row = merged.loc[idx]
        if row['SAP数量汇总'] < row['数量']:
            merged.loc[idx, '是否可开票'] = '数量不足'
        elif row['SAP含税金额汇总'] < row['金额']:
            merged.loc[idx, '是否可开票'] = '金额不足'
        else:
            merged.loc[idx, '是否可开票'] = '均可开票'

    merged['最终可开票金额'] = merged.apply(
        lambda row: row['金额'] if row['是否可开票'] == '均可开票' else 0,
        axis=1
    )

    return merged


def extract_model(product_name: str) -> str:
    """从后端商品名称中提取空调型号（如 KFR-35GW/JF1Ta+B1）"""
    if pd.isna(product_name):
        return ""
    # 匹配 KFR 开头的型号，包括 +B1 等后缀
    match = re.search(r'(KFR[\w\-+/]+)', str(product_name))
    if match:
        return match.group(1)
    return ""


def get_order_number(row: pd.Series) -> str:
    """获取签收单的优先级订单号: NC订单号 > 审批单号 > 平台订单号"""
    nc_order = row.get(RECEIPT_COLS['nc_order_no'])
    approval = row.get(RECEIPT_COLS['approval_no'])
    platform = row.get(RECEIPT_COLS['platform_no'])

    if pd.notna(nc_order) and str(nc_order).strip() != '':
        return extract_nc_order_prefix(nc_order)
    elif pd.notna(approval) and str(approval).strip() != '':
        return str(approval).strip()
    elif pd.notna(platform) and str(platform).strip() != '':
        return str(platform).strip()
    else:
        return ""


def create_settlement_key(row: pd.Series) -> str:
    """创建结算单的匹配键: 交易主单|含税金额|型号"""
    order_id_col = SETTLEMENT_COLS['order_id']
    amount_col = SETTLEMENT_COLS['amount']
    product_name_col = SETTLEMENT_COLS['product_name']

    order_id = str(row.get(order_id_col, '')).strip() if pd.notna(row.get(order_id_col)) else ''
    amount = str(row.get(amount_col, '')).strip() if pd.notna(row.get(amount_col)) else ''
    product_name = str(row.get(product_name_col, '')).strip() if pd.notna(row.get(product_name_col)) else ''
    model = extract_model(product_name)

    return f"{order_id}|{amount}|{model}"


def create_receipt_key(row: pd.Series) -> str:
    """创建签收单的匹配键: 平台订单号前缀|型号|签收金额
    注意：签收单平台订单号格式为 数字#LPxxx，取#号前的部分
    """
    platform_order = row.get(RECEIPT_COLS['platform_no'])
    order_no = ''
    if pd.notna(platform_order):
        platform_str = str(platform_order).strip()
        # 取#号前的部分
        if '#' in platform_str:
            order_no = platform_str.split('#')[0]
        else:
            order_no = platform_str
    
    model = str(row.get(RECEIPT_COLS['model'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['model'])) else ''
    amount = str(row.get(RECEIPT_COLS['amount'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['amount'])) else ''

    return f"{order_no}|{amount}|{model}"


def reconcile(settlement_df: pd.DataFrame, receipt_df: pd.DataFrame) -> dict:
    """执行核对逻辑"""
    settlement_df = settlement_df.copy()
    settlement_df['_match_key'] = settlement_df.apply(create_settlement_key, axis=1)

    receipt_df = receipt_df.copy()
    receipt_df['_match_key'] = receipt_df.apply(create_receipt_key, axis=1)

    print(f"\n结算单匹配键数量: {settlement_df['_match_key'].nunique()}")
    print(f"签收单匹配键数量: {receipt_df['_match_key'].nunique()}")

    receipt_keys = receipt_df['_match_key'].value_counts()

    matched_records = []
    unmatched_settlement = []
    amount_diff_records = []
    match_id_map = {}
    match_id_counter = 1
    today = datetime.now().strftime("%Y%m%d")

    for idx, s_row in settlement_df.iterrows():
        s_key = s_row['_match_key']

        if s_key == '' or s_key == '||':
            unmatched_settlement.append({
                'settlement_idx': idx, 'settlement_data': s_row,
                'reason': '匹配键为空'
            })
            continue

        matching_receipts = receipt_df[receipt_df['_match_key'] == s_key]

        if len(matching_receipts) == 0:
            unmatched_settlement.append({
                'settlement_idx': idx, 'settlement_data': s_row,
                'reason': '无匹配签收单'
            })
        elif len(matching_receipts) == 1:
            match_id = f"M-{today}-{match_id_counter:03d}"
            matched_records.append({
                'settlement_idx': idx, 'receipt_idx': matching_receipts.index[0],
                'match_id': match_id, 'settlement_data': s_row,
                'receipt_data': matching_receipts.iloc[0], 'status': '已匹配'
            })
            match_id_map[match_id] = {'settlement_idx': idx, 'receipt_idx': matching_receipts.index[0]}
            match_id_counter += 1
        else:
            match_id = f"M-{today}-{match_id_counter:03d}"
            for r_idx in matching_receipts.index:
                amount_diff_records.append({
                    'settlement_idx': idx, 'receipt_idx': r_idx,
                    'match_id': match_id, 'settlement_data': s_row,
                    'receipt_data': receipt_df.loc[r_idx], 'status': '多重匹配'
                })
            match_id_map[match_id] = {'settlement_idx': idx, 'receipt_idx': list(matching_receipts.index)}
            match_id_counter += 1

    return {
        'matched': matched_records,
        'unmatched_settlement': unmatched_settlement,
        'amount_diff': amount_diff_records,
        'match_id_map': match_id_map
    }


def generate_output(result: dict, settlement_df: pd.DataFrame, receipt_df: pd.DataFrame, sap_summary: pd.DataFrame = None):
    """生成输出Excel文件"""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    output_file = OUTPUT_DIR / f"天猫优品-空调-寄售-核对结果-{timestamp}.xlsx"

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        ws_summary = writer.book.create_sheet("核对汇总")
        ws_settlement = writer.book.create_sheet("结算单明细")
        ws_receipt = writer.book.create_sheet("签收单明细")
        ws_diff = writer.book.create_sheet("差异明细")
        ws_invoice = writer.book.create_sheet("可开票清单")

        settlement_amount_total = 0
        receipt_amount_total = 0

        for m in result['matched']:
            settlement_amount_total += float(m['settlement_data'].get(SETTLEMENT_COLS['amount'], 0))
            if pd.notna(m['receipt_data'].get(RECEIPT_COLS['amount'])):
                receipt_amount_total += float(m['receipt_data'].get(RECEIPT_COLS['amount']))

        diff_amount_total = 0
        for d in result['amount_diff']:
            if d.get('diff_amount'):
                diff_amount_total += d['diff_amount']

        summary_data = [
            ["统计项", "数值"],
            ["结算单总条数", len(settlement_df)],
            ["签收单总条数", len(receipt_df)],
            ["匹配成功条数", len(result['matched'])],
            ["未匹配条数", len(result['unmatched_settlement'])],
            ["金额差异条数", len(result['amount_diff'])],
            ["匹配率", f"{len(result['matched']) / len(settlement_df) * 100:.2f}%" if len(settlement_df) > 0 else "0.00%"],
            ["结算单总金额", settlement_amount_total],
            ["签收单总金额", receipt_amount_total],
            ["差异总金额", diff_amount_total],
        ]

        for row_data in summary_data:
            ws_summary.append(row_data)

        # 结算单明细
        settlement_records = []
        for m in result['matched']:
            s_data = m['settlement_data'].to_dict()
            record = {'匹配状态': m['status'], '匹配ID': m['match_id']}
            record.update(s_data)
            settlement_records.append(record)

        for u in result['unmatched_settlement']:
            s_data = u['settlement_data'].to_dict()
            record = {'匹配状态': '未匹配', '匹配ID': 'M-UNMATCHED'}
            record.update(s_data)
            settlement_records.append(record)

        for d in result['amount_diff']:
            s_data = d['settlement_data'].to_dict()
            record = {'匹配状态': d['status'], '匹配ID': d['match_id']}
            record.update(s_data)
            settlement_records.append(record)

        if settlement_records:
            settlement_df_out = pd.DataFrame(settlement_records)
            settlement_df_out.to_excel(writer, sheet_name="结算单明细", index=False)

        # 签收单明细
        receipt_matched_map = {}
        for m in result['matched']:
            receipt_matched_map[m['receipt_idx']] = m['match_id']

        receipt_records = []
        for idx, r_row in receipt_df.iterrows():
            if idx in receipt_matched_map:
                r_data = r_row.to_dict()
                record = {'匹配状态': '已匹配', '匹配ID': receipt_matched_map[idx]}
                record.update(r_data)
                receipt_records.append(record)

        if receipt_records:
            receipt_df_out = pd.DataFrame(receipt_records)
            receipt_df_out.to_excel(writer, sheet_name="签收单明细", index=False)

        # 差异明细
        diff_records = []
        for u in result['unmatched_settlement']:
            s_data = u['settlement_data'].to_dict()
            record = {
                '差异类型': '未匹配',
                '结算单交易主单': s_data.get(SETTLEMENT_COLS['order_id'], ''),
                '结算单后端商品名称': s_data.get(SETTLEMENT_COLS['product_name'], ''),
                '结算单含税金额': s_data.get(SETTLEMENT_COLS['amount'], ''),
                '签收单订单号': '',
                '签收单型号': '',
                '签收单金额': '',
                '差异金额': '',
                '原因': u['reason'],
            }
            diff_records.append(record)

        for d in result['amount_diff']:
            s_data = d['settlement_data'].to_dict()
            r_data = d['receipt_data'].to_dict() if d['receipt_data'] is not None else {}
            record = {
                '差异类型': d['status'],
                '结算单交易主单': s_data.get(SETTLEMENT_COLS['order_id'], ''),
                '结算单后端商品名称': s_data.get(SETTLEMENT_COLS['product_name'], ''),
                '结算单含税金额': s_data.get(SETTLEMENT_COLS['amount'], ''),
                '签收单订单号': get_order_number(pd.Series(r_data)) if r_data else '',
                '签收单型号': r_data.get(RECEIPT_COLS['model'], '') if r_data else '',
                '签收单金额': r_data.get(RECEIPT_COLS['amount'], '') if r_data else '',
                '差异金额': d.get('diff_amount', ''),
                '原因': '金额不一致' if d['status'] == '金额差异' else '多重匹配',
            }
            diff_records.append(record)

        if diff_records:
            diff_df_out = pd.DataFrame(diff_records)
            diff_df_out.to_excel(writer, sheet_name="差异明细", index=False)

        # 可开票清单
        invoice_records = []
        for m in result['matched']:
            s_data = m['settlement_data'].to_dict()
            r_data = m['receipt_data'].to_dict()
            order_no = get_order_number(pd.Series(r_data))
            record = {
                '新方舟销售单号': r_data.get('新方舟销售单号', ''),
                '规格型号': r_data.get(RECEIPT_COLS['model'], ''),
                '商品编码': r_data.get('产品编码', ''),
                '数量': s_data.get(SETTLEMENT_COLS['quantity'], ''),
                '单价': s_data.get('含税单价', ''),
                '金额': s_data.get(SETTLEMENT_COLS['amount'], ''),
                '订单号': order_no,
                '结算单交易主单': s_data.get(SETTLEMENT_COLS['order_id'], ''),
            }
            invoice_records.append(record)

        if invoice_records:
            invoice_df_out = pd.DataFrame(invoice_records)

            if sap_summary is not None:
                invoice_df_out = match_with_sap(invoice_df_out, sap_summary)
                invoice_df_out.to_excel(writer, sheet_name="可开票清单", index=False)
            else:
                invoice_df_out.to_excel(writer, sheet_name="可开票清单", index=False)

    print(f"\n输出文件已生成: {output_file}")
    return output_file


def generate_sap_template(invoice_df: pd.DataFrame) -> Path:
    """生成SAP预制模板"""
    timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    output_path = OUTPUT_DIR / f"SAP预制模板-空调-寄售-{timestamp}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    # 写入表头
    headers = ["销售组织", "分销渠道", "产品组", "订单类型", "客户", "物料", "订单数量", "订单价格"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    # 写入数据
    current_row = 2
    for _, row in invoice_df.iterrows():
        ws.cell(row=current_row, column=1, value="2000")
        ws.cell(row=current_row, column=2, value="20")
        ws.cell(row=current_row, column=3, value="20")
        ws.cell(row=current_row, column=4, value="ZCR1")
        ws.cell(row=current_row, column=5, value="0000110000")
        ws.cell(row=current_row, column=6, value=row.get('商品编码', ''))
        ws.cell(row=current_row, column=7, value=row.get('数量', ''))
        ws.cell(row=current_row, column=8, value=row.get('单价', ''))
        ws.cell(row=current_row, column=9, value=None)
        ws.cell(row=current_row, column=10, value=None)
        current_row += 1

    wb.save(output_path)
    print(f"SAP预制模板已生成: {output_path}")
    return output_path


def main():
    """主函数"""
    settlement_df = load_settlement_data()
    receipt_df = load_receipt_data()
    sap_df = load_sap_data()
    sap_summary = summarize_sap(sap_df)

    result = reconcile(settlement_df, receipt_df)

    print(f"\n匹配结果:")
    print(f"  已匹配: {len(result['matched'])}")
    print(f"  未匹配: {len(result['unmatched_settlement'])}")
    print(f"  金额差异/多重匹配: {len(result['amount_diff'])}")

    output_file = generate_output(result, settlement_df, receipt_df, sap_summary)
    print(f"\n输出文件: {output_file}")

    invoice_records = []
    for m in result['matched']:
        s_data = m['settlement_data'].to_dict()
        r_data = m['receipt_data'].to_dict()
        order_no = get_order_number(pd.Series(r_data))
        record = {
            '新方舟销售单号': r_data.get('新方舟销售单号', ''),
            '规格型号': r_data.get(RECEIPT_COLS['model'], ''),
            '商品编码': r_data.get('产品编码', ''),
            '数量': s_data.get(SETTLEMENT_COLS['quantity'], ''),
            '单价': s_data.get('含税单价', ''),
            '金额': s_data.get(SETTLEMENT_COLS['amount'], ''),
            '订单号': order_no,
            '结算单交易主单': s_data.get(SETTLEMENT_COLS['order_id'], ''),
        }
        invoice_records.append(record)

    if invoice_records:
        invoice_df = pd.DataFrame(invoice_records)
        # 确保数值列是数值类型
        invoice_df['单价'] = pd.to_numeric(invoice_df['单价'], errors='coerce')
        invoice_df['数量'] = pd.to_numeric(invoice_df['数量'], errors='coerce')
        invoice_df['金额'] = pd.to_numeric(invoice_df['金额'], errors='coerce')
        if sap_summary is not None:
            invoice_df = match_with_sap(invoice_df, sap_summary)
        invoice_df_can_open = invoice_df[invoice_df['是否可开票'] == '均可开票']
        generate_sap_template(invoice_df_can_open)


if __name__ == "__main__":
    main()
