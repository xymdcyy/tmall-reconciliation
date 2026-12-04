import pandas as pd
from pathlib import Path
from datetime import datetime
import re
from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

INPUT_DIR = Path(r"/Users/yimingxu/Dev/archive/代码仓库/天猫优品核对/input")
OUTPUT_DIR = Path(r"/Users/yimingxu/Dev/archive/代码仓库/天猫优品核对/output")
#配置结算单的地址
SETTLEMENT_FILE = "优品系统结算单导出-门锁-批量账单明细-2026-03-19 10_19_58-3711.xlsx"
SETTLEMENT_SHEET = 0
#配置签收单的地址
RECEIPT_FILE = "天猫优品-CIoT-寄售-2024-01-01至2026-03-23-离线销售签收表.xlsx"
RECEIPT_SHEET = 0

SETTLEMENT_COLS = {
    'order_id': '交易主单',
    'amount': '含税金额',
    'product_name': '后端商品名称'
}

RECEIPT_COLS = {
    'approval_no': '审批单号',
    'nc_order_no': 'NC订单号',
    'platform_no': '平台订单号',
    'model': '产品型号',
    'amount': '签收金额'
}

SAP_FILE = "SAP明细导出-CIoT-寄售.xlsx"
SAP_TEMPLATE_FILE = "SAP明细导入预制模板.xlsx"


def extract_nc_order_prefix(nc_order: str) -> str:
    """从NC订单号中提取井号前的数字前缀"""
    if pd.isna(nc_order):
        return ""
    nc_str = str(nc_order).strip()
    if '#' in nc_str:
        return nc_str.split('#')[0]
    return nc_str


def load_settlement_data():
    """加载结算单数据"""
    file_path = INPUT_DIR / SETTLEMENT_FILE
    df = pd.read_excel(file_path, sheet_name=SETTLEMENT_SHEET, dtype={SETTLEMENT_COLS['order_id']: str})
    print(f"结算单加载完成: {len(df)} 行")
    return df


def load_receipt_data():
    """加载签收单数据"""
    file_path = INPUT_DIR / RECEIPT_FILE
    df = pd.read_excel(file_path, sheet_name=RECEIPT_SHEET)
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
        # 检查未匹配记录的型号是否在SAP中存在
        model_exists = dict(zip(sap_by_model['规格型号'], 
                               [(r['SAP含税金额汇总'], r['SAP数量汇总']) for _, r in sap_by_model.iterrows()]))
        
        def check_model_exists(row):
            model = row['规格型号']
            if pd.isna(model) or str(model).strip() == '':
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
    """从后端商品名称中提取型号（CIoT专用：提取字母+数字+可选字母的核心型号）"""
    if pd.isna(product_name):
        return ""
    text = str(product_name).upper()
    # CIoT型号格式：S10R, X9S, K9G, C10R 等（字母+数字+可选字母）
    pattern = r'([A-Z]\d+[A-Z]?)'
    match = re.search(pattern, text)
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
    """创建结算单的匹配键: 交易主单|含税金额|型号核心"""
    order_id_col = SETTLEMENT_COLS['order_id']
    amount_col = SETTLEMENT_COLS['amount']
    product_name_col = SETTLEMENT_COLS['product_name']

    order_id = str(row.get(order_id_col, '')).strip() if pd.notna(row.get(order_id_col)) else ''
    amount = str(row.get(amount_col, '')).strip() if pd.notna(row.get(amount_col)) else ''
    product_name = str(row.get(product_name_col, '')).strip() if pd.notna(row.get(product_name_col)) else ''
    model = extract_model(product_name)

    return f"{order_id}|{amount}|{model}"


def create_receipt_key(row: pd.Series) -> str:
    """创建签收单的匹配键: 平台订单号前缀|签收金额|型号核心"""
    platform_order = row.get(RECEIPT_COLS['platform_no'])
    order_no = extract_nc_order_prefix(platform_order) if pd.notna(platform_order) else ''
    amount = str(row.get(RECEIPT_COLS['amount'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['amount'])) else ''
    # 从产品型号中提取核心型号
    product_model = str(row.get(RECEIPT_COLS['model'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['model'])) else ''
    model = extract_model(product_model)

    return f"{order_no}|{amount}|{model}"


def reconcile(settlement_df: pd.DataFrame, receipt_df: pd.DataFrame) -> dict:
    """执行核对逻辑"""
    # 过滤掉交易主单为空的记录（费用单等）
    settlement_df = settlement_df[settlement_df[SETTLEMENT_COLS['order_id']].notna()].copy()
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
                'index': idx, 'data': s_row, 'reason': '订单号为空'
            })
            continue

        if s_key in receipt_keys.index:
            matching_receipts = receipt_df[receipt_df['_match_key'] == s_key]

            if len(matching_receipts) == 1:
                r_row = matching_receipts.iloc[0]
                s_amount = float(s_row.get(SETTLEMENT_COLS['amount'], 0)) if pd.notna(s_row.get(SETTLEMENT_COLS['amount'])) else 0
                r_amount = float(r_row.get(RECEIPT_COLS['amount'], 0)) if pd.notna(r_row.get(RECEIPT_COLS['amount'])) else 0

                if abs(s_amount - r_amount) < 0.01:
                    match_id = f"M-{today}-{match_id_counter:03d}"
                    matched_records.append({
                        'settlement_idx': idx, 'receipt_idx': r_row.name,
                        'match_id': match_id, 'settlement_data': s_row,
                        'receipt_data': r_row, 'status': '已匹配'
                    })
                    match_id_map[match_id] = {'settlement_idx': idx, 'receipt_idx': r_row.name}
                    match_id_counter += 1
                else:
                    match_id = f"M-DIFF-{match_id_counter:03d}"
                    amount_diff_records.append({
                        'settlement_idx': idx, 'receipt_idx': r_row.name,
                        'match_id': match_id, 'settlement_data': s_row,
                        'receipt_data': r_row, 'settlement_amount': s_amount,
                        'receipt_amount': r_amount, 'diff_amount': s_amount - r_amount,
                        'status': '金额差异'
                    })
                    match_id_counter += 1
            else:
                match_id = f"M-MULTI-{match_id_counter:03d}"
                amount_diff_records.append({
                    'settlement_idx': idx, 'receipt_idx': None,
                    'match_id': match_id, 'settlement_data': s_row,
                    'receipt_data': None, 'settlement_amount': float(s_row.get(SETTLEMENT_COLS['amount'], 0)),
                    'receipt_amount': None, 'diff_amount': None, 'status': '多重匹配'
                })
                match_id_counter += 1
        else:
            unmatched_settlement.append({
                'index': idx, 'data': s_row, 'reason': '签收表无此订单'
            })

    return {
        'matched': matched_records,
        'unmatched_settlement': unmatched_settlement,
        'amount_diff': amount_diff_records,
        'match_id_map': match_id_map,
        'settlement_df': settlement_df,
        'receipt_df': receipt_df
    }


def generate_output(result: dict, settlement_df: pd.DataFrame, receipt_df: pd.DataFrame, sap_summary: pd.DataFrame = None):
    """生成输出Excel文件"""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    output_file = OUTPUT_DIR / f"天猫优品-CIoT-寄售-核对结果-{timestamp}.xlsx"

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
            ["匹配率", f"{len(result['matched']) / len(settlement_df) * 100:.2f}%"],
            ["结算单总金额", settlement_amount_total],
            ["签收单总金额", receipt_amount_total],
            ["差异总金额", diff_amount_total],
        ]

        for row_data in summary_data:
            ws_summary.append(row_data)

        settlement_records = []
        for m in result['matched']:
            s_data = m['settlement_data'].to_dict()
            record = {'匹配状态': m['status'], '匹配ID': m['match_id']}
            record.update(s_data)
            settlement_records.append(record)

        for u in result['unmatched_settlement']:
            s_data = u['data'].to_dict()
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
            # 将交易主单转换为字符串，避免科学计数法
            settlement_df_out[SETTLEMENT_COLS['order_id']] = settlement_df_out[SETTLEMENT_COLS['order_id']].astype(str)
            settlement_df_out.to_excel(writer, sheet_name="结算单明细", index=False)
            # 将交易主单列设置为文本格式
            ws_settlement = writer.sheets["结算单明细"]
            order_id_col = None
            for idx, col_name in enumerate(settlement_df_out.columns, 1):
                if col_name == SETTLEMENT_COLS['order_id']:
                    order_id_col = idx
                    break
            if order_id_col:
                from openpyxl.styles import numbers
                for row in range(2, ws_settlement.max_row + 1):
                    cell = ws_settlement.cell(row=row, column=order_id_col)
                    cell.number_format = '@'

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

        diff_records = []
        for u in result['unmatched_settlement']:
            s_data = u['data'].to_dict()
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
            # 将结算单交易主单转换为字符串，避免科学计数法
            diff_df_out['结算单交易主单'] = diff_df_out['结算单交易主单'].astype(str)
            diff_df_out.to_excel(writer, sheet_name="差异明细", index=False)
            # 将结算单交易主单列设置为文本格式
            ws_diff = writer.sheets["差异明细"]
            diff_order_id_col = None
            for idx, col_name in enumerate(diff_df_out.columns, 1):
                if col_name == '结算单交易主单':
                    diff_order_id_col = idx
                    break
            if diff_order_id_col:
                from openpyxl.styles import numbers
                for row in range(2, ws_diff.max_row + 1):
                    cell = ws_diff.cell(row=row, column=diff_order_id_col)
                    cell.number_format = '@'

        invoice_records = []
        for m in result['matched']:
            s_data = m['settlement_data'].to_dict()
            r_data = m['receipt_data'].to_dict()
            order_no = get_order_number(pd.Series(r_data))
            record = {
                '新方舟销售单号': r_data.get('新方舟销售单号', ''),
                '规格型号': r_data.get(RECEIPT_COLS['model'], ''),
                '商品编码': r_data.get('产品编码', ''),
                '数量': s_data.get('商品数量', ''),
                '单价': s_data.get('含税单价', ''),
                '金额': s_data.get(SETTLEMENT_COLS['amount'], ''),
                '订单号': order_no,
                '结算单交易主单': s_data.get(SETTLEMENT_COLS['order_id'], ''),
            }
            invoice_records.append(record)

        if invoice_records:
            invoice_df_out = pd.DataFrame(invoice_records)
            # 将结算单交易主单转换为字符串，避免科学计数法
            invoice_df_out['结算单交易主单'] = invoice_df_out['结算单交易主单'].astype(str)
            # 确保单价和数量是数值类型，避免与SAP汇总merge时的类型不匹配
            invoice_df_out['单价'] = pd.to_numeric(invoice_df_out['单价'], errors='coerce')
            invoice_df_out['数量'] = pd.to_numeric(invoice_df_out['数量'], errors='coerce')
            invoice_df_out['金额'] = pd.to_numeric(invoice_df_out['金额'], errors='coerce')

            if sap_summary is not None:
                invoice_df_out = match_with_sap(invoice_df_out, sap_summary)
                invoice_df_out.to_excel(writer, sheet_name="可开票清单", index=False)
            else:
                invoice_df_out.to_excel(writer, sheet_name="可开票清单", index=False)
            
            # 将结算单交易主单列设置为文本格式
            ws_invoice = writer.sheets["可开票清单"]
            invoice_order_id_col = None
            for idx, col_name in enumerate(invoice_df_out.columns, 1):
                if col_name == '结算单交易主单':
                    invoice_order_id_col = idx
                    break
            if invoice_order_id_col:
                from openpyxl.styles import numbers
                for row in range(2, ws_invoice.max_row + 1):
                    cell = ws_invoice.cell(row=row, column=invoice_order_id_col)
                    cell.number_format = '@'

    print(f"\n输出文件已生成: {output_file}")
    return output_file


def generate_sap_template(invoice_df: pd.DataFrame):
    """生成SAP预制模板"""
    template_path = INPUT_DIR / SAP_TEMPLATE_FILE
    wb = load_workbook(template_path)
    ws = wb.active

    start_row = 3
    for idx, (_, row) in enumerate(invoice_df.iterrows(), start=1):
        current_row = start_row + idx - 1
        ws.cell(row=current_row, column=1, value=idx)
        ws.cell(row=current_row, column=2, value=1)
        ws.cell(row=current_row, column=3, value=None)
        ws.cell(row=current_row, column=4, value=row['新方舟销售单号'])
        ws.cell(row=current_row, column=5, value=row['商品编码'])
        ws.cell(row=current_row, column=6, value=row['规格型号'])
        ws.cell(row=current_row, column=7, value=row['单价'])
        ws.cell(row=current_row, column=8, value=row['金额'])
        ws.cell(row=current_row, column=9, value=row['数量'])
        ws.cell(row=current_row, column=10, value=None)

    timestamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    output_path = OUTPUT_DIR / f"SAP预制模板-CIoT-寄售-{timestamp}.xlsx"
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
            '数量': s_data.get('商品数量', ''),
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
