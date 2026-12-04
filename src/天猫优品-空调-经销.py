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
SETTLEMENT_FILE = "优品系统结算单导出-空调-批量账单明细-经销户+寄售户（菜鸟仓） .xlsx"
SETTLEMENT_SHEET = 0
#配置签收单的地址
RECEIPT_FILE = "天猫优品-空调-经销-2024-01-01至2026-03-24-离线销售签收表.xlsx"

SETTLEMENT_COLS = {
    'order_id': '业务主单据编码',  # 空调经销使用业务主单据编码作为订单号
    'amount': '含税金额',
    'product_name': '后端商品名称',
    'supplier': '供应商名称',
    'quantity': '计费数量',
    'business_attr': '经营属性'  # 用于区分经销/寄售
}

RECEIPT_COLS = {
    'approval_no': '审批单号',
    'nc_order_no': 'NC订单号',
    'platform_no': '平台订单号',
    'customer_order_no': '客户订单号',
    'model': '产品型号',
    'amount': '签收金额'
}

SAP_FILE = "SAP明细导出-空调-经销.xlsx"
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
    """加载结算单数据（筛选经销记录和空调产品）"""
    file_path = INPUT_DIR / SETTLEMENT_FILE
    df = pd.read_excel(file_path)

    # 筛选经销记录（经营属性 = '经销'）
    df = df[df[SETTLEMENT_COLS['business_attr']] == '经销']

    # 筛选空调产品（后端商品名称以KFR开头）
    df = df[df[SETTLEMENT_COLS['product_name']].apply(is_air_conditioner)]

    print(f"结算单加载完成: {len(df)} 行（已筛选经销+空调）")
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
    # 匹配模式：KFR + 数字 + 字母/数字/连字符/斜杠/加号等
    match = re.search(r'(KFR[\w\-+/]+)', str(product_name))
    if match:
        return match.group(1)
    return ""


def get_order_number(row: pd.Series) -> str:
    """获取签收单的优先级订单号: NC订单号 > 客户订单号 > 平台订单号"""
    nc_order = row.get(RECEIPT_COLS['nc_order_no'])
    customer_order = row.get(RECEIPT_COLS['customer_order_no'])
    platform = row.get(RECEIPT_COLS['platform_no'])

    if pd.notna(nc_order) and str(nc_order).strip() != '':
        return extract_nc_order_prefix(nc_order)
    elif pd.notna(customer_order) and str(customer_order).strip() != '':
        return str(customer_order).strip()
    elif pd.notna(platform) and str(platform).strip() != '':
        return str(platform).strip()
    else:
        return ""


def create_settlement_key(row: pd.Series) -> str:
    """创建结算单的匹配键: 业务主单据编码|型号
    支持所有订单号类型（RO、PON等）
    金额不参与匹配键（签收单可能合并多订单金额）
    """
    order_id_col = SETTLEMENT_COLS['order_id']
    product_name_col = SETTLEMENT_COLS['product_name']

    order_id = str(row.get(order_id_col, '')).strip() if pd.notna(row.get(order_id_col)) else ''
    product_name = str(row.get(product_name_col, '')).strip() if pd.notna(row.get(product_name_col)) else ''
    model = extract_model(product_name)

    return f"{order_id}|{model}"


def split_order_string(order_str: str) -> list:
    """将包含多个订单号的字符串拆分为列表
    支持的分隔符：、（中文顿号）、/（斜杠）、,（英文逗号）
    """
    if not order_str or order_str == '':
        return []
    parts = re.split(r'[、/,，]', order_str)
    return [p.strip() for p in parts if p.strip()]


def build_receipt_index(receipt_df: pd.DataFrame) -> pd.DataFrame:
    """构建签收单扩展索引
    将包含多个订单号的签收记录拆分为多条记录，每条记录关联一个订单号
    同时检查平台订单号和NC订单号
    返回扩展后的DataFrame，增加 _order_id 和 _order_source 列
    """
    expanded_rows = []
    for idx, row in receipt_df.iterrows():
        order_ids = set()

        platform_str = str(row.get(RECEIPT_COLS['platform_no'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['platform_no'])) else ''
        nc_str = str(row.get(RECEIPT_COLS['nc_order_no'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['nc_order_no'])) else ''
        customer_str = str(row.get(RECEIPT_COLS['customer_order_no'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['customer_order_no'])) else ''

        if platform_str:
            order_ids.update(split_order_string(platform_str))
        if nc_str:
            nc_clean = nc_str.split('#')[0].strip() if '#' in nc_str else nc_str
            if nc_clean:
                order_ids.add(nc_clean)
        if customer_str:
            order_ids.update(split_order_string(customer_str))

        if not order_ids:
            order_ids.add('')

        model = str(row.get(RECEIPT_COLS['model'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['model'])) else ''
        amount = str(row.get(RECEIPT_COLS['amount'], '')).strip() if pd.notna(row.get(RECEIPT_COLS['amount'])) else ''

        for oid in order_ids:
            expanded_rows.append({
                '_original_idx': idx,
                '_order_id': oid,
                '_match_key': f"{oid}|{model}",
                '_model': model,
                '_amount': amount,
            })

    return pd.DataFrame(expanded_rows)


def reconcile(settlement_df: pd.DataFrame, receipt_df: pd.DataFrame) -> dict:
    """执行核对逻辑
    匹配策略：
    1. 结算单按 订单号|型号 构建匹配键（支持RO、PON等所有订单类型）
    2. 签收单同时检查平台订单号、NC订单号、客户订单号，拆分多订单后按 订单号|型号 构建匹配键
    3. 匹配后严格校验金额是否相等（误差<0.01），金额不等视为未匹配
    """
    settlement_df = settlement_df.copy()
    settlement_df['_match_key'] = settlement_df.apply(create_settlement_key, axis=1)

    receipt_index = build_receipt_index(receipt_df)

    print(f"\n结算单匹配键数量: {settlement_df['_match_key'].nunique()}")
    print(f"签收单扩展索引条数: {len(receipt_index)}")

    matched_records = []
    unmatched_settlement = []
    amount_diff_records = []
    match_id_map = {}
    match_id_counter = 1
    today = datetime.now().strftime("%Y%m%d")

    for idx, s_row in settlement_df.iterrows():
        s_key = s_row['_match_key']
        s_amount = float(s_row.get(SETTLEMENT_COLS['amount'], 0)) if pd.notna(s_row.get(SETTLEMENT_COLS['amount'])) else 0

        if not s_key or s_key.replace('|', '') == '':
            unmatched_settlement.append({
                'settlement_idx': idx, 'settlement_data': s_row,
                'reason': '匹配键为空'
            })
            continue

        matching = receipt_index[receipt_index['_match_key'] == s_key]

        if len(matching) == 0:
            unmatched_settlement.append({
                'settlement_idx': idx, 'settlement_data': s_row,
                'reason': '无匹配签收单'
            })
        else:
            # 严格校验金额
            valid_matches = []
            for _, m_row in matching.iterrows():
                r_idx = m_row['_original_idx']
                r_amount = float(receipt_df.loc[r_idx, RECEIPT_COLS['amount']]) if pd.notna(receipt_df.loc[r_idx, RECEIPT_COLS['amount']]) else 0
                if abs(s_amount - r_amount) < 0.01:
                    valid_matches.append(r_idx)

            if len(valid_matches) == 0:
                # 有匹配键但金额不一致
                original_indices = matching['_original_idx'].unique()
                match_id = f"M-{today}-{match_id_counter:03d}"
                for r_idx in original_indices:
                    r_amount = float(receipt_df.loc[r_idx, RECEIPT_COLS['amount']]) if pd.notna(receipt_df.loc[r_idx, RECEIPT_COLS['amount']]) else 0
                    amount_diff_records.append({
                        'settlement_idx': idx, 'receipt_idx': r_idx,
                        'match_id': match_id, 'settlement_data': s_row,
                        'receipt_data': receipt_df.loc[r_idx], 'status': '金额差异',
                        'diff_amount': round(s_amount - r_amount, 2)
                    })
                match_id_map[match_id] = {'settlement_idx': idx, 'receipt_idx': list(original_indices)}
                match_id_counter += 1
            else:
                match_id = f"M-{today}-{match_id_counter:03d}"
                for r_idx in valid_matches:
                    matched_records.append({
                        'settlement_idx': idx, 'receipt_idx': r_idx,
                        'match_id': match_id, 'settlement_data': s_row,
                        'receipt_data': receipt_df.loc[r_idx], 'status': '已匹配'
                    })
                match_id_map[match_id] = {'settlement_idx': idx, 'receipt_idx': list(valid_matches)}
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
    output_file = OUTPUT_DIR / f"天猫优品-空调-经销-核对结果-{timestamp}.xlsx"

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        ws_summary = writer.book.create_sheet("核对汇总")
        ws_settlement = writer.book.create_sheet("结算单明细")
        ws_receipt = writer.book.create_sheet("签收单明细")
        ws_diff = writer.book.create_sheet("差异明细")
        ws_invoice = writer.book.create_sheet("可开票清单")

        matched_settlement_ids = set()
        matched_receipt_ids = set()
        settlement_amount_total = 0
        receipt_amount_total = 0

        for m in result['matched']:
            settlement_amount_total += float(m['settlement_data'].get(SETTLEMENT_COLS['amount'], 0))
            matched_settlement_ids.add(m['settlement_idx'])
            r_idx = m['receipt_idx']
            if r_idx not in matched_receipt_ids:
                matched_receipt_ids.add(r_idx)
                if pd.notna(m['receipt_data'].get(RECEIPT_COLS['amount'])):
                    receipt_amount_total += float(m['receipt_data'].get(RECEIPT_COLS['amount']))

        matched_count = len(matched_settlement_ids)
        unmatched_count = len(result['unmatched_settlement'])
        diff_count = len(result['amount_diff'])
        diff_amount_total = sum(d.get('diff_amount', 0) for d in result['amount_diff'])

        summary_data = [
            ["统计项", "数值"],
            ["结算单总条数", len(settlement_df)],
            ["签收单总条数", len(receipt_df)],
            ["匹配成功条数", matched_count],
            ["未匹配条数", unmatched_count],
            ["金额差异条数", diff_count],
            ["匹配率", f"{matched_count / len(settlement_df) * 100:.2f}%" if len(settlement_df) > 0 else "0.00%"],
            ["结算单已匹配总金额", settlement_amount_total],
            ["签收单已匹配总金额", receipt_amount_total],
            ["差异总金额", diff_amount_total],
        ]

        for row_data in summary_data:
            ws_summary.append(row_data)

        # 结算单明细
        settlement_records = []
        seen_settlement_ids = set()
        for m in result['matched']:
            s_idx = m['settlement_idx']
            if s_idx not in seen_settlement_ids:
                seen_settlement_ids.add(s_idx)
                s_data = m['settlement_data'].to_dict()
                record = {'匹配状态': m['status'], '匹配ID': m['match_id']}
                record.update(s_data)
                settlement_records.append(record)

        for u in result['unmatched_settlement']:
            s_data = u['settlement_data'].to_dict()
            record = {'匹配状态': '未匹配', '匹配ID': 'M-UNMATCHED'}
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
                '结算单业务主单据编码': s_data.get(SETTLEMENT_COLS['order_id'], ''),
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
                '结算单业务主单据编码': s_data.get(SETTLEMENT_COLS['order_id'], ''),
                '结算单后端商品名称': s_data.get(SETTLEMENT_COLS['product_name'], ''),
                '结算单含税金额': s_data.get(SETTLEMENT_COLS['amount'], ''),
                '签收单订单号': get_order_number(pd.Series(r_data)) if r_data else '',
                '签收单型号': r_data.get(RECEIPT_COLS['model'], '') if r_data else '',
                '签收单金额': r_data.get(RECEIPT_COLS['amount'], '') if r_data else '',
                '差异金额': d.get('diff_amount', ''),
                '原因': '金额不一致',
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
                '结算单业务主单据编码': s_data.get(SETTLEMENT_COLS['order_id'], ''),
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
    output_path = OUTPUT_DIR / f"SAP预制模板-空调-经销-{timestamp}.xlsx"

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

    matched_settlement_ids = set()
    for m in result['matched']:
        matched_settlement_ids.add(m['settlement_idx'])

    diff_settlement_ids = set()
    for d in result['amount_diff']:
        diff_settlement_ids.add(d['settlement_idx'])

    print(f"\n匹配结果:")
    print(f"  已匹配结算单: {len(matched_settlement_ids)} 条")
    print(f"  未匹配结算单: {len(result['unmatched_settlement'])} 条")
    print(f"  金额差异结算单: {len(diff_settlement_ids)} 条")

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
