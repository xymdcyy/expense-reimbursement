import msoffcrypto
import io
import json
import pandas as pd
import shutil
import os
import sys
import zipfile
import re
import argparse
from datetime import datetime
from openpyxl import load_workbook

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.normpath(os.path.join(SCRIPT_DIR, '..', '..', 'data'))

def _find_person_file():
    """自动查找人员表文件。review M3：取文件名月份最大的（最新月）。"""
    import glob
    import re
    pattern = os.path.join(DATA_DIR, 'EXPORT_*.xlsx')
    matches = glob.glob(pattern)
    if not matches:
        raise FileNotFoundError(
            f"未在 {DATA_DIR} 找到人员表文件（EXPORT_*.xlsx）。\n"
            f"请将加密人员表放入 data/ 目录。"
        )

    def _month_key(path):
        m = re.search(r'EXPORT_(\d{6})', os.path.basename(path))
        return m.group(1) if m else '000000'

    matches.sort(key=_month_key, reverse=True)
    if len(matches) > 1:
        print(f"  检测到 {len(matches)} 个人员表文件，使用最新月: {os.path.basename(matches[0])}")
    return matches[0]

def _derive_password(filepath):
    basename = os.path.basename(filepath)
    match = re.search(r'EXPORT_(\d{6})', basename)
    if not match:
        raise ValueError(
            f"无法从文件名解析密码：'{basename}'\n"
            f"文件名需包含6位年月数字，如：EXPORT_202607.xlsx"
        )
    return match.group(1)

PERSON_FILE = _find_person_file()
PERSON_PASSWORD = _derive_password(PERSON_FILE)
TEMPLATE_FILE = os.path.join(DATA_DIR, '个人标准费用事项报销单-填写模板.xlsx')

if not os.path.exists(TEMPLATE_FILE):
    raise FileNotFoundError(
        f"模板文件未找到：{TEMPLATE_FILE}\n"
        f"请将通讯费单据模板（个人标准费用事项报销单-填写模板.xlsx）放入 data/ 目录。"
    )

OUTPUT_DIR = os.path.normpath(os.path.join(SCRIPT_DIR, '..', '..', 'output'))

FEE_TYPE_MAP = {
    '招待费用': '业务招待费-招待费',
    '差旅费用': '国内差旅车船费用',
    '办公费用': '办公费-其他',
    '通讯费': '手机费-个人报销',
}

COMMUNICATION_FEE_FIXED = {
    'invoice_type': '电子发票（普票）|PTFP',
    'project': '无|无',
    'internal_order': '无|NBDDWU',
    'fee_subtype': '手机费-个人报销|00400001',
    'accounting_subject': '通讯费-手机费|6601100104',
    'settlement': '电汇',
    'series': '无|无',
    'accounting_item': '无|无',
    'bank_name': '中国建设银行',
    # 付款区统驭科目（通讯费报销固定值）
    'control_account': '其他应付款-员工个人往来-员工费用款|2241020102',
    # 承担部门（固定值1）
    'bear_dept': '1',
}


def load_person_data(identifier):
    with open(PERSON_FILE, 'rb') as f:
        office_file = msoffcrypto.OfficeFile(f)
        office_file.load_key(password=PERSON_PASSWORD)
        decrypted_io = io.BytesIO()
        office_file.decrypt(decrypted_io)
        df = pd.read_excel(decrypted_io, sheet_name=0, dtype=str)

    df = df.fillna('').apply(lambda col: col.str.strip() if col.dtype == 'object' else col)

    results = df[df['姓名'].astype(str).str.strip() == str(identifier).strip()]

    if len(results) > 1:
        raise ValueError(
            f"存在多条姓名为'{identifier}'的记录，请改用人员编号。"
        )

    if len(results) == 0:
        id_col = None
        for col in ['人员编号', '员工编号', '工号']:
            if col in df.columns:
                id_col = col
                break
        if id_col:
            results = df[df[id_col].astype(str).str.strip() == str(identifier).strip()]
        if len(results) == 0:
            raise ValueError(f"未找到姓名或人员编号为'{identifier}'的记录")

    row = results.iloc[0]

    hs_area = str(row['核算区域'])
    area_code_match = re.search(r'\(([^)]+)\)', hs_area)
    area_code = area_code_match.group(1) if area_code_match else hs_area
    area_name = re.sub(r'\([^)]*\)-?', '', hs_area).strip()

    return {
        '人员编号': str(row['人员编号']),
        '姓名': str(row['姓名']),
        '五级单位': str(row.get('五级单位', '')),
        '成本中心01': str(row['成本中心01']),
        '成本中心名称01': str(row['成本中心名称01']),
        '费用明细区-品类': str(row['费用明细区-品类']),
        '品类': str(row.get('品类', '')),
        '品类ID': str(row.get('品类ID', '')),
        '预算部门编码': str(row['预算部门编码']),
        '预算部门描述': str(row['预算部门描述']),
        '品牌': str(row.get('品牌ID', '')),
        '品牌名称': str(row.get('品牌01', '')),
        '核算区域': hs_area,
        '核算区域编码': area_code,
        '核算区域名称': area_name,
        '核算渠道': str(row['核算渠道']),
        '渠道名称': str(row.get('渠道01', '')),
        '渠道ID': str(row.get('渠道ID', '')),
    }


def derive_fee_subtype(fee_type):
    if fee_type not in FEE_TYPE_MAP:
        raise ValueError(f"无法推导费用细类，请检查费用类型：{fee_type}")

    fee_name = FEE_TYPE_MAP[fee_type]

    if fee_type == '通讯费':
        return ('手机费-个人报销', '00400001')

    with open(PERSON_FILE, 'rb') as f:
        office_file = msoffcrypto.OfficeFile(f)
        office_file.load_key(password=PERSON_PASSWORD)
        decrypted_io = io.BytesIO()
        office_file.decrypt(decrypted_io)
        df = pd.read_excel(decrypted_io, sheet_name='费用细类', header=1, dtype=str)

    df = df.dropna(subset=['费用细类编码', '费用细类'])

    match = df[df['费用细类'].astype(str).str.strip() == fee_name]
    if len(match) == 0:
        raise ValueError(f"费用细类字典表中未找到'{fee_name}'")

    row = match.iloc[0]
    return (fee_name, str(row['费用细类编码']))


def fill_template(person_data, business_data):
    date_str = datetime.now().strftime('%Y%m%d')
    fee_type = business_data['fee_type']
    if fee_type == '通讯费':
        filename = f"{business_data['name']}_通讯费用报销_{date_str}.xlsx"
    else:
        filename = f"{business_data['name']}_{fee_type}_{date_str}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, filename)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    shutil.copy2(TEMPLATE_FILE, output_path)

    is_communication = (fee_type == '通讯费')
    amount = float(business_data['amount'])
    today = datetime.now().strftime('%Y-%m-%d')

    # 构造受益人格式: 姓名-五级单位|工号
    wu_name = person_data.get('五级单位', '')
    beneficiary = f"{person_data['姓名']}-{wu_name}|{person_data['人员编号']}"

    # 构造成本中心格式: 名称|编码
    cost_center = f"{person_data['成本中心名称01']}|{person_data['成本中心01']}"

    # 构造承担部门格式: 名称|编码
    dept = f"{person_data['预算部门描述']}|{person_data['预算部门编码']}"

    # 构造品牌格式: 名称|编码
    brand = f"{person_data['品牌名称']}|{person_data['品牌']}" if person_data.get('品牌') else ''

    # 构造核算品类格式: 仅填编码（通讯费报销）
    category = person_data['品类ID'] if person_data.get('品类ID') else ''

    # 构造核算区域格式: 名称|编码
    area = f"{person_data['核算区域名称']}|{person_data['核算区域编码']}" if person_data.get('核算区域编码') else ''

    # 构造核算渠道格式: 名称|编码
    channel = f"{person_data['渠道名称']}|{person_data['渠道ID']}" if person_data.get('渠道ID') else ''

    # 付款区: 员工名称使用人员标签编码（带前缀0），系统自动填充开户行
    raw_person_id = person_data['人员编号']
    pay_employee = f"0{raw_person_id}" if not raw_person_id.startswith('0') else raw_person_id
    employee_id = raw_person_id

    # 公司代码 = 成本中心编码前4位
    cost_center_code = person_data['成本中心01']
    company_code = cost_center_code[:4] if len(cost_center_code) >= 4 else cost_center_code

    cell_values = {
        '明细区': {
            'A2': business_data['summary'],
            'B2': COMMUNICATION_FEE_FIXED['fee_subtype'],
            'C2': COMMUNICATION_FEE_FIXED['project'],
            'D2': beneficiary,
            'E2': COMMUNICATION_FEE_FIXED['accounting_subject'],
            'F2': COMMUNICATION_FEE_FIXED['invoice_type'],
            'G2': amount,
            'H2': amount,
            'I2': COMMUNICATION_FEE_FIXED['internal_order'],
            'J2': cost_center,
            'L2': COMMUNICATION_FEE_FIXED['bear_dept'],
            'M2': brand,
            'N2': COMMUNICATION_FEE_FIXED['series'],
            'Q2': category,
            'R2': area,
            'S2': COMMUNICATION_FEE_FIXED['accounting_item'],
            'U2': channel,
        },
        '付款区': {
            'A2': pay_employee,
            'C2': COMMUNICATION_FEE_FIXED['bank_name'],
            'D2': person_data['姓名'],
            'E2': amount,
            'F2': amount,
            'G2': COMMUNICATION_FEE_FIXED['control_account'],
            'H2': employee_id,
            'I2': today,
            'J2': COMMUNICATION_FEE_FIXED['settlement'],
        },
        '付款统计区': {
            'A2': COMMUNICATION_FEE_FIXED['settlement'],
            'B2': f"{amount:.2f}",
        },
    }

    _patch_xml_cells(output_path, cell_values)

    # 输出元数据文件（供自动化脚本读取公司代码等信息）
    meta_path = output_path.replace('.xlsx', '.meta.json')
    meta_data = {
        'company_code': company_code,
        'employee_id': person_data['人员编号'],
        'employee_name': person_data['姓名'],
        'cost_center': person_data.get('成本中心01', ''),
        'pay_employee': pay_employee,
        'amount': float(amount),
        'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
    }
    with open(meta_path, 'w', encoding='utf-8') as f:
        json.dump(meta_data, f, ensure_ascii=False, indent=2)

    # 校验
    wb2 = load_workbook(output_path)
    ws2 = wb2['明细区']
    required_cols = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'J', 'L']
    missing = [col for col in required_cols if not ws2[f'{col}2'].value]
    if missing:
        print(f"警告：明细区以下必填字段为空：{', '.join(missing)}")

    ws_pay = wb2['付款区']
    pay_required = ['A', 'E', 'G', 'I', 'J']
    pay_missing = [col for col in pay_required if not ws_pay[f'{col}2'].value]
    if pay_missing:
        print(f"警告：付款区以下必填字段为空：{', '.join(pay_missing)}")

    print(f"  公司代码: {company_code}")
    print(f"  元数据文件: {meta_path}")
    return {
        'path': output_path,
        'company_code': company_code,
        'employee_id': person_data['人员编号'],
        'employee_name': person_data['姓名'],
    }


def _read_zip_xml(z, filename):
    data = z.read(filename)
    try:
        return data.decode('utf-8')
    except UnicodeDecodeError:
        try:
            return data.decode('gbk')
        except UnicodeDecodeError:
            return data.decode('latin-1')


def _patch_xml_cells(xlsx_path, cell_values_by_sheet):
    with zipfile.ZipFile(xlsx_path, 'r') as z:
        wb_xml = _read_zip_xml(z, 'xl/workbook.xml')
        rels_xml = _read_zip_xml(z, 'xl/_rels/workbook.xml.rels')
        shared_xml = _read_zip_xml(z, 'xl/sharedStrings.xml')
        styles_xml = _read_zip_xml(z, 'xl/styles.xml')

    sheet_rids = {}
    for m in re.finditer(r'<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb_xml):
        sheet_rids[m.group(1)] = m.group(2)

    rid_to_file = {}
    for m in re.finditer(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels_xml):
        rid_to_file[m.group(1)] = m.group(2)

    sheet_to_xml = {}
    for name, rid in sheet_rids.items():
        target = rid_to_file.get(rid, '')
        if target and not target.startswith('xl/'):
            target = 'xl/' + target
        sheet_to_xml[name] = target

    si_count_match = re.search(r'<sst[^>]*uniqueCount="(\d+)"', shared_xml)
    si_count = int(si_count_match.group(1)) if si_count_match else 0

    existing_si = re.findall(
        r'<si><t/></si>|<si><t[^>]*>(.*?)</t></si>',
        shared_xml,
        re.DOTALL
    )
    existing_map = {}
    for idx, val in enumerate(existing_si):
        existing_map[val] = idx

    string_cells = {}
    new_strings = []

    for sheet_name, cells in cell_values_by_sheet.items():
        for cell_ref, value in cells.items():
            if not isinstance(value, (int, float)):
                val_escaped = (str(value)
                               .replace('&', '&amp;')
                               .replace('<', '&lt;')
                               .replace('>', '&gt;'))
                if val_escaped in existing_map:
                    string_cells[(sheet_name, cell_ref)] = existing_map[val_escaped]
                else:
                    new_idx = si_count + len(new_strings)
                    string_cells[(sheet_name, cell_ref)] = new_idx
                    new_strings.append(val_escaped)

    if new_strings:
        new_si = ''.join(f'<si><t>{s}</t></si>' for s in new_strings)
        new_count = si_count + len(new_strings)
        shared_xml = shared_xml.replace(
            f'uniqueCount="{si_count}"',
            f'uniqueCount="{new_count}"'
        )
        # 同步更新 count（总引用数）属性（review M5：与日费版对齐，仅改 uniqueCount 严格校验工具会告警）
        old_total_match = re.search(r'<sst[^>]*\scount="(\d+)"', shared_xml)
        if old_total_match:
            old_total = old_total_match.group(1)
            shared_xml = shared_xml.replace(
                f'count="{old_total}"',
                f'count="{int(old_total) + len(new_strings)}"',
                1
            )
        shared_xml = shared_xml.replace('</sst>', new_si + '</sst>')

    has_float = any(isinstance(v, float) for cells in cell_values_by_sheet.values() for v in cells.values())
    float_style_id = None
    if has_float:
        cellxfs_m = re.search(r'<cellXfs[^>]*>(.*?)</cellXfs>', styles_xml, re.DOTALL)
        xfs = re.findall(r'<xf\b[^>]*(?:>.*?</xf>|/>)', cellxfs_m.group(1), re.DOTALL)
        xf_amount = xfs[3] if len(xfs) > 3 else xfs[0]
        new_xf = re.sub(r'numFmtId="\d+"', 'numFmtId="2"', xf_amount)
        float_style_id = len(xfs)
        styles_xml = re.sub(
            r'(<cellXfs\s+count=")(\d+)(")',
            rf'\g<1>{len(xfs) + 1}\g<3>',
            styles_xml
        )
        styles_xml = styles_xml.replace('</cellXfs>', new_xf + '</cellXfs>')

    tmp_path = xlsx_path + '.tmp'
    with zipfile.ZipFile(xlsx_path, 'r') as zin:
        with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)

                if item.filename == 'xl/sharedStrings.xml' and new_strings:
                    data = shared_xml.encode('utf-8')
                elif item.filename == 'xl/styles.xml' and has_float:
                    data = styles_xml.encode('utf-8')
                else:
                    for sheet_name, xml_path in sheet_to_xml.items():
                        if item.filename == xml_path and sheet_name in cell_values_by_sheet:
                            xml_str = data.decode('utf-8')
                            for cell_ref, value in cell_values_by_sheet[sheet_name].items():
                                si_idx = string_cells.get((sheet_name, cell_ref))
                                xml_str = _replace_cell_xml(xml_str, cell_ref, value, si_idx, float_style_id)
                            data = xml_str.encode('utf-8')
                            break

                zout.writestr(item, data)

    os.replace(tmp_path, xlsx_path)


def _replace_cell_xml(xml_str, cell_ref, value, shared_str_idx=None, float_style_id=None):
    if isinstance(value, float):
        val_str = f"{value:.2f}"
    else:
        val_str = str(value)
    val_escaped = (val_str
                   .replace('&', '&amp;')
                   .replace('<', '&lt;')
                   .replace('>', '&gt;'))
    is_numeric = isinstance(value, (int, float))

    cell_pattern = rf'<c r="{cell_ref}"([^>]*)>(.*?)</c>'
    match = re.search(cell_pattern, xml_str, re.DOTALL)

    if match:
        attrs = match.group(1)
        if isinstance(value, float) and float_style_id is not None:
            new_attrs = re.sub(r'\s*s="\d+"', '', attrs)
            s_attr = f' s="{float_style_id}"'
            attrs = new_attrs + s_attr
        s_match = re.search(r's="[^"]*"', attrs)
        s_attr = s_match.group(0) if s_match else ''
    else:
        sc_pattern = rf'<c r="{cell_ref}"([^>]*)/>'
        match = re.search(sc_pattern, xml_str)
        if match:
            attrs = match.group(1)
            if isinstance(value, float) and float_style_id is not None:
                attrs = re.sub(r'\s*s="\d+"', '', attrs) + f' s="{float_style_id}"'
            s_match = re.search(r's="[^"]*"', attrs)
            s_attr = s_match.group(0) if s_match else ''
        else:
            if is_numeric:
                if isinstance(value, float) and float_style_id is not None:
                    s_attr = f' s="{float_style_id}"'
                else:
                    s_attr = ''
                new_cell = f'<c r="{cell_ref}"{s_attr} t="n"><v>{val_escaped}</v></c>'
            else:
                new_cell = f'<c r="{cell_ref}" t="s"><v>{shared_str_idx}</v></c>'
            row_num = int(re.search(r'\d+$', cell_ref).group())
            row_pattern = rf'(<row r="{row_num}"[^>]*>)'
            row_match = re.search(row_pattern, xml_str)
            if row_match:
                pos = row_match.end()
                xml_str = xml_str[:pos] + new_cell + xml_str[pos:]
            return xml_str

    if is_numeric:
        new_cell = f'<c r="{cell_ref}" {s_attr} t="n"><v>{val_escaped}</v></c>'
    else:
        new_cell = f'<c r="{cell_ref}" {s_attr} t="s"><v>{shared_str_idx}</v></c>'

    return xml_str[:match.start()] + new_cell + xml_str[match.end():]


def _safe_input(prompt):
    try:
        return input(prompt)
    except EOFError:
        raise ValueError(f"输入已结束，未能获取输入。提示：{prompt}")


def interactive_input():
    identifier = _safe_input("请输入姓名或人员编号：").strip()

    print("\n可选费用类型：")
    for i, fee_type in enumerate(FEE_TYPE_MAP.keys(), 1):
        print(f"  {i}. {fee_type}")
    fee_type_input = _safe_input("请选择费用类型（输入序号或名称）：").strip()

    fee_types = list(FEE_TYPE_MAP.keys())
    if fee_type_input.isdigit():
        idx = int(fee_type_input) - 1
        if idx < 0 or idx >= len(fee_types):
            raise ValueError("无效的费用类型序号")
        fee_type = fee_types[idx]
    else:
        fee_type = fee_type_input

    while True:
        amount = _safe_input("请输入金额：").strip()
        try:
            float(amount)
            break
        except ValueError:
            print("金额必须为数字，请重新输入")

    summary = _safe_input("请输入摘要（直接回车使用默认）：").strip()

    business_data = {
        'name': identifier,
        'fee_type': fee_type,
        'amount': amount,
        'summary': summary,
    }

    return identifier, business_data


def main():
    # stdout 编码修复：print 含非 GBK 字符（✅/emoji）时抛 UnicodeEncodeError
    for _s in (sys.stdout, sys.stderr):
        try:
            if _s and hasattr(_s, 'reconfigure'):
                _s.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass

    parser = argparse.ArgumentParser(description='生成费用报销单据Excel（支持通讯费报销）')
    parser.add_argument('--name', help='姓名或人员编号')
    parser.add_argument('--type', help='费用类型（招待费用/差旅费用/办公费用/通讯费）')
    parser.add_argument('--amount', help='报销金额')
    parser.add_argument('--summary', default='', help='摘要（通讯费默认为申请标题）')
    parser.add_argument('--dept-code', default='', help='预算部门编码（可选）')
    parser.add_argument('--category', default='', help='品类编码（可选）')
    parser.add_argument('--channel', default='', help='核算渠道编码（可选）')
    parser.add_argument('--area', default='', help='核算区域编码（可选）')
    args = parser.parse_args()

    if args.name and args.type and args.amount:
        identifier = args.name.strip()
        fee_type_input = args.type.strip()
        amount = args.amount.strip()
        summary = args.summary.strip()
        dept_code = args.dept_code.strip()

        fee_types = list(FEE_TYPE_MAP.keys())
        if fee_type_input.isdigit():
            idx = int(fee_type_input) - 1
            if idx < 0 or idx >= len(fee_types):
                raise ValueError("无效的费用类型序号")
            fee_type = fee_types[idx]
        else:
            fee_type = fee_type_input
    else:
        identifier, business_data = interactive_input()
        person_data = load_person_data(identifier)
        business_data['name'] = person_data['姓名']
        fee_type = business_data['fee_type']
        if not business_data['summary']:
            if fee_type == '通讯费':
                business_data['summary'] = f"{person_data['姓名']}通讯费用报销"
            else:
                business_data['summary'] = f"{person_data['预算部门描述']}-{business_data['fee_type']}"
        dept_code = str(person_data.get('预算部门编码', ''))
        if not dept_code:
            dept_code = _safe_input("人员表中预算部门编码为空，请手动输入预算部门编码：").strip()
            if not dept_code:
                raise ValueError("预算部门编码不能为空，请使用 --dept-code 参数指定")
            person_data['预算部门编码'] = dept_code
        fee_name, fee_code = derive_fee_subtype(business_data['fee_type'])
        business_data['fee_subtype_name'] = fee_name
        business_data['fee_subtype_code'] = fee_code
        result = fill_template(person_data, business_data)
        print(f"\n单据已生成：{result['path']}")
        print(f"人员编号：{person_data['人员编号']}")
        print(f"公司代码：{result.get('company_code', '')}")
        return

    business_data = {
        'name': identifier,
        'fee_type': fee_type,
        'amount': amount,
        'summary': summary,
    }
    person_data = load_person_data(identifier)
    business_data['name'] = person_data['姓名']
    if not business_data['summary']:
        if fee_type == '通讯费':
            business_data['summary'] = f"{person_data['姓名']}通讯费用报销"
        else:
            business_data['summary'] = f"{person_data['预算部门描述']}-{fee_type}"
    if dept_code:
        person_data['预算部门编码'] = dept_code
    if not person_data.get('预算部门编码', ''):
        raise ValueError(
            f"人员'{person_data['姓名']}'的预算部门编码为空。\n"
            f"请使用 --dept-code 参数手动指定，如：--dept-code A00098466"
        )
    category_override = args.category.strip()
    if category_override:
        person_data['费用明细区-品类'] = category_override
    channel_override = args.channel.strip()
    if channel_override:
        person_data['核算渠道'] = channel_override
    area_override = args.area.strip()
    if area_override:
        person_data['核算区域编码'] = area_override
    fee_name, fee_code = derive_fee_subtype(business_data['fee_type'])
    business_data['fee_subtype_name'] = fee_name
    business_data['fee_subtype_code'] = fee_code
    result = fill_template(person_data, business_data)
    print(f"\n单据已生成：{result['path']}")
    print(f"人员编号：{person_data['人员编号']}")
    print(f"公司代码：{result.get('company_code', '')}")


if __name__ == "__main__":
    try:
        main()
    except FileNotFoundError as e:
        print(f"错误：{os.linesep}{e}", file=sys.stderr)
        sys.exit(1)
    except ValueError as e:
        print(f"错误：{e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        # 2026-08-14 review H1：必须 sys.exit(1)，否则 web_app 按退出码 0 误判成功，
        # 可能把旧单据提交进 FSSC
        print(f"未预期错误：{e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)