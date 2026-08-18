import msoffcrypto
import io
import pandas as pd
import shutil
import os
import sys
import zipfile
import re
import argparse
from datetime import datetime
from openpyxl import load_workbook

# 基于脚本位置计算路径，支持任意目录运行
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(SCRIPT_DIR, '..', 'data')

# 人员表文件名含月份，自动匹配 data/ 目录下的 人员表单-保密*.XLSX
def _find_person_file():
    """自动查找人员表文件，找不到则报错提示。

    review M3：取文件名月份最大的（最新月），避免旧月份文件与旧密码并存时用错数据。
    """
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

# 从文件名提取密码：EXPORT_YYYYMM.xlsx → 密码 YYYYMM
def _derive_password(filepath):
    """从文件名解析密码，如 EXPORT_202607.xlsx → 202607"""
    import re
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
TEMPLATE_FILE = os.path.join(DATA_DIR, 'M43326070900QS.xlsx')

# 启动时校验模板文件存在
if not os.path.exists(TEMPLATE_FILE):
    raise FileNotFoundError(
        f"模板文件未找到：{TEMPLATE_FILE}\n"
        f"请将费用单据模板（M43326070900QS.xlsx）放入 data/ 目录。"
    )

OUTPUT_DIR = os.path.join(SCRIPT_DIR, '..', 'output')

# 费用类型 → 费用细类名称的推导规则
# 编码从人员表"费用细类"Sheet动态查询
FEE_TYPE_MAP = {
    '招待费用': '业务招待费-招待费',
    '差旅费用': '国内差旅车船费用',
    '办公费用': '办公费-其他',
}

# 多行场景缓存（避免每行重复解密整个加密人员表）
_PERSON_CACHE = {}
_FEE_SUBTYPE_CACHE = {}


def load_person_data(identifier):
    """从加密人员表读取员工主数据，返回dict。支持按姓名或人员编号查找。找不到抛ValueError。"""
    cache_key = str(identifier).strip()
    if cache_key in _PERSON_CACHE:
        return _PERSON_CACHE[cache_key]
    with open(PERSON_FILE, 'rb') as f:
        office_file = msoffcrypto.OfficeFile(f)
        office_file.load_key(password=PERSON_PASSWORD)
        decrypted_io = io.BytesIO()
        office_file.decrypt(decrypted_io)
        df = pd.read_excel(decrypted_io, sheet_name=0, dtype=str)

    # 去除NaN转字符串后的 "nan" 和首尾空格
    df = df.fillna('').apply(lambda col: col.str.strip() if col.dtype == 'object' else col)

    # 先按姓名查找
    results = df[df['姓名'].astype(str).str.strip() == str(identifier).strip()]

    if len(results) > 1:
        raise ValueError(
            f"存在多条姓名为'{identifier}'的记录，请改用人员编号。"
        )

    if len(results) == 0:
        # 按人员编号查找（尝试常见列名）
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
    # 核算区域编码从 核算区域 字段提取括号内编码，如 "(A09001)-CBG不分区域" → "A09001"
    hs_area = str(row['核算区域'])
    area_code_match = re.search(r'\(([^)]+)\)', hs_area)
    area_code = area_code_match.group(1) if area_code_match else hs_area
    result = {
        '人员编号': str(row['人员编号']),
        '姓名': str(row['姓名']),
        '成本中心01': str(row['成本中心01']),
        '成本中心名称01': str(row['成本中心名称01']),
        '费用明细区-品类': str(row['费用明细区-品类']),
        '预算部门编码': str(row['预算部门编码']),
        '预算部门描述': str(row['预算部门描述']),
        '品牌': str(row['品牌ID']),
        '核算区域': hs_area,
        '核算区域编码': area_code,
        '核算渠道': str(row['核算渠道']),
    }
    _PERSON_CACHE[cache_key] = result
    return result


def derive_fee_subtype(fee_type):
    """根据费用类型推导费用细类，返回(名称, 编码)。推导失败抛ValueError。"""
    if fee_type not in FEE_TYPE_MAP:
        raise ValueError(f"无法推导费用细类，请检查费用类型：{fee_type}")
    if fee_type in _FEE_SUBTYPE_CACHE:
        return _FEE_SUBTYPE_CACHE[fee_type]

    fee_name = FEE_TYPE_MAP[fee_type]

    with open(PERSON_FILE, 'rb') as f:
        office_file = msoffcrypto.OfficeFile(f)
        office_file.load_key(password=PERSON_PASSWORD)
        decrypted_io = io.BytesIO()
        office_file.decrypt(decrypted_io)
        df = pd.read_excel(decrypted_io, sheet_name='费用细类', header=1, dtype=str)

    # 清理空行
    df = df.dropna(subset=['费用细类编码', '费用细类'])

    match = df[df['费用细类'].astype(str).str.strip() == fee_name]
    if len(match) == 0:
        raise ValueError(f"费用细类字典表中未找到'{fee_name}'")

    row = match.iloc[0]
    result = (fee_name, str(row['费用细类编码']))
    _FEE_SUBTYPE_CACHE[fee_type] = result
    return result


def _daily_cell_values(person_data, business_data, row=2):
    """日常费用报销单（M43326070900QS）单元格映射。row=数据行号（多行时从2递增）。

    模板第2行的默认值（O/AD/AH/AJ/BL等）在新增行（第3行起）不存在，
    必须显式写入，否则导入校验/无纸化检查失败（2026-08-13 实测）。
    """
    return {
        '费用明细区': {
            f'B{row}': business_data['summary'],
            f'C{row}': business_data['fee_subtype_code'],
            f'I{row}': person_data['费用明细区-品类'],
            f'J{row}': f"{person_data['预算部门描述']}|{person_data['预算部门编码']}",
            f'L{row}': '无|无',
            f'M{row}': f"{person_data['成本中心名称01']}|{person_data['成本中心01']}",
            f'O{row}': '电子发票（普票）|PTFP',       # 发票类型（模板默认）
            f'P{row}': float(business_data['amount']),
            f'U{row}': float(business_data['amount']),
            f'AD{row}': '否|TX02',                     # 是否摊销（模板默认）
            f'AH{row}': 1,                             # 承担部门（模板默认）
            f'AJ{row}': 0,                             # 预扣税（模板默认）
            f'AO{row}': person_data['品牌'],
            f'AV{row}': person_data['费用明细区-品类'],
            f'AW{row}': person_data['核算区域编码'],
            f'BA{row}': person_data['核算渠道'],
            f'BL{row}': '成本中心组|CostCenterGroup',  # 默认策略（模板默认）
        },
        '付款区': {
            f'F{row}': datetime.now().strftime('%Y-%m-%d'),
        },
    }


def fill_template(rows):
    """复制模板并直接修改XML写入数据，保留模板的空字符串单元格。返回输出文件路径。

    rows: 数据行列表，每项为 (person_data, business_data)。
    单行=1项（写入第2行）；多行=n项（写入第2~n+1行，n人报销n种费用）。
    """
    template_file = TEMPLATE_FILE
    verify_sheet = '费用明细区'
    required_cols = ['B', 'C', 'I', 'J', 'L', 'M', 'O', 'P', 'AH']
    cell_values = {}
    for idx, (person_data, business_data) in enumerate(rows):
        row = 2 + idx
        for sheet, cells in _daily_cell_values(person_data, business_data, row).items():
            cell_values.setdefault(sheet, {}).update(cells)

    date_str = datetime.now().strftime('%Y%m%d')
    if len(rows) == 1:
        business_data = rows[0][1]
        filename = f"{business_data['name']}_{business_data['fee_type']}_{date_str}.xlsx"
    else:
        filename = f"多人报销_{date_str}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, filename)

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # 复制模板（保留所有原始XML，包括空字符串单元格）
    shutil.copy2(template_file, output_path)

    # 直接修改xlsx XML，只替换目标单元格，不影响其他单元格（新行自动创建）
    _patch_xml_cells(output_path, cell_values)

    # 验证：重新打开检查每行必填字段
    wb2 = load_workbook(output_path)
    ws2 = wb2[verify_sheet]
    for idx in range(len(rows)):
        row = 2 + idx
        missing = [col for col in required_cols if not ws2[f'{col}{row}'].value]
        if missing:
            print(f"警告：第{row}行以下必填字段为空：{', '.join(missing)}")

    return output_path


def _read_zip_xml(z, filename):
    """读取ZIP中的XML文件，自动处理编码（UTF-8/GBK回退）"""
    data = z.read(filename)
    try:
        return data.decode('utf-8')
    except UnicodeDecodeError:
        try:
            return data.decode('gbk')
        except UnicodeDecodeError:
            return data.decode('latin-1')


def _patch_xml_cells(xlsx_path, cell_values_by_sheet):
    """直接修改xlsx文件中指定单元格的XML，不影响其他单元格。

    解决openpyxl保存时会清除空字符串单元格的问题。
    模板中空字符串以共享字符串形式存储(t="s" <v>12</v>)，
    openpyxl save会跳过value==''的单元格导致丢失。
    本函数直接操作XML，只替换目标单元格。

    字符串值写入sharedStrings.xml并使用t="s"引用，
    数字使用t="n"，与模板格式保持一致。

    对于float值，自动在styles.xml中添加numFmtId="2"(0.00)的样式，
    并将单元格s属性修改为对应索引，避免FSSC系统将金额取整。
    """
    # 1. 建立sheet名 → XML文件路径的映射
    with zipfile.ZipFile(xlsx_path, 'r') as z:
        wb_xml = _read_zip_xml(z, 'xl/workbook.xml')
        rels_xml = _read_zip_xml(z, 'xl/_rels/workbook.xml.rels')
        shared_xml = _read_zip_xml(z, 'xl/sharedStrings.xml')
        styles_xml = _read_zip_xml(z, 'xl/styles.xml')

    # 解析 workbook.xml: <sheet name="费用明细区" r:id="rId4"/>
    sheet_rids = {}
    for m in re.finditer(r'<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb_xml):
        sheet_rids[m.group(1)] = m.group(2)

    # 解析 rels: <Relationship Id="rId4" Target="worksheets/sheet2.xml"/>
    rid_to_file = {}
    for m in re.finditer(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels_xml):
        rid_to_file[m.group(1)] = m.group(2)

    # sheet name → XML文件路径
    sheet_to_xml = {}
    for name, rid in sheet_rids.items():
        target = rid_to_file.get(rid, '')
        if target and not target.startswith('xl/'):
            target = 'xl/' + target
        sheet_to_xml[name] = target

    # 2. 收集所有字符串值，构建共享字符串索引
    # 解析现有sharedStrings.xml
    # 格式: <sst count="N" uniqueCount="M"><si><t>val1</t></si>...</sst>
    si_count_match = re.search(r'<sst[^>]*uniqueCount="(\d+)"', shared_xml)
    si_count = int(si_count_match.group(1)) if si_count_match else 0

    # 提取现有共享字符串（用于去重）
    # 需匹配三种格式: <si><t>val</t></si>, <si><t xml:space="preserve">val</t></si>, <si><t/></si>
    # 注意: <si><t/></si> 必须优先匹配，否则 <si><t[^>]*>(.*?)</t></si> 会跨标签匹配
    existing_si = re.findall(
        r'<si><t/></si>|<si><t[^>]*>(.*?)</t></si>',
        shared_xml,
        re.DOTALL
    )
    existing_map = {}  # value → index
    for idx, val in enumerate(existing_si):
        # val为空字符串表示 <si><t/></si> 或 <si><t></t></si>
        existing_map[val] = idx

    # 为新字符串值分配索引
    string_cells = {}  # cell_ref → shared_string_index
    new_strings = []  # 新增的共享字符串列表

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

    # 3. 更新sharedStrings.xml
    if new_strings:
        new_si = ''.join(f'<si><t>{s}</t></si>' for s in new_strings)
        new_count = si_count + len(new_strings)
        # 在</sst>前插入新的si
        shared_xml = shared_xml.replace(
            f'uniqueCount="{si_count}"',
            f'uniqueCount="{new_count}"'
        )
        # 同步更新 count（总引用数）属性（2026-08-13 review: 仅改 uniqueCount 严格校验工具会告警）
        old_total_match = re.search(r'<sst[^>]*\scount="(\d+)"', shared_xml)
        if old_total_match:
            old_total = int(old_total_match.group(1))
            shared_xml = shared_xml.replace(
                f'count="{old_total}"',
                f'count="{old_total + len(new_strings)}"'
            )
        shared_xml = shared_xml.replace('</sst>', new_si + '</sst>')

    # 3.5 为float金额值添加 numFmtId="2" (0.00) 的样式
    # 模板中金额单元格使用 numFmtId="1"(整数格式)，导致FSSC取整
    has_float = any(isinstance(v, float) for cells in cell_values_by_sheet.values() for v in cells.values())
    float_style_id = None
    if has_float:
        # 解析cellXfs，找到模板金额样式(xf[3])，复制并改numFmtId为"2"
        cellxfs_m = re.search(r'<cellXfs[^>]*>(.*?)</cellXfs>', styles_xml, re.DOTALL)
        xfs = re.findall(r'<xf\b[^>]*(?:>.*?</xf>|/>)', cellxfs_m.group(1), re.DOTALL)
        # 取第4个xf(索引3)作为模板金额样式
        xf_amount = xfs[3] if len(xfs) > 3 else xfs[0]
        new_xf = re.sub(r'numFmtId="\d+"', 'numFmtId="2"', xf_amount)
        float_style_id = len(xfs)  # 新样式索引 = 原数量（0-based）
        # 插入新xf到</cellXfs>之前，并更新count
        styles_xml = re.sub(
            r'(<cellXfs\s+count=")(\d+)(")',
            rf'\g<1>{len(xfs) + 1}\g<3>',
            styles_xml
        )
        styles_xml = styles_xml.replace('</cellXfs>', new_xf + '</cellXfs>')

    # 4. 修改XML：只替换目标单元格
    tmp_path = xlsx_path + '.tmp'
    with zipfile.ZipFile(xlsx_path, 'r') as zin:
        with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)

                # 更新sharedStrings.xml
                if item.filename == 'xl/sharedStrings.xml' and new_strings:
                    data = shared_xml.encode('utf-8')
                # 更新styles.xml
                elif item.filename == 'xl/styles.xml' and has_float:
                    data = styles_xml.encode('utf-8')
                else:
                    # 更新worksheet XML
                    for sheet_name, xml_path in sheet_to_xml.items():
                        if item.filename == xml_path and sheet_name in cell_values_by_sheet:
                            xml_str = data.decode('utf-8')
                            # 模板现有最大行号（新行需要创建 row 元素）
                            max_row = 0
                            for m in re.finditer(r'<row r="(\d+)"', xml_str):
                                max_row = max(max_row, int(m.group(1)))
                            # 替换现有单元格 + 收集新行单元格
                            new_row_cells = {}
                            for cell_ref, value in cell_values_by_sheet[sheet_name].items():
                                row_num = int(re.search(r'\d+$', cell_ref).group())
                                si_idx = string_cells.get((sheet_name, cell_ref))
                                if row_num <= max_row:
                                    xml_str = _replace_cell_xml(xml_str, cell_ref, value, si_idx, float_style_id)
                                else:
                                    new_row_cells.setdefault(row_num, {})[cell_ref] = value
                            # 创建新行（多行报销：n人n种费用 → 第3行起）
                            for row_num in sorted(new_row_cells):
                                row_xml = _build_row_xml(row_num, new_row_cells[row_num], string_cells, sheet_name, float_style_id)
                                if '</sheetData>' not in xml_str:
                                    raise ValueError(
                                        f"工作表 {sheet_name} 缺少 </sheetData>，无法创建第{row_num}行"
                                    )
                                xml_str = xml_str.replace('</sheetData>', row_xml + '</sheetData>')
                            data = xml_str.encode('utf-8')
                            break

                zout.writestr(item, data)

    os.replace(tmp_path, xlsx_path)


def _col_index(cell_ref):
    """单元格列字母转数字（A=1, B=2, ..., AA=27, BA=53...）"""
    col = re.match(r'[A-Z]+', cell_ref).group()
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch) - ord('A') + 1)
    return idx


def _build_row_xml(row_num, cells, string_cells, sheet_name, float_style_id=None):
    """构造新数据行的XML（<row>...</row>），用于多行报销（模板中不存在的行）。

    单元格样式参考模板第2行：字符串 s="2" t="s"，float金额用 float_style_id。
    注意：单元格必须按列顺序排列（字典序会把 AD3 排到 B3 前，Excel/WPS/导入解析可能出错）。
    """
    parts = []
    for cell_ref in sorted(cells.keys(), key=lambda ref: (_col_index(ref),)):
        value = cells[cell_ref]
        if isinstance(value, float):
            s_attr = f' s="{float_style_id}"' if float_style_id is not None else ''
            parts.append(f'<c r="{cell_ref}"{s_attr} t="n"><v>{value:.2f}</v></c>')
        elif isinstance(value, int):
            parts.append(f'<c r="{cell_ref}" t="n"><v>{value}</v></c>')
        else:
            si_idx = string_cells.get((sheet_name, cell_ref))
            if si_idx is None:
                continue
            parts.append(f'<c r="{cell_ref}" s="2" t="s"><v>{si_idx}</v></c>')
    return f'<row r="{row_num}">' + ''.join(parts) + '</row>'


def _replace_cell_xml(xml_str, cell_ref, value, shared_str_idx=None, float_style_id=None):
    """在sheet XML中替换单元格的值，保留原有样式(s属性)。

    字符串使用 t="s" + 共享字符串索引，数字使用 t="n"。
    float值自动切换样式为float_style_id（numFmtId="2", 0.00格式）。
    """
    if isinstance(value, float):
        val_str = f"{value:.2f}"
    else:
        val_str = str(value)
    val_escaped = (val_str
                   .replace('&', '&amp;')
                   .replace('<', '&lt;')
                   .replace('>', '&gt;'))
    is_numeric = isinstance(value, (int, float))

    # 查找现有单元格: <c r="B2" s="2" t="s"><v>12</v></c>
    cell_pattern = rf'<c r="{cell_ref}"([^>]*)>(.*?)</c>'
    match = re.search(cell_pattern, xml_str, re.DOTALL)

    if match:
        attrs = match.group(1)
        # float值使用新样式（numFmtId="2"），避免FSSC取整
        if isinstance(value, float) and float_style_id is not None:
            new_attrs = re.sub(r'\s*s="\d+"', '', attrs)
            s_attr = f' s="{float_style_id}"'
            attrs = new_attrs + s_attr
        s_match = re.search(r's="[^"]*"', attrs)
        s_attr = s_match.group(0) if s_match else ''
    else:
        # 尝试自闭合: <c r="B2" s="2"/>
        sc_pattern = rf'<c r="{cell_ref}"([^>]*)/>'
        match = re.search(sc_pattern, xml_str)
        if match:
            attrs = match.group(1)
            if isinstance(value, float) and float_style_id is not None:
                attrs = re.sub(r'\s*s="\d+"', '', attrs) + f' s="{float_style_id}"'
            s_match = re.search(r's="[^"]*"', attrs)
            s_attr = s_match.group(0) if s_match else ''
        else:
            # 单元格不存在，插入到所在行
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

    # 构建新cell
    if is_numeric:
        new_cell = f'<c r="{cell_ref}" {s_attr} t="n"><v>{val_escaped}</v></c>'
    else:
        new_cell = f'<c r="{cell_ref}" {s_attr} t="s"><v>{shared_str_idx}</v></c>'

    return xml_str[:match.start()] + new_cell + xml_str[match.end():]


def _safe_input(prompt):
    """input() 包装，管道模式下 EOFError 转为清晰错误。"""
    try:
        return input(prompt)
    except EOFError:
        raise ValueError(f"输入已结束，未能获取输入。提示：{prompt}")


def interactive_input():
    """交互式收集业务数据，返回(identifier, business_data)。"""
    identifier = _safe_input("请输入姓名或人员编号：").strip()

    print("\n可选费用类型：")
    for i, fee_type_name in enumerate(FEE_TYPE_MAP.keys(), 1):
        print(f"  {i}. {fee_type_name}")
    fee_type_input = _safe_input("请选择费用类型（输入序号或名称）：").strip()

    # 支持序号或名称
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
        'name': identifier,  # 占位，main中会用人员表查到的姓名覆盖
        'fee_type': fee_type,
        'amount': amount,
        'summary': summary,  # 空字符串表示用默认值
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

    parser = argparse.ArgumentParser(description='生成费用报销单据Excel（日常费用报销单，支持多行）')
    parser.add_argument('--name', action='append', help='姓名或人员编号（可多次传入，每行一个；单次=单行报销）')
    parser.add_argument('--type', action='append', help='费用类型（招待费用/差旅费用/办公费用，可多次传入）')
    parser.add_argument('--amount', action='append', help='报销金额（可多次传入，与 --name 一一对应）')
    parser.add_argument('--summary', action='append', default=[],
                        help='摘要（可选；默认"部门-费用类型"；可多次传入）')
    parser.add_argument('--dept-code', default='', help='预算部门编码（可选，人员表中该字段为空时必须提供）')
    parser.add_argument('--category', default='', help='品类编码（可选，覆盖人员表值，如 PD900901）')
    parser.add_argument('--channel', default='', help='核算渠道编码（可选，覆盖人员表值，如 CH05900）')
    parser.add_argument('--area', default='', help='核算区域编码（可选，覆盖人员表值，如 A09001）')
    args = parser.parse_args()

    if args.name or args.amount:
        # CLI模式：直接使用参数，避免stdin编码问题
        # 支持多行：--name/--type/--amount 可重复传入，每行一组（n人报销n种费用）
        if not args.name or not args.amount:
            raise ValueError("--name 与 --amount 必须同时提供（--amount 缺失时无法生成单据）")
        if not args.type:
            raise ValueError("必须提供 --type 参数（招待费用/差旅费用/办公费用）")
        names = [x.strip() for x in args.name]
        amounts = [x.strip() for x in args.amount]
        types = [x.strip() for x in args.type]
        summaries = [x.strip() for x in args.summary]
        n = len(names)
        if len(amounts) != n:
            raise ValueError(f"--name({n}) 与 --amount({len(amounts)}) 数量不一致")
        if len(types) != n:
            raise ValueError(f"--type({len(types)}) 与 --name({n}) 数量不一致")
        if len(summaries) > n:
            raise ValueError(f"--summary({len(summaries)}) 超过 --name({n}) 数量（缺失的摘要将使用默认值）")
        # 提前校验金额格式
        for i, amount in enumerate(amounts):
            try:
                float(amount)
            except ValueError:
                raise ValueError(f"第{i+1}行金额无效：'{amount}' 不是数字")

        rows = []
        for i in range(n):
            identifier = names[i]
            amount = amounts[i]
            summary = summaries[i] if i < len(summaries) else ''
            fee_type_input = types[i]
            # 支持序号或名称
            fee_types = list(FEE_TYPE_MAP.keys())
            if fee_type_input.isdigit():
                idx = int(fee_type_input) - 1
                if idx < 0 or idx >= len(fee_types):
                    raise ValueError("无效的费用类型序号")
                fee_type = fee_types[idx]
            else:
                fee_type = fee_type_input
            business_data = {
                'name': identifier,
                'fee_type': fee_type,
                'amount': amount,
                'summary': summary,
            }
            person_data = load_person_data(identifier)
            business_data['name'] = person_data['姓名']
            if not business_data['summary']:
                business_data['summary'] = f"{person_data['预算部门描述']}-{business_data['fee_type']}"
            # 用CLI参数覆盖人员表字段（预算部门/品类/渠道/区域）
            if args.dept_code:
                person_data['预算部门编码'] = args.dept_code.strip()
            if not person_data.get('预算部门编码', ''):
                raise ValueError(
                    f"人员'{person_data['姓名']}'的预算部门编码为空。\n"
                    f"请使用 --dept-code 参数手动指定，如：--dept-code A00098466"
                )
            if args.category:
                person_data['费用明细区-品类'] = args.category.strip()
            if args.channel:
                person_data['核算渠道'] = args.channel.strip()
            if args.area:
                person_data['核算区域编码'] = args.area.strip()
            fee_name, fee_code = derive_fee_subtype(business_data['fee_type'])
            business_data['fee_subtype_name'] = fee_name
            business_data['fee_subtype_code'] = fee_code
            rows.append((person_data, business_data))

        output_path = fill_template(rows)
        print(f"\n单据已生成：{output_path}")
        if len(rows) == 1:
            print(f"人员编号：{rows[0][0]['人员编号']}")
        else:
            row_desc = []
            for r in rows:
                row_desc.append(f"{r[0]['姓名']}-{r[1]['fee_type']}-{r[1]['amount']}元")
            print(f"共 {len(rows)} 行：{'、'.join(row_desc)}")
        return
    else:
        # 交互模式
        identifier, business_data = interactive_input()
        person_data = load_person_data(identifier)
        business_data['name'] = person_data['姓名']
        if not business_data['summary']:
            business_data['summary'] = f"{person_data['预算部门描述']}-{business_data['fee_type']}"
        # 如果人员表中预算部门编码为空，交互提示输入
        dept_code = str(person_data.get('预算部门编码', ''))
        if not dept_code:
            raise ValueError("预算部门编码不能为空，请使用 --dept-code 参数指定")
        person_data['预算部门编码'] = dept_code
        fee_name, fee_code = derive_fee_subtype(business_data['fee_type'])
        business_data['fee_subtype_name'] = fee_name
        business_data['fee_subtype_code'] = fee_code
        output_path = fill_template([(person_data, business_data)])
        print(f"\n单据已生成：{output_path}")
        print(f"人员编号：{person_data['人员编号']}")
        return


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
        print(f"未预期错误：{e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        sys.exit(1)
