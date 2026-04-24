import re
import os
import io
import sys
from datetime import datetime
from openpyxl import load_workbook, Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, Alignment
from PIL import Image, ImageDraw, ImageFont

# 服务端LOG整理
# ---------- 过滤配置 ----------
FILTER_TEXTS = ["SendSeparate         System.Byte[]"]
IGNORE_PREFIXES = ["GetBOM"]

DELETE_PREFIXES = [
    "frmParameterMonitor",
    "ISMaterialReady",
    "RefreshSVIDData",
    "OpenBLT",
    "ISToolReady",
    "GetVoidData",
    "GetBWLBLTData",
    "ElogDataCheck",
    "ClearEQPendingStatus",
    "Host",
    "ToolingCheck",
    "checkToolingType",
]

NEW_DELETE_PREFIXES = [
    "TEST",
    "MaterialCheck",
    "Upload",
    "ElogSheet",
    "InputTextBox",
    "SaveTempOEE",
    "SaveDataCollection",
    "ChangeWafer",
    "ISOP",
    "queryMatReq",
    "queryLotInfo",
    "frm",
    "Wafer QTY",
    "END_LOT",
    'AddLog2',
    'GetPCBindMachine',
    'RemoveMaterials',
    'LotEnd',
    'RefeshSVIDData',
    'consumeMat'
]

DELETE_CONTAINS = ["ShowValues"]
SPECIAL_KEEP_FIRST_PREFIX = "ElogDataCheckW"

# ---------- 标签规则 ----------
LABEL_RULES = [
    ("deadlock", "死锁"),
    ("StringToNumber", "输入的字符串格式不正确"),
    ("Thread.Sleep", "线程正在被终止"),
    ("FileStream.Init", "该进程无法访问文件，因为它正在被另一个进程使用"),
    ("ThrowKeyNotFoundException", "给定的键不在字典中"),
    ("SqlConnection.PermissionDemand", "ConnectionString 属性尚未初始化"),
    ("A network-related or instance-specific error occurred while establishing", "数据库连接异常"),
    ("ParseInt64", "输入的字符串格式不正确"),
    ("There is no row at position 0", "位置 0 没有行"),
    ('Timeout', '超时'),
    ('NullReferenceException', '访问空对象'),
    ('BG_RemoveData', '对象引用未设置为对象的实例')
]

# ---------- 其他参数 ----------
ENCODING = 'utf-8'
# 生成带日期的Excel文件名：服务器EXC_LOG_YYYYMMDD-LYM.xlsx
current_date = datetime.now().strftime("%Y%m%d")
DEFAULT_EXCEL_FILE = f"服务器EXC_LOG_{current_date}-LYM.xlsx"

IMAGE_WIDTH = 1600
FONT_SIZE = 14
LINE_SPACING = 4
TEXT_PADDING = 10


def get_chinese_font(size):
    """尝试获取支持中文的字体，返回 ImageFont 对象"""
    font_names = [
        "msyh.ttc",  # 微软雅黑
        "simhei.ttf",  # 黑体
        "simsun.ttc",  # 宋体
        "DengXian.ttf",  # 等线
        "cour.ttf",  # Courier New（英文等宽）
        "consolas.ttf",  # Consolas（英文等宽）
    ]
    for name in font_names:
        try:
            return ImageFont.truetype(name, size)
        except (IOError, OSError):
            continue
    # 如果都找不到，使用默认字体（可能不支持中文）
    return ImageFont.load_default()


def read_logs(file_path):
    pattern = re.compile(r'^\d{4}/\d{2}/\d{2} \d{2}:\d{2}:\d{2}')
    entries, current = [], []
    with open(file_path, 'r', encoding=ENCODING) as f:
        for line in f:
            if pattern.match(line):
                if current:
                    entry = ''.join(current)
                    entry_lower = entry.lower()
                    if not any(t.lower() in entry_lower for t in FILTER_TEXTS):
                        content = entry[20:] if len(entry) > 20 else entry
                        content_lower = content.lower()
                        if not any(content_lower.startswith(p.lower()) for p in IGNORE_PREFIXES):
                            entries.append(entry)
                current = [line]
            else:
                if current:
                    current.append(line)
        if current:
            entry = ''.join(current)
            entry_lower = entry.lower()
            if not any(t.lower() in entry_lower for t in FILTER_TEXTS):
                content = entry[20:] if len(entry) > 20 else entry
                content_lower = content.lower()
                if not any(content_lower.startswith(p.lower()) for p in IGNORE_PREFIXES):
                    entries.append(entry)
    return entries


def deduplicate(logs):
    seen, unique = set(), []
    for log in logs:
        key = log[20:40]
        if key not in seen:
            seen.add(key)
            unique.append(log)
    return unique


def get_sheet_name(file_path):
    """从文件路径获取工作表名称（文件名去掉扩展名）"""
    base_name = os.path.basename(file_path)
    # 去掉扩展名
    sheet_name = os.path.splitext(base_name)[0]
    # Excel工作表名称不能超过31个字符
    if len(sheet_name) > 31:
        sheet_name = sheet_name[:31]
    return sheet_name


def get_log_label(log_text):
    log_lower = log_text.lower()
    for keyword, label in LABEL_RULES:
        if keyword.lower() in log_lower:
            return label
    return ""


def text_to_image(text, max_width=IMAGE_WIDTH):
    font = get_chinese_font(FONT_SIZE)

    temp_img = Image.new('RGB', (1, 1))
    draw = ImageDraw.Draw(temp_img)

    lines = []
    for para in text.split('\n'):
        if para == '':
            lines.append('')
            continue
        current_line = ''
        for char in para:
            test_line = current_line + char
            bbox = draw.textbbox((0, 0), test_line, font=font)
            w = bbox[2] - bbox[0]
            if w <= max_width - 2 * TEXT_PADDING:
                current_line = test_line
            else:
                if current_line:
                    lines.append(current_line)
                current_line = char
        if current_line:
            lines.append(current_line)

    max_text_width = 0
    total_text_height = 0
    line_heights = []
    for line in lines:
        bbox = draw.textbbox((0, 0), line, font=font)
        w = bbox[2] - bbox[0]
        h = bbox[3] - bbox[1]
        max_text_width = max(max_text_width, w)
        line_heights.append(h)
        total_text_height += h + LINE_SPACING
    total_text_height += TEXT_PADDING * 2

    img_width = min(max_width, max_text_width + 2 * TEXT_PADDING)
    img_height = int(total_text_height)

    img = Image.new('RGB', (img_width, img_height), color='white')
    draw = ImageDraw.Draw(img)

    y = TEXT_PADDING
    for line, line_h in zip(lines, line_heights):
        draw.text((TEXT_PADDING, y), line, fill='black', font=font)
        y += line_h + LINE_SPACING

    return img


def write_to_excel(file_path, logs_by_sheet):
    if os.path.exists(file_path):
        try:
            wb = load_workbook(file_path)
        except Exception:
            wb = Workbook()
            if 'Sheet' in wb.sheetnames:
                wb.remove(wb['Sheet'])
    else:
        wb = Workbook()
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb['Sheet'])

    label_font = Font(name='等线', size=11)
    label_alignment = Alignment(horizontal='center', vertical='center')

    for sheet_name, logs in logs_by_sheet.items():
        # 确保工作表名有效
        valid_sheet_name = re.sub(r'[\\/*?:\[\]]', '', sheet_name)
        if valid_sheet_name != sheet_name:
            print(f"工作表名 '{sheet_name}' 包含非法字符，已重命名为 '{valid_sheet_name}'")

        ws = wb[valid_sheet_name] if valid_sheet_name in wb.sheetnames else wb.create_sheet(valid_sheet_name)
        start = sum(1 for _ in ws.iter_rows(min_col=1, max_col=1, values_only=True) if _[0]) + 1
        for i, log in enumerate(logs):
            row = start + i
            # 图片
            img = text_to_image(log, max_width=IMAGE_WIDTH)
            img_bytes = io.BytesIO()
            img.save(img_bytes, format='PNG')
            img_bytes.seek(0)
            xl_img = XLImage(img_bytes)
            ws.add_image(xl_img, f'A{row}')
            ws.row_dimensions[row].height = img.height * 0.75
            col_a_width = img.width / 7
            ws.column_dimensions['A'].width = max(ws.column_dimensions['A'].width or 8.43, col_a_width)
            ws[f'A{row}'].value = ""

            # 标签
            label = get_log_label(log)
            cell = ws.cell(row=row, column=2, value=label)
            cell.font = label_font
            cell.alignment = label_alignment

    for ws in wb.worksheets:
        ws.column_dimensions['B'].width = max(ws.column_dimensions['B'].width or 15, 20)

    wb.save(file_path)
    print(f"已保存至 {file_path}")


def process_files(paths):
    logs_by_sheet = {}
    for path in paths:
        print(f"处理: {os.path.basename(path)}")
        sheet_name = get_sheet_name(path)
        logs = read_logs(path)
        logs_by_sheet.setdefault(sheet_name, []).extend(logs)

    for sheet_name in logs_by_sheet:
        logs = logs_by_sheet[sheet_name]

        filtered_logs = []
        for log in logs:
            content = log[20:] if len(log) > 20 else log
            content_lower = content.lower()
            log_lower = log.lower()

            all_delete_prefixes = DELETE_PREFIXES + NEW_DELETE_PREFIXES
            if any(content_lower.startswith(p.lower()) for p in all_delete_prefixes):
                continue
            if any(contain_word.lower() in log_lower for contain_word in DELETE_CONTAINS):
                continue
            filtered_logs.append(log)

        logs = filtered_logs

        special_seen = False
        special_filtered = []
        for log in logs:
            content = log[20:] if len(log) > 20 else log
            content_lower = content.lower()
            if content_lower.startswith(SPECIAL_KEEP_FIRST_PREFIX.lower()):
                if not special_seen:
                    special_seen = True
                    special_filtered.append(log)
            else:
                special_filtered.append(log)
        logs = special_filtered

        before = len(logs)
        logs = deduplicate(logs)
        logs_by_sheet[sheet_name] = logs
        print(f"工作表 {sheet_name}: {before} -> {len(logs)} 条")

    return logs_by_sheet


if __name__ == "__main__":
    # 获取程序所在的目录
    script_dir = os.path.dirname(os.path.abspath(__file__))
    out_file = os.path.join(script_dir, DEFAULT_EXCEL_FILE)

    print("1. 单文件  2. 文件夹")
    choice = input("选择: ").strip()

    if choice == '1':
        path = input("文件路径: ").strip()
        if not os.path.exists(path):
            print("文件不存在！")
            exit(1)
        logs_by_sheet = process_files([path])
    elif choice == '2':
        folder = input("文件夹路径: ").strip()
        if not os.path.exists(folder):
            print("文件夹不存在！")
            exit(1)
        files = [os.path.join(r, f) for r, _, fs in os.walk(folder) for f in fs]
        if not files:
            print("没有找到任何文件！")
            exit(1)
        logs_by_sheet = process_files(files)
    else:
        print("无效选择！")
        exit(1)

    # 确保输出目录存在（程序所在目录）
    os.makedirs(script_dir, exist_ok=True)
    write_to_excel(out_file, logs_by_sheet)
    print(f"\n完成！总计 {sum(len(v) for v in logs_by_sheet.values())} 条不重复日志")
    print(f"Excel文件已保存到: {out_file}")