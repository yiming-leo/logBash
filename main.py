import re
import os
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Border, Side
from datetime import datetime

# 客户端LOG整理
# ---------- 服务器与电脑编号映射表 ----------
SERVER_TO_PC = {
    "8062": "2224",
    "8063": "2116",
    "8065": "2239",
    "8067": "2141",
    "8068": "2221",
    "8069": "1958",
    "8074": "2155",
    "8075": "2328",
    "8076": "1944",
    "8077": "2175",
}

# 颜色定义
HEADER_FILL = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
GRAY_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")  # 浅灰色

# 边框定义
THIN_BORDER = Border(
    left=Side(style='thin', color='000000'),
    right=Side(style='thin', color='000000'),
    top=Side(style='thin', color='000000'),
    bottom=Side(style='thin', color='000000')
)

# 需要忽略的日志开头
IGNORE_PREFIX = "TEST_WT32_100Check"

# 需要特殊匹配的日志开头（用于聚合）
SPECIAL_PREFIXES = [
    "frmEQHeader|timer2_Tick",
    "frmEQStatus|timer1_Tick"
]

# 截取标记
CUT_MARKER = "System.Collections.ListDictionaryInternal"


# ---------- 辅助函数：生成带日期的文件名 ----------
def generate_excel_filename():
    """
    生成带日期的Excel文件名
    格式：客户端EXC_LOG_YYYYMMDD-LYM.xlsx
    例如：客户端EXC_LOG_20260424-LYM.xlsx
    """
    current_date = datetime.now().strftime("%Y%m%d")
    filename = f"客户端EXC_LOG_{current_date}-LYM.xlsx"
    return filename


# ---------- 第一步：读取日志文件并按时间戳分割 ----------
def read_logs_to_list(file_path, encoding='utf-8'):
    """
    从文本文件读取日志，以时间戳（YYYY/MM/DD HH:MM:SS）为分割点，
    返回完整日志条目列表。
    """
    pattern = re.compile(r'^\d{4}/\d{2}/\d{2} \d{2}:\d{2}:\d{2}')
    entries = []
    current = []
    with open(file_path, 'r', encoding=encoding) as f:
        for line in f:
            if pattern.match(line):
                if current:
                    entries.append(''.join(current))
                current = [line]
            else:
                if current:
                    current.append(line)
        if current:
            entries.append(''.join(current))
    return entries


# ---------- 第二步：提取匹配键（忽略时间戳差异） ----------
def get_match_key(log_str):
    """
    截取日志的第21~60字符作为匹配键（用于聚合相似日志）。
    若日志长度不足，自动截取到末尾。
    特殊处理：对于 frmEQHeader|timer2_Tick 和 frmEQStatus|timer1_Tick 开头的日志，
    使用固定键进行聚合。
    """
    # 去掉时间戳后的内容（从第20字符开始）
    content = log_str[20:] if len(log_str) > 20 else log_str

    # 检查是否匹配特殊前缀
    for prefix in SPECIAL_PREFIXES:
        if content.startswith(prefix):
            return prefix  # 使用前缀本身作为匹配键

    # 默认使用第21~60字符
    return log_str[20:60]


# ---------- 第三步：统计出现次数 ----------
def count_occurrences_by_key(initial_keys, big_list):
    """
    统计不同匹配键的出现次数。
    initial_keys: 初始已知的匹配键列表（可为空）
    返回：
        cnt_dict: {匹配键: 出现次数}
        first_seen: {匹配键: 首次遇到的完整日志条目}
    """
    cnt_dict = {key: 0 for key in initial_keys}
    first_seen = {}

    for log in big_list:
        # 过滤掉以 IGNORE_PREFIX 开头的日志
        content = log[20:] if len(log) > 20 else log
        if content.startswith(IGNORE_PREFIX):
            continue

        key = get_match_key(log)
        if key in cnt_dict:
            cnt_dict[key] += 1
        else:
            cnt_dict[key] = 1
            first_seen[key] = log

    return cnt_dict, first_seen


# ---------- 第四步：提取时间戳（用于写入Excel的C列） ----------
def extract_timestamp(log_str):
    """提取日志开头的时间戳（前19个字符）"""
    return log_str[:19] if len(log_str) >= 19 else ""


# ---------- 第五步：分割文本 ----------
def split_by_first_period(text):
    """
    以第一个中文句号"。"为分隔符，分割文本。
    返回：(第一句话, 剩余部分)
    若无句号，则返回("", text)
    """
    if '。' in text:
        parts = text.split('。', 1)
        return parts[0], parts[1]
    return "", text


# ---------- 第六步：处理截取标记 ----------
def extract_before_marker(text):
    """
    如果文本中包含 CUT_MARKER，则截取该标记之前的内容（包含标记本身）。
    返回：(截取部分, 剩余部分)
    若无标记，则返回("", text)
    """
    if CUT_MARKER in text:
        idx = text.find(CUT_MARKER) + len(CUT_MARKER)
        return text[:idx], text[idx:]
    return "", text


# ---------- 第七步：按第一个中文分割 ----------
def split_at_first_chinese(text):
    """
    在第一个中文字符处分割文本。
    返回：(中文之前的部分, 从第一个中文开始到末尾的部分)
    若无中文，则返回(text, "")
    """
    chinese_pattern = re.compile(r'[\u4e00-\u9fff]')
    match = chinese_pattern.search(text)
    if match:
        idx = match.start()
        return text[:idx], text[idx:]
    return text, ""


# ---------- 新增功能：从文件名提取服务器编号 ----------
def extract_server_number(file_path):
    """
    从文件路径中提取文件名，并提取数字部分作为服务器编号。
    例如：文件名为 "8076-EXCLOG.13" 返回 "8076"
         文件名为 "8067.23" 返回 "8067"
         文件名为 "8075" 返回 "8075"
    """
    filename = os.path.basename(file_path)  # 获取文件名（不含路径）
    # 去掉扩展名
    name_without_ext = os.path.splitext(filename)[0]
    # 提取开头的数字部分（服务器编号）
    match = re.match(r'^(\d+)', name_without_ext)
    if match:
        return match.group(1)
    # 如果没有找到数字，返回原文件名
    return name_without_ext


# ---------- 新增功能：根据服务器编号获取电脑编号 ----------
def get_pc_number(server_num):
    """
    根据服务器编号从映射表中获取对应的电脑编号。
    如果找不到映射，返回空字符串。
    """
    return SERVER_TO_PC.get(server_num, "")


# ---------- 第八步：将结果追加写入Excel（指定列A、B、C、D、E、F、G） ----------
def append_to_excel(file_path, data_rows, server_num, pc_num, apply_gray=False):
    """
    将统计结果写入Excel。
    - 若文件不存在，创建并写入标题行。
    - 若文件已存在，在C列第一个空行处开始追加数据。
    - data_rows: 列表，每个元素为 (timestamp, full_log, count)
    - server_num: 服务器编号，写入B列
    - pc_num: 电脑编号，写入A列
    - apply_gray: 是否对该批次数据应用浅灰色背景
    """
    if os.path.exists(file_path):
        wb = load_workbook(file_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        # 写入标题行并设置背景色和边框
        headers = ["电脑编号", "服务器", "发生时间", "报错描述1", "报错描述2", "报错描述3", "次数"]
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.fill = HEADER_FILL
            cell.border = THIN_BORDER

    # 找到C列当前最后一个有数据的行，从下一行开始追加
    start_row = 2
    while ws[f'C{start_row}'].value not in (None, ''):
        start_row += 1

    for i, (timestamp, full_log, count) in enumerate(data_rows):
        row = start_row + i

        # 处理截取标记：提取 CUT_MARKER 及之前的内容
        cut_part, remaining_after_cut = extract_before_marker(full_log)

        # 处理句号分割
        first_part, remaining = split_by_first_period(remaining_after_cut)

        # D列初始内容：优先放截取部分，否则放第一句话
        d_content = cut_part if cut_part else first_part

        # F列：剩余部分
        f_content = remaining.lstrip() if not cut_part else remaining.lstrip()

        # 按第一个中文分割D列内容
        d_before_chinese, e_content = split_at_first_chinese(d_content)

        # 写入数据
        ws[f'A{row}'] = pc_num
        ws[f'B{row}'] = server_num
        ws[f'C{row}'] = timestamp
        ws[f'D{row}'] = d_before_chinese
        ws[f'E{row}'] = e_content
        ws[f'F{row}'] = f_content
        ws[f'G{row}'] = count

        # 设置边框和背景色
        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
            cell = ws[f'{col}{row}']
            cell.border = THIN_BORDER
            if apply_gray:
                cell.fill = GRAY_FILL

    wb.save(file_path)
    print(f"数据已写入 {file_path} （共 {len(data_rows)} 行）")


# ---------- 新增功能：处理单个日志文件 ----------
def process_single_log_file(log_file_path, known_keys, file_encoding):
    """
    处理单个日志文件，返回统计结果和服务器、电脑编号信息。
    """
    print(f"\n正在处理文件: {os.path.basename(log_file_path)}")

    # 提取服务器编号
    server_num = extract_server_number(log_file_path)
    pc_num = get_pc_number(server_num)
    if pc_num:
        print(f"  服务器编号: {server_num}, 电脑编号: {pc_num}")
    else:
        print(f"  服务器编号: {server_num}, 电脑编号: (未找到映射)")

    # 读取日志
    try:
        log_entries = read_logs_to_list(log_file_path, encoding=file_encoding)
        print(f"  读取到 {len(log_entries)} 条日志条目")
    except Exception as e:
        print(f"  读取文件失败: {e}")
        return None

    if not log_entries:
        print(f"  文件无有效日志条目，跳过")
        return None

    # 统计
    cnt_dict, first_seen = count_occurrences_by_key(known_keys, log_entries)

    # 准备写入Excel的数据
    rows_to_write = []
    for key, count in cnt_dict.items():
        full_log = first_seen[key]
        timestamp = extract_timestamp(full_log[:20])
        rows_to_write.append((timestamp, full_log[20:], count))

    return {
        'server_num': server_num,
        'pc_num': pc_num,
        'rows': rows_to_write,
        'total_types': len(cnt_dict)
    }


# ---------- 新增功能：扫描文件夹并处理所有日志文件 ----------
def process_folder(folder_path, excel_file_path, file_encoding='utf-8'):
    """
    扫描文件夹内的所有文件，处理所有文件（不再限制文件名必须包含"-"）。
    """
    # 获取文件夹内所有文件
    all_files = []
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            all_files.append(os.path.join(root, file))

    print(f"文件夹中共发现 {len(all_files)} 个文件")
    print("=" * 70)

    # 已知匹配键（全局共用）
    known_keys = []

    # 统计信息
    processed_count = 0
    total_rows = 0
    gray_toggle = False  # 用于交替切换灰色背景

    for file_path in all_files:
        # 处理所有文件，不再限制文件名必须包含"-"
        filename = os.path.basename(file_path)

        # 处理单个文件
        result = process_single_log_file(file_path, known_keys, file_encoding)

        if result:
            # 写入Excel，交替应用灰色背景
            append_to_excel(excel_file_path, result['rows'], result['server_num'], result['pc_num'],
                            apply_gray=gray_toggle)
            processed_count += 1
            total_rows += len(result['rows'])
            print(f"  发现 {result['total_types']} 种不同的日志模板")

            # 切换颜色状态（每处理完一个文件就切换一次）
            gray_toggle = not gray_toggle

    print("\n" + "=" * 70)
    print(f"处理完成！共处理 {processed_count} 个日志文件，写入 {total_rows} 行数据")


# ---------- 主程序 ----------
if __name__ == "__main__":
    # 打印当前工作目录，便于调试路径问题
    print("当前工作目录:", os.getcwd())

    # 生成带日期的Excel文件名
    EXCEL_FILE_PATH = generate_excel_filename()

    FOLDER_PATH = ""
    FILE_ENCODING = 'utf-8'

    print(f"\n输出文件名将自动生成为: {EXCEL_FILE_PATH}")

    print("\n请选择运行模式:")
    print("1. 处理单个文件")
    print("2. 处理整个文件夹")
    mode = input("请输入数字 (1 或 2): ").strip()

    if mode == "1":
        LOG_FILE_PATH = input("请输入日志文件路径: ").strip()
        if not os.path.exists(LOG_FILE_PATH):
            print(f"错误：文件不存在 - {LOG_FILE_PATH}")
            exit(1)

        result = process_single_log_file(LOG_FILE_PATH, [], FILE_ENCODING)
        if result:
            append_to_excel(EXCEL_FILE_PATH, result['rows'], result['server_num'], result['pc_num'], apply_gray=False)
            print(f"\n处理完成！共写入 {len(result['rows'])} 行数据")
            print(f"输出文件: {EXCEL_FILE_PATH}")

    elif mode == "2":
        FOLDER_PATH = input("请输入文件夹路径: ").strip()
        if not os.path.exists(FOLDER_PATH):
            print(f"错误：文件夹不存在 - {FOLDER_PATH}")
            exit(1)

        process_folder(FOLDER_PATH, EXCEL_FILE_PATH, FILE_ENCODING)
        print(f"\n输出文件: {EXCEL_FILE_PATH}")

    else:
        print("无效的选择，程序退出")
        exit(1)