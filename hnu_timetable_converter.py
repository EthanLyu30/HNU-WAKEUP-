# hnu_timetable_converter.py
# 湖南大学课表 .xls 转 WakeUp 课表 CSV 模板

import xlrd
import csv
import re
import os
import argparse
from typing import List, Tuple, Iterable

try:
    # 可选依赖：仅在需要导出 Excel 时使用
    import openpyxl  # type: ignore
except Exception:  # pragma: no cover - 环境可能未安装
    openpyxl = None  # noqa: E305

# 星期映射（保持与模板一致：星期列为 1-7 的数字）
WEEKDAY_MAP = {
    '星期一': 1,
    '星期二': 2,
    '星期三': 3,
    '星期四': 4,
    '星期五': 5,
    '星期六': 6,
    '星期日': 7
}

WEEK_SEG_PATTERN_RANGE = re.compile(r'^(\d+)-(\d+)(单|双)?$')
WEEK_SEG_PATTERN_SINGLE = re.compile(r'^(\d+)(单|双)?$')


def _read_sheet_rows(input_file: str) -> List[List[str]]:
    """根据扩展名读取 .xls 或 .xlsx，返回二维字符串数组。

    .xls 使用 xlrd；.xlsx 使用 openpyxl。
    抛出 FileNotFoundError / ImportError / ValueError 对应问题。
    """
    if not os.path.exists(input_file):
        raise FileNotFoundError('输入文件不存在')
    ext = os.path.splitext(input_file)[1].lower()
    rows: List[List[str]] = []
    if ext == '.xls':
        try:
            wb = xlrd.open_workbook(input_file)  # type: ignore
        except Exception as e:  # noqa: BLE001
            raise ValueError(f'无法读取 xls 文件: {e}')
        sheet = wb.sheet_by_index(0)
        for r in range(sheet.nrows):
            rows.append([str(v).strip() for v in sheet.row_values(r)])
    elif ext == '.xlsx':
        if openpyxl is None:
            raise ImportError('需要 openpyxl 读取 .xlsx, 请先安装: pip install openpyxl')
        try:
            wb = openpyxl.load_workbook(input_file, read_only=True, data_only=True)  # type: ignore
        except Exception as e:  # noqa: BLE001
            raise ValueError(f'无法读取 xlsx 文件: {e}')
        sheet = wb.worksheets[0]
        for row in sheet.iter_rows(values_only=True):
            rows.append([str(v).strip() if v is not None else '' for v in row])
    else:
        raise ValueError('仅支持 .xls 或 .xlsx 文件')
    return rows


def detect_header_row(sheet) -> Tuple[int, List[str]]:
    """自动检测含星期列的表头行。

    扫描前 10 行, 寻找同时出现 >=4 个 '星期X' 的行。返回 (row_index, row_values)。
    若未找到, 抛出 ValueError。
    """
    max_scan = min(10, sheet.nrows)
    weekday_keys = set(WEEKDAY_MAP.keys()) | {'星期日', '星期天'}
    for r in range(max_scan):
        row_vals = [str(v).strip() for v in sheet.row_values(r)]
        count = sum(1 for v in row_vals if v in weekday_keys)
        if count >= 4:  # 认为是星期表头
            return r, row_vals
    raise ValueError('无法自动识别星期表头行: 请确认文件是否为教务导出的个人课表 .xls')


def detect_header_row_from_rows(rows: List[List[str]], max_scan: int = 15) -> Tuple[int, List[str]]:
    """在前 max_scan 行中查找星期表头。

    优先严格匹配: 行中出现 >=4 个标准 “星期X”。
    若未找到, 进行宽松匹配: 出现 >=3 个“星期X” 且 总列数 <= 15。
    找到后返回 (行号, 行值)。否则抛出 ValueError。
    """
    max_scan = min(max_scan, len(rows))
    weekday_keys = set(WEEKDAY_MAP.keys()) | {'星期日', '星期天'}
    strict_candidate = None
    loose_candidate = None
    for r in range(max_scan):
        row_vals = [str(v).strip() for v in rows[r]]
        if not any(row_vals):
            continue
        count = sum(1 for v in row_vals if v in weekday_keys)
        if count >= 4:
            strict_candidate = (r, row_vals)
            break
        if loose_candidate is None and count >= 3 and len(row_vals) <= 15:
            loose_candidate = (r, row_vals)
    if strict_candidate:
        return strict_candidate
    if loose_candidate:
        return loose_candidate
    raise ValueError('无法自动识别星期表头行: 未找到包含 >=3 个星期列的行')


def _merge_plain_segments(segments: Iterable[Tuple[int, int, str]]) -> List[Tuple[int, int, str]]:
    """只合并没有单双标记且连续的区间。"""
    merged: List[Tuple[int, int, str]] = []
    for s, e, flag in segments:
        if flag:  # 有单双标记不合并
            merged.append((s, e, flag))
            continue
        if not merged or merged[-1][2]:  # 前一个有标记，不能合并
            merged.append((s, e, flag))
            continue
        ps, pe, pf = merged[-1]
        if pf == '' and s <= pe + 1:  # 连续
            merged[-1] = (ps, max(pe, e), '')
        else:
            merged.append((s, e, flag))
    return merged


def normalize_week_segments(raw: str) -> str:
    """把原始周次串(含 <br> / , / ； / 顿号 / 周 字等)规范化为: 1-5、7-11单、12-16双
    与用户提供模板保持一致：
    - 片段之间用中文顿号 '、'
    - 每个片段如有单双周限制，直接在该片段末尾追加 '单' 或 '双'
    - 允许混合: 1-5、7-11单、12-16双、8单、9
    - 数字范围裁剪到 1-30
    - 自动合并相邻无单双标记的区间
    """
    if not raw:
        return ''
    s = str(raw)
    # 统一分隔
    for ch in ['<br>', ';', '；', ',', '，', '、', ' ']:
        s = s.replace(ch, '、')
    s = s.replace('周', '')
    # 压缩连续分隔符
    s = re.sub(r'、+', '、', s).strip('、')
    parts = [p for p in s.split('、') if p]

    segments: List[Tuple[int, int, str]] = []  # (start,end,flag)
    for part in parts:
        m = WEEK_SEG_PATTERN_RANGE.match(part)
        if m:
            a, b, flag = int(m.group(1)), int(m.group(2)), m.group(3) or ''
        else:
            m2 = WEEK_SEG_PATTERN_SINGLE.match(part)
            if not m2:
                continue
            a, b, flag = int(m2.group(1)), int(m2.group(1)), m2.group(2) or ''
        # 规范化
        if a > b:
            a, b = b, a
        a = max(1, min(30, a))
        b = max(1, min(30, b))
        segments.append((a, b, flag))

    # 按开始周排序但保持原顺序的稳定 (Python sort 稳定)
    segments.sort(key=lambda x: (x[0], x[1]))
    merged = _merge_plain_segments(segments)

    out: List[str] = []
    for a, b, flag in merged:
        base = f"{a}-{b}" if a != b else str(a)
        if flag:
            base += flag
        out.append(base)
    return '、'.join(out)


def extract_teacher(cell_lines: List[str]) -> str:
    """教师信息：第二行第一个分号前字段。移除职称。"""
    if len(cell_lines) < 2:
        return '无'
    teacher_line = cell_lines[1]
    teacher_field = teacher_line.split(';')[0]
    teacher_field = re.sub(r'(教授|副教授|讲师|助教)', '', teacher_field)
    teacher_field = teacher_field.strip()
    # 有些教师名中可能被空格分开(如 "夏福 英"), 压缩空格
    teacher_field = re.sub(r'\s+', '', teacher_field)
    return teacher_field or '无'


def extract_weeks_raw(cell_lines: List[str]) -> str:
    """提取原始周次字段(未标准化, 保留可能出现的 0 起始)。"""
    if len(cell_lines) < 2:
        return ''
    parts = cell_lines[1].split(';')[1:]  # 跳过教师字段
    for p in parts:
        if '周' in p and re.search(r'\d', p):
            return p.strip()
    return ''


def normalize_week_segments_with_offset(raw: str, offset: int) -> str:
    """在完成周次归一化的同时, 先应用 offset, 以便正确处理 0-3 -> 1-4 的需求。

    与 normalize_week_segments 类似, 但顺序不同:
    1) 拆分片段, 解析数字范围(允许 0 起始)
    2) 应用整体偏移 offset (可为 0/正/负)
    3) 对结果再裁剪到 1-30
    4) 合并相邻无单双标记区间
    """
    if not raw:
        return ''
    s = str(raw)
    # 统一分隔符
    for ch in ['<br>', ';', '；', ',', '，', '、', ' ']:
        s = s.replace(ch, '、')
    s = s.replace('周', '')
    s = re.sub(r'、+', '、', s).strip('、')
    parts = [p for p in s.split('、') if p]

    segments: List[Tuple[int, int, str]] = []
    for part in parts:
        m = WEEK_SEG_PATTERN_RANGE.match(part)
        if m:
            a, b, flag = int(m.group(1)), int(m.group(2)), m.group(3) or ''
        else:
            m2 = WEEK_SEG_PATTERN_SINGLE.match(part)
            if not m2:
                continue
            a, b, flag = int(m2.group(1)), int(m2.group(1)), m2.group(2) or ''
        # 先排序修正
        if a > b:
            a, b = b, a
        # 应用偏移前不要裁剪, 避免 0 先被提到 1 再加 offset
        if offset:
            a += offset
            b += offset
        # 偏移后裁剪
        a = max(1, min(30, a))
        b = max(1, min(30, b))
        if a > b:
            a, b = b, a
        segments.append((a, b, flag))

    segments.sort(key=lambda x: (x[0], x[1]))
    merged = _merge_plain_segments(segments)
    out: List[str] = []
    for a, b, flag in merged:
        base = f"{a}-{b}" if a != b else str(a)
        if flag:
            base += flag
        out.append(base)
    return '、'.join(out)


def extract_location(cell_lines: List[str]) -> str:
    """地点提取 (增强版):

    - 优先第二行分号分隔字段 (跳过教师与纯周次字段)
    - 过滤日期/考试/纯数字备注: 形如 9月16日 / 11月12日 / 6月9日 / 2025-09-16
    - 关键词: 楼/馆/场/教室/舍/楼栋/实验室/中心/基地/厅/堂
    - 回退扫描【...】/括号
    - 最终兜底: 选取第一个既不是纯周次也不是日期的 token
    """
    if len(cell_lines) < 2:
        return '无'
    date_pattern = re.compile(r'(?:\d{1,2}月\d{1,2}日)|(?:\d{4}-\d{1,2}-\d{1,2})')
    tokens = cell_lines[1].split(';')
    cand: List[str] = []
    pure_candidates: List[str] = []  # 不含地点关键词但可能是真地点的保留
    for tk in tokens[1:]:  # 跳过教师
        t = tk.strip()
        if not t or t.lower() == 'null':
            continue
        # 排除纯周次或日期类
        if '周' in t and re.fullmatch(r'[\d,\-~至单双周 ]+', t):
            continue
        if date_pattern.search(t) and not any(k in t for k in ['楼', '馆', '场', '教室']):
            continue
        if any(k in t for k in ['楼', '馆', '场', '教室', '舍', '实验室', '中心', '基地', '厅', '堂']):
            cand.append(t)
            continue
        # 括号包含地点关键词
        if ('(' in t or '（' in t) and any(k in t for k in ['楼', '馆', '场', '教室', '舍']):
            cand.append(t)
            continue
        pure_candidates.append(t)
    if cand:
        return cand[0]
    # 回退: 全行扫描
    for line in cell_lines:
        if not line.strip():
            continue
        m = re.search(r'【([^】]{2,})】', line)
        if m:
            val = m.group(1)
            if any(k in val for k in ['楼', '馆', '场', '教室', '舍', '实验室', '中心', '基地', '厅', '堂']):
                return val
        m2 = re.search(r'[(（]([^)）]{2,})[)）]', line)
        if m2:
            val = m2.group(1)
            if any(k in val for k in ['楼', '馆', '场', '教室', '舍', '实验室', '中心', '基地', '厅', '堂']):
                return line.strip()
    # 兜底：返回第一个普通候选（避免地点整行被误过滤成 “无”）
    if pure_candidates:
        return pure_candidates[0]
    return '无'


def parse_section(section_cell: str) -> Tuple[int, int]:
    """解析左侧“大节”列的节次。

    该列通常形如：
        第一大节\n01、02小节\n08:00~09:40
        第二大节 03、04小节 10:00~11:40

    修正规则：
    - 仅在含有 “小节” 或 “节” 的那部分文字里提取数字，忽略时间段 08:00 09:40 等，避免把 01,02,08,00,09,40 合并导致 1-40。
    - 支持格式: "01、02节" "03、04小节" "第5-6节" "7-8节" "9-11节" "9,10,11节"。
    - 提取到的 1-20 之间数字取最小和最大；未解析则返回 (1,2)。
    """
    text = str(section_cell)
    # 优先找到包含 '小节' 或 '节' 的片段
    target_part = ''
    for line in re.split(r'[\n ]+', text):
        if '小节' in line or (line.endswith('节') and '周' not in line):
            target_part += ' ' + line
    if not target_part:
        target_part = text
    # 去除时间段 (HH:MM)
    target_part = re.sub(r'\b\d{1,2}:\d{2}\b', '', target_part)
    # 仅提取节次相关数字 (避免把年份/周次数字搞进来)
    nums = [int(x) for x in re.findall(r'\d{1,2}', target_part) if 1 <= int(x) <= 20]
    if not nums:
        return (1, 2)
    return (min(nums), max(nums))


SECTION_INLINE_PATTERN = re.compile(r'(?:第)?(\d{1,2})\s*[-~到至—]+\s*(\d{1,2})节?')
SINGLE_SECTION_PATTERN = re.compile(r'(?:第)?(\d{1,2})节')

def parse_section_inline(text: str) -> Tuple[int, int] | None:
    """尝试在课程单元格内部文本中解析节次覆盖。

    支持形式: '第3-4节', '3-4节', '3-4', '第5节', '5节'.
    返回 (start,end) 或 None.
    """
    t = text.replace(' ', '')
    m = SECTION_INLINE_PATTERN.search(t)
    if m:
        a, b = int(m.group(1)), int(m.group(2))
        if 1 <= a <= 20 and 1 <= b <= 20:
            if a > b:
                a, b = b, a
            return (a, b)
    # 单节形式
    m2 = SINGLE_SECTION_PATTERN.search(t)
    if m2:
        a = int(m2.group(1))
        if 1 <= a <= 20:
            return (a, a)
    # 另一种简单写法: 3-4 不带“节”字
    m3 = re.search(r'(\d{1,2})\s*[-~到至]+\s*(\d{1,2})', t)
    if m3:
        a, b = int(m3.group(1)), int(m3.group(2))
        if 1 <= a <= 20 and 1 <= b <= 20:
            if a > b:
                a, b = b, a
            return (a, b)
    return None


def _shift_weeks(weeks: str, offset: int) -> str:
    """对规范化后的周次串整体偏移 (用于处理源数据从第0周开始的情况)。

    weeks 形如: '1-5、7-11单、12-16双、8单、9'
    规则:
    - 只处理纯数字或区间前缀部分, 保留单双标记
    - 结果若 <1 则设为 1
    - 上限仍限制到 30
    - 空串直接返回
    """
    if not weeks or offset == 0:
        return weeks
    parts = weeks.split('、')
    new_parts: List[str] = []
    for p in parts:
        m = re.match(r'^(\d+)-(\d+)(单|双)?$', p)
        if m:
            a, b, flag = int(m.group(1)), int(m.group(2)), m.group(3) or ''
            a = max(1, min(30, a + offset))
            b = max(1, min(30, b + offset))
            if a > b:
                a, b = b, a
            base = f"{a}-{b}" if a != b else str(a)
            if flag:
                base += flag
            new_parts.append(base)
            continue
        m2 = re.match(r'^(\d+)(单|双)?$', p)
        if m2:
            a, flag = int(m2.group(1)), m2.group(2) or ''
            a = max(1, min(30, a + offset))
            base = str(a)
            if flag:
                base += flag
            new_parts.append(base)
            continue
        # 未匹配保持原样
        new_parts.append(p)
    return '、'.join(new_parts)


def convert(input_file: str, output_file: str, header_scan_max: int = 15, week_offset: int = 1, skip_no_location: bool = False):
    """将湖南大学教务个人课表 .xls 转换为 WakeUp CSV。

    自动适配不同学号(文件名形如: 学生个人课表_XXXXXXXXXXXX.xls) 及可能出现的前置说明行：
    - 扫描前 10 行检测包含 >=4 个 '星期X' 的表头行
    - 表头下一行起为数据行
    - 星期列可乱序存在, 动态映射
    - 节次单元格通过提取全部数字得到开始/结束节次
    """
    rows = _read_sheet_rows(input_file)
    if not rows:
        raise ValueError('表格为空，无法解析')
    try:
        header_row_index, header = detect_header_row_from_rows(rows, max_scan=header_scan_max)
    except ValueError as e:
        raise ValueError(f'{e}\n(文件: {input_file})')

    weekday_cols: List[Tuple[int, int]] = []
    for col_idx, val in enumerate(header):
        if val in ('星期日', '星期天'):
            weekday_cols.append((col_idx, 7))
        else:
            wk = WEEKDAY_MAP.get(str(val))
            if wk:
                weekday_cols.append((col_idx, wk))
    if not weekday_cols:
        raise ValueError('未在表头中识别到任何星期列 (星期一~星期日)')

    with open(output_file, 'w', encoding='utf-8', newline='') as f:
        writer = csv.writer(f)
        # WakeUp 模板列：课程名称, 星期, 开始节数, 结束节数, 教师, 地点, 周数
        # 注意: 模板列名为 "老师" 而非 "教师"
        writer.writerow(['课程名称', '星期', '开始节数', '结束节数', '老师', '地点', '周数'])

        # 数据起始行: 表头下一行开始
        prev_section: Tuple[int, int] | None = None
        for row_idx in range(header_row_index + 1, len(rows)):
            row = rows[row_idx]
            if not any(row):
                continue
            section_cell = row[0] if row else ''

            if section_cell:
                start_section, end_section = parse_section(section_cell)
                prev_section = (start_section, end_section)
            else:
                # 合并单元格下的空行 / 缺节次：沿用上一行 or 回退 (1,2)
                if prev_section:
                    start_section, end_section = prev_section
                else:
                    start_section, end_section = (1, 2)

            for col_idx, weekday in weekday_cols:
                if col_idx >= len(row):
                    continue
                cell_value = row[col_idx]
                if not cell_value or str(cell_value).lower() == 'null':
                    continue

                raw_text = str(cell_value).replace('\r', '')
                if '<br>' in raw_text:
                    temp_parts = [p for p in raw_text.split('<br>')]
                else:
                    temp_parts = raw_text.split('\n')
                # 展开再次按 \n 切割, 去除空白行
                lines = []
                for seg in temp_parts:
                    for sub in seg.split('\n'):
                        sub = sub.strip()
                        if sub:
                            lines.append(sub)
                course_name = lines[0].strip() if lines else ''
                if not course_name:
                    continue
                # 课程单元格内部节次覆盖（仅当文本里显式出现“节”字，避免把“6-17周”之类周次范围误识别为节次）
                inline_text_full = ' '.join(lines)
                inline_sec = None
                if '节' in inline_text_full and '周' not in inline_text_full:  # 避免 '6-17周' 干扰
                    inline_sec = parse_section_inline(inline_text_full)
                if inline_sec:
                    # 仅在检测到明确“第3-4节 / 3-4节 / 第5节”这类形式时覆盖
                    start_section, end_section = inline_sec
                    prev_section = inline_sec
                teacher = extract_teacher(lines)
                weeks_raw = extract_weeks_raw(lines)
                if not weeks_raw:
                    # 回退默认周次: 若用户设 week_offset, 需要同步偏移
                    base_default = '1-16'
                    if week_offset != 0:
                        # 将默认周次按区间逻辑偏移
                        # 解析 1-16 -> shift -> (1+offset)-(16+offset)
                        try:
                            start_d, end_d = 1 + week_offset, 16 + week_offset
                            start_d = max(1, min(30, start_d))
                            end_d = max(1, min(30, end_d))
                            if start_d > end_d:
                                start_d, end_d = end_d, start_d
                            weeks = f"{start_d}-{end_d}" if start_d != end_d else str(start_d)
                        except Exception:  # noqa: BLE001
                            weeks = base_default
                    else:
                        weeks = base_default
                else:
                    weeks = normalize_week_segments_with_offset(weeks_raw, week_offset)
                location = extract_location(lines)
                if skip_no_location and (not location or location == '无'):
                    continue  # 跳过无地点课程（按用户需求可选）

                # CSV 输出
                writer.writerow([
                    course_name,
                    weekday,
                    start_section,
                    end_section,
                    teacher,
                    location,
                    weeks
                ])

    abs_out = os.path.abspath(output_file)
    print('\n================ 生成结果 =================')
    print(f'✅ 已生成 WakeUp CSV: {abs_out}')
    print('导入路径: WakeUp -> 课程表 -> 导入课表 -> 从文件导入 -> 从CSV')
    print('==========================================\n')


def build_arg_parser():
    p = argparse.ArgumentParser(description='湖南大学课表 .xls 转换为 WakeUp 课表 CSV / 模板化 Excel')
    p.add_argument('input', help='教务导出的 .xls 文件路径')
    p.add_argument('-o', '--output', default='wakeup_schedule.csv', help='输出 CSV 文件名 (默认 wakeup_schedule.csv)')
    p.add_argument('--excel-output', dest='excel_output', help='额外输出 Excel (.xlsx) 文件路径，可选')
    p.add_argument('--header-scan-max', type=int, default=15, help='扫描前多少行尝试识别星期表头 (默认 15)')
    p.add_argument('--week-offset', type=int, default=1, help='对解析出的周次整体偏移 (默认 1: 将第0周视为第1周)。设为 0 关闭。')
    p.add_argument('--skip-no-location', action='store_true', help='跳过无法识别地点的课程行 (地点=无 时不输出)')
    return p


def _export_excel_from_csv(csv_path: str, excel_path: str):
    if openpyxl is None:
        print('⚠️ 未安装 openpyxl，无法导出 Excel。请运行: pip install openpyxl')
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '课表'
    with open(csv_path, 'r', encoding='utf-8') as f:
        reader = csv.reader(f)
        for row in reader:
            ws.append(row)
    wb.save(excel_path)
    print(f'✅ 已额外生成 Excel: {excel_path}')


def main():
    parser = build_arg_parser()
    args = parser.parse_args()
    convert(args.input, args.output, header_scan_max=args.header_scan_max, week_offset=args.week_offset, skip_no_location=args.skip_no_location)
    if args.excel_output:
        _export_excel_from_csv(args.output, args.excel_output)


if __name__ == '__main__':
    main()