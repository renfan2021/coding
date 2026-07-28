import pandas as pd
import numpy as np
import os
import subprocess
import sys


# 期限顺序，以及每档对应的上下边界（单位：年，None 表示无上界）
PERIOD_ORDER = ['1Y及以下', '1-3Y', '3-5Y', '5-7Y', '7-10Y', '10Y以上']
PERIOD_BOUNDS = {
    '1Y及以下': (0, 1),
    '1-3Y': (1, 3),
    '3-5Y': (3, 5),
    '5-7Y': (5, 7),
    '7-10Y': (7, 10),
    '10Y以上': (10, None),
}


def merge_adjacent_periods(periods):
    """
    合并相邻期限，使表达更自然

    连续区间一律按区间的左右边界生成，避免出现方向说反的情况：
        覆盖全部6档   -> 全期限
        从最短一档起  -> {上界}Y及以下      如 1Y及以下+1-3Y+3-5Y -> 5Y及以下
        到最长一档止  -> {下界}Y以上        如 5-7Y+7-10Y+10Y以上 -> 5Y以上
        位于中间     -> {下界}-{上界}Y     如 3-5Y+5-7Y+7-10Y   -> 3-10Y
    非连续的组合则原样罗列。
    """
    if not periods:
        return ""

    # 按标准顺序排序选中的期限
    sorted_periods = [p for p in PERIOD_ORDER if p in periods]
    if not sorted_periods:
        return ""
    if len(sorted_periods) == 1:
        return sorted_periods[0]

    # 检查是否为连续期限
    indices = [PERIOD_ORDER.index(p) for p in sorted_periods]
    is_continuous = all(indices[i] + 1 == indices[i + 1] for i in range(len(indices) - 1))

    if is_continuous:
        first_idx, last_idx = indices[0], indices[-1]
        lower = PERIOD_BOUNDS[PERIOD_ORDER[first_idx]][0]
        upper = PERIOD_BOUNDS[PERIOD_ORDER[last_idx]][1]

        if first_idx == 0 and last_idx == len(PERIOD_ORDER) - 1:
            return '全期限'
        if first_idx == 0:
            return f'{upper}Y及以下'
        if last_idx == len(PERIOD_ORDER) - 1:
            return f'{lower}Y以上'
        return f'{lower}-{upper}Y'

    # 如果不是连续的，返回原始组合
    if len(sorted_periods) == 2:
        return '和'.join(sorted_periods)
    return '、'.join(sorted_periods[:-1]) + '和' + sorted_periods[-1]


def find_concentrated_periods(values, period_names):
    """
    基于递减阈值 + 递增比率思路，找出集中的期限
    输入: values = [各期限的数值]
          period_names = [期限名称列表]
    """
    # 过滤掉0值和NaN
    filtered_data = [(period_names[i], values[i]) for i in range(len(values))
                     if values[i] != 0 and not pd.isna(values[i])]

    if not filtered_data:
        return ""

    # 计算绝对值总数和占比
    total = sum(abs(v) for _, v in filtered_data)
    if total == 0:
        return ""

    proportions = [(name, val, abs(val) / total) for name, val in filtered_data]

    # 按占比排序（从大到小）
    sorted_items = sorted(proportions, key=lambda x: x[2], reverse=True)

    # 阈值参数（针对6个期限调整）
    delta = {2: 0.15, 3: 0.12, 4: 0.09, 5: 0.07, 6: 0.05}
    ratio = {2: 0.80, 3: 0.85, 4: 0.90, 5: 0.93, 6: 0.95}

    # 递进挑选
    concentrated = [sorted_items[0]]
    for i in range(2, min(7, len(sorted_items) + 1)):
        if i > len(sorted_items):
            break
        prev_p = sorted_items[i - 2][2]  # 前一个占比
        cur_p = sorted_items[i - 1][2]  # 当前占比
        diff = prev_p - cur_p
        r = cur_p / prev_p if prev_p > 0 else 0

        if diff <= delta[i] and r >= ratio[i]:
            concentrated.append(sorted_items[i - 1])
        else:
            break

    # 提取期限名称并合并相邻期限
    period_list = [item[0] for item in concentrated]
    return merge_adjacent_periods(period_list)


def analyze_maturity_structure(df, institution, bond_type):
    """
    分析单个机构和债券类型的期限结构
    """
    # 期限列名
    period_columns = PERIOD_ORDER

    try:
        # 找到对应行
        mask = (df.iloc[:, 0] == institution) & (df.iloc[:, 1] == bond_type)
        if not mask.any():
            return ""

        row = df[mask].iloc[0]
        total = row['合计']

        # 获取各期限数据
        period_values = [row[col] for col in period_columns]

        # 判断买入还是卖出
        if total > 0:
            # 净买入，只看正数期限
            positive_values = [val if val > 0 else 0 for val in period_values]
            if sum(positive_values) > 0:
                concentrated_periods = find_concentrated_periods(positive_values, period_columns)
                if concentrated_periods:
                    return f"对{bond_type}净买入主要集中在{concentrated_periods}"

        elif total < 0:
            # 净卖出，只看负数期限（取绝对值）
            negative_values = [abs(val) if val < 0 else 0 for val in period_values]
            if sum(negative_values) > 0:
                concentrated_periods = find_concentrated_periods(negative_values, period_columns)
                if concentrated_periods:
                    return f"对{bond_type}净卖出主要集中在{concentrated_periods}"

        return ""

    except Exception as e:
        return ""


def safe_convert_to_float(value):
    """
    安全地将值转换为浮点数
    """
    try:
        if pd.isna(value) or value == '':
            return 0.0
        if isinstance(value, str):
            # 移除可能的逗号和其他非数字字符
            value = value.replace(',', '').replace('，', '')
            # 处理可能的中文数字或特殊字符
            value = ''.join(c for c in value if c.isdigit() or c in '.-+')
        return float(value) if value else 0.0
    except (ValueError, TypeError):
        return 0.0


def cell_value(df, ref):
    """
    按 Excel 单元格地址（如 'R2'）从 header=None 读入的 DataFrame 中取值
    """
    letters = ''.join(c for c in ref if c.isalpha()).upper()
    digits = ''.join(c for c in ref if c.isdigit())
    col = 0
    for ch in letters:
        col = col * 26 + (ord(ch) - ord('A') + 1)
    return df.iloc[int(digits) - 1, col - 1]


def format_amount(value):
    """
    金额按亿元表述：10亿以上取整，10亿以内保留一位小数
    """
    value = abs(value)
    if value >= 10:
        return f"{value:.0f}"
    return f"{value:.1f}".rstrip('0').rstrip('.')


# 是否把生成结果自动复制到剪贴板
COPY_TO_CLIPBOARD = True


def copy_to_clipboard(text):
    """
    把文本复制到系统剪贴板，成功返回 True

    依次尝试三条路子，任意一条走通即可：
        1. pyperclip（若已安装，最省事）
        2. 系统命令（Windows 的 clip、macOS 的 pbcopy、Linux 的 xclip/xsel）
        3. tkinter（标准库自带，作为兜底）
    全部不可用时返回 False，只影响复制，不影响正文输出。
    """
    if not text:
        return False

    try:
        import pyperclip
        pyperclip.copy(text)
        return True
    except Exception:
        pass

    if sys.platform == 'win32':
        commands = [['clip']]
    elif sys.platform == 'darwin':
        commands = [['pbcopy']]
    else:
        commands = [['xclip', '-selection', 'clipboard'], ['xsel', '--clipboard', '--input']]

    for command in commands:
        try:
            # Windows 的 clip 需要带 BOM 的 UTF-16 才能正确处理中文
            data = text.encode('utf-16') if sys.platform == 'win32' else text.encode('utf-8')
            subprocess.run(command, input=data, check=True)
            return True
        except Exception:
            continue

    try:
        import tkinter
        root = tkinter.Tk()
        root.withdraw()
        root.clipboard_clear()
        root.clipboard_append(text)
        root.update()  # 必须 update，剪贴板内容才会真正写入
        root.destroy()
        return True
    except Exception:
        return False


# ==================== 大行国债买卖分析 ====================

# "大行"sheet 的取数位置（Excel 行号，明细列固定为 B=期限、C=新债、D=老债、E=合计）
BIG_BANK_YESTERDAY_ROWS = (2, 10)      # 昨日明细 B2:D10
BIG_BANK_YESTERDAY_TOTAL_ROW = 11      # 昨日合计 E11
BIG_BANK_TODAY_ROWS = (14, 22)         # 今日明细 B14:D22
BIG_BANK_TODAY_TOTAL_ROW = 23          # 今日合计 E23

# 期限档在行文中的习惯叫法：≦1Y 称"1Y及以内"，1-3Y 保留区间，其余一律取区间右端
BIG_BANK_PERIOD_ALIAS = {
    '≦1Y': '1Y及以内', '<=1Y': '1Y及以内', '≤1Y': '1Y及以内',
    '1-3Y': '1-3Y',
    '3-5Y': '5Y', '5-7Y': '7Y', '7-10Y': '10Y',
    '10-15Y': '15Y', '15-20Y': '20Y', '20-30Y': '30Y',
    '>30Y': '30Y以上',
}

# 各期限档的上下边界（单位：年，None 表示无上界），用于把连续档合并成区间
BIG_BANK_PERIOD_BOUNDS = {
    '≦1Y': (0, 1), '<=1Y': (0, 1), '≤1Y': (0, 1),
    '1-3Y': (1, 3), '3-5Y': (3, 5), '5-7Y': (5, 7), '7-10Y': (7, 10),
    '10-15Y': (10, 15), '15-20Y': (15, 20), '20-30Y': (20, 30),
    '>30Y': (30, None),
}

# 主次划分的尺度：占比够大、且与榜首差距不悬殊的才算"主要"，其余够格的算"小幅"
MAJOR_MIN_SHARE = 0.15   # 入选"主要"的最低占比
MAJOR_MIN_RATIO = 0.50   # 入选"主要"须达到榜首的比例
MAJOR_MAX_COUNT = 3      # "主要"最多列几项
MINOR_MIN_SHARE = 0.08   # 入选"小幅"的最低占比
MINOR_MAX_COUNT = 4      # "小幅"最多列几项

BOND_KINDS = ('老券', '新券')


def read_big_bank_data(file_path):
    """
    读取"大行"sheet

    返回 (昨日合计, 今日合计, 今日明细, 期限顺序)
    明细为 [(期限, 券种, 数值)]，券种取"新券"/"老券"
    """
    df = pd.read_excel(file_path, sheet_name='大行', header=None)

    def read_detail(row_range):
        start, end = row_range
        records = []
        periods = []
        for excel_row in range(start, end + 1):
            row = df.iloc[excel_row - 1]
            period = str(row[1]).strip()
            if period in ('', 'nan', '合计'):
                continue
            periods.append(period)
            records.append((period, '新券', safe_convert_to_float(row[2])))
            records.append((period, '老券', safe_convert_to_float(row[3])))
        return records, periods

    yesterday_total = safe_convert_to_float(df.iloc[BIG_BANK_YESTERDAY_TOTAL_ROW - 1, 4])
    today_total = safe_convert_to_float(df.iloc[BIG_BANK_TODAY_TOTAL_ROW - 1, 4])
    today_detail, periods = read_detail(BIG_BANK_TODAY_ROWS)

    return yesterday_total, today_total, today_detail, periods


def describe_big_bank_scale(yesterday, today):
    """
    生成大行国债买卖规模的首句
    """
    y_text, t_text = format_amount(yesterday), format_amount(today)

    if yesterday == 0 and today == 0:
        return "大行对国债维持净买卖平衡"
    if yesterday == 0:
        return f"大行对国债转为{'增持' if today > 0 else '减持'}{t_text}亿元"
    if today == 0:
        return f"大行对国债从昨日的{'增持' if yesterday > 0 else '减持'}{y_text}亿元转为持平"

    if yesterday > 0 and today > 0:
        trend = '升' if today > yesterday else '降'
        return f"大行增持国债规模从昨日的{y_text}亿元{trend}至{t_text}亿元"
    if yesterday < 0 and today < 0:
        trend = '升' if abs(today) > abs(yesterday) else '降'
        return f"大行减持国债规模从昨日的{y_text}亿元{trend}至{t_text}亿元"
    if today > 0:
        return f"大行对国债从昨日的减持{y_text}亿元转为增持{t_text}亿元"
    return f"大行对国债从昨日的增持{y_text}亿元转为减持{t_text}亿元"


def select_major_minor(entries):
    """
    从同方向的明细中挑出"主要"和"小幅"两档

    entries: [(期限, 券种, 绝对值)]，已过滤为同一方向
    返回 ([(期限, 券种)] 主要, [(期限, 券种)] 小幅)
    """
    total = sum(value for _, _, value in entries)
    if total <= 0:
        return [], []

    ranked = sorted(entries, key=lambda item: item[2], reverse=True)
    top = ranked[0][2]

    majors = []
    for period, kind, value in ranked[:MAJOR_MAX_COUNT]:
        if value / total >= MAJOR_MIN_SHARE and value / top >= MAJOR_MIN_RATIO:
            majors.append((period, kind))
        else:
            break
    if not majors:  # 全都不够格时，至少保留占比最高的一项
        majors = [(ranked[0][0], ranked[0][1])]

    minors = []
    for period, kind, value in ranked[len(majors):]:
        if value / total < MINOR_MIN_SHARE or len(minors) >= MINOR_MAX_COUNT:
            break
        minors.append((period, kind))

    return majors, minors


def join_period_labels(labels):
    """
    把若干期限叫法连成中文短语
    """
    if len(labels) == 1:
        return labels[0]
    if len(labels) == 2:
        return '和'.join(labels)
    return '、'.join(labels[:-1]) + '和' + labels[-1]


def join_kind_groups(groups):
    """
    连接不同券种的短语；某个券种内部已经用过"和"时，券种之间改用顿号，避免"和"字叠用
    """
    if len(groups) <= 1:
        return ''.join(groups)
    separator = '、' if any('和' in group for group in groups) else '和'
    return separator.join(groups)


def merge_big_bank_periods(selected, periods):
    """
    把选中的期限档按连续性合并成区间

    单档直接用习惯叫法，连续多档按区间左右边界表述：
        ≦1Y+1-3Y      -> 3Y及以内
        3-5Y+5-7Y     -> 3-7Y
        20-30Y+>30Y   -> 20Y以上
    """
    ordered = sorted(set(selected), key=periods.index)
    if not ordered:
        return []

    # 先切成若干段连续的档位
    runs = [[ordered[0]]]
    for period in ordered[1:]:
        if periods.index(period) == periods.index(runs[-1][-1]) + 1:
            runs[-1].append(period)
        else:
            runs.append([period])

    labels = []
    for run in runs:
        if len(run) == 1:
            labels.append(BIG_BANK_PERIOD_ALIAS.get(run[0], run[0]))
            continue

        lower = BIG_BANK_PERIOD_BOUNDS.get(run[0], (None, None))[0]
        upper = BIG_BANK_PERIOD_BOUNDS.get(run[-1], (None, None))[1]

        if lower is None:  # 期限档不认识，退回逐档罗列
            labels.extend(BIG_BANK_PERIOD_ALIAS.get(p, p) for p in run)
        elif lower == 0 and upper is None:
            labels.append('全期限')
        elif lower == 0:
            labels.append(f'{upper}Y及以内')
        elif upper is None:
            labels.append(f'{lower}Y以上')
        else:
            labels.append(f'{lower}-{upper}Y')

    return labels


def format_bond_picks(picks, periods):
    """
    把 [(期限, 券种)] 按券种归并、连续档合并成区间，如"1Y和3-7Y老券、10Y新券"
    """
    groups = []
    for kind in BOND_KINDS:
        selected = [p for p, k in picks if k == kind]
        if selected:
            labels = merge_big_bank_periods(selected, periods)
            groups.append(join_period_labels(labels) + kind)
    return join_kind_groups(groups)


def describe_big_bank_flows(detail, periods):
    """
    生成"净买入国债主要为…，同时小幅净买入…"这几个分句
    """
    clauses = []
    for direction, sign in (('净买入', 1), ('净卖出', -1)):
        entries = [(p, k, abs(v)) for p, k, v in detail if v * sign > 0]
        majors, minors = select_major_minor(entries)
        if not majors:
            continue

        clauses.append(f"{direction}国债主要为{format_bond_picks(majors, periods)}")
        if minors:
            clauses.append(f"同时小幅{direction}{format_bond_picks(minors, periods)}")

    return clauses


def analyze_big_bank(file_path):
    """
    生成大行国债买卖的完整段落
    """
    try:
        yesterday_total, today_total, today_detail, periods = read_big_bank_data(file_path)
    except Exception as e:
        print(f"读取大行数据时出错: {e}")
        return ""

    parts = [describe_big_bank_scale(yesterday_total, today_total)]
    parts.extend(describe_big_bank_flows(today_detail, periods))
    return "，".join(parts)


# ==================== 交易盘/配置盘整体表述 ====================

# "Result"sheet 中的取数位置
REPORT_DATE_CELL = 'A2'                # 报告日期
TRADING_CELLS = ('R2', 'R3')           # 交易盘今日、昨日
ALLOCATION_CELLS = ('S2', 'S3')        # 配置盘今日、昨日

# 交易盘讲"净买入/净卖出"，配置盘讲"增持/减持"
TRADING_WORDS = {'buy': '净买入', 'sell': '净卖出', 'to_buy': '转为净买入', 'to_sell': '转为净卖出'}
ALLOCATION_WORDS = {'buy': '增持', 'sell': '减持', 'to_buy': '转为增持', 'to_sell': '转为减持'}


def describe_overall_position(today, yesterday, words):
    """
    按今日/昨日合计生成整体表述，共六种措辞
    """
    if yesterday <= 0 < today:
        return words['to_buy']
    if yesterday >= 0 > today:
        return words['to_sell']
    if today > 0:
        return f"{words['buy']}规模{'上升' if today > yesterday else '下降'}"
    if today < 0:
        return f"{words['sell']}规模{'上升' if today < yesterday else '下降'}"
    return f"{words['buy']}规模持平"


def analyze_overall_positions(file_path):
    """
    读取 Result sheet，返回 (报告日期, 交易盘表述, 配置盘表述)
    报告日期取不到时返回 None
    """
    try:
        df = pd.read_excel(file_path, sheet_name='Result', header=None)
    except Exception as e:
        print(f"读取Result数据时出错: {e}")
        return None, "", ""

    try:
        report_date = pd.to_datetime(cell_value(df, REPORT_DATE_CELL))
    except Exception:
        report_date = None

    def describe(cells, words):
        today = safe_convert_to_float(cell_value(df, cells[0]))
        yesterday = safe_convert_to_float(cell_value(df, cells[1]))
        return describe_overall_position(today, yesterday, words)

    return (report_date,
            describe(TRADING_CELLS, TRADING_WORDS),
            describe(ALLOCATION_CELLS, ALLOCATION_WORDS))


def merge_similar_descriptions(desc_list):
    """
    合并相同行为的债券类别描述
    例如：将"对国债转为净买入"和"对政金债转为净买入"合并为"对国债、政金债均转为净买入"
    """
    if not desc_list:
        return []

    # 按行为类型分组
    behavior_groups = {}
    for bond_name, full_desc in desc_list:
        # 提取行为描述（去掉"对XX"部分）
        behavior = full_desc.replace(f"对{bond_name}", "")
        if behavior not in behavior_groups:
            behavior_groups[behavior] = []
        behavior_groups[behavior].append(bond_name)

    # 生成合并后的描述
    merged_descriptions = []
    for behavior, bonds in behavior_groups.items():
        if len(bonds) == 1:
            merged_descriptions.append(f"对{bonds[0]}{behavior}")
        else:
            bonds_str = "、".join(bonds)
            # 判断"均"字的位置：如果是"转为XX"类型，均字在前；如果是"净XX上升/下降"类型，均字在动作前
            if "转为" in behavior:
                merged_descriptions.append(f"对{bonds_str}均{behavior}")
            else:
                # 对于"净XX上升/下降"类型，将"均"字放在最后的动作词前
                if "上升" in behavior:
                    new_behavior = behavior.replace("上升", "均上升")
                elif "下降" in behavior:
                    new_behavior = behavior.replace("下降", "均下降")
                else:
                    new_behavior = f"均{behavior}"
                merged_descriptions.append(f"对{bonds_str}{new_behavior}")

    return merged_descriptions


def analyze_institution_behavior():
    """
    分析债市机构行为变化
    """
    # 读取Excel文件
    file_path = r"D:\Desktop\每日现券点评.xlsx"

    try:
        # 读取"规模"sheet
        df_scale = pd.read_excel(file_path, sheet_name="规模")

        # 读取"期限"sheet
        try:
            df_maturity = pd.read_excel(file_path, sheet_name="期限")
        except:
            df_maturity = None
            print("未找到期限数据，将只分析机构行为")

        # 分析基金公司行为
        fund_analysis = analyze_fund_company_behavior(df_scale, df_maturity)

        # 分析其它机构和产品行为
        other_products_analysis = analyze_other_products_behavior(df_scale, df_maturity)

        # 分析证券公司行为
        securities_analysis = analyze_securities_company_behavior(df_scale, df_maturity)

        # 分析中小型银行行为
        rural_bank_analysis, rural_bank_maturity = analyze_rural_bank_behavior(df_scale, df_maturity)

        # 分析保险行为
        insurance_analysis, insurance_maturity = analyze_insurance_behavior(df_scale, df_maturity)

        # 分析理财行为
        wealth_management_analysis, wealth_management_maturity = analyze_wealth_management_behavior(df_scale,
                                                                                                    df_maturity)

        # 收集后三个机构的期限分析
        backend_maturity_analyses = []
        if rural_bank_maturity:
            backend_maturity_analyses.append(f"中小型银行{rural_bank_maturity}")
        if insurance_maturity:
            backend_maturity_analyses.append(f"保险{insurance_maturity}")
        if wealth_management_maturity:
            backend_maturity_analyses.append(f"理财{wealth_management_maturity}")

        # 大行国债买卖分析
        big_bank_analysis = analyze_big_bank(file_path)

        # 报告日期、交易盘与配置盘整体表述
        report_date, trading_desc, allocation_desc = analyze_overall_positions(file_path)

        # 标题用月日（如0723），正文用"7月23日"
        title_date = report_date.strftime('%m%d') if report_date is not None else ""
        date_prefix = f"{report_date.month}月{report_date.day}日，" if report_date is not None else ""

        # 组装正文
        lines = [f"债市情绪跟踪—{title_date}", ""]
        if big_bank_analysis:
            lines.append(f"{date_prefix}{big_bank_analysis}。")
        lines.append("")
        lines.append(f"交易盘整体债券{trading_desc}。")
        lines.append(fund_analysis + "。")
        lines.append(other_products_analysis + "。")
        lines.append(securities_analysis + "。")
        lines.append("")
        lines.append(f"配置型机构整体债券{allocation_desc}。")
        lines.append(rural_bank_analysis + "；")
        lines.append(insurance_analysis + "；")
        lines.append(wealth_management_analysis + "。")

        # 如果有后三个机构的期限分析，单独成句
        if backend_maturity_analyses:
            lines.append(f"从期限上看，{'，'.join(backend_maturity_analyses)}。")

        return {
            "正文": "\n".join(lines),
            "大行": big_bank_analysis,
            "交易盘": trading_desc,
            "配置盘": allocation_desc,
            "基金公司": fund_analysis,
            "其它机构和产品": other_products_analysis,
            "证券公司": securities_analysis,
            "中小型银行": rural_bank_analysis,
            "保险": insurance_analysis,
            "理财": wealth_management_analysis
        }

    except Exception as e:
        print(f"读取文件时出错: {e}")
        return None


def get_behavior_description(yesterday_val, today_val, institution_name, category="总计"):
    """
    根据昨日和今日数值判断机构行为变化
    """
    # 去掉"总计"字，简化表述
    category_clean = category.replace("总计", "") if category != "总计" else ""

    if yesterday_val <= 0 and today_val > 0:
        return f"{institution_name}{category_clean}转为净买入"
    elif yesterday_val >= 0 and today_val < 0:
        return f"{institution_name}{category_clean}转为净卖出"
    elif yesterday_val > 0 and today_val > 0:
        if today_val > yesterday_val:
            return f"{institution_name}{category_clean}净买入上升"
        else:
            return f"{institution_name}{category_clean}净买入下降"
    elif yesterday_val < 0 and today_val < 0:
        if today_val > yesterday_val:
            return f"{institution_name}{category_clean}净卖出下降"
        else:
            return f"{institution_name}{category_clean}净卖出上升"
    else:
        return f"{institution_name}{category}债券无变化"


def analyze_fund_company_behavior(df_scale, df_maturity):
    """
    分析基金公司行为
    """
    try:
        # 找到基金公司总计行
        fund_total_row = df_scale[df_scale.iloc[:, 0].str.contains('基金公司', na=False) &
                                  df_scale.iloc[:, 1].str.contains('总计', na=False)]

        if fund_total_row.empty:
            return "未找到基金公司总计数据"

        # 获取昨日和今日数值（第3列是今日，第4列是昨日）
        today_val = safe_convert_to_float(fund_total_row.iloc[0, 2]) if len(fund_total_row.columns) > 2 else 0
        yesterday_val = safe_convert_to_float(fund_total_row.iloc[0, 3]) if len(fund_total_row.columns) > 3 else 0
        change_val = safe_convert_to_float(fund_total_row.iloc[0, 4]) if len(
            fund_total_row.columns) > 4 else today_val - yesterday_val

        # 整体行为描述
        overall_behavior = get_behavior_description(yesterday_val, today_val, "基金公司整体债券")

        # 分类别描述
        category_analysis = analyze_fund_categories(df_scale, change_val)

        # 期限分析（仅对国债和政金债）
        maturity_analysis = ""
        if df_maturity is not None:
            maturity_parts = []
            for bond_type in ["国债", "政金债"]:
                maturity_desc = analyze_maturity_structure(df_maturity, "基金公司", bond_type)
                if maturity_desc:
                    maturity_parts.append(maturity_desc)

            if maturity_parts:
                maturity_analysis = "、".join(maturity_parts)

        # 组合成连贯的句子
        result = overall_behavior
        if category_analysis and category_analysis != "各类别变化不明显":
            result += f"，{category_analysis}"
        if maturity_analysis:
            result += f"，其中{maturity_analysis}"

        return result

    except Exception as e:
        return f"分析基金公司行为时出错: {e}"


def analyze_fund_categories(df, total_change):
    """
    分析基金公司各类别债券行为
    """
    categories = ["国债", "政金债", "地方债", "中票", "短融", "企业债", "存单", "二永债"]
    category_data = []

    try:
        # 查找基金公司各类别数据
        for category in categories:
            category_row = df[df.iloc[:, 0].str.contains('基金公司', na=False) &
                              df.iloc[:, 1].str.contains(category, na=False)]

            if not category_row.empty:
                today_val = safe_convert_to_float(category_row.iloc[0, 2]) if len(category_row.columns) > 2 else 0
                yesterday_val = safe_convert_to_float(category_row.iloc[0, 3]) if len(category_row.columns) > 3 else 0
                change_val = safe_convert_to_float(category_row.iloc[0, 4]) if len(
                    category_row.columns) > 4 else today_val - yesterday_val

                category_data.append({
                    'name': category,
                    'yesterday': yesterday_val,
                    'today': today_val,
                    'change': change_val
                })

        # 根据总计变化选择描述的类别
        # 债市惯例：负数=净卖出，正数=净买入
        if total_change > 0:
            # 总计是净买入，选择买入最多的两个类别（正值最大）
            same_direction = sorted([c for c in category_data if c['change'] > 0],
                                    key=lambda x: x['change'], reverse=True)
            # 反方向：选择卖出最多的一个类别（负值最小）
            opposite_direction = sorted([c for c in category_data if c['change'] < 0],
                                        key=lambda x: x['change'])
        else:
            # 总计是净卖出，选择卖出最多的两个类别（负值最小，即绝对值最大）
            same_direction = sorted([c for c in category_data if c['change'] < 0],
                                    key=lambda x: x['change'])
            # 反方向：选择买入最多的一个类别（正值最大）
            opposite_direction = sorted([c for c in category_data if c['change'] > 0],
                                        key=lambda x: x['change'], reverse=True)

        # 合并同向的前两个和反向的第一个
        sorted_categories = same_direction[:2] + opposite_direction[:1]

        # 确保国债和政金债始终出现在分析中
        selected_categories = []
        selected_names = []

        # 先添加所有选中的类别（同向2个+反向1个）
        for cat in sorted_categories:
            selected_categories.append(cat)
            selected_names.append(cat['name'])

        # 检查是否包含国债和政金债，缺少的要补充
        important_bonds = ["国债", "政金债"]
        for bond_type in important_bonds:
            if bond_type not in selected_names and len(selected_categories) < 5:  # 最多5个类别
                # 寻找该类别的数据
                for cat in category_data:
                    if cat['name'] == bond_type:
                        selected_categories.append(cat)
                        selected_names.append(cat['name'])
                        break

        # 生成描述
        same_direction_descs = []
        opposite_direction_descs = []

        for cat in selected_categories:
            desc = get_behavior_description(cat['yesterday'], cat['today'], "", cat['name'])
            # 去掉多余的"债券"字并添加"对"字
            desc = desc.replace("债券", "").replace(cat['name'], f"对{cat['name']}")

            # 判断是否与总计方向相同
            if (total_change > 0 and cat['change'] > 0) or (total_change < 0 and cat['change'] < 0):
                same_direction_descs.append((cat['name'], desc))
            else:
                opposite_direction_descs.append((cat['name'], desc))

        # 合并同类别描述
        merged_same = merge_similar_descriptions(same_direction_descs)
        merged_opposite = merge_similar_descriptions(opposite_direction_descs)

        # 组合最终描述
        final_descriptions = []
        if merged_same:
            final_descriptions.extend(merged_same)
        if merged_opposite:
            # 为反方向描述添加"但"字
            for i, desc in enumerate(merged_opposite):
                if i == 0:
                    merged_opposite[i] = "但" + desc
            final_descriptions.extend(merged_opposite)

        return "，".join(final_descriptions) if final_descriptions else "各类别变化不明显"

    except Exception as e:
        return f"分析基金公司类别时出错: {e}"


def analyze_other_products_behavior(df_scale, df_maturity):
    """
    分析其它机构和产品行为
    """
    try:
        # 找到其它机构和产品总计行
        other_total_row = df_scale[df_scale.iloc[:, 0].str.contains('其它机构和产品', na=False) &
                                   df_scale.iloc[:, 1].str.contains('总计', na=False)]

        if other_total_row.empty:
            return "未找到其它机构和产品总计数据"

        # 获取昨日和今日数值（第3列是今日，第4列是昨日）
        today_val = safe_convert_to_float(other_total_row.iloc[0, 2]) if len(other_total_row.columns) > 2 else 0
        yesterday_val = safe_convert_to_float(other_total_row.iloc[0, 3]) if len(other_total_row.columns) > 3 else 0
        change_val = safe_convert_to_float(other_total_row.iloc[0, 4]) if len(
            other_total_row.columns) > 4 else today_val - yesterday_val

        # 整体行为描述
        overall_behavior = get_behavior_description(yesterday_val, today_val, "其它机构和产品整体债券")

        # 分类别描述（使用相同逻辑）
        category_analysis = analyze_other_categories(df_scale, change_val)

        # 期限分析（仅对国债和政金债）
        maturity_analysis = ""
        if df_maturity is not None:
            maturity_parts = []
            for bond_type in ["国债", "政金债"]:
                maturity_desc = analyze_maturity_structure(df_maturity, "其它机构和产品", bond_type)
                if maturity_desc:
                    maturity_parts.append(maturity_desc)

            if maturity_parts:
                maturity_analysis = "、".join(maturity_parts)

        # 组合成连贯的句子
        result = overall_behavior
        if category_analysis and category_analysis != "各类别变化不明显":
            result += f"，{category_analysis}"
        if maturity_analysis:
            result += f"，其中{maturity_analysis}"

        return result

    except Exception as e:
        return f"分析其它机构和产品行为时出错: {e}"


def analyze_other_categories(df, total_change):
    """
    分析其它机构和产品各类别债券行为
    """
    categories = ["国债", "政金债", "地方债", "中票", "短融", "企业债", "存单", "二永债"]
    category_data = []

    try:
        for category in categories:
            category_row = df[df.iloc[:, 0].str.contains('其它机构和产品', na=False) &
                              df.iloc[:, 1].str.contains(category, na=False)]

            if not category_row.empty:
                today_val = safe_convert_to_float(category_row.iloc[0, 2]) if len(category_row.columns) > 2 else 0
                yesterday_val = safe_convert_to_float(category_row.iloc[0, 3]) if len(category_row.columns) > 3 else 0
                change_val = safe_convert_to_float(category_row.iloc[0, 4]) if len(
                    category_row.columns) > 4 else today_val - yesterday_val

                category_data.append({
                    'name': category,
                    'yesterday': yesterday_val,
                    'today': today_val,
                    'change': change_val
                })

        # 根据总计变化选择描述的类别
        # 债市惯例：负数=净卖出，正数=净买入
        if total_change > 0:
            # 总计是净买入，选择买入最多的两个类别（正值最大）
            same_direction = sorted([c for c in category_data if c['change'] > 0],
                                    key=lambda x: x['change'], reverse=True)
            # 反方向：选择卖出最多的一个类别（负值最小）
            opposite_direction = sorted([c for c in category_data if c['change'] < 0],
                                        key=lambda x: x['change'])
        else:
            # 总计是净卖出，选择卖出最多的两个类别（负值最小，即绝对值最大）
            same_direction = sorted([c for c in category_data if c['change'] < 0],
                                    key=lambda x: x['change'])
            # 反方向：选择买入最多的一个类别（正值最大）
            opposite_direction = sorted([c for c in category_data if c['change'] > 0],
                                        key=lambda x: x['change'], reverse=True)

        # 合并同向的前两个和反向的第一个
        sorted_categories = same_direction[:2] + opposite_direction[:1]

        # 确保国债和政金债始终出现在分析中
        selected_categories = []
        selected_names = []

        # 先添加所有选中的类别（同向2个+反向1个）
        for cat in sorted_categories:
            selected_categories.append(cat)
            selected_names.append(cat['name'])

        # 检查是否包含国债和政金债，缺少的要补充
        important_bonds = ["国债", "政金债"]
        for bond_type in important_bonds:
            if bond_type not in selected_names and len(selected_categories) < 5:  # 最多5个类别
                # 寻找该类别的数据
                for cat in category_data:
                    if cat['name'] == bond_type:
                        selected_categories.append(cat)
                        selected_names.append(cat['name'])
                        break

        # 生成描述
        same_direction_descs = []
        opposite_direction_descs = []

        for cat in selected_categories:
            desc = get_behavior_description(cat['yesterday'], cat['today'], "", cat['name'])
            # 去掉多余的"债券"字并添加"对"字
            desc = desc.replace("债券", "").replace(cat['name'], f"对{cat['name']}")

            # 判断是否与总计方向相同
            if (total_change > 0 and cat['change'] > 0) or (total_change < 0 and cat['change'] < 0):
                same_direction_descs.append((cat['name'], desc))
            else:
                opposite_direction_descs.append((cat['name'], desc))

        # 合并同类别描述
        merged_same = merge_similar_descriptions(same_direction_descs)
        merged_opposite = merge_similar_descriptions(opposite_direction_descs)

        # 组合最终描述
        final_descriptions = []
        if merged_same:
            final_descriptions.extend(merged_same)
        if merged_opposite:
            # 为反方向描述添加"但"字
            for i, desc in enumerate(merged_opposite):
                if i == 0:
                    merged_opposite[i] = "但" + desc
            final_descriptions.extend(merged_opposite)

        return "，".join(final_descriptions) if final_descriptions else "各类别变化不明显"

    except Exception as e:
        return f"分析其它机构和产品类别时出错: {e}"


def analyze_securities_company_behavior(df_scale, df_maturity):
    """
    分析证券公司行为
    """
    try:
        # 找到证券公司总计行
        securities_total_row = df_scale[df_scale.iloc[:, 0].str.contains('证券公司', na=False) &
                                        df_scale.iloc[:, 1].str.contains('总计', na=False)]

        if securities_total_row.empty:
            return "未找到证券公司总计数据"

        # 获取昨日和今日数值（第3列是今日，第4列是昨日）
        today_val = safe_convert_to_float(securities_total_row.iloc[0, 2]) if len(
            securities_total_row.columns) > 2 else 0
        yesterday_val = safe_convert_to_float(securities_total_row.iloc[0, 3]) if len(
            securities_total_row.columns) > 3 else 0
        change_val = safe_convert_to_float(securities_total_row.iloc[0, 4]) if len(
            securities_total_row.columns) > 4 else today_val - yesterday_val

        # 整体行为描述
        overall_behavior = get_behavior_description(yesterday_val, today_val, "证券公司整体债券")

        # 分类别描述
        category_analysis = analyze_securities_categories(df_scale, change_val)

        # 期限分析（仅对国债和政金债）
        maturity_analysis = ""
        if df_maturity is not None:
            maturity_parts = []
            for bond_type in ["国债", "政金债"]:
                maturity_desc = analyze_maturity_structure(df_maturity, "证券公司", bond_type)
                if maturity_desc:
                    maturity_parts.append(maturity_desc)

            if maturity_parts:
                maturity_analysis = "、".join(maturity_parts)

        # 组合成连贯的句子
        result = overall_behavior
        if category_analysis and category_analysis != "各类别变化不明显":
            result += f"，{category_analysis}"
        if maturity_analysis:
            result += f"，其中{maturity_analysis}"

        return result

    except Exception as e:
        return f"分析证券公司行为时出错: {e}"


def analyze_securities_categories(df, total_change):
    """
    分析证券公司各类别债券行为
    """
    categories = ["国债", "政金债", "地方债", "中票", "短融", "企业债", "存单", "二永债"]
    category_data = []

    try:
        for category in categories:
            category_row = df[df.iloc[:, 0].str.contains('证券公司', na=False) &
                              df.iloc[:, 1].str.contains(category, na=False)]

            if not category_row.empty:
                today_val = safe_convert_to_float(category_row.iloc[0, 2]) if len(category_row.columns) > 2 else 0
                yesterday_val = safe_convert_to_float(category_row.iloc[0, 3]) if len(category_row.columns) > 3 else 0
                change_val = safe_convert_to_float(category_row.iloc[0, 4]) if len(
                    category_row.columns) > 4 else today_val - yesterday_val

                category_data.append({
                    'name': category,
                    'yesterday': yesterday_val,
                    'today': today_val,
                    'change': change_val
                })

        # 根据总计变化选择描述的类别
        # 债市惯例：负数=净卖出，正数=净买入
        if total_change > 0:
            # 总计是净买入，选择买入最多的两个类别（正值最大）
            same_direction = sorted([c for c in category_data if c['change'] > 0],
                                    key=lambda x: x['change'], reverse=True)
            # 反方向：选择卖出最多的一个类别（负值最小）
            opposite_direction = sorted([c for c in category_data if c['change'] < 0],
                                        key=lambda x: x['change'])
        else:
            # 总计是净卖出，选择卖出最多的两个类别（负值最小，即绝对值最大）
            same_direction = sorted([c for c in category_data if c['change'] < 0],
                                    key=lambda x: x['change'])
            # 反方向：选择买入最多的一个类别（正值最大）
            opposite_direction = sorted([c for c in category_data if c['change'] > 0],
                                        key=lambda x: x['change'], reverse=True)

        # 合并同向的前两个和反向的第一个
        sorted_categories = same_direction[:2] + opposite_direction[:1]

        # 确保国债和政金债始终出现在分析中
        selected_categories = []
        selected_names = []

        # 先添加所有选中的类别（同向2个+反向1个）
        for cat in sorted_categories:
            selected_categories.append(cat)
            selected_names.append(cat['name'])

        # 检查是否包含国债和政金债，缺少的要补充
        important_bonds = ["国债", "政金债"]
        for bond_type in important_bonds:
            if bond_type not in selected_names and len(selected_categories) < 5:  # 最多5个类别
                # 寻找该类别的数据
                for cat in category_data:
                    if cat['name'] == bond_type:
                        selected_categories.append(cat)
                        selected_names.append(cat['name'])
                        break

        # 生成描述
        same_direction_descs = []
        opposite_direction_descs = []

        for cat in selected_categories:
            desc = get_behavior_description(cat['yesterday'], cat['today'], "", cat['name'])
            # 去掉多余的"债券"字并添加"对"字
            desc = desc.replace("债券", "").replace(cat['name'], f"对{cat['name']}")

            # 判断是否与总计方向相同
            if (total_change > 0 and cat['change'] > 0) or (total_change < 0 and cat['change'] < 0):
                same_direction_descs.append((cat['name'], desc))
            else:
                opposite_direction_descs.append((cat['name'], desc))

        # 合并同类别描述
        merged_same = merge_similar_descriptions(same_direction_descs)
        merged_opposite = merge_similar_descriptions(opposite_direction_descs)

        # 组合最终描述
        final_descriptions = []
        if merged_same:
            final_descriptions.extend(merged_same)
        if merged_opposite:
            # 为反方向描述添加"但"字
            for i, desc in enumerate(merged_opposite):
                if i == 0:
                    merged_opposite[i] = "但" + desc
            final_descriptions.extend(merged_opposite)

        return "，".join(final_descriptions) if final_descriptions else "各类别变化不明显"

    except Exception as e:
        return f"分析证券公司类别时出错: {e}"


def analyze_rural_bank_behavior(df_scale, df_maturity):
    """
    分析中小型银行行为
    """
    try:
        # 找到中小型银行总计行
        rural_bank_total_row = df_scale[df_scale.iloc[:, 0].str.contains('中小型银行', na=False) &
                                        df_scale.iloc[:, 1].str.contains('总计', na=False)]

        if rural_bank_total_row.empty:
            return "未找到中小型银行总计数据", ""

        # 获取昨日和今日数值（第3列是今日，第4列是昨日）
        today_val = safe_convert_to_float(rural_bank_total_row.iloc[0, 2]) if len(
            rural_bank_total_row.columns) > 2 else 0
        yesterday_val = safe_convert_to_float(rural_bank_total_row.iloc[0, 3]) if len(
            rural_bank_total_row.columns) > 3 else 0
        change_val = safe_convert_to_float(rural_bank_total_row.iloc[0, 4]) if len(
            rural_bank_total_row.columns) > 4 else today_val - yesterday_val

        # 整体行为描述
        overall_behavior = get_behavior_description(yesterday_val, today_val, "中小型银行整体债券")

        # 分类别描述
        category_analysis = analyze_rural_bank_categories(df_scale, change_val)

        # 期限分析（仅对国债和政金债）
        maturity_analysis = ""
        if df_maturity is not None:
            maturity_parts = []
            for bond_type in ["国债", "政金债"]:
                maturity_desc = analyze_maturity_structure(df_maturity, "中小型银行", bond_type)
                if maturity_desc:
                    maturity_parts.append(maturity_desc)

            if maturity_parts:
                maturity_analysis = "、".join(maturity_parts)

        # 组合成连贯的句子
        result = overall_behavior
        if category_analysis and category_analysis != "各类别变化不明显":
            result += f"，{category_analysis}"

        return result, maturity_analysis

    except Exception as e:
        return f"分析中小型银行行为时出错: {e}", ""


def analyze_rural_bank_categories(df, total_change):
    """
    分析中小型银行各类别债券行为
    """
    categories = ["国债", "政金债", "地方债", "中票", "短融", "企业债", "存单", "二永债"]
    category_data = []

    try:
        # 查找中小型银行各类别数据
        for category in categories:
            category_row = df[df.iloc[:, 0].str.contains('中小型银行', na=False) &
                              df.iloc[:, 1].str.contains(category, na=False)]

            if not category_row.empty:
                today_val = safe_convert_to_float(category_row.iloc[0, 2]) if len(category_row.columns) > 2 else 0
                yesterday_val = safe_convert_to_float(category_row.iloc[0, 3]) if len(category_row.columns) > 3 else 0
                change_val = safe_convert_to_float(category_row.iloc[0, 4]) if len(
                    category_row.columns) > 4 else today_val - yesterday_val

                category_data.append({
                    'name': category,
                    'yesterday': yesterday_val,
                    'today': today_val,
                    'change': change_val
                })

        # 根据总计变化选择描述的类别
        # 债市惯例：负数=净卖出，正数=净买入
        if total_change > 0:
            # 总计是净买入，选择买入最多的两个类别（正值最大）
            same_direction = sorted([c for c in category_data if c['change'] > 0],
                                    key=lambda x: x['change'], reverse=True)
            # 反方向：选择卖出最多的一个类别（负值最小）
            opposite_direction = sorted([c for c in category_data if c['change'] < 0],
                                        key=lambda x: x['change'])
        else:
            # 总计是净卖出，选择卖出最多的两个类别（负值最小，即绝对值最大）
            same_direction = sorted([c for c in category_data if c['change'] < 0],
                                    key=lambda x: x['change'])
            # 反方向：选择买入最多的一个类别（正值最大）
            opposite_direction = sorted([c for c in category_data if c['change'] > 0],
                                        key=lambda x: x['change'], reverse=True)

        # 合并同向的前两个和反向的第一个
        sorted_categories = same_direction[:2] + opposite_direction[:1]

        # 确保国债和政金债始终出现在分析中
        selected_categories = []
        selected_names = []

        # 先添加所有选中的类别（同向2个+反向1个）
        for cat in sorted_categories:
            selected_categories.append(cat)
            selected_names.append(cat['name'])

        # 检查是否包含国债和政金债，缺少的要补充
        important_bonds = ["国债", "政金债"]
        for bond_type in important_bonds:
            if bond_type not in selected_names and len(selected_categories) < 5:  # 最多5个类别
                # 寻找该类别的数据
                for cat in category_data:
                    if cat['name'] == bond_type:
                        selected_categories.append(cat)
                        selected_names.append(cat['name'])
                        break

        # 生成描述
        same_direction_descs = []
        opposite_direction_descs = []

        for cat in selected_categories:
            desc = get_behavior_description(cat['yesterday'], cat['today'], "", cat['name'])
            # 去掉多余的"债券"字并添加"对"字
            desc = desc.replace("债券", "").replace(cat['name'], f"对{cat['name']}")

            # 判断是否与总计方向相同
            if (total_change > 0 and cat['change'] > 0) or (total_change < 0 and cat['change'] < 0):
                same_direction_descs.append((cat['name'], desc))
            else:
                opposite_direction_descs.append((cat['name'], desc))

        # 合并同类别描述
        merged_same = merge_similar_descriptions(same_direction_descs)
        merged_opposite = merge_similar_descriptions(opposite_direction_descs)

        # 组合最终描述
        final_descriptions = []
        if merged_same:
            final_descriptions.extend(merged_same)
        if merged_opposite:
            # 为反方向描述添加"但"字
            for i, desc in enumerate(merged_opposite):
                if i == 0:
                    merged_opposite[i] = "但" + desc
            final_descriptions.extend(merged_opposite)

        return "，".join(final_descriptions) if final_descriptions else "各类别变化不明显"

    except Exception as e:
        return f"分析中小型银行类别时出错: {e}"


def analyze_insurance_behavior(df_scale, df_maturity):
    """
    分析保险行为
    """
    try:
        # 找到保险总计行
        insurance_total_row = df_scale[df_scale.iloc[:, 0].str.contains('保险', na=False) &
                                       df_scale.iloc[:, 1].str.contains('总计', na=False)]

        if insurance_total_row.empty:
            return "未找到保险总计数据", ""

        # 获取昨日和今日数值（第3列是今日，第4列是昨日）
        today_val = safe_convert_to_float(insurance_total_row.iloc[0, 2]) if len(insurance_total_row.columns) > 2 else 0
        yesterday_val = safe_convert_to_float(insurance_total_row.iloc[0, 3]) if len(
            insurance_total_row.columns) > 3 else 0
        change_val = safe_convert_to_float(insurance_total_row.iloc[0, 4]) if len(
            insurance_total_row.columns) > 4 else today_val - yesterday_val

        # 整体行为描述
        overall_behavior = get_behavior_description(yesterday_val, today_val, "保险整体债券")

        # 分类别描述
        category_analysis = analyze_insurance_categories(df_scale, change_val)

        # 期限分析（仅对国债和政金债）
        maturity_analysis = ""
        if df_maturity is not None:
            maturity_parts = []
            for bond_type in ["国债", "政金债"]:
                maturity_desc = analyze_maturity_structure(df_maturity, "保险", bond_type)
                if maturity_desc:
                    maturity_parts.append(maturity_desc)

            if maturity_parts:
                maturity_analysis = "、".join(maturity_parts)

        # 组合成连贯的句子
        result = overall_behavior
        if category_analysis and category_analysis != "各类别变化不明显":
            result += f"，{category_analysis}"

        return result, maturity_analysis

    except Exception as e:
        return f"分析保险行为时出错: {e}", ""


def analyze_insurance_categories(df, total_change):
    """
    分析保险各类别债券行为
    """
    categories = ["国债", "政金债", "地方债", "中票", "短融", "企业债", "存单", "二永债"]
    category_data = []

    try:
        for category in categories:
            category_row = df[df.iloc[:, 0].str.contains('保险', na=False) &
                              df.iloc[:, 1].str.contains(category, na=False)]

            if not category_row.empty:
                today_val = safe_convert_to_float(category_row.iloc[0, 2]) if len(category_row.columns) > 2 else 0
                yesterday_val = safe_convert_to_float(category_row.iloc[0, 3]) if len(category_row.columns) > 3 else 0
                change_val = safe_convert_to_float(category_row.iloc[0, 4]) if len(
                    category_row.columns) > 4 else today_val - yesterday_val

                category_data.append({
                    'name': category,
                    'yesterday': yesterday_val,
                    'today': today_val,
                    'change': change_val
                })

        # 根据总计变化选择描述的类别
        # 债市惯例：负数=净卖出，正数=净买入
        if total_change > 0:
            # 总计是净买入，选择买入最多的两个类别（正值最大）
            same_direction = sorted([c for c in category_data if c['change'] > 0],
                                    key=lambda x: x['change'], reverse=True)
            # 反方向：选择卖出最多的一个类别（负值最小）
            opposite_direction = sorted([c for c in category_data if c['change'] < 0],
                                        key=lambda x: x['change'])
        else:
            # 总计是净卖出，选择卖出最多的两个类别（负值最小，即绝对值最大）
            same_direction = sorted([c for c in category_data if c['change'] < 0],
                                    key=lambda x: x['change'])
            # 反方向：选择买入最多的一个类别（正值最大）
            opposite_direction = sorted([c for c in category_data if c['change'] > 0],
                                        key=lambda x: x['change'], reverse=True)

        # 合并同向的前两个和反向的第一个
        sorted_categories = same_direction[:2] + opposite_direction[:1]

        # 确保国债和政金债始终出现在分析中
        selected_categories = []
        selected_names = []

        # 先添加所有选中的类别（同向2个+反向1个）
        for cat in sorted_categories:
            selected_categories.append(cat)
            selected_names.append(cat['name'])

        # 检查是否包含国债和政金债，缺少的要补充
        important_bonds = ["国债", "政金债"]
        for bond_type in important_bonds:
            if bond_type not in selected_names and len(selected_categories) < 5:  # 最多5个类别
                # 寻找该类别的数据
                for cat in category_data:
                    if cat['name'] == bond_type:
                        selected_categories.append(cat)
                        selected_names.append(cat['name'])
                        break

        # 生成描述
        same_direction_descs = []
        opposite_direction_descs = []

        for cat in selected_categories:
            desc = get_behavior_description(cat['yesterday'], cat['today'], "", cat['name'])
            # 去掉多余的"债券"字并添加"对"字
            desc = desc.replace("债券", "").replace(cat['name'], f"对{cat['name']}")

            # 判断是否与总计方向相同
            if (total_change > 0 and cat['change'] > 0) or (total_change < 0 and cat['change'] < 0):
                same_direction_descs.append((cat['name'], desc))
            else:
                opposite_direction_descs.append((cat['name'], desc))

        # 合并同类别描述
        merged_same = merge_similar_descriptions(same_direction_descs)
        merged_opposite = merge_similar_descriptions(opposite_direction_descs)

        # 组合最终描述
        final_descriptions = []
        if merged_same:
            final_descriptions.extend(merged_same)
        if merged_opposite:
            # 为反方向描述添加"但"字
            for i, desc in enumerate(merged_opposite):
                if i == 0:
                    merged_opposite[i] = "但" + desc
            final_descriptions.extend(merged_opposite)

        return "，".join(final_descriptions) if final_descriptions else "各类别变化不明显"

    except Exception as e:
        return f"分析保险类别时出错: {e}"


def analyze_wealth_management_behavior(df_scale, df_maturity):
    """
    分析理财行为
    """
    try:
        # 找到理财总计行
        wealth_total_row = df_scale[df_scale.iloc[:, 0].str.contains('理财', na=False) &
                                    df_scale.iloc[:, 1].str.contains('总计', na=False)]

        if wealth_total_row.empty:
            return "未找到理财总计数据", ""

        # 获取昨日和今日数值（第3列是今日，第4列是昨日）
        today_val = safe_convert_to_float(wealth_total_row.iloc[0, 2]) if len(wealth_total_row.columns) > 2 else 0
        yesterday_val = safe_convert_to_float(wealth_total_row.iloc[0, 3]) if len(wealth_total_row.columns) > 3 else 0
        change_val = safe_convert_to_float(wealth_total_row.iloc[0, 4]) if len(
            wealth_total_row.columns) > 4 else today_val - yesterday_val

        # 整体行为描述
        overall_behavior = get_behavior_description(yesterday_val, today_val, "理财整体债券")

        # 分类别描述
        category_analysis = analyze_wealth_management_categories(df_scale, change_val)

        # 期限分析（仅对国债和政金债）
        maturity_analysis = ""
        if df_maturity is not None:
            maturity_parts = []
            for bond_type in ["国债", "政金债"]:
                maturity_desc = analyze_maturity_structure(df_maturity, "理财", bond_type)
                if maturity_desc:
                    maturity_parts.append(maturity_desc)

            if maturity_parts:
                maturity_analysis = "、".join(maturity_parts)

        # 组合成连贯的句子
        result = overall_behavior
        if category_analysis and category_analysis != "各类别变化不明显":
            result += f"，{category_analysis}"

        return result, maturity_analysis

    except Exception as e:
        return f"分析理财行为时出错: {e}", ""


def analyze_wealth_management_categories(df, total_change):
    """
    分析理财各类别债券行为
    """
    categories = ["国债", "政金债", "地方债", "中票", "短融", "企业债", "存单", "二永债"]
    category_data = []

    try:
        for category in categories:
            category_row = df[df.iloc[:, 0].str.contains('理财', na=False) &
                              df.iloc[:, 1].str.contains(category, na=False)]

            if not category_row.empty:
                today_val = safe_convert_to_float(category_row.iloc[0, 2]) if len(category_row.columns) > 2 else 0
                yesterday_val = safe_convert_to_float(category_row.iloc[0, 3]) if len(category_row.columns) > 3 else 0
                change_val = safe_convert_to_float(category_row.iloc[0, 4]) if len(
                    category_row.columns) > 4 else today_val - yesterday_val

                category_data.append({
                    'name': category,
                    'yesterday': yesterday_val,
                    'today': today_val,
                    'change': change_val
                })

        # 根据总计变化选择描述的类别
        # 债市惯例：负数=净卖出，正数=净买入
        if total_change > 0:
            # 总计是净买入，选择买入最多的两个类别（正值最大）
            same_direction = sorted([c for c in category_data if c['change'] > 0],
                                    key=lambda x: x['change'], reverse=True)
            # 反方向：选择卖出最多的一个类别（负值最小）
            opposite_direction = sorted([c for c in category_data if c['change'] < 0],
                                        key=lambda x: x['change'])
        else:
            # 总计是净卖出，选择卖出最多的两个类别（负值最小，即绝对值最大）
            same_direction = sorted([c for c in category_data if c['change'] < 0],
                                    key=lambda x: x['change'])
            # 反方向：选择买入最多的一个类别（正值最大）
            opposite_direction = sorted([c for c in category_data if c['change'] > 0],
                                        key=lambda x: x['change'], reverse=True)

        # 合并同向的前两个和反向的第一个
        sorted_categories = same_direction[:2] + opposite_direction[:1]

        # 确保国债和政金债始终出现在分析中
        selected_categories = []
        selected_names = []

        # 先添加所有选中的类别（同向2个+反向1个）
        for cat in sorted_categories:
            selected_categories.append(cat)
            selected_names.append(cat['name'])

        # 检查是否包含国债和政金债，缺少的要补充
        important_bonds = ["国债", "政金债"]
        for bond_type in important_bonds:
            if bond_type not in selected_names and len(selected_categories) < 5:  # 最多5个类别
                # 寻找该类别的数据
                for cat in category_data:
                    if cat['name'] == bond_type:
                        selected_categories.append(cat)
                        selected_names.append(cat['name'])
                        break

        # 生成描述
        same_direction_descs = []
        opposite_direction_descs = []

        for cat in selected_categories:
            desc = get_behavior_description(cat['yesterday'], cat['today'], "", cat['name'])
            # 去掉多余的"债券"字并添加"对"字
            desc = desc.replace("债券", "").replace(cat['name'], f"对{cat['name']}")

            # 判断是否与总计方向相同
            if (total_change > 0 and cat['change'] > 0) or (total_change < 0 and cat['change'] < 0):
                same_direction_descs.append((cat['name'], desc))
            else:
                opposite_direction_descs.append((cat['name'], desc))

        # 合并同类别描述
        merged_same = merge_similar_descriptions(same_direction_descs)
        merged_opposite = merge_similar_descriptions(opposite_direction_descs)

        # 组合最终描述
        final_descriptions = []
        if merged_same:
            final_descriptions.extend(merged_same)
        if merged_opposite:
            # 为反方向描述添加"但"字
            for i, desc in enumerate(merged_opposite):
                if i == 0:
                    merged_opposite[i] = "但" + desc
            final_descriptions.extend(merged_opposite)

        return "，".join(final_descriptions) if final_descriptions else "各类别变化不明显"

    except Exception as e:
        return f"分析理财类别时出错: {e}"


def find_concentrated_institutions(values, institution_names, is_buy=True):
    """
    基于"递减阈值 + 递增比率"思路筛选主要机构

    参数:
    values: 机构净买入/净卖出数值列表
    institution_names: 对应的机构名称列表
    is_buy: True表示净买入方，False表示净卖出方

    返回: [(机构名, 数值, 占比%)] 的列表
    """

    # 1. 过滤数据并计算绝对值占比
    if is_buy:
        # 净买入方：只考虑正值
        filtered_data = [(name, val) for name, val in zip(institution_names, values) if val > 0]
    else:
        # 净卖出方：只考虑负值，转为正值处理
        filtered_data = [(name, abs(val)) for name, val in zip(institution_names, values) if val < 0]

    if not filtered_data:
        return []

    # 2. 计算总数和占比
    total = sum(val for _, val in filtered_data)
    if total == 0:
        return []

    proportions = [(name, val, val / total) for name, val in filtered_data]

    # 3. 按占比排序
    sorted_items = sorted(proportions, key=lambda x: x[2], reverse=True)

    # 4. 递减阈值 + 递增比率参数
    delta = {2: 0.12, 3: 0.09, 4: 0.07, 5: 0.05, 6: 0.04}
    ratio = {2: 0.85, 3: 0.90, 4: 0.93, 5: 0.95, 6: 0.96}

    # 5. 递进筛选
    concentrated = [sorted_items[0]]  # 第一名直接入选

    for i in range(2, min(7, len(sorted_items) + 1)):  # 最多选6个
        if i > len(sorted_items):
            break

        prev_p = sorted_items[i - 2][2]  # 前一项占比
        cur_p = sorted_items[i - 1][2]  # 当前项占比
        diff = prev_p - cur_p  # 占比差值
        r = cur_p / prev_p if prev_p > 0 else 0  # 占比比率

        # 同时满足差值条件和比率条件
        if diff <= delta[i] and r >= ratio[i]:
            concentrated.append(sorted_items[i - 1])
        else:
            break

    # 6. 返回结果 (机构名, 原始数值, 占比%)
    result = []
    for name, original_val, proportion in concentrated:
        if is_buy:
            result.append((name, original_val, round(proportion * 100, 2)))
        else:
            # 净卖出方返回负值
            result.append((name, -original_val, round(proportion * 100, 2)))

    return result


def analyze_10y_above_bonds():
    """
    分析10Y以上国债的机构行为变化
    """

    # 1. 读取Excel数据
    excel_path = r"D:\Desktop\每日现券点评.xlsx"

    if not os.path.exists(excel_path):
        return ""

    try:
        # 读取10Y sheet
        df = pd.read_excel(excel_path, sheet_name='10Y')

        # 机构名称列表（根据数据格式）
        institution_names = [
            '大行', '中小行', '券商',
            '保险', '基金', '理财', '境外机构', '其它机构和产品', '货币基金'
        ]

        # 假设数据在第一行（根据实际情况调整）
        if len(df) == 0:
            return ""

        # 获取第一行数据作为各机构的净买入/净卖出数值
        values = df.iloc[0].values.tolist()[:len(institution_names)]

        # 2. 筛选主要净买入方
        major_buyers = find_concentrated_institutions(values, institution_names, is_buy=True)

        # 3. 筛选主要净卖出方
        major_sellers = find_concentrated_institutions(values, institution_names, is_buy=False)

        # 4. 生成描述
        buyers_text = ""
        sellers_text = ""

        if major_buyers:
            buyer_names = [item[0] for item in major_buyers]
            buyers_text = "和".join(buyer_names)

        if major_sellers:
            seller_names = [item[0] for item in major_sellers]
            sellers_text = "和".join(seller_names)

        # 5. 生成最终描述
        if buyers_text and sellers_text:
            final_description = f"此外，对于10Y以上国债，{buyers_text}为主要净买入方，{sellers_text}为主要净卖出方"
        elif buyers_text:
            final_description = f"此外，对于10Y以上国债，{buyers_text}为主要净买入方"
        elif sellers_text:
            final_description = f"此外，对于10Y以上国债，{sellers_text}为主要净卖出方"
        else:
            final_description = ""

        return final_description

    except Exception as e:
        return ""


if __name__ == "__main__":
    sections = []

    # 分析债市机构行为
    result = analyze_institution_behavior()
    if result:
        sections.append(result["正文"])

    # 分析10Y以上国债机构行为
    ten_year_analysis = analyze_10y_above_bonds()
    if ten_year_analysis:
        sections.append(ten_year_analysis + "。")

    report = "\n\n".join(sections)
    if report:
        print("")
        print(report)

        if COPY_TO_CLIPBOARD:
            if copy_to_clipboard(report):
                print("\n（以上内容已复制到剪贴板）")
            else:
                print("\n（复制剪贴板失败，请手动复制；可执行 pip install pyperclip 后重试）")
