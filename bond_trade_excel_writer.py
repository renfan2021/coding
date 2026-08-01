# -*- coding: utf-8 -*-
"""
Created on Tue Aug 15 13:50:48 2023
@author: Jesse
更新为新口径版本 - 2025年1月
性能优化版 - 2026年8月

程序使用
1.手动打开三个EXCEL文件
2.将新的原始数据放入文件夹./原始数据/现券成交分机构统计/
3.手动修改本程序的开始日期——start_date变量
接下去本程序写入从开始日期到源数据最新日期的所有数据。注意，为防止数据录入缺失，输入的开始日期必须早于或等于Excel的最新数据日期。
例如start_date设置为20190102，源数据最新日期为20230725，则程序写入从20230725到20190102的所有数据。

新口径变化说明：
- 源数据机构从13个变为8个：大型银行、中小型银行、证券公司、保险公司、基金公司及产品、货币市场基金、理财子公司及理财类产品、其他
- 日度数据起始行从394改为701
- 债券sheet数据范围从D-EC改为D-CO（90列）

========== 性能优化说明（写入结果与原版一致） ==========
慢的根因：原版每做一次写入/插行，Excel 都在自动重算模式下把整个工作簿的公式算一遍，
而且每天每张 sheet 都要单独发好几次 COM 调用。优化点：

1. 全程关闭自动重算 / 屏幕刷新 / 事件 / 弹窗（excel_turbo），全部写完后统一
   calculate() 一次再保存。这是最主要的提速点。
2. 插行从「循环 N 次 Rows(701).Insert()」改为「一次性插入 N 行」，COM 调用由 N 次降为 1 次。
3. 写入改为「先在内存按行缓存，最后按连续行块一次性写回」。同时把日期列(A:C)和
   数据列合并成一次写入（分券种表 A:CO，分机构表 A:BD）。
   原来是 3 文件 × 18 sheet × N 天 × 2 次调用，现在是 3 × 18 次（每张表一个连续块）。
4. 每天的原始数据文件只解析一次，三个方向（净买入/买入/卖出）共用，读盘量降到 1/3。
5. 逐券种/逐机构那 60 多次 DataFrame 筛选 + category 排序，改为一次 reindex 成
   (机构 × 期限 × 券种) 的三维数组后直接切片。
6. 覆盖模式下的日期列（C 列）一次性整列读取，不再逐行读单元格。
7. 分隔用的空字符串不再把整行数字变成文本：原版 np.concatenate([float数组, ['']])
   会把整行转成 '<U32' 字符串（靠 Excel 再把文本转回数字），现在直接按数值写入。

如需保留原版的行为对照，可把 FLUSH_EVERY_N_DAYS 调小以获得更频繁的中途保存。
"""

import os
import re
import shutil
import time
from contextlib import contextmanager
from datetime import datetime

import numpy as np
import pandas as pd
import xlwings as xw

t0 = time.time()
pd.set_option('mode.chained_assignment', None)


def log(msg):
    print('%6.1f %s' % (time.time() - t0, msg))


# 获取脚本所在目录
script_dir = os.path.dirname(os.path.abspath(__file__))
# 设置工作目录为脚本所在目录
os.chdir(script_dir)

copy_targets = {
    '净买入': r'D:\Desktop\邮箱附件\买入卖出净买入 周末\净买入',
    '买入':  r'D:\Desktop\邮箱附件\买入卖出净买入 周末\买入',
    '卖出':  r'D:\Desktop\邮箱附件\买入卖出净买入 周末\卖出',
}

for folder_name, folder_path in copy_targets.items():
    if os.path.exists(folder_path):
        for f in os.listdir(folder_path):
            fp = os.path.join(folder_path, f)
            if os.path.isfile(fp):
                os.remove(fp)
            elif os.path.isdir(fp):
                shutil.rmtree(fp)
        print(f'已清空文件夹: {folder_path}')
    else:
        os.makedirs(folder_path, exist_ok=True)
        print(f'文件夹不存在，已创建: {folder_path}')

road = r'.\原始数据'
dirs2 = os.listdir(road)

# 设置待写入的最早日期
start_date = '20260727'
start_date_dt = datetime.strptime(start_date, '%Y%m%d')

# 更新方式：1==insert 插入模式（添加新行，不改写原有数据），
#                   2==覆盖模式（不添加新行，只改写现有数据）
mod_write = 1

# ========== 新口径配置 ==========
# 日度数据起始行（新口径从701行开始）
DATA_START_ROW = 701

# ========== 性能相关配置 ==========
# 每处理多少天回写一次 Excel 并保存（0 = 全部写完后只写一次，最快）。
# 调小可以更频繁地落盘防止意外中断丢数据，代价是多几次块写入 + 保存。
FLUSH_EVERY_N_DAYS = 60
# 写完后是否统一重算一次公式（保证保存/复制出去的文件里公式值是最新的）
RECALC_AT_END = True

cur_pth = os.getcwd()
tag_pth = cur_pth + r'\待写入数据'
file_name_net = tag_pth + r'\现券市场交易情况汇总跟踪--净买入.xlsx'
file_name_pur = tag_pth + r'\现券市场交易情况汇总跟踪--买入.xlsx'
file_name_sell = tag_pth + r'\现券市场交易情况汇总跟踪--卖出.xlsx'

DIRECTIONS = ['净买入', '买入', '卖出']

print('')

# 初始化xlwings程序
output_xl_l = []
for file_name in [file_name_net, file_name_pur, file_name_sell]:
    if file_name is None:
        output_xl_l.append(file_name)

    else:
        log('正在打开待更新《%s》文件...' % file_name)
        wb_tmp = xw.Book(file_name)
        output_xl_l.append(wb_tmp)
        log('待更新文件已打开')

# ========== 新口径：机构、券种与期限列表 ==========
# 源数据中的机构（新口径8个机构，不含境外机构）
inst = ['大型银行', '中小型银行', '证券公司', '保险公司', '基金公司及产品', '货币市场基金', '理财子公司及理财类产品', '其他']

# 源数据中的券种（保持不变）
prod = ['国债-新债', '国债-老债', '政策性金融债-新债', '政策性金融债-老债', '中期票据', '短期/超短期融资券', '企业债', '地方政府债', '同业存单', '资产支持证券', '其他']
matr = ['≦1Y', '1-3Y', '3-5Y', '5-7Y', '7-10Y', '10-15Y', '15-20Y', '20-30Y', '>30Y', '合计']

# 合并后券种与期限列表（新/老券、超长期限合并）
prodnew = ['国债', '政策性金融债', '地方政府债', '同业存单', '中期票据', '短期/超短期融资券', '企业债', '其他', '资产支持证券', '期限合计']
matrnew = ['≦1Y', '1-3Y', '3-5Y', '5-7Y', '7-10Y', '超长期限', '合计']

# ========== 新口径：排序后机构与期限列表（9个机构，含境外机构填0） ==========
# 顺序与数据库一致：大型银行、中小型银行、证券公司、保险公司、基金公司及产品、理财类产品、境外机构、其他、货币基金
# 注意：源数据中"理财子公司及理财类产品"对应数据库"理财类产品"，"货币市场基金"对应"货币基金"
instsort = ['大型银行', '中小型银行', '证券公司', '保险公司', '基金公司及产品', '理财子公司及理财类产品', '境外机构', '其他', '货币市场基金']
matrsort = ['合计', '≦1Y', '1-3Y', '3-5Y', '5-7Y', '7-10Y', '10-15Y', '15-20Y', '20-30Y', '>30Y']

# ========== 新口径：Excel中sheet名称 ==========
# 分机构sheet（9个，含境外机构），顺序与instsort一致
inst_excl = ['分机构--大型银行', '分机构--中小型银行', '分机构--券商', '分机构--保险', '分机构--基金', '分机构--理财', '分机构--境外机构', '分机构--其他', '分机构--货币基金']
# 分券种sheet（9个）
prod_excl = ['国债', '政金债', '地方政府债', '同业存单', '中票', '短融超短融', '企业债', '其他', 'ABS']
prod_excl2 = ['国债', '政金债', '同业存单', '其他', '中票', '短融超短融', '地方政府债', '企业债', 'ABS']  # 汇总表顺序

# 券种在 prodnew 中的位置（用于分机构表的取数）
I_GZ = prodnew.index('国债')
I_ZJZ = prodnew.index('政策性金融债')
I_DFZ = prodnew.index('地方政府债')
I_ZP = prodnew.index('中期票据')
I_DR = prodnew.index('短期/超短期融资券')
I_QYZ = prodnew.index('企业债')
I_TERM_TOTAL = matrsort.index('合计')

# (机构 × 期限) 的完整索引，用于把每天的原始数据一次性摆成固定顺序
FULL_IDX = pd.MultiIndex.from_product([instsort, matrsort], names=['机构名称', '期限'])

# 机构名称映射（处理旧格式文件）
remap_inst_dict = {
    '大型银行\n（Large Banks）': '大型银行',
    '中小型银行\n（Small and Medium Banks）': '中小型银行',
    '证券公司\n（Securities companies）': '证券公司',
    '证券公司\n（Securities companies ）': '证券公司',
    '保险公司\n（The insurance company）': '保险公司',
    '基金公司及产品\n（Fund companies and products）': '基金公司及产品',
    '货币市场基金\n（Money Market Fund）': '货币市场基金',
    '理财子公司及理财类产品\n（Wealth management products）': '理财子公司及理财类产品',
    '其他\n(Others)': '其他',
}

remap_term_dict = {
    '1年及1年以下\n（Less then 1Y，including 1Y）': '≦1Y',
    '1年及1年以下\n(Less then 1Y,including 1Y)': '≦1Y',
    '1-3年\n（1~3Y）': '1-3Y',
    '1-3年\n(1~3Y)': '1-3Y',
    '3-5年\n（3~5Y）': '3-5Y',
    '3-5年\n(3~5Y)': '3-5Y',
    '5-7年\n（5~7Y）': '5-7Y',
    '5-7年\n(5~7Y)': '5-7Y',
    '7-10年\n（7~10Y）': '7-10Y',
    '7-10年\n(7~10Y)': '7-10Y',
    '10-15年\n（10~15Y）': '10-15Y',
    '10-15年\n(10~15Y)': '10-15Y',
    '15-20年\n（15~20Y）': '15-20Y',
    '15-20年\n(15~20Y)': '15-20Y',
    '20-30年\n（20~30Y）': '20-30Y',
    '20-30年\n(20~30Y)': '20-30Y',
    '30年以上\n（More then 30Y）': '>30Y',
    '30年以上\n(More then 30Y)': '>30Y',
    '合计\n(Total)': '合计',
}

COLUMN_RENAME = {
    'Unnamed: 0': '机构名称', 'Unnamed: 1': '期限', 'Unnamed: 2': '国债-新债', 'Unnamed: 3': '国债-老债',
    'Unnamed: 4': '政策性金融债-新债', 'Unnamed: 5': '政策性金融债-老债', 'Unnamed: 6': '中期票据',
    'Unnamed: 7': '短期/超短期融资券', 'Unnamed: 8': '企业债', 'Unnamed: 9': '地方政府债',
    'Unnamed: 10': '同业存单', 'Unnamed: 11': '资产支持证券', 'Unnamed: 12': '其他', 'Unnamed: 13': '期限合计',
}


# ============================================================
# Excel 提速工具
# ============================================================
_CALC_MANUAL = -4135      # xlCalculationManual
_CALC_AUTOMATIC = -4105   # xlCalculationAutomatic


def _unique_apps(books):
    """三个工作簿可能属于同一个 Excel 实例，去重后逐个设置。"""
    apps, seen = [], set()
    for book in books:
        if book is None:
            continue
        app = book.app
        key = getattr(app, 'pid', None) or id(app)
        if key not in seen:
            seen.add(key)
            apps.append(app)
    return apps


def _set_calculation(app, mode):
    """mode: 'manual' / 'automatic'（兼容不同版本的 xlwings）"""
    try:
        app.calculation = mode
    except Exception:
        app.api.Calculation = _CALC_MANUAL if mode == 'manual' else _CALC_AUTOMATIC


@contextmanager
def excel_turbo(books):
    """关闭自动重算 / 屏幕刷新 / 事件 / 弹窗，退出时恢复原设置。

    原版每写一个区域、每插一行，Excel 都会把整个工作簿的公式重算一遍，
    这里把重算推迟到最后统一做一次。
    """
    apps = _unique_apps(books)
    saved = []
    for app in apps:
        state = {}
        try:
            state['calculation'] = app.calculation
        except Exception:
            state['calculation'] = 'automatic'
        try:
            state['screen_updating'] = app.screen_updating
        except Exception:
            state['screen_updating'] = True
        try:
            state['display_alerts'] = app.display_alerts
        except Exception:
            state['display_alerts'] = True
        try:
            state['enable_events'] = app.api.EnableEvents
        except Exception:
            state['enable_events'] = True
        saved.append((app, state))

        _set_calculation(app, 'manual')
        try:
            app.screen_updating = False
        except Exception:
            pass
        try:
            app.display_alerts = False
        except Exception:
            pass
        try:
            app.api.EnableEvents = False
        except Exception:
            pass

    if apps:
        log('已关闭 Excel 自动重算 / 屏幕刷新 / 事件')
    try:
        yield apps
    finally:
        for app, state in saved:
            for setter in (
                lambda: setattr(app, 'screen_updating', state['screen_updating']),
                lambda: setattr(app, 'display_alerts', state['display_alerts']),
                lambda: setattr(app.api, 'EnableEvents', state['enable_events']),
                lambda: _set_calculation(app, state['calculation']),
            ):
                try:
                    setter()
                except Exception:
                    pass
        if apps:
            log('Excel 设置已恢复')


def insert_rows_block(sht, start_row, n_rows):
    """一次性插入 n_rows 行，再用下方模板行填充格式与公式（原版是循环插 n 次）。"""
    if n_rows <= 0:
        return
    rng = f'{start_row}:{start_row + n_rows - 1}'
    sht.api.Rows(rng).Insert()
    sht.api.Rows(start_row + n_rows).Copy(sht.api.Rows(rng))
    try:
        sht.api.Application.CutCopyMode = False
    except Exception:
        pass


def _contiguous_blocks(rowmap):
    """把 {行号: 整行数据} 切成若干「行号连续且列数相同」的块，每块只发一次 COM 调用。"""
    blocks = []
    start, cur = None, []
    for r in sorted(rowmap):
        vals = rowmap[r]
        if cur and r == start + len(cur) and len(vals) == len(cur[0]):
            cur.append(vals)
        else:
            if cur:
                blocks.append((start, cur))
            start, cur = r, [vals]
    if cur:
        blocks.append((start, cur))
    return blocks


class SheetBuffer:
    """按 sheet 缓存整行数据，flush 时按连续行块一次性写回 Excel。"""

    def __init__(self, book):
        self.book = book
        self.rows = {}   # sheet_name -> {行号: [从A列开始的整行值]}

    def add_row(self, sheet_name, row_no, values):
        self.rows.setdefault(sheet_name, {})[row_no] = values

    def pending(self):
        return sum(len(v) for v in self.rows.values())

    def flush(self):
        written = 0
        for sheet_name, rowmap in self.rows.items():
            sht = self.book.sheets[sheet_name]
            for first_row, block in _contiguous_blocks(rowmap):
                last_row = first_row + len(block) - 1
                sht.range((first_row, 1), (last_row, len(block[0]))).value = block
                written += len(block)
        self.rows = {}
        return written


# ============================================================
# 原始数据读取与整理
# ============================================================
def read_raw_day(file_name, pp):
    """一次打开当天的原始文件，把三个方向的表一起读出来（原版每个方向各开一次文件）。"""
    path = os.path.join(road, file_name)
    is_daily_report = file_name.startswith('现券市场交易情况总结日报')
    tables = {}
    with pd.ExcelFile(path) as xls:
        for s in DIRECTIONS:
            sheet = f'机构{s}债券成交金额统计表_{pp}' if is_daily_report else f'机构{s}债券成交金额统计表'
            try:
                tables[s] = pd.read_excel(xls, sheet_name=sheet)
            except Exception:
                tables[s] = None
                log(f'警告：{file_name} 中找不到 sheet「{sheet}」，该方向当天跳过')
    return tables, is_daily_report


def clean_raw(orda, is_daily_report):
    """把原始表整理成 [机构名称, 期限, 各券种...] 的宽表（逻辑与原版一致）。"""
    if not is_daily_report:
        orda = orda.iloc[3:]
    else:
        # 第1列（机构）与第2列（期限）名称统一处理
        orda = orda.replace({'Unnamed: 0': remap_inst_dict})
        orda = orda.replace({'Unnamed: 1': remap_term_dict})
        orda['Unnamed: 0'] = orda['Unnamed: 0'].ffill()

        try:
            _nfirst = np.where(orda['Unnamed: 1'] == '≦1Y')[0][0]
        except Exception:
            try:
                _nfirst = np.where(orda['Unnamed: 1'] == '1年及1年以下\n(Less then 1Y,including 1Y)')[0][0]
            except Exception:
                _nfirst = 4
                print('无法定位原始文件首行，按默认值4处理…')
        orda = orda.iloc[_nfirst:, :]

    orda = orda.rename(columns=COLUMN_RENAME)
    orda = orda.set_index(['机构名称', '期限'])

    # 合并利率新老债
    for t in orda.columns[:]:
        orda[t] = pd.to_numeric(orda[t], errors='coerce')
    orda = orda.fillna(0)
    orda['国债'] = orda['国债-新债'] + orda['国债-老债']
    orda['政策性金融债'] = orda['政策性金融债-新债'] + orda['政策性金融债-老债']
    orda = orda.drop(['国债-新债', '国债-老债', '政策性金融债-新债', '政策性金融债-老债'], axis=1)
    orda = orda.reset_index()

    # 剔除无效行
    orda = orda[orda['机构名称'].str.contains('分类') == False]
    orda = orda[orda['期限'].str.contains('nan') == False]

    # 补充可能缺失的机构（包括境外机构，填0）
    existing = set(orda['机构名称'].tolist())
    missing = [name for name in instsort if name not in existing]
    if missing:
        pad = pd.DataFrame({
            '机构名称': np.repeat(missing, len(matr)),
            '期限': matr * len(missing),
        })
        orda = pd.concat([orda, pad], axis=0)
    orda = orda.fillna(0)

    assert len(pd.unique(orda['机构名称'])) == len(instsort), \
        f"机构数量不匹配: {len(pd.unique(orda['机构名称']))} vs {len(instsort)}"
    assert orda.shape[0] == 9 * 10, f"数据应该一共有9*10行，实际有{orda.shape[0]}行"
    return orda


def build_payloads(orda):
    """生成当天要写入的整行数据。

    原版对每个券种/每个机构反复做 DataFrame 筛选 + category 排序（每天 60 多次），
    这里改为一次 reindex 成 (机构 × 期限 × 券种) 的三维数组，再直接切片，结果完全一致。
    """
    if orda.duplicated(['机构名称', '期限']).any():
        dup = orda.loc[orda.duplicated(['机构名称', '期限'], keep=False), ['机构名称', '期限']]
        raise ValueError(f'原始数据存在重复的(机构, 期限)组合：\n{dup}')

    wide = orda.set_index(['机构名称', '期限']).reindex(FULL_IDX)[prodnew]
    if wide.isna().any().any():
        log('警告：原始数据缺少部分 (机构, 期限) 组合，缺失部分按 0 处理')
        wide = wide.fillna(0)
    arr = wide.to_numpy(dtype=float).reshape(len(instsort), len(matrsort), len(prodnew))

    # 分券种 sheet：按「期限 → 机构」排序的 90 个数（等价于原版 sort_values(['期限','机构名称'])）
    prod_rows = [arr[:, :, k].T.ravel().tolist() for k in range(len(prodnew))]

    # 分机构 sheet：国债 / 政金债 / 信用债(中票+短融+企业债) / 地方债 / 合计，中间用空格列隔开
    inst_rows = []
    for p in range(len(instsort)):
        cachegz = arr[p, :, I_GZ]
        cachezjz = arr[p, :, I_ZJZ]
        cachexyz = arr[p, :, I_ZP] + arr[p, :, I_DR] + arr[p, :, I_QYZ]
        cachedfz = arr[p, :, I_DFZ]
        cachehz = arr[p, I_TERM_TOTAL, :]
        inst_rows.append(
            cachegz.tolist() + [''] + cachezjz.tolist() + [''] + cachexyz.tolist()
            + [''] + cachedfz.tolist() + [''] + cachehz[0:9].tolist()
        )
    return prod_rows, inst_rows


# ============================================================
# 主流程
# ============================================================
# 生成 ( 文件名, 日期 ) 列表
date_filename_pp = dict()
for i in range(len(dirs2)):
    if dirs2[i].startswith("现券成交分机构统计") | dirs2[i].startswith("现券市场交易情况总结日报"):
        orda_excl_name = re.sub('.xlsx{0,1}', '', dirs2[i])
        dtpp = orda_excl_name[-8:]
        d = datetime.strptime(dtpp, '%Y%m%d')
        date_filename_pp[d] = (dirs2[i], dtpp)
date_filename_pp = dict(sorted(date_filename_pp.items(), key=lambda ele: ele[0], reverse=True))
date = list(date_filename_pp.keys())

with excel_turbo(output_xl_l) as apps:

    # get all trade days
    # 从三个Excel中提取Wind的最新交易日
    for xl in output_xl_l:          # output_xl_l中可能有None
        try:
            trddays_wind = xl.sheets['交易日'].range("A1").expand().value    # 交易日，逆序
            baselinedt = xl.sheets[prod_excl[0]].range(f"C{DATA_START_ROW}").value    # 判断有无是否需要插行以及插到哪里
        except Exception:
            continue
        else:
            break

    trddays_wind = np.array(trddays_wind)
    ltrddays_wind = np.array([kkk.strftime('%Y/%m/%d') for kkk in trddays_wind])

    # 确定待写入原始文件最早日期==start_date_dt
    # 与已写入最新日期==baselinedt比较
    if start_date_dt > baselinedt:
        start_date_index = np.where(trddays_wind == start_date_dt)[0][0]
        baseline_date_index = np.where(trddays_wind == baselinedt)[0][0]
        if start_date_index != baseline_date_index - 1:
            print("警告：输入的开始日期和Excel的最新数据日期之间有空交易日，将出现空缺日期！")
    end_date_dt = date[0]  # 结束日是源数据文件的最新日期
    n_rows_insert = np.where(trddays_wind == baselinedt)[0][0] - np.where(trddays_wind == end_date_dt)[0][0]  # 确定开始日期和结束日期之间的插行数，使用交易日序列确定

    # 进行插行
    log(f'正在插行...，插行数为{n_rows_insert}')

    if n_rows_insert > 0:
        for xl in output_xl_l:
            if xl is None:
                continue
            # 9个债券类sheet + 9个机构类sheet（新口径，含境外机构）
            for name in prod_excl + inst_excl:
                log(f'插行表格为{name}')
                insert_rows_block(xl.sheets[name], DATA_START_ROW, n_rows_insert)

    # 确定开始日excel坐标（行数）
    st_idx_excl = DATA_START_ROW + (np.where(np.array(date) == start_date_dt)[0][0] - np.where(np.array(date) == end_date_dt)[0][0])
    print(f"开始日行数为{st_idx_excl}")

    # 确定待写入日期
    date_needed = date[np.where(np.array(date) == end_date_dt)[0][0]:(np.where(np.array(date) == start_date_dt)[0][0] + 1)]

    # ---------- 排期：先算出「哪一天要写到哪个文件的哪一行」 ----------
    # 这样同一天的原始文件只需解析一次，三个方向共用。
    buffers = {}
    work = {}   # 日期 -> [(方向, 行号), ...]

    for s, xl in zip(DIRECTIONS, output_xl_l):
        if xl is None:
            continue
        buffers[s] = SheetBuffer(xl)

        if mod_write == 1:
            # 插入模式只遍历新插入的行，日期取自源数据文件
            j = 0
            for row_no in range(DATA_START_ROW, st_idx_excl + 1):
                if j >= len(date_needed):
                    break
                idate = date_needed[j]
                if idate not in date_filename_pp:
                    continue
                j += 1
                work.setdefault(idate, []).append((s, row_no))
        else:
            # 覆盖模式：日期取自Excel现有的C列，整列一次性读出（原版是逐行读单元格）
            row_end = DATA_START_ROW + 1336
            col_dates = xl.sheets['国债'].range((DATA_START_ROW, 3), (row_end - 1, 3)).value
            for k, idate in enumerate(col_dates):
                if not isinstance(idate, datetime) or idate not in date_filename_pp:
                    continue
                work.setdefault(idate, []).append((s, DATA_START_ROW + k))

    dates_to_process = sorted(work.keys(), reverse=True)   # 与 Excel 自上而下的顺序一致
    print("开始写入...")
    log(f'共需处理 {len(dates_to_process)} 个交易日')

    def save_books():
        for book in output_xl_l:
            if book is None:
                continue
            try:
                book.save()
            except Exception:
                pass

    def flush_all(save=False):
        total = sum(buf.flush() for buf in buffers.values())
        if total:
            log(f'已写回 Excel {total} 行')
        if save:
            log('正在保存文件…')
            save_books()
            log('文件已保存')

    # ---------- 主循环：一天一个原始文件，全部结果先缓存在内存 ----------
    processed = 0
    for idate in dates_to_process:
        file_name, pp = date_filename_pp[idate]
        log(f'正在记录 {idate.strftime("%Y-%m-%d")}（{file_name}）')

        raw_tables, is_daily_report = read_raw_day(file_name, pp)
        date_head = [idate.year, idate.month, idate.strftime('%Y-%m-%d')]

        payload_cache = {}
        for s, row_no in work[idate]:
            if s not in payload_cache:
                orda = raw_tables.get(s)
                if orda is None:
                    payload_cache[s] = None
                else:
                    payload_cache[s] = build_payloads(clean_raw(orda, is_daily_report))
            payload = payload_cache[s]
            if payload is None:
                continue
            prod_rows, inst_rows = payload

            buf = buffers[s]
            # 日期(A:C) 与数据(D:CO / D:BD) 合并成一次写入
            for u, name in enumerate(prod_excl):
                buf.add_row(name, row_no, date_head + prod_rows[u])
            for u, name in enumerate(inst_excl):
                buf.add_row(name, row_no, date_head + inst_rows[u])

        processed += 1
        if FLUSH_EVERY_N_DAYS and processed % FLUSH_EVERY_N_DAYS == 0:
            flush_all(save=True)

    # ---------- 收尾：整块写回 → 统一重算 → 保存 ----------
    log('正在写回 Excel…')
    flush_all(save=False)

    if RECALC_AT_END:
        log('正在统一重算公式…')
        for app in apps:
            try:
                app.calculate()
            except Exception:
                pass
        log('公式重算完成')

    log('正在保存文件…')
    save_books()
    log('文件已保存')

# 将三个结果文件复制到对应的目标文件夹
file_copy_map = {
    file_name_net:  copy_targets['净买入'],
    file_name_pur:  copy_targets['买入'],
    file_name_sell: copy_targets['卖出'],
}

for src_file, dst_folder in file_copy_map.items():
    if src_file and os.path.exists(src_file):
        shutil.copy2(src_file, dst_folder)
        log(f'已复制 {os.path.basename(src_file)} → {dst_folder}')

log('全部完成！')
