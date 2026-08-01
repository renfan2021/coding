import xlwings as xw
import time
import os
import shutil
import pandas as pd
import numpy as np

from datetime import datetime
from datetime import timedelta
import calendar
# tdc = 989+393 #20221219是20190102以来第989个交易日，393为日度数据开始

############################################
# 现券数据库更新
# 240109 改用Categorical函数处理按类别排序（原为reorder_categories函数）

t0 = time.time()
tdu = time.time() - t0
print('')
print('%02d 程序启动...' % tdu )

# 获取脚本所在目录，确保相对路径正确
script_dir = os.path.dirname(os.path.abspath(__file__))
os.chdir(script_dir)  # 切换工作目录到脚本所在位置

road = r'./新增数据'
dirs = os.listdir('.')
dirs2 = os.listdir(road)

start_date = '20260727'
end_date = start_date                   #开始和结束日期中间可以间隔多天，但是两头的数值必须保证是实际存在的交易日，否则找不到
# end_date = '20260417'
file_name = '【完整版】现券市场交易情况汇总跟踪--更新至20260727.xlsx'

# Wind新数据中的机构名称（按Wind数据顺序）
inst = ['大型银行','中小型银行','证券公司','保险公司','基金公司及产品','货币市场基金','理财子公司及理财类产品','其他']
prod = ['国债-新债','国债-老债','政策性金融债-新债','政策性金融债-老债','中期票据','短期/超短期融资券','企业债','地方政府债','同业存单','资产支持证券','其他']
matr = ['≦1Y','1-3Y','3-5Y','5-7Y','7-10Y','10-15Y','15-20Y','20-30Y','>30Y','合计']

prodnew = ['国债','政策性金融债','地方政府债','同业存单','中期票据','短期/超短期融资券','企业债','其他','资产支持证券','期限合计']
matrnew = ['≦1Y','1-3Y','3-5Y','5-7Y','7-10Y','超长期限','合计']
matr_credit = ['合计','≦1Y','1-3Y','3-5Y']
matr_LGDebt = ['合计','≦5Y','5-10Y','10-20Y','30Y及以上']

# Excel表格中的机构顺序（用于排序和写入）
# 券种sheet顺序：大型银行、中小型银行、证券公司、保险公司、基金公司及产品、理财类产品、境外机构(占位)、其他、货币基金
instsort = ['大型银行','中小型银行','证券公司','保险公司','基金公司及产品','理财子公司及理财类产品','其他','货币市场基金']
# prodsort = ['国债','政策性金融债','地方政府债','中期票据','短期/超短期融资券','企业债','同业存单']
matrsort = ['合计','≦1Y','1-3Y','3-5Y','5-7Y','7-10Y','超长期限']

# 更新后的Excel sheet名称（8个机构）
inst_excl = ['分机构--大型银行','分机构--中小型银行','分机构--券商','分机构--保险','分机构--基金','分机构--理财','分机构--其他','分机构--货币基金']
prod_excl = ['国债','政金债','地方政府债','同业存单','中票','短融超短融','企业债','其他','ABS']
prod_excl2 = ['国债','政金债','同业存单','其他','中票','短融超短融','地方政府债','企业债','ABS']  #汇总表顺序

# 更新后的机构映射（8个机构）
inst_to = {'大型银行':'C6:N15','中小型银行':'C16:N25','证券公司':'C26:N35','保险公司':'C36:N45','基金公司及产品':'C46:N55',
    '理财子公司及理财类产品':'C56:N65','其他':'C66:N75','货币市场基金':'C76:N85'}

dtnm, date, dtpp, year, month = [], [], [], [], []
for i in range(len(dirs2)):
    if(dirs2[i][0:9]=="现券成交分机构统计"):
        dtnm.append(dirs2[i])
        dtpp.append(dirs2[i][9:17])
        date.append(str(int(dirs2[i][9:13]))+"/"+str(int(dirs2[i][13:15]))+"/"+str(int(dirs2[i][15:17])))
        year.append(int(dirs2[i][9:13]))
        month.append(int(dirs2[i][13:15]))
dtpp = np.array(dtpp) #用于扔进numpy对应下标

def is_book_open(app, path):
    """判断某个文件是否已在该Excel实例中打开"""
    path = os.path.normcase(os.path.abspath(path))
    for bk in app.books:
        try:
            if os.path.normcase(bk.fullname) == path:
                return True
        except Exception:
            continue
    return False

def open_book_no_prompt(app, path):
    """打开工作簿并自动更新外部链接，屏蔽"更新链接/只读/修复"等对话框
    这些对话框是模态的，一旦弹出会让COM调用无限期挂起（表现为程序卡住不动）
    文件若已打开则直接接管，不重复打开"""
    path = os.path.abspath(path)
    for bk in app.books:
        try:
            if os.path.normcase(bk.fullname) == os.path.normcase(path):
                return bk
        except Exception:
            continue
    prev_alerts = app.api.DisplayAlerts
    prev_ask_links = app.api.AskToUpdateLinks
    app.api.DisplayAlerts = False       # 屏蔽弹窗，Excel按默认选项处理
    app.api.AskToUpdateLinks = False    # 不询问是否更新链接
    try:
        # 位置参数：Filename, UpdateLinks(3 = xlUpdateLinksAlways，等同于手动点"更新")
        wb = app.api.Workbooks.Open(path, 3)
    finally:
        app.api.DisplayAlerts = prev_alerts
        app.api.AskToUpdateLinks = prev_ask_links
    return app.books[wb.Name]

tdu = time.time() - t0
print('%02d 正在打开待更新《汇总跟踪》文件...' % tdu )

# 先取得（或启动）Excel实例，Excel保持可见，万一真弹框也能看见并手动处理
if xw.apps.count == 0:
    app = xw.App(visible=True, add_book=False)
else:
    app = xw.apps.active
app.visible = True

output_xl = open_book_no_prompt(app, os.path.join(script_dir, file_name))

if output_xl.api.ReadOnly:
    raise RuntimeError('《汇总跟踪》文件被以只读方式打开（可能被其他Excel进程占用），'
                       '请关闭所有Excel进程并删除目录下的 ~$ 临时文件后重试')

# 关闭Excel自动计算以提升性能
app = output_xl.app
app.calculation = 'manual'          # 设置为手动计算
app.screen_updating = False         # 关闭屏幕刷新（进一步提升速度）

tdu = time.time() - t0
print('%02d 《汇总跟踪》文件已打开，已关闭自动计算' % tdu )

trddays_wind = output_xl.sheets['交易日'].range("A2:A499").value    #2023年底以前的交易日
ltrddays_wind = np.array([kkk.strftime('%Y/%m/%d') for kkk in trddays_wind])
trddays_wind = np.array(trddays_wind)

def get_date(dt):
    year,month,day = dt[0:4],dt[4:6],dt[6:8]
    return year+'/'+month+'/'+day
def get_trd_idx(dt):  #需要标准化的输入流，否则找不到，比如0103
    return np.where(ltrddays_wind==dt)[0][0] + 1
def get_near_trd(dt):
    comp = []
    for t in trddays_wind:
        comp.append((t-datetime.strptime(dt,'%Y/%m/%d')).days)
    return trddays_wind[comp.index(max([x for x in comp if x < 0]))]

def unwind_get_diff(stdt,eddt):  #数据反正从23年开始更新，这里不考虑决算日的问题了，结果与get_tday_difcount()一致
    if((stdt[0:4]=='2022') & (eddt[0:4]=='2023')):
        flag = 1
    else:
        flag = 0
    stdt = get_near_trd(stdt).strftime('%Y/%m/%d')
    eddt = get_near_trd(eddt).strftime('%Y/%m/%d')
    return get_trd_idx(stdt) - get_trd_idx(eddt) - flag   # 还是考虑下吧。。

def unwind_tday_offset(k,dt):      #程序只用过一次，默认周期是周了
    dt = datetime.strptime(dt,'%Y/%m/%d')
    ofs_dt,comp =  dt + timedelta(days = 7*k),[]
    for t in trddays_wind:
        comp.append((t-ofs_dt).days)
    return trddays_wind[comp.index(max([x for x in comp if x < 0]))]

baselinedt = output_xl.sheets[prod_excl[0]].range("C701").value    #判断有无是否需要插行以及插到哪里
edidx = unwind_get_diff(baselinedt.strftime("%Y/%m/%d"),date[np.where(dtpp==end_date)[0][0]])
stidx = unwind_get_diff(baselinedt.strftime("%Y/%m/%d"),date[np.where(dtpp==start_date)[0][0]])
#判断黏贴至范围
if(edidx > 0):    
    sttrg,edtrg = 701, 701 + np.where(dtpp==end_date)[0][0] - np.where(dtpp==start_date)[0][0]
else:
    sttrg,edtrg = 701 - stidx,701 - edidx

if(edidx > 0):
    for i in range(0,9):
        sht = output_xl.sheets[prod_excl[i]]
        for j in range(0,edidx):
            sht.api.Rows(701).Insert()
            sht.api.Rows(702).Copy(sht.api.Rows(701))
    for i in range(0,8):  # 机构数量从13改为8
        sht = output_xl.sheets[inst_excl[i]]
        for j in range(0,edidx):
            sht.api.Rows(701).Insert()
            sht.api.Rows(702).Copy(sht.api.Rows(701))

tdu = time.time() - t0
print('%02d 遍历交易日文件…' % tdu )

for i in range(np.where(dtpp==start_date)[0][0], np.where(dtpp==end_date)[0][0]+1):
    tdc = sttrg + unwind_get_diff(date[i],date[np.where(dtpp==end_date)[0][0]])  #获得相对引用位置
    if(edidx <= 0):tdc = edtrg+unwind_get_diff(date[i],date[np.where(dtpp==end_date)[0][0]])
    # if(year[i]>=2023): tdc = tdc - 1  #20221231决算日被wind算作交易日了

    orda = pd.read_excel(road+"\\"+dtnm[i],sheet_name="机构净买入债券成交金额统计表")  #不指定也可以，会默认打开第一张表-即净买入
    orda.replace(to_replace="--",value = 0, inplace= True)
    orda.ffill(axis=0, inplace=True) 
    orda.dropna(inplace=True)
    orda.rename(columns={'Unnamed: 0':'机构名称','Unnamed: 1':'期限','Unnamed: 2':'国债-新债','Unnamed: 3':'国债-老债','Unnamed: 4':'政策性金融债-新债','Unnamed: 5':'政策性金融债-老债','Unnamed: 6':'中期票据',
        'Unnamed: 7':'短期/超短期融资券','Unnamed: 8':'企业债','Unnamed: 9':'地方政府债','Unnamed: 10':'同业存单','Unnamed: 11':'资产支持证券','Unnamed: 12':'其他','Unnamed: 13':'期限合计'},inplace=True)
    orda = orda.iloc[1:]
    orda.set_index(['机构名称','期限'],inplace = True)

    #合并利率新老债
    for j in orda.columns[:]:  
        orda[j] = pd.to_numeric(orda[j])
    orda['国债']=orda.apply(lambda x:x['国债-新债']+x['国债-老债'], axis=1) #上下两种表达等价
    orda['政策性金融债']=orda['政策性金融债-新债']+orda['政策性金融债-老债']
    orda.drop(['国债-新债','国债-老债','政策性金融债-新债','政策性金融债-老债'],axis = 1, inplace = True)

    #合并超长期限
    orda = orda.reset_index(['期限'])
    orda2 = orda.copy(deep = True)  #需要开辟新的内存空间

    orda.loc[orda['期限']=='>30Y'] = orda.loc[orda['期限']=='10-15Y']+orda.loc[orda['期限']=='15-20Y']+orda.loc[orda['期限']=='20-30Y']+orda.loc[orda['期限']=='>30Y']
    orda.replace(to_replace="10-15Y15-20Y20-30Y>30Y",value = '超长期限', inplace= True)

    orda = orda.reset_index(['机构名称'])  #为了避免删行时候合并index全部删除
    orda.drop(orda[(orda['期限']=='10-15Y')|(orda['期限']=='15-20Y')|(orda['期限']=='20-30Y')].index, inplace = True)

    #针对地方债的新排序
    orda2.loc[orda2['期限']=='20-30Y'] = orda2.loc[orda2['期限']=='20-30Y']+orda2.loc[orda2['期限']=='>30Y']
    orda2.loc[orda2['期限']=='15-20Y'] = orda2.loc[orda2['期限']=='10-15Y']+orda2.loc[orda2['期限']=='15-20Y']
    orda2.loc[orda2['期限']=='7-10Y'] = orda2.loc[orda2['期限']=='5-7Y']+orda2.loc[orda2['期限']=='7-10Y']
    orda2.loc[orda2['期限']=='3-5Y'] = orda2.loc[orda2['期限']=='≦1Y']+orda2.loc[orda2['期限']=='1-3Y']+orda2.loc[orda2['期限']=='3-5Y']
    orda2.replace(to_replace="≦1Y1-3Y3-5Y",value = '≦5Y', inplace= True)
    orda2.replace(to_replace="5-7Y7-10Y",value = '5-10Y', inplace= True)
    orda2.replace(to_replace="10-15Y15-20Y",value = '10-20Y', inplace= True)
    orda2.replace(to_replace="20-30Y>30Y",value = '30Y及以上', inplace= True)
    orda2 = orda2.reset_index(['机构名称'])  #为了避免删行时候合并index全部删除
    orda2.drop(orda2[(orda2['期限']=='≦1Y')|(orda2['期限']=='1-3Y')|(orda2['期限']=='5-7Y')|(orda2['期限']=='10-15Y')|(orda2['期限']=='>30Y')].index, inplace = True)

    #拆成三字段单行便于换指定格式，这个是拆散形式的元表，上传SQL也可以上传这个表，加个日期戳将成为绝杀
    orda_split = pd.melt(orda,id_vars=['机构名称','期限'],var_name = '券种', value_name='净买入规模') 
    orda_split = orda_split[orda_split['机构名称'].isin(inst)]   

    orda_split2 = pd.melt(orda2,id_vars=['机构名称','期限'],var_name = '券种', value_name='净买入规模') 
    orda_split2 = orda_split2[orda_split2['机构名称'].isin(inst)]   

    #定义输入区域，初始化日期
    daterange = "A"+str(tdc)+":C"+str(tdc)
    prodrange = "D"+str(tdc)+":BN"+str(tdc)  # 9列×7组=63列，D到BN
    instrange = "D"+str(tdc)+":AM"+str(tdc)
    for p in range(0,9):
        output_xl.sheets[prod_excl[p]].range(daterange).value = [year[i],month[i],date[i]]
    for p in range(0,8):  # 机构数量从12改为8
        output_xl.sheets[inst_excl[p]].range(daterange).value = [year[i],month[i],date[i]]

    #导入数据——券种-期限部分
    prod_datalist = []
    n_inst = len(instsort)  # 机构数量：8
    n_matr = len(matrsort)  # 期限数量：7
    
    for p in range(0,9):
        qz = orda_split[orda_split['券种'] == prodnew[p]].copy()

        #转成cat格式然后自定义排序
        qz['机构名称'] = pd.Categorical(qz['机构名称'], categories=instsort, ordered=True)
        qz['期限'] = pd.Categorical(qz['期限'], categories=matrsort, ordered=True)
        qz.sort_values( by=['期限', '机构名称'], axis=0, inplace = True)

        cache = np.array(qz['净买入规模'])
        
        # 新顺序：大型银行(0)、中小型银行(1)、证券公司(2)、保险公司(3)、基金(4)、理财(5)、境外机构(6-占位)、其他(7)、货币基金(8)
        # 8个机构数据，需要在第6位（理财后面）插入境外机构占位0
        # 每组9列，共7组。从后往前插入，避免索引偏移问题
        for t in range(n_matr - 1, -1, -1):  # 从最后一组往前插入
            insert_pos = 6 + n_inst * t  # 每组n_inst个机构，在第6位后插入
            if insert_pos <= len(cache):
                cache = np.insert(cache, insert_pos, 0)
        prod_datalist.append(cache)

    for p in range(0,9):
        output_xl.sheets[prod_excl[p]].range(prodrange).value = prod_datalist[p]

    #导入数据——机构-期限部分（8个机构）
    inst_datalist = []
    for p in range(0,8):  # 机构数量从12改为8
        qz = orda_split[(orda_split['机构名称']==instsort[p]) & (orda_split['券种']==prodnew[0])].copy()
        qz['期限'] = pd.Categorical(qz['期限'], categories=matrsort, ordered=True)
        qz.sort_values( by=['期限'], axis=0, inplace = True)
        cachegz = np.array(qz['净买入规模'])

        qz = orda_split[(orda_split['机构名称']==instsort[p]) & (orda_split['券种']==prodnew[1])].copy()
        qz['期限'] = pd.Categorical(qz['期限'], categories=matrsort, ordered=True)
        qz.sort_values( by=['期限'], axis=0, inplace = True)
        cachezjz = np.array(qz['净买入规模'])

        #中票汇总
        qz = orda_split[(orda_split['机构名称']==instsort[p]) & (orda_split['券种']==prodnew[4])].copy()
        qz['期限'] = pd.Categorical(qz['期限'], categories=matrsort, ordered=True)
        qz.sort_values( by=['期限'], axis=0, inplace = True)
        cachezp = np.array(qz['净买入规模'])

        qz = orda_split[(orda_split['机构名称']==instsort[p]) & (orda_split['券种']==prodnew[5])].copy()
        qz['期限'] = pd.Categorical(qz['期限'], categories=matrsort, ordered=True)
        qz.sort_values( by=['期限'], axis=0, inplace = True)
        cachedr = np.array(qz['净买入规模'])

        qz = orda_split[(orda_split['机构名称']==instsort[p]) & (orda_split['券种']==prodnew[6])].copy()
        qz['期限'] = pd.Categorical(qz['期限'], categories=matrsort, ordered=True)
        qz.sort_values( by=['期限'], axis=0, inplace = True)
        cacheqyz = np.array(qz['净买入规模'])

        #地方债汇总
        qz = orda_split2[(orda_split2['机构名称']==instsort[p]) & (orda_split2['券种']==prodnew[2])].copy()
        qz['期限'] = pd.Categorical(qz['期限'], categories=matr_LGDebt, ordered=True)
        qz.sort_values( by=['期限'], axis=0, inplace = True)
        cachedfz = np.array(qz['净买入规模'])

        #加总数据
        qz = orda_split2[(orda_split2['机构名称']==instsort[p]) & (orda_split2['期限']=='合计')].copy()
        qz['券种'] = pd.Categorical(qz['券种'], categories=prodnew, ordered=True)
        qz.sort_values( by=['券种'], axis=0, inplace = True)
        cachehz = np.array(qz['净买入规模'])

        space=[0]
        cachexyz = cachezp + cachedr + cacheqyz
        res = np.concatenate([cachegz,space,cachezjz,space,cachexyz[0:4],space,cachedfz,space,cachehz[0:9]])
        
        inst_datalist.append(res)
    
    for p in range(0,8):  # 机构数量从12改为8
        output_xl.sheets[inst_excl[p]].range(instrange).value = inst_datalist[p]

tdu = time.time() - t0
print('%02d 《券种-期限》表与《机构-期限》表已处理完成' % tdu )

############################################
#数据全部录入完毕后一次性生成汇总表

#相对引用位置一定是锁定的，只要Wind维护的交易日期不出错，当然这增加了本程序的外部风险
rgix = [kkk for kkk in range(701,710)]                          # 《target表》写入行号
last_week_endlist, last_week_startlist, weekend_idx, divw= [], [], [], []
stt_idx = datetime.strptime('2024/12/29',"%Y/%m/%d")

for itr in range(1,4):
    tmp = unwind_tday_offset(-itr, date[np.where(dtpp==end_date)[0][0]])
    tmp_end = tmp + timedelta(days = 6 - tmp.weekday())  #周一weekday是0
    tmp_start = tmp - timedelta(days =  tmp.weekday())
    tmp_end = tmp_end.strftime("%Y/%m/%d")
    tmp_start = tmp_start.strftime("%Y/%m/%d")
    last_week_endlist.append(tmp_end) 
    last_week_startlist.append(tmp_start) 
    tmp_end = datetime.strptime(tmp_end,"%Y/%m/%d")
    weekend_idx.append(int((stt_idx - tmp_end).days/7 + 78))
for itr in range(0,3):
    wtrdd = unwind_get_diff(last_week_startlist[itr], last_week_endlist[itr])
    if((last_week_startlist[itr][0:4]=='2022') & (last_week_endlist[itr][0:4]=='2023')):  #221231决算日去除
        wtrdd = wtrdd - 1
    divw.append(wtrdd)

#获取两个月末日期及编号
year = datetime.strptime(date[np.where(dtpp==end_date)[0][0]],'%Y/%m/%d').year
month = datetime.strptime(date[np.where(dtpp==end_date)[0][0]],'%Y/%m/%d').month
this_firstday = datetime(year,month,1).date()
last_monthend = this_firstday - timedelta(days=1)
last_firstday = datetime(last_monthend.year,last_monthend.month,1).date()
two_monthend = last_firstday - timedelta(days=1)
two_firstday  = datetime(two_monthend.year,two_monthend.month,1).date()

last_monthend_idx = (2024 - last_monthend.year)*12 + (12-last_monthend.month) + 4
two_monthend_idx = last_monthend_idx + 1

div1 = unwind_get_diff(last_firstday.strftime("%Y/%m/%d"), last_monthend.strftime("%Y/%m/%d"))
div2 = unwind_get_diff(two_firstday.strftime("%Y/%m/%d"), two_monthend.strftime("%Y/%m/%d"))

tdu = time.time() - t0
print('%02d 《汇总》表已处理完成' % tdu )

############################################
# 附加任务：如果文件名不含"完整版"，则复制Wind数据到日度数据图片sheet
if "完整版" not in file_name:
    tdu = time.time() - t0
    print('%02d 正在复制Wind数据到日度数据图片sheet...' % tdu )
    
    # 读取最新一天的Wind数据文件的C5:D84
    latest_wind_file = road + "\\" + dtnm[np.where(dtpp==end_date)[0][0]]
    wind_df = pd.read_excel(latest_wind_file, sheet_name=0, header=None, usecols="C:D", skiprows=4, nrows=80)
    
    # 将"--"替换为空值
    wind_df.replace(to_replace="--", value=None, inplace=True)
    
    # 取消隐藏目标sheet
    target_sheet = output_xl.sheets['2-日度数据图片 (改) ']
    target_sheet.api.Visible = -1  # -1 表示 xlSheetVisible
    
    # 粘贴数据到AM2:AN81
    target_sheet.range("AM2:AN81").value = wind_df.values
    
    tdu = time.time() - t0
    print('%02d Wind数据已复制到日度数据图片sheet' % tdu )

# 恢复Excel自动计算和屏幕刷新，保存主文件
app.screen_updating = True          # 恢复屏幕刷新
app.calculation = 'automatic'       # 恢复自动计算

tdu = time.time() - t0
print('%02d 正在重新计算公式并保存...' % tdu )

#output_file = '现券市场交易情况汇总跟踪--更新至{}.xlsx'.format(end_date)
#output_xl.save(output_file)
# 注意：此处日度数据图片sheet仍保持可见，桌面副本要的就是这一版；主文件随后隐藏该sheet再存一次
output_xl.save()

tdu = time.time() - t0
print('%02d 主文件保存完毕。' % tdu )

############################################
# 附加任务：如果文件名不含"完整版"，则复制一份到桌面（固定文件名，重名直接替换）
# 桌面副本保留可见的"2-日度数据图片 (改) "sheet，主文件仍按原样隐藏该sheet
if "完整版" not in file_name:
    desktop_copy_path = r'D:\Desktop\现券市场交易情况汇总跟踪--更新至.xlsx'
    src_main_path = os.path.join(script_dir, file_name)
    shutil.copy2(src_main_path, desktop_copy_path)  # copy2会直接覆盖同名文件

    tdu = time.time() - t0
    print('%02d 最终文件已复制到桌面（日度数据图片sheet可见）：%s' % (tdu, desktop_copy_path))

    # 主文件重新隐藏日度数据图片sheet后再保存一次
    target_sheet = output_xl.sheets['2-日度数据图片 (改) ']
    target_sheet.api.Visible = 0  # 0 表示 xlSheetHidden
    output_xl.save()

    tdu = time.time() - t0
    print('%02d 主文件已隐藏日度数据图片sheet并重新保存。' % tdu )

############################################
# 附加任务：如果文件名含"完整版"，则复制一份到邮箱附件文件夹
if "完整版" in file_name:
    full_copy_dir = r'D:\Desktop\邮箱附件\现券完整版'
    full_copy_path = os.path.join(full_copy_dir, file_name)
    src_full_path = os.path.join(script_dir, file_name)
    shutil.copy2(src_full_path, full_copy_path)
    
    tdu = time.time() - t0
    print('%02d 完整版文件已复制到：%s' % (tdu, full_copy_dir))

############################################
# 附加任务：如果文件名含"完整版"，则导出指定sheet的快照（公式转数值，保留格式）
if "完整版" in file_name:
    snapshot_sheet_name = '分机构净买入国债+政金债（24年以来）'
    
    tdu = time.time() - t0
    print('%02d 正在生成「%s」快照...' % (tdu, snapshot_sheet_name))
    
    file_base = os.path.splitext(file_name)[0]
    file_ext = os.path.splitext(file_name)[1]
    snapshot_name = file_base + "-快照-国债政金债" + file_ext
    snapshot_gzjz_dir = r'D:\Desktop\邮箱附件\林悦 openclaw'
    snapshot_path = os.path.join(snapshot_gzjz_dir, snapshot_name)
    
    src_sht = output_xl.sheets[snapshot_sheet_name]
    src_sht.api.Copy()  # 通过COM API调用，无参数时复制单个sheet到新工作簿
    
    new_wb = app.books.active
    
    # 删除多余的sheet，只保留目标sheet
    sheets_to_del = [s.name for s in new_wb.sheets if s.name != new_wb.sheets[0].name]
    for sn in sheets_to_del:
        new_wb.sheets[sn].delete()
    
    new_sht = new_wb.sheets[0]
    used_range = new_sht.used_range
    if used_range is not None:
        used_range.value = used_range.value
    app.api.CutCopyMode = False
    
    new_wb.save(snapshot_path)
    new_wb.close()
    
    tdu = time.time() - t0
    print('%02d 快照已生成：%s' % (tdu, snapshot_name))

############################################
# 附加任务：如果文件名含"完整版"，则滚动更新《每日现券点评》的"大行"sheet
# 先把原C14:D23（上一交易日）挪到C2:D11，再把新增数据文件的C5:D14写入C14:D23，均只粘贴数值
if "完整版" in file_name:
    review_path = r'D:\Desktop\每日现券点评.xlsx'
    review_sheet_name = '大行'

    tdu = time.time() - t0
    print('%02d 正在更新《每日现券点评》的「%s」sheet...' % (tdu, review_sheet_name))

    def to_number(v):  # 只保留数字，"--"、空值、文本一律置空
        try:
            v = float(v)
        except (TypeError, ValueError):
            return None
        return None if np.isnan(v) else v

    # 读取最新一天的Wind数据文件的C5:D14
    latest_wind_file = road + "\\" + dtnm[np.where(dtpp==end_date)[0][0]]
    wind_df = pd.read_excel(latest_wind_file, sheet_name=0, header=None, usecols="C:D", skiprows=4, nrows=10)
    new_values = [[to_number(v) for v in row] for row in wind_df.values.tolist()]

    # 判断《每日现券点评》是否本来就开着，只有本程序打开的才在处理完后关闭
    review_opened = is_book_open(app, review_path)

    # 打开时自动更新外部链接并屏蔽弹窗，免去手动点"更新"
    review_xl = open_book_no_prompt(app, review_path)
    review_sht = review_xl.sheets[review_sheet_name]

    # 第一步：原C14:D23 -> C2:D11
    old_values = review_sht.range("C14:D23").value
    review_sht.range("C2:D11").value = [[to_number(v) for v in row] for row in old_values]

    # 第二步：新增数据文件的C5:D14 -> C14:D23
    review_sht.range("C14:D23").value = new_values

    review_xl.save()
    if not review_opened:
        review_xl.close()

    tdu = time.time() - t0
    print('%02d 《每日现券点评》「%s」sheet已更新' % (tdu, review_sheet_name))

############################################
# 附加任务：如果文件名不含"完整版"，则生成快照版文件（公式转数值，保留格式）
if "完整版" not in file_name:
    
    # 再次关闭自动计算和屏幕刷新，提升快照生成速度
    app.calculation = 'manual'
    app.screen_updating = False
    
    tdu = time.time() - t0
    print('%02d 已关闭自动计算，开始生成快照...' % tdu )
    
    # 获取原文件名（不含扩展名）
    file_base = os.path.splitext(file_name)[0]
    file_ext = os.path.splitext(file_name)[1]
    
    # 任务1：生成快照版文件（公式转数值）
    output_dir = os.path.join(script_dir, '其他输出文件')
    snapshot_name = file_base + "-快照" + file_ext
    snapshot_kz_dir = r'D:\Desktop\邮箱附件\现券快照'
    snapshot_path = os.path.join(snapshot_kz_dir, snapshot_name)
    
    tdu = time.time() - t0
    print('%02d 正在生成快照版文件（公式转数值）...' % tdu )
    
    # 遍历所有sheet，将公式转换为数值（复制粘贴为值）
    for sht in output_xl.sheets:
        used_range = sht.used_range
        if used_range is not None:
            # 复制整个使用区域，然后粘贴为值
            used_range.copy()
            used_range.paste(paste='values')
    
    # 清除剪贴板
    output_xl.app.api.CutCopyMode = False
    
    # 删除所有隐藏的sheet
    # 先收集隐藏sheet的名称，再删除（避免遍历时修改集合）
    hidden_sheets = [sht.name for sht in output_xl.sheets if sht.api.Visible != -1]  # -1 表示 xlSheetVisible
    for sheet_name in hidden_sheets:
        output_xl.sheets[sheet_name].delete()
    
    # 另存为快照文件
    output_xl.save(snapshot_path)
    
    tdu = time.time() - t0
    print('%02d 快照版文件已生成：%s' % (tdu, snapshot_name) )
    
    # 任务2：将快照数据填入模板，生成带日期的副本
    tdu = time.time() - t0
    print('%02d 正在将快照数据填入模板文件...' % tdu )
    
    template_name = '现券市场交易情况汇总跟踪--模板.xlsx'
    template_path = os.path.join(output_dir, template_name)
    template_output_name = '现券市场交易情况汇总跟踪--{}.xlsx'.format(end_date)
    template_yjj_dir = r'D:\Desktop\邮箱附件\晏建军'
    template_output_path = os.path.join(template_yjj_dir, template_output_name)
    
    template_xl = open_book_no_prompt(app, template_path)
    
    sheets_to_keep = ['国债', '政金债', '地方政府债', '中票', '短融超短融', '企业债', '同业存单', '其他', 'ABS']
    
    for sht_name in sheets_to_keep:
        src_sht = output_xl.sheets[sht_name]
        dst_sht = template_xl.sheets[sht_name]
        
        src_last_row = src_sht.used_range.last_cell.row
        if src_last_row >= 701:
            src_range = src_sht.range("A701:BN{}".format(src_last_row))
            data = src_range.value
            
            num_rows = src_last_row - 701 + 1
            dst_range = dst_sht.range("A2:BN{}".format(2 + num_rows - 1))
            dst_range.value = data
    
    template_xl.save(template_output_path)
    template_xl.close()
    
    tdu = time.time() - t0
    print('%02d 模板副本已生成：%s' % (tdu, template_output_name) )
    
    # 任务3：生成快照1版文件（只保留指定sheet）
    snapshot1_name = file_base + "-快照1" + file_ext
    snapshot1_dir = r'D:\Desktop\邮箱附件\tkfyanglf17'
    snapshot1_path = os.path.join(snapshot1_dir, snapshot1_name)
    
    tdu = time.time() - t0
    print('%02d 正在生成快照1版文件...' % tdu )
    
    # 需要保留的sheet名称列表
    sheets_to_keep = ['国债', '政金债', '地方政府债', '中票', '短融超短融', '企业债', '同业存单', '其他', 'ABS']
    
    # 获取所有sheet名称（需要倒序删除，避免索引问题）
    all_sheets = [sht.name for sht in output_xl.sheets]
    
    # 删除不在保留列表中的sheet
    for sheet_name in all_sheets:
        if sheet_name not in sheets_to_keep:
            output_xl.sheets[sheet_name].delete()
    
    # 另存为快照1文件
    output_xl.save(snapshot1_path)
    
    tdu = time.time() - t0
    print('%02d 快照1版文件已生成：%s' % (tdu, snapshot1_name) )
    
    # 恢复自动计算和屏幕刷新
    app.screen_updating = True
    app.calculation = 'automatic'
    
    # 关闭工作簿（不再保存原文件，因为已经被修改了）
    output_xl.close()
    
    tdu = time.time() - t0
    print('%02d 快照生成完毕，已恢复自动计算。' % tdu )

############################################
# 清理邮箱附件文件夹：每个文件夹只保留最新的一个文件
cleanup_dirs = [
    r'D:\Desktop\邮箱附件\tkfyanglf17',
    r'D:\Desktop\邮箱附件\林悦 openclaw',
    r'D:\Desktop\邮箱附件\现券快照',
    r'D:\Desktop\邮箱附件\现券完整版',
    r'D:\Desktop\邮箱附件\晏建军',
]

for folder in cleanup_dirs:
    if not os.path.exists(folder):
        continue
    files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
    if len(files) <= 1:
        continue
    files_with_ctime = [(f, os.path.getctime(os.path.join(folder, f))) for f in files]
    files_with_ctime.sort(key=lambda x: x[1], reverse=True)
    for f, _ in files_with_ctime[1:]:
        os.remove(os.path.join(folder, f))
        print('  已删除旧文件: %s' % os.path.join(folder, f))

tdu = time.time() - t0
print('%02d 邮箱附件文件夹已清理完毕。' % tdu )

tdu = time.time() - t0
print('%02d 程序运行完毕。' % tdu )


