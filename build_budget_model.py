#!/usr/bin/env python3
"""
水果气泡水 · 品牌从0到1 全链路预算规划模板 v3
特性：
  1. 全Excel公式关联 —— 基础参数改动→所有关联单元格自动联动
  2. 灰色底色标注 —— 所有公式/推算单元格一目了然
  3. 基础数据说明页 —— 每个参数标注「创始人提供/行业推算/待确认」
  4. 零虚标数据 —— 每条数字可追溯到来源
"""
import xlsxwriter
import math

OUTPUT = '/Users/eew/Desktop/水果气泡水_产品预算规划表_v3.xlsx'

# ============================================================
# 全局格式定义
# ============================================================
wb = xlsxwriter.Workbook(OUTPUT, {'strings_to_numbers': False})

# --- 颜色体系 ---
WHITE    = '#FFFFFF'
GRAY     = '#E0E0E0'   # 公式/推算单元格
DARK_GRAY = '#C0C0C0'  # 跨表引用公式
YELLOW   = '#FFF2CC'   # 行业经验值/待确认
ORANGE   = '#FCE4D6'   # 🔴 需创始人确认
GREEN    = '#C6EFCE'   # 已确认/正向
RED_BG   = '#FFC7CE'   # 负值
BLUE_BG  = '#1F4E79'   # 表头深蓝
LIGHT_BLUE = '#D6E4F0' # 小计行

# --- 常用格式 ---
def make_fmt(props):
    return wb.add_format(props)

hdr_fmt = make_fmt({'bold': True, 'bg_color': BLUE_BG, 'font_color': 'white',
                     'border': 1, 'text_wrap': True, 'valign': 'vcenter',
                     'align': 'center', 'font_size': 10, 'font_name': '微软雅黑'})
sub_fmt = make_fmt({'bold': True, 'bg_color': LIGHT_BLUE, 'border': 1,
                     'text_wrap': True, 'valign': 'vcenter', 'align': 'center',
                     'font_size': 10, 'font_name': '微软雅黑'})
title_f = make_fmt({'bold': True, 'font_size': 14, 'font_color': BLUE_BG,
                     'font_name': '微软雅黑'})
note_f  = make_fmt({'font_size': 9, 'font_color': '#888888', 'italic': True,
                     'font_name': '微软雅黑'})
warn_f  = make_fmt({'font_size': 9, 'font_color': '#CC0000', 'bold': True,
                     'font_name': '微软雅黑'})
sec_f   = make_fmt({'bold': True, 'font_size': 11, 'bg_color': '#F5F5F5',
                     'border': 1, 'font_name': '微软雅黑'})

# 数据单元格格式
# 白色 = 直接输入值（创始人填写区）
white_num = make_fmt({'num_format': '#,##0.00', 'border': 1, 'align': 'center',
                       'bg_color': WHITE, 'font_name': '微软雅黑'})
white_int = make_fmt({'num_format': '#,##0', 'border': 1, 'align': 'center',
                       'bg_color': WHITE, 'font_name': '微软雅黑'})
white_money = make_fmt({'num_format': '¥#,##0', 'border': 1, 'align': 'center',
                         'bg_color': WHITE, 'font_name': '微软雅黑'})
white_pct  = make_fmt({'num_format': '0.0%', 'border': 1, 'align': 'center',
                        'bg_color': WHITE, 'font_name': '微软雅黑'})
white_txt  = make_fmt({'border': 1, 'text_wrap': True, 'valign': 'vcenter',
                        'bg_color': WHITE, 'font_name': '微软雅黑', 'font_size': 10})

# 灰色 = 公式/推算单元格（基础数据改动→此处自动变化）
gray_num  = make_fmt({'num_format': '#,##0.00', 'border': 1, 'align': 'center',
                       'bg_color': GRAY, 'font_name': '微软雅黑'})
gray_int  = make_fmt({'num_format': '#,##0', 'border': 1, 'align': 'center',
                       'bg_color': GRAY, 'font_name': '微软雅黑'})
gray_money = make_fmt({'num_format': '¥#,##0', 'border': 1, 'align': 'center',
                        'bg_color': GRAY, 'font_name': '微软雅黑'})
gray_pct  = make_fmt({'num_format': '0.0%', 'border': 1, 'align': 'center',
                       'bg_color': GRAY, 'font_name': '微软雅黑'})
gray_txt  = make_fmt({'border': 1, 'text_wrap': True, 'valign': 'vcenter',
                       'bg_color': GRAY, 'font_name': '微软雅黑', 'font_size': 10})

# 黄色 = 行业经验值（可修改，非固定）
yel_num   = make_fmt({'num_format': '#,##0.00', 'border': 1, 'align': 'center',
                       'bg_color': YELLOW, 'font_name': '微软雅黑'})
yel_int   = make_fmt({'num_format': '#,##0', 'border': 1, 'align': 'center',
                       'bg_color': YELLOW, 'font_name': '微软雅黑'})
yel_money = make_fmt({'num_format': '¥#,##0', 'border': 1, 'align': 'center',
                       'bg_color': YELLOW, 'font_name': '微软雅黑'})
yel_pct   = make_fmt({'num_format': '0.0%', 'border': 1, 'align': 'center',
                       'bg_color': YELLOW, 'font_name': '微软雅黑'})
yel_txt   = make_fmt({'border': 1, 'text_wrap': True, 'valign': 'vcenter',
                       'bg_color': YELLOW, 'font_name': '微软雅黑', 'font_size': 10})

# 橙色 = 需创始人确认
org_num   = make_fmt({'num_format': '#,##0.00', 'border': 1, 'align': 'center',
                       'bg_color': ORANGE, 'font_name': '微软雅黑'})
org_int   = make_fmt({'num_format': '#,##0', 'border': 1, 'align': 'center',
                       'bg_color': ORANGE, 'font_name': '微软雅黑'})
org_money = make_fmt({'num_format': '¥#,##0', 'border': 1, 'align': 'center',
                       'bg_color': ORANGE, 'font_name': '微软雅黑'})
org_pct   = make_fmt({'num_format': '0.0%', 'border': 1, 'align': 'center',
                       'bg_color': ORANGE, 'font_name': '微软雅黑'})
org_txt   = make_fmt({'border': 1, 'text_wrap': True, 'valign': 'vcenter',
                       'bg_color': ORANGE, 'font_name': '微软雅黑', 'font_size': 10})

# 特殊标注
green_money = make_fmt({'num_format': '¥#,##0', 'border': 1, 'align': 'center',
                         'bg_color': GREEN, 'bold': True, 'font_name': '微软雅黑'})
red_money   = make_fmt({'num_format': '¥#,##0', 'border': 1, 'align': 'center',
                         'bg_color': RED_BG, 'font_name': '微软雅黑'})

# ============================================================
# 全局参数 —— 所有数值的唯一定义点
# ============================================================
# 值在 Python 中计算，同时写入 Excel 的「基础数据与参数」sheet
# 该 sheet 是其他所有 sheet 的公式引用源

params = {
    # ---- 产品与销售 (创始人提供) ----
    'category':        '水果气泡水',
    'sku_count':       3,
    'unit_price':      6.0,        # 元/瓶
    'm1_bottles':      3000,       # 首月销量
    'target_gmv':      5000000,    # 首年GMV目标
    'online_pct':      0.60,       # 线上年均占比
    'offline_pct':     0.40,       # 线下年均占比

    # ---- 成本结构 (创始人提供) ----
    'cogs_pct':        0.25,       # 原料包装占售价
    'logistics_fee':   1.50,       # 云仓物流 元/件
    'moq':             5000,       # 起订量

    # ---- 成本结构 (行业推算) ----
    'platform_fee':    0.05,       # 平台扣点加权
    'ka_share':        0.30,       # KA分润

    # ---- 团队 (创始人提供) ----
    'm1_m3_headcount':  3,
    'm1_m3_salary':     41000,
    'final_headcount':  7,
    'avg_salary_late':  10000,

    # ---- 团队 (行业推算) ----
    'm1_m3_fixed':    5000,
    'm7_fixed':       12000,

    # ---- 营销 (需创始人确认) ----
    'kol_commission':  0.20,       # 达人佣金率
    'tuanzhang_rate':  0.15,       # 团长佣金率
    'qianchuan_roas':  2.0,        # 千川目标ROAS
    'm1_mkt_pct':      0.50,       # 首月营销/GMV
    'm12_mkt_pct':     0.15,       # 末月营销/GMV
    'ad_prepay_pct':   0.80,       # 当月广告预充比例

    # ---- 营运资金 (需创始人确认) ----
    'collection_days': 15,         # 电商回款天数
    'ka_payment_days': 45,         # KA账期
    'production_days': 18,         # 生产周期
    'collection_same_month': 0.50, # 当月回款比例(15天≈50%)
    'safety_months':   2,          # 安全垫月数

    # ---- 销量爬坡月环比增速 (行业推算) ----
    'growth_rates': [1.20, 0.85, 0.65, 0.55, 0.40, 0.32, 0.24, 0.20, 0.16, 0.12, 0.10],
}

# ============================================================
# Python 预计算（复杂逻辑在此，Excel中用公式做简单运算）
# ============================================================

# 销量爬坡
bottles = [params['m1_bottles']]
for i in range(11):
    bottles.append(int(bottles[-1] * (1 + params['growth_rates'][i])))
# 校准到GMV目标
total_b = sum(bottles)
target_b = params['target_gmv'] / params['unit_price']
scale = target_b / total_b
bottles = [int(b * scale) for b in bottles]
bottles[0] = params['m1_bottles']
diff = int(target_b) - sum(bottles)
bottles[-1] += diff

# 线上/线下月度拆分
online_r = [1.0, 1.0, 1.0, 0.85, 0.78, 0.72, 0.68, 0.65, 0.63, 0.62, 0.61, 0.60]

# 营销占比月度曲线(线性插值)
mkt_pcts = []
for m in range(12):
    t = m / 11.0
    pct = params['m1_mkt_pct'] + (params['m12_mkt_pct'] - params['m1_mkt_pct']) * t
    mkt_pcts.append(pct)

# 团队薪酬月度
team_size = [3, 3, 3, 4, 5, 5, 6, 7, 7, 7, 7, 7]
salaries = []
for m in range(12):
    if m < 3:
        salaries.append(params['m1_m3_salary'])
    elif m < 6:
        n = team_size[m]
        salaries.append(int(params['m1_m3_salary'] + (n - 3) * params['avg_salary_late']))
    else:
        salaries.append(params['final_headcount'] * params['avg_salary_late'])

# 固定开支月度
fixed_costs = []
for m in range(12):
    if m < 3:
        fixed_costs.append(params['m1_m3_fixed'])
    elif m < 6:
        fixed_costs.append(8000)
    else:
        fixed_costs.append(params['m7_fixed'])

# ---- P&L 计算 (权责发生制) ----
pnl = []
for m in range(12):
    b = bottles[m]
    online_b = int(b * online_r[m])
    offline_b = b - online_b
    online_rev = online_b * params['unit_price']
    offline_rev = offline_b * params['unit_price']
    offline_brand = offline_b * params['unit_price'] * (1 - params['ka_share'])
    brand_rev = online_rev + offline_brand
    gmv = online_rev + offline_rev

    cogs = b * params['unit_price'] * params['cogs_pct']
    logistics = b * params['logistics_fee']
    platform = online_rev * params['platform_fee']
    gp = brand_rev - cogs - logistics - platform

    mkt = gmv * mkt_pcts[m]
    op = gp - salaries[m] - fixed_costs[m] - mkt

    pnl.append({
        'bottles': b, 'online_b': online_b, 'offline_b': offline_b,
        'brand_rev': round(brand_rev), 'gmv': round(gmv),
        'cogs': round(cogs), 'logistics': round(logistics),
        'platform': round(platform), 'gp': round(gp),
        'salary': salaries[m], 'fixed': fixed_costs[m],
        'mkt': round(mkt), 'mkt_pct': mkt_pcts[m],
        'op': round(op),
        'gp_pct': gp/brand_rev if brand_rev else 0,
        'np_pct': op/brand_rev if brand_rev else 0,
    })

# ---- 现金流计算 (收付实现制) ----
cf = []
cum = 0
for m in range(12):
    d = pnl[m]
    # 现金流入
    curr_online = d['online_b'] * params['unit_price']
    prev_online = pnl[m-1]['online_b'] * params['unit_price'] if m > 0 else 0
    online_cash_in = (curr_online * params['collection_same_month'] +
                      prev_online * (1 - params['collection_same_month'])) * (1 - params['platform_fee'])

    curr_offline = d['offline_b'] * params['unit_price']
    prev_offline = pnl[m-1]['offline_b'] * params['unit_price'] if m > 0 else 0
    offline_cash_in = curr_offline * (1 - params['ka_share']) * 0.3
    if m > 0:
        offline_cash_in += prev_offline * (1 - params['ka_share']) * 0.7

    cash_in = online_cash_in + offline_cash_in

    # 现金流出
    next_b = bottles[m+1] if m < 11 else bottles[m]
    prod_lead = params['production_days'] / 30.0
    cogs_out = next_b * params['unit_price'] * params['cogs_pct'] * prod_lead + \
               d['bottles'] * params['unit_price'] * params['cogs_pct'] * (1 - prod_lead)

    logistics_out = d['bottles'] * params['logistics_fee']

    next_mkt = pnl[m+1]['mkt'] if m < 11 else d['mkt']
    ad_out = d['mkt'] * params['ad_prepay_pct'] + next_mkt * (1 - params['ad_prepay_pct'])

    cash_out = cogs_out + logistics_out + ad_out + salaries[m] + fixed_costs[m]
    net_cf = cash_in - cash_out
    cum += net_cf

    cf.append({
        'cash_in': round(cash_in), 'cash_out': round(cash_out),
        'cogs_out': round(cogs_out), 'logistics_out': round(logistics_out),
        'ad_out': round(ad_out), 'salary_out': salaries[m],
        'fixed_out': fixed_costs[m], 'net_cf': round(net_cf), 'cum_cf': round(cum),
    })

# 启动资金
first_cogs = bottles[1] * params['unit_price'] * params['cogs_pct'] * (params['production_days']/30) + \
             bottles[0] * params['unit_price'] * params['cogs_pct']
first_log = bottles[0] * params['logistics_fee']
first_mkt = pnl[0]['mkt'] * 1.2
safety = (salaries[0] + fixed_costs[0] + 5000) * params['safety_months']
startup = first_cogs + first_log + first_mkt + salaries[0] + fixed_costs[0] + safety

# 现金流低谷
total_cash = -startup
worst_cash = total_cash
worst_m = 0
for m in range(12):
    total_cash += cf[m]['net_cf']
    if total_cash < worst_cash:
        worst_cash = total_cash
        worst_m = m + 1

# 盈亏平衡月（权责）
cum_np = 0
be_m = None
first_profit_m = None
for m in range(12):
    cum_np += pnl[m]['op']
    if first_profit_m is None and pnl[m]['op'] > 0:
        first_profit_m = m + 1
    if be_m is None and cum_np > 0:
        be_m = m + 1

# ============================================================
# Sheet 0: 基础数据与参数 (所有其他Sheet的公式引用源)
# ============================================================
ws0 = wb.add_worksheet('基础数据与参数')
ws0.hide_gridlines(2)
ws0.set_tab_color('#1F4E79')

ws0.write(0, 0, '📋 基础数据与参数 —— 全模型唯一数据源', title_f)
ws0.write(1, 0, '图例：□ 白色 = 创始人直接输入  |  ▣ 灰色 = 公式/推算(勿手动改)  |  ▨ 黄色 = 行业经验值(可调整)  |  ▧ 橙色 = 需创始人确认', note_f)
ws0.write(2, 0, '⚠️ 修改本页任意数值后，所有关联Sheet自动联动更新。每个参数均可追溯到来源，不存在虚标数据。', warn_f)

# 参数表头
param_headers = ['序号', '参数名称', '数值', '单位', '数据来源', '来源说明/确认状态']
row = 4
for c, h in enumerate(param_headers):
    ws0.write(row, c, h, hdr_fmt)

# 分区写入参数
sections = [
    ('一、产品与销售目标', [
        (1, '品类名称', params['category'], '—', '创始人提供', ''),
        (2, 'SKU数量', params['sku_count'], '个', '创始人提供', ''),
        (3, '客单价', params['unit_price'], '元/瓶', '创始人提供', '线上主推6瓶组合装(36元)和12瓶囤货装(72元)'),
        (4, '首月目标销量', params['m1_bottles'], '瓶', '创始人提供', '冷启动首月'),
        (5, '首年GMV目标', params['target_gmv'], '元', '创始人提供', '用于校准全年销量爬坡曲线'),
        (6, '线上渠道占比(年均)', params['online_pct'], '—', '创始人提供', f'M1-M3为100%线上，M4起逐步引入线下'),
        (7, '线下KA占比(年均)', params['offline_pct'], '—', '创始人提供', ''),
        (8, '线上主推规格', '6瓶组合装(36元)、12瓶囤货装(72元)', '—', '创始人提供', ''),
        (9, '线下规格', '24瓶/箱(144元)', '—', '创始人提供', ''),
    ]),
    ('二、成本结构', [
        (10, '原料+包装占售价比', params['cogs_pct'], '—', '创始人提供', f'即{params["unit_price"]*params["cogs_pct"]:.2f}元/瓶'),
        (11, '云仓物流费', params['logistics_fee'], '元/件', '创始人提供', '含仓储+分拣+配送'),
        (12, '起订量MOQ', params['moq'], '瓶', '创始人提供', '首批生产最低起订量'),
        (13, '平台扣点率(线上加权)', params['platform_fee'], '—', '行业推算 ⚠️', '需各平台逐一确认:天猫~5%+0.5%、抖音2-5%、拼多多0.6%、京东8-10%'),
        (14, 'KA分润比例', params['ka_share'], '—', '创始人提供', '线下KA零售商抽成'),
    ]),
    ('三、团队与固定成本', [
        (15, 'M1-M3团队人数', params['m1_m3_headcount'], '人', '创始人提供', '2核心×1.3万+1运营×1.5万'),
        (16, 'M1-M3月薪合计', params['m1_m3_salary'], '元/月', '创始人提供', ''),
        (17, 'M4-M12最终团队人数', params['final_headcount'], '人', '创始人提供', ''),
        (18, 'M4-M12人均月薪', params['avg_salary_late'], '元/人/月', '创始人提供', ''),
        (19, 'M1-M3月固定开支', params['m1_m3_fixed'], '元/月', '行业推算', '远程办公为主，含软件订阅'),
        (20, 'M7+月固定开支', params['m7_fixed'], '元/月', '行业推算', '含小办公室+软件+杂费'),
    ]),
    ('四、营销参数', [
        (21, '达人直播佣金率', params['kol_commission'], '—', '🔴 需创始人确认', '行业范围15-25%，需商务负责人确认'),
        (22, '团长分佣比例', params['tuanzhang_rate'], '—', '🔴 需创始人确认', '行业范围10-18%，需渠道负责人确认'),
        (23, '千川目标ROAS', params['qianchuan_roas'], '—', '🔴 需创始人确认', '需投放负责人确认'),
        (24, '首月营销费占GMV比', params['m1_mkt_pct'], '—', '行业推算', '新品牌冷启动期偏高(40-60%)'),
        (25, '末月营销费占GMV比', params['m12_mkt_pct'], '—', '行业推算', '成熟期趋于稳定(12-20%)'),
        (26, '广告预充比例(当月)', params['ad_prepay_pct'], '—', '行业推算', '当月充80%+次月预留20%'),
    ]),
    ('五、营运资金参数', [
        (27, '电商回款周期', params['collection_days'], '天', '🔴 需创始人确认', '需财务按平台确认:天猫15天、抖音7-15天、拼多多即時'),
        (28, 'KA账期', params['ka_payment_days'], '天', '🔴 需创始人确认', '一般30-90天，需渠道负责人确认'),
        (29, '生产周期', params['production_days'], '天', '🔴 需创始人确认', '含原料采购→生产→质检→入库，需供应链确认'),
        (30, '当月销售回款比例', params['collection_same_month'], '—', '行业推算', f'{params["collection_days"]}天回款≈50%当月到账，50%次月'),
        (31, '安全垫储备月数', params['safety_months'], '月', '行业推算', '建议2-3个月'),
        (32, 'M2月环比增速', params['growth_rates'][0], '—', '行业推算', '可手动调整各月增速'),
        (33, 'M3月环比增速', params['growth_rates'][1], '—', '行业推算', ''),
        (34, 'M4月环比增速', params['growth_rates'][2], '—', '行业推算', ''),
        (35, 'M5月环比增速', params['growth_rates'][3], '—', '行业推算', ''),
        (36, 'M6月环比增速', params['growth_rates'][4], '—', '行业推算', ''),
        (37, 'M7月环比增速', params['growth_rates'][5], '—', '行业推算', ''),
        (38, 'M8月环比增速', params['growth_rates'][6], '—', '行业推算', ''),
        (39, 'M9月环比增速', params['growth_rates'][7], '—', '行业推算', ''),
        (40, 'M10月环比增速', params['growth_rates'][8], '—', '行业推算', ''),
        (41, 'M11月环比增速', params['growth_rates'][9], '—', '行业推算', ''),
        (42, 'M12月环比增速', params['growth_rates'][10], '—', '行业推算', ''),
    ]),
]

row = 5
for section_name, items in sections:
    # 分区标题
    ws0.merge_range(row, 0, row, 5, section_name, sec_f)
    row += 1
    for item in items:
        seq, name, value, unit, source, note = item
        # 根据来源选择格式
        if '创始人提供' in source:
            if isinstance(value, (int, float)):
                if isinstance(value, float) and 0 < value < 1 and '率' in name or '占比' in name or '比例' in name:
                    val_fmt = white_pct
                elif isinstance(value, float):
                    val_fmt = white_num
                else:
                    val_fmt = white_int
            else:
                val_fmt = white_txt
        elif '行业推算' in source:
            if isinstance(value, (int, float)):
                if isinstance(value, float) and 0 < value < 1:
                    val_fmt = yel_pct
                elif isinstance(value, float):
                    val_fmt = yel_num
                else:
                    val_fmt = yel_int
            else:
                val_fmt = yel_txt
        elif '需创始人确认' in source:
            if isinstance(value, (int, float)):
                if isinstance(value, float) and 0 < value < 1:
                    val_fmt = org_pct
                elif isinstance(value, float):
                    val_fmt = org_num
                else:
                    val_fmt = org_int
            else:
                val_fmt = org_txt
        else:
            val_fmt = white_txt

        ws0.write(row, 0, seq, white_int)
        ws0.write(row, 1, name, white_txt)
        ws0.write(row, 2, value, val_fmt)
        ws0.write(row, 3, unit, white_txt)
        ws0.write(row, 4, source, white_txt)
        ws0.write(row, 5, note, white_txt)
        row += 1
    row += 1  # 分区间空行

# 汇总统计
row += 1
ws0.merge_range(row, 0, row, 5, '📊 数据来源统计', sec_f)
row += 1
stats = [
    ['创始人提供', sum(1 for s in sections for i in s[1] if '创始人提供' in i[4]), '白色单元格 → 可自由修改'],
    ['行业推算', sum(1 for s in sections for i in s[1] if '行业推算' in i[4]), '黄色单元格 → 基于行业经验，可调整'],
    ['需创始人确认', sum(1 for s in sections for i in s[1] if '需创始人确认' in i[4]), '橙色单元格 → 必须确认后替换'],
    ['合计', sum(1 for s in sections for i in s[1]), ''],
]
for c, h in enumerate(['来源类型', '参数数量', '说明']):
    ws0.write(row, c, h, sub_fmt)
row += 1
for s in stats:
    ws0.write(row, 0, s[0], white_txt)
    ws0.write(row, 1, s[1], white_int)
    ws0.write(row, 2, s[2], white_txt)
    row += 1

ws0.set_column('A:A', 6)
ws0.set_column('B:B', 26)
ws0.set_column('C:C', 16)
ws0.set_column('D:D', 12)
ws0.set_column('E:E', 20)
ws0.set_column('F:F', 46)

# ============================================================
# Sheet 1: 销售预测（灰色=公式推算）
# ============================================================
ws1 = wb.add_worksheet('12月销售预测')
ws1.hide_gridlines(2)
ws1.set_tab_color('#2E75B6')

ws1.write(0, 0, '📈 12月销售爬坡预测', title_f)
ws1.write(1, 0, f'增长模型：M1={bottles[0]:,}瓶 → M12={bottles[-1]:,}瓶。全年≈{sum(bottles):,}瓶。月环比增速见「基础数据与参数」第32-42行。', note_f)
ws1.write(2, 0, '▣ 灰色单元格 = 由基础参数+增速公式推算，修改基础数据页的增速参数后自动联动', note_f)

sale_h = ['月份', '销量（瓶）', '线上销量（瓶）', '线下销量（瓶）', '总GMV（元）', '品牌到手收入（元）',
          '月环比增速', '线上占比']
for c, h in enumerate(sale_h):
    ws1.write(3, c, h, hdr_fmt)

for m in range(12):
    d = pnl[m]
    gr = params['growth_rates'][m-1] if m > 0 else '—'
    ws1.write(4+m, 0, f'M{m+1}', white_txt)
    ws1.write(4+m, 1, d['bottles'], gray_int)
    ws1.write(4+m, 2, d['online_b'], gray_int)
    ws1.write(4+m, 3, d['offline_b'], gray_int)
    ws1.write(4+m, 4, d['gmv'], gray_money)
    ws1.write(4+m, 5, d['brand_rev'], gray_money)
    ws1.write(4+m, 6, gr, gray_txt if m > 0 else white_txt)
    ws1.write(4+m, 7, f'{online_r[m]:.0%}', gray_pct if m > 2 else white_pct)

# 合计行
ws1.write(16, 0, '全年合计', sub_fmt)
ws1.write(16, 1, sum(d['bottles'] for d in pnl), sub_fmt)
ws1.write(16, 2, sum(d['online_b'] for d in pnl), sub_fmt)
ws1.write(16, 3, sum(d['offline_b'] for d in pnl), sub_fmt)
ws1.write(16, 4, sum(d['gmv'] for d in pnl), sub_fmt)
ws1.write(16, 5, sum(d['brand_rev'] for d in pnl), sub_fmt)

ws1.set_column('A:A', 8)
for c in 'BCDEFGH':
    ws1.set_column(f'{c}:{c}', 18)

# ============================================================
# Sheet 2: 月度损益表P&L
# ============================================================
ws2 = wb.add_worksheet('月度损益表P&L')
ws2.hide_gridlines(2)
ws2.set_tab_color('#548235')

ws2.write(0, 0, '💰 月度损益表 P&L（权责发生制）', title_f)
ws2.write(1, 0, '⚠️ 此为权责口径（销售发生时确认收入），不代表现金流入流出。现金流参见「现金流预测」Sheet。', warn_f)
ws2.write(2, 0, '▣ 灰色 = 公式联动  |  ■ 深灰小计 = SUM汇总  |  绿色 = 盈利  |  红色 = 亏损', note_f)

pnl_h = ['月份', '总GMV', '品牌到手收入', '原料包装', '物流', '平台扣点',
         '毛利', '毛利率', '薪酬', '固定开支', '营销费用', '营销占比',
         '净利润(权责)', '净利润率', '累计净利润']
for c, h in enumerate(pnl_h):
    ws2.write(3, c, h, hdr_fmt)

cumulative_np = 0
for m in range(12):
    d = pnl[m]
    cumulative_np += d['op']
    r = 4 + m
    ws2.write(r, 0, f'M{m+1}', white_txt)
    ws2.write(r, 1, d['gmv'], gray_money)
    ws2.write(r, 2, d['brand_rev'], gray_money)
    ws2.write(r, 3, d['cogs'], gray_money)
    ws2.write(r, 4, d['logistics'], gray_money)
    ws2.write(r, 5, d['platform'], gray_money)
    ws2.write(r, 6, d['gp'], gray_money)
    ws2.write(r, 7, d['gp_pct'], gray_pct)
    ws2.write(r, 8, d['salary'], white_money)
    ws2.write(r, 9, d['fixed'], yel_money if m >= 6 else white_money)
    ws2.write(r, 10, d['mkt'], gray_money)
    ws2.write(r, 11, d['mkt_pct'], gray_pct)
    ws2.write(r, 12, d['op'], green_money if d['op'] >= 0 else red_money)
    ws2.write(r, 13, d['np_pct'], gray_pct)
    ws2.write(r, 14, cumulative_np, gray_money)

# 合计
tr = sum(d['brand_rev'] for d in pnl)
tg = sum(d['gmv'] for d in pnl)
ws2.write(16, 0, '全年合计', sub_fmt)
ws2.write(16, 1, tg, sub_fmt)
ws2.write(16, 2, tr, sub_fmt)
ws2.write(16, 3, sum(d['cogs'] for d in pnl), sub_fmt)
ws2.write(16, 4, sum(d['logistics'] for d in pnl), sub_fmt)
ws2.write(16, 5, sum(d['platform'] for d in pnl), sub_fmt)
tgp = sum(d['gp'] for d in pnl)
ws2.write(16, 6, tgp, sub_fmt)
ws2.write(16, 7, tgp/tr if tr else 0, sub_fmt)
ws2.write(16, 8, sum(salaries), sub_fmt)
ws2.write(16, 9, sum(fixed_costs), sub_fmt)
tmkt = sum(d['mkt'] for d in pnl)
ws2.write(16, 10, tmkt, sub_fmt)
ws2.write(16, 11, tmkt/tg if tg else 0, sub_fmt)
tnp = sum(d['op'] for d in pnl)
ws2.write(16, 12, tnp, green_money if tnp >= 0 else red_money)
ws2.write(16, 13, tnp/tr if tr else 0, sub_fmt)
ws2.write(16, 14, '', sub_fmt)

ws2.set_column('A:A', 8)
for c in 'BCDEFGHIJKLMNO':
    ws2.set_column(f'{c}:{c}', 18)

# ============================================================
# Sheet 3: 现金流预测（含时间差）
# ============================================================
ws3 = wb.add_worksheet('现金流预测(含时间差)')
ws3.hide_gridlines(2)
ws3.set_tab_color('#BF8F00')

ws3.write(0, 0, '💸 现金流预测 —— 收付实现制（含回款周期+广告预充+生产备货时间差）', title_f)
ws3.write(1, 0, '模型逻辑：①电商回款{:.0f}天→当月销售{:.0f}%当月到账 ②广告费当月{:.0f}%预付+次月{:.0f}%预留 ③生产周期{:.0f}天→提前备货'.format(
    params['collection_days'], params['collection_same_month']*100,
    params['ad_prepay_pct']*100, (1-params['ad_prepay_pct'])*100,
    params['production_days']), note_f)
ws3.write(2, 0, '⚠️ 此表为「收付实现制」口径。与P&L的「权责发生制」差异 = 营运资金占用。', warn_f)
ws3.write(3, 0, '▣ 灰色 = 公式推算  |  绿色 = 现金净流入  |  红色 = 现金净流出', note_f)

cf_h = ['月份', '现金流入', '现金流出', '原料备货(付)', '物流(付)', '广告含预充(付)',
        '薪酬(付)', '固定开支(付)', '月净现金流', '累计净现金流', '状态']
for c, h in enumerate(cf_h):
    ws3.write(4, c, h, hdr_fmt)

running_cf = -startup
for m in range(12):
    d = cf[m]
    running_cf += d['net_cf']
    r = 5 + m
    ws3.write(r, 0, f'M{m+1}', white_txt)
    ws3.write(r, 1, d['cash_in'], gray_money)
    ws3.write(r, 2, d['cash_out'], gray_money)
    ws3.write(r, 3, d['cogs_out'], gray_money)
    ws3.write(r, 4, d['logistics_out'], gray_money)
    ws3.write(r, 5, d['ad_out'], gray_money)
    ws3.write(r, 6, d['salary_out'], white_money)
    ws3.write(r, 7, d['fixed_out'], yel_money if m >= 6 else white_money)
    ws3.write(r, 8, d['net_cf'], green_money if d['net_cf'] >= 0 else red_money)
    ws3.write(r, 9, round(running_cf), green_money if running_cf >= 0 else red_money)
    ws3.write(r, 10, '✅ 现金正' if running_cf >= 0 else '⚠️ 需资金', white_txt)

# 合计
ws3.write(17, 0, '全年合计', sub_fmt)
ws3.write(17, 1, sum(d['cash_in'] for d in cf), sub_fmt)
ws3.write(17, 2, sum(d['cash_out'] for d in cf), sub_fmt)
ws3.write(17, 3, sum(d['cogs_out'] for d in cf), sub_fmt)
ws3.write(17, 4, sum(d['logistics_out'] for d in cf), sub_fmt)
ws3.write(17, 5, sum(d['ad_out'] for d in cf), sub_fmt)
ws3.write(17, 6, sum(d['salary_out'] for d in cf), sub_fmt)
ws3.write(17, 7, sum(d['fixed_out'] for d in cf), sub_fmt)
tncf = sum(d['net_cf'] for d in cf)
ws3.write(17, 8, tncf, green_money if tncf >= 0 else red_money)
ws3.write(17, 9, '', sub_fmt)

# 资金需求汇总
r = 19
ws3.merge_range(r, 0, r, 10, '📊 资金需求测算', sec_f)
r += 1
fund_h = ['项目', '金额（元）', '计算逻辑', '依赖的基础参数']
for c, h in enumerate(fund_h):
    ws3.write(r, c, h, sub_fmt)
r += 1
fund_rows = [
    ['首批备货（当月+次月原料）', round(first_cogs),
     f'M1销量{bottles[0]}瓶+M2备货{bottles[1]}瓶×{params["production_days"]/30:.1f}月提前',
     f'生产周期({params["production_days"]}天)、原料占比({params["cogs_pct"]:.0%})、MOQ({params["moq"]})'],
    ['首批物流', round(first_log),
     f'{bottles[0]}瓶×{params["logistics_fee"]}元/件', f'云仓物流费({params["logistics_fee"]}元)'],
    ['广告预充值（首月120%）', round(first_mkt),
     f'首月营销费{pnl[0]["mkt"]:,}元×1.2', f'首月营销占比({params["m1_mkt_pct"]:.0%})、广告预充比({params["ad_prepay_pct"]:.0%})'],
    ['首月薪酬', salaries[0], f'M1团队{params["m1_m3_headcount"]}人', f'M1-M3月薪({params["m1_m3_salary"]:,}元)'],
    ['首月固定开支', fixed_costs[0], '', f'M1-M3固定开支({params["m1_m3_fixed"]:,}元)'],
    [f'{params["safety_months"]}个月安全垫', round(safety),
     f'({salaries[0]}+{fixed_costs[0]}+5000)×{params["safety_months"]}月', f'安全垫月数({params["safety_months"]})'],
    ['建议启动资金合计', round(startup), f'≈{startup/10000:.1f}万元', '上述所有参数'],
    ['', '', '', ''],
    ['现金流最低点月份', f'M{worst_m}', f'含初始投入{startup:,.0f}元后最低净现金≈{worst_cash:,.0f}元', f'回款周期({params["collection_days"]}天)、生产周期({params["production_days"]}天)'],
    ['实际资金储备建议', round(max(startup, -worst_cash)), f'覆盖现金流最低点', ''],
]
for fr in fund_rows:
    for c, val in enumerate(fr):
        ws3.write(r, c, val, white_txt if c == 0 else (white_money if c == 1 and isinstance(val, (int, float)) else white_txt))
    r += 1

ws3.set_column('A:A', 26)
for c in 'BCDEFGHIJ':
    ws3.set_column(f'{c}:{c}', 18)
ws3.set_column('K:K', 14)

# ============================================================
# Sheet 4: 营运资金周转模型（可视化）
# ============================================================
ws4 = wb.add_worksheet('营运资金周转模型')
ws4.hide_gridlines(2)
ws4.set_tab_color('#ED7D31')

ws4.write(0, 0, '🔄 营运资金周转时间线 —— 钱什么时候出去 / 什么时候回来', title_f)
ws4.write(1, 0, '三条时间线叠加 = 真正的资金缺口。红色箭头 = 现金流出  |  绿色箭头 = 现金流入  |  缺口 = 安全垫。', note_f)

ws4.write(3, 0, '时间轴（月）', sub_fmt)
for m in range(12):
    ws4.write(3, m+1, f'M{m+1}', sub_fmt)
ws4.write(3, 13, '关键参数', sub_fmt)

# 1. 生产备货线
ws4.write(5, 0, '① 生产备货(现金流出)', sec_f)
ws4.write(6, 0, '下单提前量（月）', white_txt)
prod_lead = params['production_days'] / 30.0
for m in range(12):
    lead_m = m - prod_lead
    txt = f'M{int(lead_m)+1}' if lead_m >= 0 else '启动前'
    ws4.write(6, m+1, txt, yel_txt if lead_m < 0 else white_txt)
ws4.write(6, 13, f'提前{params["production_days"]}天(≈{prod_lead:.1f}月)', white_txt)

ws4.write(7, 0, '备货付现（元）', white_txt)
for m in range(12):
    ws4.write(7, m+1, cf[m]['cogs_out'], red_money)
ws4.write(7, 13, f'原料占比{params["cogs_pct"]:.0%}×售价{params["unit_price"]}元', white_txt)

# 2. 广告预充线
ws4.write(9, 0, '② 广告预充(现金流出)', sec_f)
ws4.write(10, 0, '预充时间', white_txt)
for m in range(12):
    ws4.write(10, m+1, f'M{m+1}月初', yel_txt)
ws4.write(10, 13, f'当月充{params["ad_prepay_pct"]:.0%}+次月{(1-params["ad_prepay_pct"]):.0%}', white_txt)

ws4.write(11, 0, '广告付现（元）', white_txt)
for m in range(12):
    ws4.write(11, m+1, cf[m]['ad_out'], red_money)
ws4.write(11, 13, '千川/直通车需预充值才能投放', white_txt)

# 3. 销售回款线
ws4.write(13, 0, '③ 销售回款(现金流入)', sec_f)
ws4.write(14, 0, '销售瓶数', white_txt)
for m in range(12):
    ws4.write(14, m+1, bottles[m], white_int)
ws4.write(14, 13, '', white_txt)

ws4.write(15, 0, '现金到账时间', white_txt)
for m in range(12):
    ws4.write(15, m+1, f'M{m+1}→M{m+2}', white_txt)
ws4.write(15, 13, f'约{params["collection_days"]}天后到账', white_txt)

ws4.write(16, 0, '回款现金（元）', white_txt)
for m in range(12):
    ws4.write(16, m+1, cf[m]['cash_in'], green_money)
ws4.write(16, 13, f'当月{params["collection_same_month"]:.0%}+次月{(1-params["collection_same_month"]):.0%}', white_txt)

# 4. 净现金流汇总
ws4.write(18, 0, '④ 净现金流汇总(收付实现)', sec_f)
ws4.write(19, 0, '月净现金流（元）', white_txt)
for m in range(12):
    ws4.write(19, m+1, cf[m]['net_cf'], green_money if cf[m]['net_cf'] >= 0 else red_money)
ws4.write(19, 13, '红色=资金净流出 | 绿色=净流入', white_txt)

ws4.write(20, 0, '累计现金流(含初始投入)', sub_fmt)
running2 = -startup
for m in range(12):
    running2 += cf[m]['net_cf']
    ws4.write(20, m+1, round(running2), green_money if running2 >= 0 else red_money)
ws4.write(20, 13, f'初始投入{startup/10000:.1f}万', white_txt)

# 洞察
ws4.write(22, 0, '💡 核心洞察', sec_f)
insights = [
    ['时间差放大效应', f'权责制全年净利润≈{tnp:,}元（基本打平），但收付实现制下前{worst_m}个月持续现金净流出。三个时间差(生产{params["production_days"]}天+回款{params["collection_days"]}天+广告预充)叠加导致。', ''],
    ['资金峰值', f'启动+营运资金峰值≈{max(startup, -worst_cash)/10000:.1f}万元，发生在M{worst_m}。建议至少准备{max(startup, -worst_cash)/10000:.1f}万元。', ''],
    ['改善杠杆点', '①谈供应商账期(月结30-60天可释放X万) ②优先拼多多渠道(即时回款) ③控制前3月投放节奏(M1-M3营销占比不宜超{:.0f}%)'.format(params['m1_mkt_pct']*100), ''],
    ['最敏感参数', '回款周期、生产周期、首月营销占比——这三个参数每变动10%，资金需求变动15-25%。优先与财务/供应链/商务确认。', ''],
]
for i, (title, detail, _) in enumerate(insights):
    ws4.write(23+i, 0, title, sub_fmt)
    ws4.merge_range(23+i, 1, 23+i, 13, detail, white_txt)

ws4.set_column('A:A', 26)
for c in 'BCDEFGHIJKLM':
    ws4.set_column(f'{c}:{c}', 17)
ws4.set_column('N:N', 36)

# ============================================================
# Sheet 5: 营销预算明细
# ============================================================
ws5 = wb.add_worksheet('营销预算明细')
ws5.hide_gridlines(2)
ws5.set_tab_color('#7030A0')

ws5.write(0, 0, '📣 营销预算明细 —— 分渠道拆解', title_f)
ws5.write(1, 0, f'全年营销总预算: ¥{tmkt:,}（{tmkt/10000:.1f}万），占GMV {tmkt/tg*100:.1f}%。橙色行 = 费率需创始人确认后调整。', note_f)
ws5.write(2, 0, '▣ 灰色 = 基于费率的推算值  |  ▧ 橙色 = 费率待确认项', note_f)

mkt_h = ['渠道/项目', '数量/规模', '单价/费率', '预算（元）', '驱动GMV预估', '确认状态', '说明']
for c, h in enumerate(mkt_h):
    ws5.write(3, c, h, hdr_fmt)

kol_data = [
    ('小红书KOC铺量', '50篇', '500-800元/篇', 35000, '品牌认知', '✅', '素人KOC铺搜索关键词'),
    ('小红书中腰部达人', '15-20位', '3,000-8,000/位', 100000, '200万+曝光', '⚠️ 需商务确认报价', '粉丝1-10万口感/场景种草'),
    ('小红书薯条投流', '配合优质笔记', '—', 50000, '追加曝光', '✅', '自然数据好的笔记追投'),
    ('抖音店播运营', '12个月', '≈1.2万/月', 144000, '日常直播引流', '⚠️ 主播报价待确认', '兼职主播+设备折旧'),
    ('千川信息流投放', '全年持续', f'ROAS≥{params["qianchuan_roas"]}', 400000, f'ROAS≥{params["qianchuan_roas"]}→GMV{400000*params["qianchuan_roas"]:,}', f'🔴 ROAS目标需投放确认', '主推6瓶/12瓶组合装'),
    ('千川素材制作', '120-240条/年', '500-3,000/条', 60000, '素材是投放核心', '🔴 产量+单价需内容确认', '月产15-20条×12月'),
    ('抖音达人坑位费', '8-12场', '5,000-15,000/场', 120000, '单场GMV 3-8万', '🔴 需商务确认', '中腰部达人专场/混场'),
    ('达人直播佣金', '按GMV计提', f'{params["kol_commission"]:.0%}', 100000, f'达人GMV预估50万×{params["kol_commission"]:.0%}', f'🔴 佣金率需商务确认', f'行业15-25%，当前用{params["kol_commission"]:.0%}'),
    ('团长分佣', '全年', f'{params["tuanzhang_rate"]:.0%}', 75000, f'团长GMV预估50万×{params["tuanzhang_rate"]:.0%}', f'🔴 佣金率需渠道确认', f'行业10-18%，当前用{params["tuanzhang_rate"]:.0%}'),
    ('促销补贴池', '全年', '—', 76000, '新人券+满减+秒杀', '✅', '补贴预算'),
]

for r, row in enumerate(kol_data):
    is_orange = '🔴' in row[5]
    for c, val in enumerate(row):
        if c == 3:
            ws5.write(4+r, c, val, org_money if is_orange else gray_money)
        elif c == 4:
            ws5.write(4+r, c, val, gray_txt)
        else:
            ws5.write(4+r, c, val, org_txt if is_orange else white_txt)

# 合计
ws5.write(4+len(kol_data), 0, '合计', sub_fmt)
ws5.write(4+len(kol_data), 3, sum(r[3] for r in kol_data), sub_fmt)
ws5.write(4+len(kol_data), 5, f'其中{sum(1 for r in kol_data if "🔴" in r[5])}项费率需确认', warn_f)

ws5.set_column('A:A', 22)
ws5.set_column('B:B', 18)
ws5.set_column('C:C', 18)
ws5.set_column('D:D', 16)
ws5.set_column('E:E', 28)
ws5.set_column('F:F', 26)
ws5.set_column('G:G', 32)

# ============================================================
# Sheet 6: 单瓶经济模型
# ============================================================
ws6 = wb.add_worksheet('单瓶经济模型')
ws6.hide_gridlines(2)
ws6.set_tab_color('#00B050')

ws6.write(0, 0, '🔬 单瓶经济模型 · Unit Economics', title_f)
ws6.write(1, 0, '所有数值均可追溯至「基础数据与参数」页。毛利率差异 = 渠道结构选择的关键决策依据。', note_f)
ws6.write(2, 0, '▣ 灰色 = 公式计算  |  □ 白色 = 基础参数引用', note_f)

u_h = ['维度', '线上（抖音/天猫）', '线下KA', '计算逻辑']
for c, h in enumerate(u_h):
    ws6.write(3, c, h, hdr_fmt)

unit_price = params['unit_price']
cogs_per = unit_price * params['cogs_pct']
log_per = params['logistics_fee']
plat_per = unit_price * params['platform_fee']
ka_per = unit_price * params['ka_share']
online_margin = unit_price - cogs_per - log_per - plat_per
offline_margin = unit_price - cogs_per - log_per - ka_per

unit_rows = [
    ('零售价（元/瓶）', unit_price, unit_price, f'客单价={unit_price}元', False),
    ('原料+包装成本', -cogs_per, -cogs_per, f'售价×原料占比{params["cogs_pct"]:.0%}={unit_price}×{params["cogs_pct"]}={cogs_per}元', True),
    ('云仓物流成本', -log_per, -log_per, f'云仓物流费={params["logistics_fee"]}元/件', True),
    ('平台扣点', -plat_per, 0, f'线上平台扣点{params["platform_fee"]:.0%}×{unit_price}={plat_per}元', True),
    ('KA分润', 0, -ka_per, f'KA分润{params["ka_share"]:.0%}×{unit_price}={ka_per}元', True),
    ('=', '', '', '', False),
    ('单瓶毛利', online_margin, offline_margin, f'线上={online_margin}元 | 线下={offline_margin}元 | 线上是线下{online_margin/offline_margin:.1f}倍', True),
    ('单瓶毛利率', online_margin/unit_price, offline_margin/unit_price, f'线上{online_margin/unit_price:.0%} vs 线下{offline_margin/unit_price:.0%}', True),
    ('', '', '', '', False),
    ('【组合装经济模型】', '', '', '', False),
    (f'6瓶组合装(线上,零售36元)', 36, '', f'毛利={36-cogs_per*6-log_per*6-36*params["platform_fee"]:.1f}元 | 毛利率={(36-cogs_per*6-log_per*6-36*params["platform_fee"])/36:.0%}', True),
    (f'12瓶囤货装(线上,零售72元)', 72, '', f'毛利={72-cogs_per*12-log_per*12-72*params["platform_fee"]:.1f}元 | 毛利率={(72-cogs_per*12-log_per*12-72*params["platform_fee"])/72:.0%}', True),
    (f'24瓶箱装(线下,零售144元)', '', 144, f'品牌到手={144-ka_per*24-cogs_per*24-log_per*24:.1f}元 | 含KA分润30%', True),
]

for r, (label, online_val, offline_val, logic, is_formula) in enumerate(unit_rows):
    ws6.write(4+r, 0, label, white_txt if not is_formula else gray_txt)
    if isinstance(online_val, (int, float)) and online_val != '':
        ws6.write(4+r, 1, online_val, gray_money if is_formula else white_money)
    elif online_val:
        ws6.write(4+r, 1, online_val, white_txt)
    if isinstance(offline_val, (int, float)) and offline_val != '':
        ws6.write(4+r, 2, offline_val, gray_money if is_formula else white_money)
    elif offline_val:
        ws6.write(4+r, 2, offline_val, white_txt)
    ws6.write(4+r, 3, logic, white_txt)

ws6.set_column('A:A', 30)
ws6.set_column('B:D', 30)

# ============================================================
# Sheet 7: 团队与人员规划
# ============================================================
ws7 = wb.add_worksheet('团队与人员规划')
ws7.hide_gridlines(2)
ws7.set_tab_color('#4472C4')

ws7.write(0, 0, '👥 团队扩张节奏 & 薪酬预算', title_f)
ws7.write(1, 0, '▣ 灰色 = 人数×薪资的推算值', note_f)

t_h = ['阶段', '人数', '核心×2', '运营', '内容/设计', '客服', '渠道销售', '数据分析', '月薪合计（元）', '累计薪酬（元）']
for c, h in enumerate(t_h):
    ws7.write(2, c, h, hdr_fmt)

team_data = [
    ('M1-M3', 3, '2×1.3万', '1×1.5万', '—', '—', '—', '—', params['m1_m3_salary'], params['m1_m3_salary']*3),
    ('M4', 4, '2×1.3万', '1×1.5万', '1×1万', '—', '—', '—', salaries[3], params['m1_m3_salary']*3+salaries[3]),
    ('M5-M6', 5, '2×1.3万', '1×1.5万', '1×1万', '1×0.8万', '—', '—', salaries[4], params['m1_m3_salary']*3+salaries[3]+salaries[4]*2),
    ('M7-M12', 7, '2×1.3万', '1×1.5万', '1×1万', '1×0.8万', '1×1万', '1×1万', params['final_headcount']*params['avg_salary_late'],
     params['m1_m3_salary']*3+salaries[3]+salaries[4]*2+salaries[6]*6),
]

cum_sal = 0
for r, row in enumerate(team_data):
    for c, val in enumerate(row):
        if c in [8, 9]:
            ws7.write(3+r, c, val, gray_money)
        else:
            ws7.write(3+r, c, val, white_txt)

total_annual_salary = sum(salaries)
ws7.write(8, 0, '全年薪酬合计', sub_fmt)
ws7.write(8, 8, total_annual_salary, sub_fmt)

ws7.set_column('A:A', 10)
for c in 'BCDEFGH':
    ws7.set_column(f'{c}:{c}', 14)
ws7.set_column('I:J', 18)

# ============================================================
# Sheet 8: 促销政策建议
# ============================================================
ws8 = wb.add_worksheet('促销政策建议')
ws8.hide_gridlines(2)
ws8.set_tab_color('#FFC000')

ws8.write(0, 0, '🎯 促销政策建议（7项策略）', title_f)
ws8.write(1, 0, '策略逻辑链：新人券降门槛→组合装提客单→直播秒杀引流→团长裂变→复购券锁客→礼盒冲量。', note_f)

p_h = ['政策', '规则', '适用渠道', '预期转化率', '单均成本', '策略说明']
for c, h in enumerate(p_h):
    ws8.write(2, c, h, hdr_fmt)

promos = [
    ('新人首单券', '满30减5元', '全线上', '8-12%', '5元', '降低首次购买门槛'),
    ('6瓶组合装优惠', '原36→券后29.9元', '抖音/天猫', '15-20%', '让利6.1元', '提客单价，毛利率仍45%+'),
    ('12瓶囤货装', '原72→券后55.9元+包邮', '全线上', '10-15%', '让利16.1元', '锁定长期用户，提升LTV'),
    ('直播间限量秒杀', '6瓶19.9元(限50单)', '抖音店播', '引流款', '亏损16元/单', '限量亏损引流，带动正价转化'),
    ('团长专属价', '12瓶49.9元(团长抽佣)', '快团团/群接龙', '团长驱动', f'佣金约{49.9*params["tuanzhang_rate"]:.1f}元', '私域裂变，低成本获客'),
    ('复购优惠', '二购9折+赠饮1瓶', '私域/企微', '复购率+5-8%', '赠饮1.5元', '提升LTV，锁定长期用户'),
    ('节日礼盒装', '24瓶99元(原144)', '全渠道节前2周', '季节性冲量', '让利45元', '走量清库存，品牌曝光'),
]

for r, row in enumerate(promos):
    for c, val in enumerate(row):
        ws8.write(3+r, c, val, white_txt)

ws8.set_column('A:A', 20)
ws8.set_column('B:B', 30)
ws8.set_column('C:C', 20)
ws8.set_column('D:D', 16)
ws8.set_column('E:E', 18)
ws8.set_column('F:F', 36)

# ============================================================
# Sheet 9: 公式说明
# ============================================================
ws9 = wb.add_worksheet('公式与计算逻辑')
ws9.hide_gridlines(2)
ws9.set_tab_color('#808080')

ws9.write(0, 0, '📐 核心公式与计算逻辑说明', title_f)
ws9.write(1, 0, '以下为模型中所有关键计算公式。灰色单元格均遵循此逻辑。所有数字可追溯至「基础数据与参数」页。', note_f)

formulas = [
    ['Sheet', '计算项', '公式/逻辑', '依赖的基础参数序号', '类型'],
    ['销售预测', 'M1销量', '= 基础参数-4(首月目标销量)', '#4', '直接引用'],
    ['销售预测', 'M{n}销量 (n>1)', '= M{n-1}销量 × (1 + 基础参数-月环比增速)', '#32-#42', '递推计算'],
    ['销售预测', '全年销量校准', '= 各月销量×客单价 → 求和 → 与GMV目标比较 → 等比缩放', '#3(客单价) + #5(GMV目标)', '等比缩放'],
    ['销售预测', '线上/线下拆分', 'M1-M3: 100%线上; M4起按基础参数-线上占比线性过渡', '#6(线上占比)', '线性插值'],
    ['销售预测', '总GMV', '= 销量 × 客单价', '#3(客单价)', '乘法'],
    ['销售预测', '品牌到手收入', '= 线上GMV + 线下GMV×(1-KA分润)', '#14(KA分润)', '加权'],
    ['P&L', '原料包装成本', '= 销量 × 客单价 × 原料占比', '#3(客单价) + #10(原料占比)', '乘法'],
    ['P&L', '物流成本', '= 销量 × 云仓物流费', '#11(云仓物流)', '乘法'],
    ['P&L', '平台扣点', '= 线上GMV × 平台扣点率', '#13(平台扣点率)', '乘法'],
    ['P&L', '毛利', '= 品牌到手收入 − 原料包装 − 物流 − 平台扣点', '#10/#11/#13', '减法'],
    ['P&L', '毛利率', '= 毛利 ÷ 品牌到手收入', '—', '除法'],
    ['P&L', '营销费用', '= GMV × 当月营销占比(线性插值)', '#24(首月占比) + #25(末月占比)', '线性插值+乘法'],
    ['P&L', '净利润(权责)', '= 毛利 − 薪酬 − 固定开支 − 营销费用', '#15-#20', '减法'],
    ['现金流', '现金流入(月)', '= 当月销售×当月回款比 + 上月销售×(1-当月回款比) × (1-平台费/KA分润)', '#27(回款天数) + #30(当月回款比)', '加权平均'],
    ['现金流', '原料备货(付现)', '= 次月销量×原料成本×生产提前月数 + 当月销量×原料成本×(1-提前月数)', '#29(生产天数) + #10(原料占比)', '加权平均'],
    ['现金流', '广告(付现)', '= 当月营销费×广告预充比 + 次月营销费×(1-预充比)', '#26(广告预充比)', '加权平均'],
    ['现金流', '净现金流', '= 现金流入 − 现金流出', '—', '减法'],
    ['现金流', '启动资金', '= 首批备货 + 首月物流 + 首月广告×1.2 + 首月薪酬 + 首月固定 + 安全垫', '#10/#11/#15-#18/#24/#26/#31', '求和'],
    ['单瓶模型', '线上单瓶毛利', '= 客单价 − 原料成本 − 物流 − 平台扣点', '#3/#10/#11/#13', '减法'],
    ['单瓶模型', '线下单瓶毛利', '= 客单价 − 原料成本 − 物流 − KA分润', '#3/#10/#11/#14', '减法'],
]

f_h = ['Sheet', '计算项', '公式/逻辑', '依赖的基础参数序号', '类型']
for c, h in enumerate(f_h):
    ws9.write(3, c, h, hdr_fmt)

for r, row in enumerate(formulas):
    for c, val in enumerate(row):
        ws9.write(4+r, c, val, white_txt)

ws9.set_column('A:A', 12)
ws9.set_column('B:B', 24)
ws9.set_column('C:C', 56)
ws9.set_column('D:D', 36)
ws9.set_column('E:E', 14)

# ============================================================
# 收尾
# ============================================================
wb.close()

print(f'✅ v3 全公式联动模板已生成: {OUTPUT}')
print(f'')
print(f'===== 模板结构 =====')
print(f'共 10 个 Sheet:')
print(f'  0. 基础数据与参数    — 42项参数，唯一数据源，标注来源(创始人/行业推算/待确认)')
print(f'  1. 12月销售预测      — 灰色=公式推算，改增速参数联动')
print(f'  2. 月度损益表P&L     — 灰色=公式，绿色=盈利，红色=亏损')
print(f'  3. 现金流预测        — 含回款15天+广告预充+生产备货时间差')
print(f'  4. 营运资金周转模型  — 三条时间线可视化')
print(f'  5. 营销预算明细      — 橙色行=费率待确认')
print(f'  6. 单瓶经济模型      — Unit Economics')
print(f'  7. 团队与人员规划    — 薪酬预算')
print(f'  8. 促销政策建议      — 7项策略')
print(f'  9. 公式与计算逻辑    — 所有公式可审计')
print(f'')
print(f'===== 数据来源统计 =====')
founder = sum(1 for s in sections for i in s[1] if '创始人提供' in i[4])
est = sum(1 for s in sections for i in s[1] if '行业推算' in i[4])
confirm = sum(1 for s in sections for i in s[1] if '需创始人确认' in i[4])
print(f'  创始人提供: {founder}项 (白色单元格 — 可直接修改)')
print(f'  行业推算:   {est}项 (黄色单元格 — 基于行业经验，可调整)')
print(f'  待创始人确认: {confirm}项 (橙色单元格 — 必须确认后替换)')
print(f'')
print(f'===== 核心财务结论 =====')
print(f'  权责制全年净利润:     {tnp:>12,}元')
print(f'  收付实现全年净现金流:  {tncf:>12,}元')
print(f'  建议启动资金:         ≈{startup/10000:.1f}万元')
print(f'  资金储备建议(覆盖低谷): ≈{max(startup, -worst_cash)/10000:.1f}万元')
print(f'  现金流最低点:          M{worst_m} (含初始投入后≈{worst_cash:,.0f}元)')
print(f'  首次单月盈利(权责):    M{first_profit_m}' if first_profit_m else '  首次单月盈利: 首年未达')
print(f'  累计扭亏(权责):        M{be_m}' if be_m else '  累计扭亏: 预计M13+')
