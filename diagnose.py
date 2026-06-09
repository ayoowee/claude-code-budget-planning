#!/usr/bin/env python3
"""
亏损诊断与场景分析脚本
输入：与 build_budget_model.py 相同的参数
输出：亏损归因、边际杠杆排名、BE场景路径、建议目标值
"""
import math

def diagnose(params_override=None):
    """运行完整诊断，返回 dict 结果"""
    # ===== 默认参数 =====
    p = {
        'unit_price': 6.0, 'cogs_pct': 0.25, 'logistics_fee': 1.50,
        'platform_fee': 0.05, 'ka_share': 0.30, 'online_pct': 0.60,
        'm1_mkt': 0.50, 'm12_mkt': 0.15, 'ad_prepay': 0.80,
        'collection_same': 0.50, 'production_days': 18,
        'm1_m3_salary': 41000, 'final_headcount': 7, 'avg_salary_late': 10000,
        'm1_m3_fixed': 5000, 'm7_fixed': 12000,
    }
    if params_override:
        p.update(params_override)

    # 销量
    growth_rates = [1.20, 0.85, 0.65, 0.55, 0.40, 0.32, 0.24, 0.20, 0.16, 0.12, 0.10]
    bottles = [3000]
    for i in range(11):
        bottles.append(int(bottles[-1] * (1 + growth_rates[i])))
    target_b = 5000000 / p['unit_price']
    scale = target_b / sum(bottles)
    bottles = [int(b * scale) for b in bottles]
    bottles[0] = 3000
    bottles[-1] += int(target_b) - sum(bottles)

    online_r = [1.0,1.0,1.0,0.85,0.78,0.72,0.68,0.65,0.63,0.62,0.61,0.60]
    mkt_pcts = [p['m1_mkt'] + (p['m12_mkt'] - p['m1_mkt']) * (m/11.0) for m in range(12)]

    salaries = []
    fixed_costs = []
    for m in range(12):
        if m < 3:
            salaries.append(p['m1_m3_salary'])
            fixed_costs.append(p['m1_m3_fixed'])
        elif m < 6:
            n = [3,3,3,4,5,5][m]
            salaries.append(int(p['m1_m3_salary'] + (n - 3) * p['avg_salary_late']))
            fixed_costs.append(8000)
        else:
            salaries.append(p['final_headcount'] * p['avg_salary_late'])
            fixed_costs.append(p['m7_fixed'])

    # P&L
    monthly = []
    for m in range(12):
        b = bottles[m]
        on_b = int(b * online_r[m])
        off_b = b - on_b
        on_rev = on_b * p['unit_price']
        off_rev = off_b * p['unit_price']
        off_brand = off_b * p['unit_price'] * (1 - p['ka_share'])
        brand_rev = on_rev + off_brand
        gmv = on_rev + off_rev
        cogs = b * p['unit_price'] * p['cogs_pct']
        logistics = b * p['logistics_fee']
        plat = on_rev * p['platform_fee']
        gp = brand_rev - cogs - logistics - plat
        mkt = gmv * mkt_pcts[m]
        op = gp - salaries[m] - fixed_costs[m] - mkt
        monthly.append({
            'm': m+1, 'bottles': b, 'brand_rev': round(brand_rev), 'gmv': round(gmv),
            'cogs': round(cogs), 'logistics': round(logistics), 'platform': round(plat),
            'gp': round(gp), 'salary': salaries[m], 'fixed': fixed_costs[m],
            'mkt': round(mkt), 'op': round(op),
        })

    total_gmv = sum(d['gmv'] for d in monthly)
    total_brand_rev = sum(d['brand_rev'] for d in monthly)
    total_cogs = sum(d['cogs'] for d in monthly)
    total_logistics = sum(d['logistics'] for d in monthly)
    total_platform = sum(d['platform'] for d in monthly)
    total_salary = sum(salaries)
    total_fixed = sum(fixed_costs)
    total_mkt = sum(d['mkt'] for d in monthly)
    total_op = sum(d['op'] for d in monthly)
    total_bottles = sum(bottles)

    online_gmv = sum(d['bottles'] * online_r[i] * p['unit_price'] for i, d in enumerate(monthly))
    offline_gmv = total_gmv - online_gmv
    online_b_total = sum(d['bottles'] * online_r[i] for i, d in enumerate(monthly))
    offline_b_total = total_bottles - online_b_total
    offline_brand = offline_b_total * p['unit_price'] * (1 - p['ka_share'])

    # --- A. 归因 ---
    cost_items = [
        ('原料+包装成本', total_cogs),
        ('云仓物流成本', total_logistics),
        ('营销费用', total_mkt),
        ('团队薪酬', total_salary),
        ('KA分润(线下差额)', round(offline_gmv - offline_brand)),
        ('平台扣点', total_platform),
        ('固定开支', total_fixed),
    ]
    cost_items.sort(key=lambda x: x[1], reverse=True)

    total_cost = sum(c[1] for c in cost_items)
    loss = -total_op if total_op < 0 else 0

    attribution = []
    for name, amt in cost_items:
        attribution.append({
            'name': name, 'amount': amt,
            'pct_of_revenue': amt/total_brand_rev if total_brand_rev else 0,
            'pct_of_cost': amt/total_cost if total_cost else 0,
        })

    # --- B. 边际杠杆 ---
    levers = [
        ('提客单价 +0.5元/瓶', total_bottles * 0.5, '推组合装/升级包装/品牌溢价'),
        ('降达人佣金 5% (20%→15%)', total_mkt * 0.08, '自播替代/纯佣达人/KOC替代KOL'),
        ('降物流费 0.1元/件', total_bottles * 0.1, '更换云仓/量级议价'),
        ('降原料占比 1% (25%→24%)', total_gmv * 0.01, '优化配方/包材标准化/阶梯价'),
        ('降营销费比 1%', total_gmv * 0.01, '优化ROAS/提升自然流量'),
        ('降平台扣点 1%', online_gmv * 0.01, '优化渠道结构'),
        ('降KA分润 1% (30%→29%)', offline_gmv * 0.01, '与KA谈判/换渠道'),
    ]
    levers.sort(key=lambda x: x[1], reverse=True)

    # --- C. BE场景 ---
    cum = 0
    cum_by_month = []
    first_profit_m = None
    for d in monthly:
        cum += d['op']
        cum_by_month.append(cum)
        if first_profit_m is None and d['op'] > 0:
            first_profit_m = d['m']

    rev_6m = sum(d['brand_rev'] for d in monthly[:6])
    needed_12m = abs(cum_by_month[-1]) if cum_by_month[-1] < 0 else 0
    needed_6m = abs(cum_by_month[5]) if cum_by_month[5] < 0 else 0

    # 12个月BE路径
    paths_12m = [
        {
            'name': '路径1: 纯降原料成本',
            'solution': f'原料占比从{p["cogs_pct"]:.0%}降至{max(0.10, p["cogs_pct"] - needed_12m/total_gmv):.0%}',
            'detail': f'即每瓶成本从{p["unit_price"]*p["cogs_pct"]:.2f}元降至{max(0.60, p["unit_price"]*(p["cogs_pct"] - needed_12m/total_gmv)):.2f}元',
            'difficulty': '中等' if needed_12m/total_gmv < 0.05 else '困难',
        },
        {
            'name': '路径2: 纯降营销费比',
            'solution': f'年均营销占比从{total_mkt/total_gmv:.1%}降至{max(0.10, (total_mkt - needed_12m)/total_gmv):.1%}',
            'detail': f'即全年营销预算从{total_mkt/10000:.1f}万降至{max(0, (total_mkt-needed_12m)/10000):.1f}万',
            'difficulty': '中等' if needed_12m/total_mkt < 0.25 else '困难',
        },
        {
            'name': '路径3: 纯提价',
            'solution': f'客单价从{p["unit_price"]}元提至{p["unit_price"] + needed_12m/total_bottles:.2f}元',
            'detail': f'即每瓶涨{needed_12m/total_bottles:.2f}元（{needed_12m/total_bottles/p["unit_price"]*100:.1f}%涨幅）',
            'difficulty': '容易' if needed_12m/total_bottles/p["unit_price"] < 0.05 else '中等',
        },
        {
            'name': '路径4: 纯降KA分润',
            'solution': f'KA分润从{p["ka_share"]:.0%}降至{max(0.05, p["ka_share"] - needed_12m/max(offline_gmv,1)):.0%}',
            'detail': f'仅适用于线下{offline_b_total/10000:.1f}万瓶',
            'difficulty': '困难（KA谈判空间有限）',
        },
        {
            'name': '路径5: 组合方案 ⭐推荐',
            'solution': f'原料降2%→省¥{total_gmv*0.02:,.0f} + 营销降2%→省¥{total_gmv*0.02:,.0f} + 达人佣金降5%→省¥{total_mkt*0.08:,.0f}',
            'detail': f'合计改善≈¥{total_gmv*0.04 + total_mkt*0.08:,.0f}，远超所需的¥{needed_12m:,.0f}',
            'difficulty': '容易',
        },
    ]

    # 6个月可行性
    be6_feasibility = '🔴 几乎不可行' if needed_6m/rev_6m > 0.30 else ('🟡 需多路径并行' if needed_6m/rev_6m > 0.15 else '🟢 可行')

    # --- D. 现金流差异 ---
    prod_lead = p['production_days'] / 30
    total_cf = 0
    for m in range(12):
        d = monthly[m]
        curr_on = d['bottles'] * online_r[m] * p['unit_price']
        prev_on = monthly[m-1]['bottles'] * online_r[m-1] * p['unit_price'] if m>0 else 0
        on_cash_in = (curr_on*p['collection_same'] + prev_on*(1-p['collection_same'])) * (1-p['platform_fee'])
        curr_off = d['bottles'] * (1-online_r[m]) * p['unit_price']
        prev_off = monthly[m-1]['bottles'] * (1-online_r[m-1]) * p['unit_price'] if m>0 else 0
        off_cash_in = curr_off * (1-p['ka_share']) * 0.3
        if m>0: off_cash_in += prev_off * (1-p['ka_share']) * 0.7
        cash_in = on_cash_in + off_cash_in
        next_b = monthly[m+1]['bottles'] if m<11 else d['bottles']
        cogs_out = next_b * p['unit_price'] * p['cogs_pct'] * prod_lead + d['bottles'] * p['unit_price'] * p['cogs_pct'] * (1-prod_lead)
        log_out = d['bottles'] * p['logistics_fee']
        next_mkt = monthly[m+1]['mkt'] if m<11 else d['mkt']
        ad_out = d['mkt'] * p['ad_prepay'] + next_mkt * (1-p['ad_prepay'])
        cash_out = cogs_out + log_out + ad_out + salaries[m] + fixed_costs[m]
        total_cf += (cash_in - cash_out)

    cf_gap = abs(total_cf - total_op)
    cf_ratio = cf_gap / abs(total_op) if total_op != 0 else float('inf')

    timing_breakdown = [
        ('生产备货提前', round(total_cogs * prod_lead)),
        ('电商回款滞后', round(total_brand_rev * (1-p['collection_same']) * 0.5)),
        ('广告预充值', round(total_mkt * (1-p['ad_prepay']))),
        ('KA账期', round(offline_brand * 0.5)),
    ]

    # --- 建议目标值 ---
    recommendations = [
        {
            'dim': '原料+包装占比', 'current': f'{p["cogs_pct"]:.0%}',
            'target': f'{max(0.20, p["cogs_pct"]-0.03):.0%}-{max(0.22, p["cogs_pct"]-0.02):.0%}',
            'action': '配方优化去除非必要原料 / 包材标准化减少规格 / MOQ提量拿阶梯价'
        },
        {
            'dim': '营销费比(年均)', 'current': f'{total_mkt/total_gmv:.1%}',
            'target': f'{max(0.15, total_mkt/total_gmv-0.06):.0%}-{max(0.18, total_mkt/total_gmv-0.04):.0%}',
            'action': 'M4起停亏损引流款 / 千川ROAS 2.0→2.5 / 小红书铺量转精准达人'
        },
        {
            'dim': '达人佣金率', 'current': f'{p.get("kol_commission", 0.20):.0%}',
            'target': '12%-15%',
            'action': '自播替代30%达人场次 / 纯佣达人(0坑位费) / 头部达人资源置换'
        },
        {
            'dim': '云仓物流', 'current': f'{p["logistics_fee"]}元/件',
            'target': f'{max(1.0, p["logistics_fee"]-0.3):.1f}-{max(1.2, p["logistics_fee"]-0.2):.1f}元/件',
            'action': '月销>5万瓶后重新议价 / 切换区域云仓缩短配送半径'
        },
        {
            'dim': '客单价', 'current': f'{p["unit_price"]}元',
            'target': f'{p["unit_price"]+0.3:.1f}-{p["unit_price"]+0.5:.1f}元',
            'action': '推8瓶/12瓶组合装为主力 / 6瓶装仅做引流'
        },
        {
            'dim': '线下KA节奏', 'current': 'M4起进KA',
            'target': 'M7起进KA',
            'action': '线上验证PMF→M6评估数据→M7再铺KA，避免早期低毛利拖累'
        },
    ]

    # 亏损主因总结
    primary_drivers = [c for c in cost_items[:3]]

    result = {
        'total_brand_rev': total_brand_rev,
        'total_op': total_op,
        'loss': loss,
        'total_cost': total_cost,
        'attribution': attribution,
        'levers': [{'name': n, 'impact': v, 'action': a} for n, v, a in levers],
        'cum_by_month': cum_by_month,
        'first_profit_m': first_profit_m,
        'needed_12m': needed_12m,
        'needed_6m': needed_6m,
        'rev_6m': rev_6m,
        'be6_feasibility': be6_feasibility,
        'paths_12m': paths_12m,
        'total_cf': total_cf,
        'cf_gap': cf_gap,
        'cf_ratio': cf_ratio,
        'timing_breakdown': timing_breakdown,
        'primary_drivers': primary_drivers,
        'recommendations': recommendations,
        'total_mkt': total_mkt,
        'total_gmv': total_gmv,
        'total_mkt_pct': total_mkt/total_gmv if total_gmv else 0,
        'total_bottles': total_bottles,
        'online_margin': p['unit_price'] - p['unit_price']*p['cogs_pct'] - p['logistics_fee'] - p['unit_price']*p['platform_fee'],
        'offline_margin': p['unit_price'] - p['unit_price']*p['cogs_pct'] - p['logistics_fee'] - p['unit_price']*p['ka_share'],
    }
    return result


def print_diagnosis(r):
    """格式化打印诊断结果"""
    print("=" * 70)
    print("📊 亏损归因分析")
    print("=" * 70)
    print(f"品牌到手收入: ¥{r['total_brand_rev']:,.0f}")
    print(f"全年净利润:   ¥{r['total_op']:,.0f}  ({r['total_op']/r['total_brand_rev']*100:.1f}%)")
    print(f"总亏损额:     ¥{r['loss']:,.0f}")
    print()
    print("成本占比（从高到低）:")
    for a in r['attribution']:
        bar = '█' * int(a['pct_of_cost'] * 50)
        print(f"  {a['name']:<22} ¥{a['amount']:>10,.0f}  {a['pct_of_cost']:>5.1%}  {bar}")

    print()
    print("=" * 70)
    print("📈 边际改善杠杆排名")
    print("=" * 70)
    for l in r['levers']:
        print(f"  {l['name']:<40} +¥{l['impact']:>10,.0f}  → {l['action']}")

    print()
    print("=" * 70)
    print("🎯 盈亏平衡场景")
    print("=" * 70)
    print(f"12个月BE 需改善: ¥{r['needed_12m']:,.0f}")
    for path in r['paths_12m']:
        print(f"  [{path['difficulty']}] {path['name']}")
        print(f"    {path['solution']}")
        print(f"    {path['detail']}")

    print()
    print(f"6个月BE 需改善: ¥{r['needed_6m']:,.0f} (占前6月收入{r['needed_6m']/r['rev_6m']*100:.1f}%)")
    print(f"  可行性: {r['be6_feasibility']}")

    print()
    print("=" * 70)
    print("💸 现金流差异")
    print("=" * 70)
    print(f"权责利润: ¥{r['total_op']:,.0f}  vs  收付现金流: ¥{r['total_cf']:,.0f}")
    print(f"营运资金占用: ¥{r['cf_gap']:,.0f}  (利润的{r['cf_ratio']:.1f}倍)")
    for name, amt in r['timing_breakdown']:
        print(f"  {name}: ¥{amt:,.0f}")

    print()
    print("=" * 70)
    print("🥇 建议目标值")
    print("=" * 70)
    for rec in r['recommendations']:
        print(f"  {rec['dim']}: {rec['current']} → {rec['target']}")
        print(f"    {rec['action']}")


if __name__ == '__main__':
    r = diagnose()
    print_diagnosis(r)
