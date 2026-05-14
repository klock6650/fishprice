#!/usr/bin/env python3
"""
钓鱼收入期望计算器
根据玩家选择的条件(海域、地形、鱼钩、时间、天气)，计算钓鱼的平均每条鱼收入期望。

原理：
1. 每条鱼的"综合权重" = 海域偏好 × 地形偏好 × 鱼钩偏好 × 时间偏好 × 天气偏好 × 稀有度
2. 每条鱼被钓到的概率 = 该鱼综合权重 / 所有鱼综合权重之和
3. 每条鱼的期望价值 = 单价(元/kg) × 截断正态分布下的期望体重(kg)
4. 总期望 = Σ(每条鱼被钓到的概率 × 每条鱼的期望价值)
"""

import openpyxl
import math
from scipy import stats
import sys
import os


def truncated_normal_mean(mu, sigma, a, b):
    """
    计算截断正态分布的均值。
    截断在 [a, b] 范围内的正态分布 N(mu, sigma^2) 的期望值。
    """
    if sigma <= 0:
        return mu  # 退化为常数

    alpha = (a - mu) / sigma
    beta = (b - mu) / sigma

    phi_alpha = stats.norm.pdf(alpha)
    phi_beta = stats.norm.pdf(beta)
    Phi_alpha = stats.norm.cdf(alpha)
    Phi_beta = stats.norm.cdf(beta)

    Z = Phi_beta - Phi_alpha
    if Z < 1e-15:
        return (a + b) / 2  # 几乎不可能的区间，返回中点

    return mu + sigma * (phi_alpha - phi_beta) / Z


def load_fish_data(filepath):
    """从xlsx加载鱼类数据"""
    wb = openpyxl.load_workbook(filepath)
    ws = wb['Sheet1']

    fish_list = []
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
        name = row[20]
        if name is None:
            continue

        fish = {
            'name': name,
            'sea': {
                '浅海': row[0],
                '热带海': row[1],
                '沙漠海': row[2],
                '寒带海': row[3],
                '远海': row[4],
            },
            'terrain': {
                '沿岸礁石区': row[5],
                '近海台地': row[6],
                '深浅交接区': row[7],
                '深海': row[8],
            },
            'hook': {
                '鱼钩_微小': row[9],
                '鱼钩_小型': row[10],
                '鱼钩_中型': row[11],
                '鱼钩_大型': row[12],
                '鱼钩_巨大': row[13],
            },
            'time': {
                '白天': row[14],
                '夜晚': row[15],
            },
            'weather': {
                '晴天': row[16],
                '雨天': row[17],
            },
            'rarity': row[18],
            'price_per_kg': row[19],
            'wMin': row[21],
            'wMax': row[22],
            'wBias': row[23],
            'wSpread': row[24],
        }
        fish_list.append(fish)

    return fish_list


def calc_expected_weight(fish):
    """计算截断正态分布下的期望体重"""
    wMin = fish['wMin']
    wMax = fish['wMax']
    wBias = fish['wBias']
    wSpread = fish['wSpread']

    mu = wMin + wBias * (wMax - wMin)
    sigma = wSpread * (wMax - wMin) / 2

    return truncated_normal_mean(mu, sigma, wMin, wMax)


def calculate_fishing_income(fish_list, sea, terrain, hook, time_of_day, weather):
    """
    计算给定条件下的钓鱼平均每条鱼收入期望。

    返回：(总期望, 各鱼详情列表)
    """
    results = []

    for fish in fish_list:
        # 获取各维度偏好值
        sea_pref = fish['sea'].get(sea, 0)
        terrain_pref = fish['terrain'].get(terrain, 0)
        hook_pref = fish['hook'].get(hook, 0)
        time_pref = fish['time'].get(time_of_day, 0)
        weather_pref = fish['weather'].get(weather, 0)
        rarity = fish['rarity']

        # 综合权重 = 各偏好相乘 × 稀有度
        weight = sea_pref * terrain_pref * hook_pref * time_pref * weather_pref * rarity

        # 期望体重
        expected_weight = calc_expected_weight(fish)

        # 单条鱼期望价值
        expected_value = fish['price_per_kg'] * expected_weight

        results.append({
            'name': fish['name'],
            'weight': weight,
            'sea_pref': sea_pref,
            'terrain_pref': terrain_pref,
            'hook_pref': hook_pref,
            'time_pref': time_pref,
            'weather_pref': weather_pref,
            'rarity': rarity,
            'expected_weight_kg': expected_weight,
            'price_per_kg': fish['price_per_kg'],
            'expected_value': expected_value,
        })

    # 计算总权重
    total_weight = sum(r['weight'] for r in results)

    if total_weight == 0:
        print("⚠ 所选条件下没有任何鱼可以被钓到！(总权重为0)")
        return 0, []

    # 计算概率和期望
    for r in results:
        r['probability'] = r['weight'] / total_weight

    # 总期望 = Σ(概率 × 期望价值)
    total_expected = sum(r['probability'] * r['expected_value'] for r in results)

    # 按概率排序
    results.sort(key=lambda x: x['probability'], reverse=True)

    return total_expected, results


def main():
    # 确定xlsx路径
    script_dir = os.path.dirname(os.path.abspath(__file__))
    xlsx_path = os.path.join(script_dir, 'price.xlsx')

    print("=" * 70)
    print("    钓鱼收入期望计算器")
    print("=" * 70)

    # 加载数据
    fish_list = load_fish_data(xlsx_path)
    print(f"已加载 {len(fish_list)} 种鱼类数据\n")

    # 可选项
    seas = ['浅海', '热带海', '沙漠海', '寒带海', '远海']
    terrains = ['沿岸礁石区', '近海台地', '深浅交接区', '深海']
    hooks = ['鱼钩_微小', '鱼钩_小型', '鱼钩_中型', '鱼钩_大型', '鱼钩_巨大']
    times = ['白天', '夜晚']
    weathers = ['晴天', '雨天']

    # 用户选择（如果有命令行参数则使用，否则交互式）
    if len(sys.argv) >= 6:
        sea = sys.argv[1]
        terrain = sys.argv[2]
        hook = sys.argv[3]
        time_of_day = sys.argv[4]
        weather = sys.argv[5]
    else:
        print("【海域选择】")
        for i, s in enumerate(seas):
            print(f"  {i + 1}. {s}")
        sea_idx = int(input("请选择 (1-5): ")) - 1
        sea = seas[sea_idx]

        print("\n【地形选择】")
        for i, t in enumerate(terrains):
            print(f"  {i + 1}. {t}")
        terrain_idx = int(input("请选择 (1-4): ")) - 1
        terrain = terrains[terrain_idx]

        print("\n【鱼钩选择】")
        for i, h in enumerate(hooks):
            print(f"  {i + 1}. {h}")
        hook_idx = int(input("请选择 (1-5): ")) - 1
        hook = hooks[hook_idx]

        print("\n【时间选择】")
        for i, t in enumerate(times):
            print(f"  {i + 1}. {t}")
        time_idx = int(input("请选择 (1-2): ")) - 1
        time_of_day = times[time_idx]

        print("\n【天气选择】")
        for i, w in enumerate(weathers):
            print(f"  {i + 1}. {w}")
        weather_idx = int(input("请选择 (1-2): ")) - 1
        weather = weathers[weather_idx]

    print("\n" + "=" * 70)
    print(f"  条件: {sea} | {terrain} | {hook} | {time_of_day} | {weather}")
    print("=" * 70)

    # 计算
    total_expected, results = calculate_fishing_income(
        fish_list, sea, terrain, hook, time_of_day, weather
    )

    if not results:
        return

    # 输出结果
    print(f"\n{'排名':<4} {'鱼名':<14} {'钓到概率':>8} {'期望体重(kg)':>12} {'单价(元/kg)':>11} {'单条期望(元)':>12} {'贡献(元)':>10}")
    print("-" * 80)

    cumulative_contribution = 0
    for i, r in enumerate(results):
        if r['probability'] < 0.0001:
            # 只显示概率 >= 0.01% 的鱼
            remaining = len(results) - i
            print(f"  ... 还有 {remaining} 种鱼概率极低 (< 0.01%)，合计贡献 {sum(x['probability'] * x['expected_value'] for x in results[i:]):.4f} 元")
            break

        contribution = r['probability'] * r['expected_value']
        cumulative_contribution += contribution
        print(f"{i + 1:<4} {r['name']:<14} {r['probability']:>7.2%} {r['expected_weight_kg']:>12.4f} {r['price_per_kg']:>11.1f} {r['expected_value']:>12.4f} {contribution:>10.4f}")

    print("-" * 80)
    print(f"\n★ 平均每条鱼收入期望: {total_expected:.4f} 元")
    print(f"★ 钓 100,000 条鱼预期总收入: {total_expected * 100000:,.2f} 元")
    print(f"★ 可钓到的鱼种数(权重>0): {sum(1 for r in results if r['weight'] > 0)}")

    # 额外统计
    top3 = results[:3]
    print(f"\n【最容易钓到的3种鱼】")
    for r in top3:
        print(f"  {r['name']}: {r['probability']:.2%} (期望价值 {r['expected_value']:.2f} 元/条)")

    # 最高价值鱼
    by_value = sorted([r for r in results if r['weight'] > 0], key=lambda x: x['expected_value'], reverse=True)[:3]
    print(f"\n【单条价值最高的3种鱼(可钓到)】")
    for r in by_value:
        print(f"  {r['name']}: {r['expected_value']:.2f} 元/条 (钓到概率 {r['probability']:.2%})")


if __name__ == '__main__':
    main()
