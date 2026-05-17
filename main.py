import pandas as pd
import os
import random
import tempfile
import zipfile


def read_excel_with_fallback(path, **kwargs):
    """读取 Excel，openpyxl 样式解析失败时回退到 calamine 引擎。"""
    try:
        return pd.read_excel(path, **kwargs)
    except TypeError as e:
        err_msg = str(e)
        style_error = (
            "openpyxl.styles.fills.Fill" in err_msg
            or "Fill() takes no arguments" in err_msg
        )
        if not style_error:
            raise

        print(f"警告：{path} 的样式无法被 openpyxl 解析，尝试无样式读取。")
        try:
            with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
                tmp_path = tmp.name

            try:
                with zipfile.ZipFile(path, 'r') as zin, zipfile.ZipFile(tmp_path, 'w') as zout:
                    for item in zin.infolist():
                        if item.filename == 'xl/styles.xml':
                            continue
                        zout.writestr(item, zin.read(item.filename))

                return pd.read_excel(tmp_path, engine='openpyxl', **kwargs)
            finally:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
        except Exception:
            print(f"警告：无样式读取失败，尝试使用 calamine 引擎读取。")

        try:
            return pd.read_excel(path, engine='calamine', **kwargs)
        except ImportError:
            raise RuntimeError(
                "当前环境缺少 calamine 引擎，请先安装：pip install python-calamine"
            )

# 创建测试文件夹
if not os.path.exists('测试'):
    os.makedirs('测试')

# 读取摸排标准表格
def read_availability():
    df = read_excel_with_fallback('摸排标准/星航志愿服务团第9周时间摸排表.xlsx')
    
    # 处理人员数据
    people = []
    for i in range(1, len(df)):
        row = df.iloc[i]
        
        # 跳过无效行（姓名为空或无效）
        name = row.iloc[2]
        if pd.isna(name) or str(name).strip() in ['nan', '']:
            print(f"跳过无效行 {i+1}: 姓名为空或无效")
            continue
        
        person = {
            '部门': row.iloc[0] if pd.notna(row.iloc[0]) else '未知',  # 第一列是部门
            '职务': row.iloc[1] if pd.notna(row.iloc[1]) else '未知',  # 第二列是职务
            '姓名': str(name).strip(),  # 第三列是姓名
            '手机号': str(row.iloc[3]) if pd.notna(row.iloc[3]) else '',  # 第四列是手机号
            '空闲时间': {},
            '自由度': row.iloc[11] if len(row) > 11 and pd.notna(row.iloc[11]) else 0  # 自由度在第12列
        }
        
        # 处理空闲时间（从第5列开始到第11列，对应周一晚到周天晚）
        days = ['周一晚', '周二晚', '周三晚', '周四晚', '周五晚', '周六晚', '周天晚']
        for j, day in enumerate(days):
            if j + 4 < len(row):  # 确保不越界，空闲时间从第5列开始
                value = row.iloc[4 + j]
                # 根据规律：空着的就是没空的，填充了内容（无论哪种对勾）都是有空的
                # 注意：在Python中，nan作为布尔值会被评估为True，所以需要显式检查pd.notna(value)
                person['空闲时间'][day] = bool(pd.notna(value) and str(value).strip() != '')
        
        people.append(person)
    
    return people

# 读取平常周次表格，获取排班模板
def read_schedule_template():
    df = read_excel_with_fallback('平常周次/星航志愿服务团排班表--第九周.xlsx')
    
    # 提取排班结构
    schedule_template = {
        '周次': df.iloc[2, 0],
        '角色': [],
        '职责': []
    }
    
    # 提取角色和职责
    for i in range(2, len(df), 2):
        if pd.notna(df.iloc[i, 1]):
            schedule_template['角色'].append(df.iloc[i, 1])
            schedule_template['职责'].append(df.iloc[i, 2])
    
    return schedule_template

# 分配手机号给人员（从摸排表格中直接获取，不再从模板中提取）
def assign_phone_numbers(people, name_phone_map):
    # 这里不再需要从模板中提取手机号，因为已经从摸排表格中获取了
    return people

# 排班算法
def schedule_people(people, schedule_template):
    # 复制人员列表，避免修改原数据
    available_people = [p.copy() for p in people]

    # 确保人员数据正确加载
    print(f"加载到 {len(available_people)} 名人员")

    # 创建两个表格
    days = ['周一晚', '周二晚', '周三晚', '周四晚', '周五晚', '周六晚', '周天晚']
    schedule1 = {day: {role: None for role in schedule_template['角色']} for day in days}
    schedule2 = {day: {role: None for role in schedule_template['角色']} for day in days}

    # 已排班人员记录
    used1 = set()  # 表格1中已使用的人员
    used2 = set()  # 表格2中已使用的人员
    all_used = set()  # 两个表格中已使用的人员，用于尽量减少两个表格之间的重复

    # 统计某天当前可用的有效人数
    def count_available(day, used):
        return len([p for p in available_people if p['空闲时间'][day] and p['姓名'] not in used and p['姓名'] != 'nan'])

    # 先分配第一个表格：动态MRV，每天选可用人数最少的天先排
    remaining = list(days)
    while remaining:
        day = min(remaining, key=lambda d: count_available(d, used1))
        print(f"排班表1 当前选择{day}（可用{count_available(day, used1)}人）")
        assign_day(schedule1, day, available_people, used1, schedule_template['角色'])
        remaining.remove(day)

    # 将表格1中使用的人员添加到all_used集合中
    all_used.update(used1)

    # 分配第二个表格：同样的动态MRV
    remaining = list(days)
    while remaining:
        day = min(remaining, key=lambda d: count_available(d, used2))
        print(f"排班表2 当前选择{day}（可用{count_available(day, used2)}人）")
        assign_day(schedule2, day, available_people, used2, schedule_template['角色'], all_used)
        remaining.remove(day)

    return schedule1, schedule2

# 为某一天分配人员
def assign_day(schedule, day, available_people, used, roles, all_used=None):
    # 筛选当天有空的人员，排除无效人员
    day_available = [p for p in available_people if p['空闲时间'][day] and p['姓名'] not in used and p['姓名'] != 'nan']

    print(f"为{day}分配人员，当天有空且有效：{len(day_available)}人")

    # 职位等级（数字越小职位越高）
    RANK_MAP = {'团长': 0, '副团长': 1, '主任': 2, '部长': 3, '干事': 4}

    # 按角色分配
    for role in roles:
        # ── 小组长：必须当天职位最高 ──
        if role == '小组长':
            eligible = [p for p in day_available if p['职务'] != '干事' and p['姓名'] not in used and p['姓名'] != 'nan']

            if eligible:
                # 按职位（高→低）再按自由度（低→高）排序
                eligible.sort(key=lambda x: (RANK_MAP.get(x['职务'], 99), x['自由度']))
                best_rank = RANK_MAP.get(eligible[0]['职务'], 99)
                top_tier = [p for p in eligible if RANK_MAP.get(p['职务'], 99) == best_rank]
                # 同级中优先避开表1已用人员
                if all_used and len(top_tier) > 1:
                    fresh = [p for p in top_tier if p['姓名'] not in all_used]
                    if fresh:
                        top_tier = fresh
                # top3中随机保证公平
                person = random.choice(top_tier[:min(3, len(top_tier))])
                schedule[day][role] = person
                used.add(person['姓名'])
                print(f"  {role}: {person['姓名']} ({person['部门']}, {person['职务']}) - 自由度: {person['自由度']}")
            else:
                # 兜底：从全体人员中找非干事
                all_eligible = [p for p in available_people if p['空闲时间'][day] and p['姓名'] not in used and p['姓名'] != 'nan' and p['职务'] != '干事']
                if all_eligible:
                    all_eligible.sort(key=lambda x: (RANK_MAP.get(x['职务'], 99), x['自由度']))
                    person = all_eligible[0]
                    schedule[day][role] = person
                    used.add(person['姓名'])
                    print(f"  {role}: {person['姓名']} ({person['部门']}, {person['职务']}) - 从兜底中选择，自由度: {person['自由度']}")
                else:
                    print(f"  警告：{day}的{role}没有合适的有效人员")
                    schedule[day][role] = None
            continue

        # ── 普通成员：沿用原有逻辑 ──
        eligible = [p for p in day_available if p['姓名'] not in used and p['姓名'] != 'nan']

        if eligible:
            # 优先选择实践部成员（如果还没有实践部成员）
            has_practice = any(schedule[day][r] and schedule[day][r]['部门'] == '实践部' for r in schedule[day] if schedule[day][r] and schedule[day][r]['姓名'] != 'nan')
            if not has_practice:
                practice_members = [p for p in eligible if p['部门'] == '实践部']
                if practice_members:
                    # 优先选择自由度高且不在all_used中的实践部成员
                    if all_used:
                        # 优先选择未在表格1中使用过的人员
                        available_practice = [p for p in practice_members if p['姓名'] not in all_used]
                        if available_practice:
                            available_practice_sorted = sorted(available_practice, key=lambda x: x['自由度'])
                            # 从自由度最高的前3名中随机选择，增加随机性
                            if len(available_practice_sorted) > 1:
                                person = random.choice(available_practice_sorted[:3])
                            else:
                                person = available_practice_sorted[0]
                        else:
                            # 如果没有未使用的，就从所有实践部成员中选择
                            practice_members_sorted = sorted(practice_members, key=lambda x: x['自由度'])
                            if len(practice_members_sorted) > 1:
                                person = random.choice(practice_members_sorted[:3])
                            else:
                                person = practice_members_sorted[0]
                    else:
                        # 从自由度最高的实践部成员中随机选择
                        practice_members_sorted = sorted(practice_members, key=lambda x: x['自由度'])
                        if len(practice_members_sorted) > 1:
                            person = random.choice(practice_members_sorted[:3])
                        else:
                            person = practice_members_sorted[0]
                else:
                    # 优先选择自由度高的人员
                    if all_used:
                        # 优先选择未在表格1中使用过的人员
                        available_eligible = [p for p in eligible if p['姓名'] not in all_used]
                        if available_eligible:
                            available_eligible_sorted = sorted(available_eligible, key=lambda x: x['自由度'])
                            # 从自由度最高的前3名中随机选择，增加随机性
                            if len(available_eligible_sorted) > 1:
                                person = random.choice(available_eligible_sorted[:3])
                            else:
                                person = available_eligible_sorted[0]
                        else:
                            # 如果没有未使用的，就从所有人员中选择
                            eligible_sorted = sorted(eligible, key=lambda x: x['自由度'])
                            if len(eligible_sorted) > 1:
                                person = random.choice(eligible_sorted[:3])
                            else:
                                person = eligible_sorted[0]
                    else:
                        # 从自由度最高的人员中随机选择
                        eligible_sorted = sorted(eligible, key=lambda x: x['自由度'])
                        if len(eligible_sorted) > 1:
                            person = random.choice(eligible_sorted[:3])
                        else:
                            person = eligible_sorted[0]
            else:
                # 优先选择自由度高的人员
                if all_used:
                    # 优先选择未在表格1中使用过的人员
                    available_eligible = [p for p in eligible if p['姓名'] not in all_used]
                    if available_eligible:
                        available_eligible_sorted = sorted(available_eligible, key=lambda x: x['自由度'])
                        # 从自由度最高的前3名中随机选择，增加随机性
                        if len(available_eligible_sorted) > 1:
                            person = random.choice(available_eligible_sorted[:3])
                        else:
                            person = available_eligible_sorted[0]
                    else:
                        # 如果没有未使用的，就从所有人员中选择
                        eligible_sorted = sorted(eligible, key=lambda x: x['自由度'])
                        if len(eligible_sorted) > 1:
                            person = random.choice(eligible_sorted[:3])
                        else:
                            person = eligible_sorted[0]
                else:
                    # 从自由度最高的人员中随机选择
                    eligible_sorted = sorted(eligible, key=lambda x: x['自由度'])
                    if len(eligible_sorted) > 1:
                        person = random.choice(eligible_sorted[:3])
                    else:
                        person = eligible_sorted[0]
            
            schedule[day][role] = person
            used.add(person['姓名'])
            print(f"  {role}: {person['姓名']} ({person['部门']}) - 自由度: {person['自由度']}")
        else:
            # 如果没有合适的人员，从所有有空且未被本表使用的人员中选择
            all_eligible = [p for p in available_people if p['空闲时间'][day] and p['姓名'] not in used and p['姓名'] != 'nan']
            if all_eligible:
                # 从所有有空人员中选择，优先考虑自由度高的人员
                all_eligible_sorted = sorted(all_eligible, key=lambda x: x['自由度'])
                person = all_eligible_sorted[0]
                schedule[day][role] = person
                used.add(person['姓名'])
                print(f"  {role}: {person['姓名']} ({person['部门']}) - 从所有有空有效人员中选择，自由度: {person['自由度']}")
            else:
                print(f"  警告：{day}的{role}没有合适的有效人员")
                # 不分配无效人员
                schedule[day][role] = None

# 生成排班表格
def generate_schedule_excel(schedule, schedule_template, filename):
    """基于 测试/格式.xlsx 模板生成排班表，保留全部格式。"""
    from openpyxl import load_workbook

    wb = load_workbook('测试/格式.xlsx')
    ws = wb.active

    # 天名 → Excel 列号（格式文件中 H~N 列，即第8~14列）
    day_col = {
        '周一晚': 8,
        '周二晚': 9,
        '周三晚': 10,
        '周四晚': 11,
        '周五晚': 12,
        '周六晚': 13,
        '周天晚': 14,
    }

    # 按角色填充，每个角色占2行（姓名 + 电话）
    for i, role in enumerate(schedule_template['角色']):
        name_row = 3 + i * 2   # 3, 5, 7, 9, 11, 13, 15
        phone_row = 4 + i * 2  # 4, 6, 8, 10, 12, 14, 16

        for day, col in day_col.items():
            person = schedule[day][role]
            if person and person['姓名'] != 'nan':
                ws.cell(row=name_row, column=col).value = person['姓名']
                ws.cell(row=phone_row, column=col).value = str(person['手机号'])

    # 更新周次
    if schedule_template.get('周次'):
        ws['A3'] = schedule_template['周次']

    wb.save(f'测试/{filename}')

# ── 验证排班结果 ──
def validate_schedules(schedule1, schedule2, schedule_template):
    """对两张排班表进行二次验证，输出发现的问题和警告。"""
    days = ['周一晚', '周二晚', '周三晚', '周四晚', '周五晚', '周六晚', '周天晚']
    roles = schedule_template['角色']
    RANK_MAP = {'团长': 0, '副团长': 1, '主任': 2, '部长': 3, '干事': 4}

    issues = []
    warnings = []

    # ── 1. 空位检查 ──
    for table_name, schedule in [('排班表1', schedule1), ('排班表2', schedule2)]:
        empty_slots = []
        for day in days:
            for role in roles:
                if schedule[day][role] is None:
                    empty_slots.append(f"{day} {role}")
        if empty_slots:
            issues.append(f"{table_name} 空位 ({len(empty_slots)}个): {', '.join(empty_slots)}")

    # ── 2. 同一天一人多岗 ──
    for table_name, schedule in [('排班表1', schedule1), ('排班表2', schedule2)]:
        for day in days:
            names = [(role, schedule[day][role]['姓名']) for role in roles if schedule[day][role]]
            name_list = [n for _, n in names]
            for dup in set(n for n in name_list if name_list.count(n) > 1):
                dup_roles = [r for r, n in names if n == dup]
                issues.append(f"{table_name} {day}: {dup} 同时担任 {', '.join(dup_roles)}")

    # ── 3. 同一表内一人多天 ──
    for table_name, schedule in [('排班表1', schedule1), ('排班表2', schedule2)]:
        person_days = {}
        for day in days:
            for role in roles:
                p = schedule[day][role]
                if p:
                    person_days.setdefault(p['姓名'], []).append(day)
        for name, ad in person_days.items():
            if len(ad) > 1:
                issues.append(f"{table_name}: {name} 被安排了 {len(ad)} 天 ({', '.join(ad)})")

    # ── 4. 小组长职位检查 ──
    for table_name, schedule in [('排班表1', schedule1), ('排班表2', schedule2)]:
        for day in days:
            leader = schedule[day]['小组长']
            if leader is None:
                continue
            leader_rank = RANK_MAP.get(leader['职务'], 99)
            for role in roles:
                if role == '小组长':
                    continue
                member = schedule[day][role]
                if member:
                    member_rank = RANK_MAP.get(member['职务'], 99)
                    if member_rank < leader_rank:
                        issues.append(
                            f"{table_name} {day}: 小组长 {leader['姓名']}({leader['职务']}) "
                            f"职位低于 {role} {member['姓名']}({member['职务']})"
                        )

    # ── 5. 小组长是干事 ──
    for table_name, schedule in [('排班表1', schedule1), ('排班表2', schedule2)]:
        for day in days:
            leader = schedule[day]['小组长']
            if leader and leader['职务'] == '干事':
                issues.append(f"{table_name} {day}: 小组长 {leader['姓名']} 是干事")

    # ── 6. 每天实践部覆盖 ──
    for table_name, schedule in [('排班表1', schedule1), ('排班表2', schedule2)]:
        for day in days:
            has_practice = any(
                schedule[day][r] and schedule[day][r]['部门'] == '实践部'
                for r in roles
            )
            if not has_practice:
                warnings.append(f"{table_name} {day}: 没有实践部成员")

    # ── 7. 两表人员重叠 ──
    t1_names = set()
    t2_names = set()
    for day in days:
        for role in roles:
            if schedule1[day][role]:
                t1_names.add(schedule1[day][role]['姓名'])
            if schedule2[day][role]:
                t2_names.add(schedule2[day][role]['姓名'])
    overlap = sorted(t1_names & t2_names)
    if overlap:
        warnings.append(f"两表重叠人员 ({len(overlap)}人): {', '.join(overlap)}")

    # ── 8. 同一人同一天跨表出现 ──
    for day in days:
        t1_day_names = set()
        for role in roles:
            if schedule1[day][role]:
                t1_day_names.add(schedule1[day][role]['姓名'])
        for role in roles:
            p = schedule2[day][role]
            if p and p['姓名'] in t1_day_names:
                warnings.append(f"{day}: {p['姓名']} 在两表中同一天都有排班")

    # ── 9. 工作量统计 ──
    person_days_total = {}
    for schedule in [schedule1, schedule2]:
        for day in days:
            for role in roles:
                p = schedule[day][role]
                if p:
                    person_days_total[p['姓名']] = person_days_total.get(p['姓名'], 0) + 1
    unassigned = [name for name, d in person_days_total.items() if d == 0]
    if unassigned:
        warnings.append(f"未被安排任何班次的人员 ({len(unassigned)}人)")

    multi_day = [(n, d) for n, d in person_days_total.items() if d >= 2]
    multi_day.sort(key=lambda x: -x[1])
    if multi_day:
        detail = ', '.join(f"{n}({d}天)" for n, d in multi_day)
        warnings.append(f"跨表工作≥2天的人员 ({len(multi_day)}人): {detail}")

    # ── 输出 ──
    print("\n" + "=" * 60)
    print("排班验证报告")
    print("=" * 60)

    if issues:
        print(f"\n❌ 发现 {len(issues)} 个问题:")
        for i, issue in enumerate(issues, 1):
            print(f"  {i}. {issue}")
    else:
        print("\n✅ 未发现问题")

    if warnings:
        print(f"\n⚠️  {len(warnings)} 条提醒:")
        for i, w in enumerate(warnings, 1):
            print(f"  {i}. {w}")

    # 汇总统计
    total_slots = len(days) * len(roles)
    filled1 = sum(1 for d in days for r in roles if schedule1[d][r])
    filled2 = sum(1 for d in days for r in roles if schedule2[d][r])
    print(f"\n📊 统计:")
    print(f"  排班表1: {filled1}/{total_slots} 岗位已填")
    print(f"  排班表2: {filled2}/{total_slots} 岗位已填")
    print(f"  表1独立人数: {len(t1_names)}")
    print(f"  表2独立人数: {len(t2_names)}")
    print(f"  两表合计独立人数: {len(t1_names | t2_names)}")
    print(f"  两表重叠人数: {len(overlap)}")

    return len(issues) == 0


# 主函数
def main():
    # 读取数据
    people = read_availability()
    schedule_template = read_schedule_template()
    
    print(f"成功加载 {len(people)} 名人员")
    print(f"排班角色: {schedule_template['角色']}")
    
    # 排班
    schedule1, schedule2 = schedule_people(people, schedule_template)
    
    # 生成表格
    generate_schedule_excel(schedule1, schedule_template, '排班表1.xlsx')
    generate_schedule_excel(schedule2, schedule_template, '排班表2.xlsx')

    print('排班完成！表格已生成到"测试"文件夹中。')

    # 验证
    validate_schedules(schedule1, schedule2, schedule_template)

if __name__ == '__main__':
    main()