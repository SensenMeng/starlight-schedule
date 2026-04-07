import pandas as pd
import os
import random

# 创建测试文件夹
if not os.path.exists('测试'):
    os.makedirs('测试')

# 读取摸排标准表格
def read_availability():
    df = pd.read_excel('摸排标准/星航志愿服务团第九周时间摸排表.xlsx')
    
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
    df = pd.read_excel('平常周次/星航志愿服务团排班表--第九周.xlsx')
    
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
    schedule1 = {day: {role: None for role in schedule_template['角色']} for day in ['周一晚', '周二晚', '周三晚', '周四晚', '周五晚', '周六晚', '周天晚']}
    schedule2 = {day: {role: None for role in schedule_template['角色']} for day in ['周一晚', '周二晚', '周三晚', '周四晚', '周五晚', '周六晚', '周天晚']}
    
    # 已排班人员记录
    used1 = set()  # 表格1中已使用的人员
    used2 = set()  # 表格2中已使用的人员
    all_used = set()  # 两个表格中已使用的人员，用于尽量减少两个表格之间的重复
    
    # 先分配第一个表格的所有人员
    for day in ['周一晚', '周二晚', '周三晚', '周四晚', '周五晚', '周六晚', '周天晚']:
        assign_day(schedule1, day, available_people, used1, schedule_template['角色'])
    
    # 将表格1中使用的人员添加到all_used集合中
    all_used.update(used1)
    
    # 分配第二个表格的人员，尽量避免使用表格1中已经使用过的人员
    for day in ['周一晚', '周二晚', '周三晚', '周四晚', '周五晚', '周六晚', '周天晚']:
        assign_day(schedule2, day, available_people, used2, schedule_template['角色'], all_used)
    
    return schedule1, schedule2

# 为某一天分配人员
def assign_day(schedule, day, available_people, used, roles, all_used=None):
    # 筛选当天有空的人员，排除无效人员
    day_available = [p for p in available_people if p['空闲时间'][day] and p['姓名'] not in used and p['姓名'] != 'nan']
    
    print(f"为{day}分配人员，当天有空且有效：{len(day_available)}人")
    
    # 按角色分配
    for role in roles:
        if role == '小组长':
            # 小组长不能是干事，且必须是有效人员
            eligible = [p for p in day_available if p['职务'] != '干事' and p['姓名'] not in used and p['姓名'] != 'nan']
        else:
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
                            available_practice_sorted = sorted(available_practice, key=lambda x: x['自由度'], reverse=True)
                            # 从自由度最高的前3名中随机选择，增加随机性
                            if len(available_practice_sorted) > 1:
                                person = random.choice(available_practice_sorted[:3])
                            else:
                                person = available_practice_sorted[0]
                        else:
                            # 如果没有未使用的，就从所有实践部成员中选择
                            practice_members_sorted = sorted(practice_members, key=lambda x: x['自由度'], reverse=True)
                            if len(practice_members_sorted) > 1:
                                person = random.choice(practice_members_sorted[:3])
                            else:
                                person = practice_members_sorted[0]
                    else:
                        # 从自由度最高的实践部成员中随机选择
                        practice_members_sorted = sorted(practice_members, key=lambda x: x['自由度'], reverse=True)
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
                            available_eligible_sorted = sorted(available_eligible, key=lambda x: x['自由度'], reverse=True)
                            # 从自由度最高的前3名中随机选择，增加随机性
                            if len(available_eligible_sorted) > 1:
                                person = random.choice(available_eligible_sorted[:3])
                            else:
                                person = available_eligible_sorted[0]
                        else:
                            # 如果没有未使用的，就从所有人员中选择
                            eligible_sorted = sorted(eligible, key=lambda x: x['自由度'], reverse=True)
                            if len(eligible_sorted) > 1:
                                person = random.choice(eligible_sorted[:3])
                            else:
                                person = eligible_sorted[0]
                    else:
                        # 从自由度最高的人员中随机选择
                        eligible_sorted = sorted(eligible, key=lambda x: x['自由度'], reverse=True)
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
                        available_eligible_sorted = sorted(available_eligible, key=lambda x: x['自由度'], reverse=True)
                        # 从自由度最高的前3名中随机选择，增加随机性
                        if len(available_eligible_sorted) > 1:
                            person = random.choice(available_eligible_sorted[:3])
                        else:
                            person = available_eligible_sorted[0]
                    else:
                        # 如果没有未使用的，就从所有人员中选择
                        eligible_sorted = sorted(eligible, key=lambda x: x['自由度'], reverse=True)
                        if len(eligible_sorted) > 1:
                            person = random.choice(eligible_sorted[:3])
                        else:
                            person = eligible_sorted[0]
                else:
                    # 从自由度最高的人员中随机选择
                    eligible_sorted = sorted(eligible, key=lambda x: x['自由度'], reverse=True)
                    if len(eligible_sorted) > 1:
                        person = random.choice(eligible_sorted[:3])
                    else:
                        person = eligible_sorted[0]
            
            schedule[day][role] = person
            used.add(person['姓名'])
            print(f"  {role}: {person['姓名']} ({person['部门']}) - 自由度: {person['自由度']}")
        else:
            # 如果没有合适的人员，从所有有空的有效人员中选择
            all_eligible = [p for p in available_people if p['空闲时间'][day] and p['姓名'] != 'nan']
            if all_eligible:
                # 从所有有空人员中选择，优先考虑自由度高的人员
                all_eligible_sorted = sorted(all_eligible, key=lambda x: x['自由度'], reverse=True)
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
    # 重新读取模板表格，获取完整的结构
    template_df = pd.read_excel('平常周次/星航志愿服务团排班表--第九周.xlsx')
    
    # 创建一个与模板相同结构的DataFrame
    df = template_df.copy()
    
    # 处理每天对应的列索引，注意模板中"周一晚"写成了"周 一晚"
    day_mapping = {
        '周一晚': ['周一晚', '周 一晚'],
        '周二晚': ['周二晚'],
        '周三晚': ['周三晚'],
        '周四晚': ['周四晚'],
        '周五晚': ['周五晚'],
        '周六晚': ['周六晚'],
        '周天晚': ['周日晚']  # 模板中是"周日晚"，不是"周天晚"
    }
    
    day_columns = {}
    for day in day_mapping:
        for j in range(len(df.columns)):
            if df.iloc[1, j] in day_mapping[day]:
                day_columns[day] = j
                break
    
    # 填充每天的人员和手机号
    for day in day_columns:
        col = day_columns[day]
        
        # 按角色填充
        for i, role in enumerate(schedule_template['角色']):
            # 计算起始行：第3行开始是小组长，然后是小组成员1-6，每个角色占2行
            name_row = 2 + i * 2  # 姓名行
            phone_row = 3 + i * 2  # 电话行
            
            person = schedule[day][role]
            if person and person['姓名'] != 'nan':
                df.iloc[name_row, col] = person['姓名']
                df.iloc[phone_row, col] = person['手机号']
            else:
                # 如果没有合适的人员，保持模板中的默认值或留空
                pass
    
    # 保存Excel文件
    df.to_excel(f'测试/{filename}', index=False, header=False)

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

if __name__ == '__main__':
    main()