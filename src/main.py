import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import random
import time
from datetime import datetime

# --- 1. 辅助函数：生成18位复杂学号 ---
def generate_student_id(enrollment_timestamp):
    """
    生成规则：5位随机数 + 10位时间戳 + 3位随机数 = 18位
    """
    # 1. 前5位随机数 (10000-99999)
    prefix = random.randint(10000, 99999)

    # 2. 中间10位时间戳 (入学时间)
    # 确保是整数形式，例如 1696137600
    timestamp_part = int(enrollment_timestamp)

    # 3. 后3位随机数 (0-999, 补零对齐，例如 007)
    suffix = random.randint(0, 999)

    # 拼接成字符串
    # f"{suffix:03d}" 表示将数字格式化为3位，不足补0
    student_id = f"{prefix}{timestamp_part}{suffix:03d}"

    return student_id

# --- 2. 创建工作簿 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "学生档案表"

# --- 3. 写入标题 ---
ws.merge_cells("A1:G1")  # 注意：因为增加了一列，这里合并到 G1
title_cell = ws["A1"]
title_cell.value = "2026年度学生详细档案统计表"
title_cell.font = Font(name="微软雅黑", size=18, bold=True, color="FFFFFF")
title_cell.fill = PatternFill("solid", fgColor="4472C4")
title_cell.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 30

# --- 4. 写入表头 ---
# 增加了 "入学时间" 列
headers = ["学号", "姓名", "语文", "数学", "英语", "班级", "入学时间"]
ws.append(headers)

# --- 5. 模拟数据并写入 ---
# 定义一个基准入学时间：2023年9月1日 08:00:00
base_enrollment_dt = datetime(2023, 9, 1, 8, 0, 0)
# 转为时间戳
base_timestamp = base_enrollment_dt.timestamp()

data_count = 20  # 模拟生成20条数据
for i in range(data_count):
    # 随机生成姓名
    name = f"学生{i+1:02d}"

    # 生成18位学号
    # 为了让数据看起来真实，每个人的入学时间戳在原基础上随机浮动 +/- 10000秒
    random_offset = random.randint(-10000, 10000)
    current_timestamp = base_timestamp + random_offset
    student_id = generate_student_id(current_timestamp)

    # 格式化入学时间字符串：xxxx年xx月xx日 xx:xx:xx
    # 同样加上随机偏移量来生成具体时间
    current_dt = base_enrollment_dt.fromtimestamp(current_timestamp)
    enrollment_time_str = current_dt.strftime("%Y年%m月%d日 %H:%M:%S")

    # 组装行数据
    row_data = [
        student_id,       # 18位学号
        name,             # 姓名
        random.randint(60, 100), # 语文
        random.randint(60, 100), # 数学
        random.randint(60, 100), # 英语
        random.choice(["一班", "二班", "三班"]), # 班级
        enrollment_time_str   # 新增的入学时间列
    ]

    ws.append(row_data)

# --- 6. 样式美化与进阶设置 ---

# 1. 设置列宽 (因为有7列了，所以这里增加了宽度定义)
# A:学号(20), B:姓名(10), C:语文(10), D:数学(10), E:英语(10), F:班级(10), G:入学时间(25)
column_widths = [20, 10, 10, 10, 10, 10, 25]
for i, width in enumerate(column_widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = width

# 2. 设置表头样式 (第2行)
header_fill = PatternFill("solid", fgColor="D9E1F2")
header_font = Font(bold=True, color="000000")
header_alignment = Alignment(horizontal="center", vertical="center")

for cell in ws[2]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = header_alignment

# 3. 设置数据居中对齐 (从第3行开始到最后)
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

for row in ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=1, max_col=7):
    for cell in row:
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
        # 特殊处理：入学时间列（第7列/G列）文字较多，可以设置为左对齐或者自动换行，这里保持居中
        if cell.column == 7:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# 4. 冻结窗格 (冻结标题和表头，即冻结到第2行，所以选A3)
ws.freeze_panes = "A3"

# 5. 添加自动筛选 (范围更新为 A2:G...)
ws.auto_filter.ref = f"A2:G{ws.max_row}"

# --- 7. 保存文件 ---
filename = "学生档案统计表_18位学号版.xlsx"
wb.save(filename)
print(f"✅ Excel文件已生成：{filename}")