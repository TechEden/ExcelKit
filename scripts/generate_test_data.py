"""
生成各种场景的测试 Excel 文件
使用方法: python scripts/generate_test_data.py
输出目录: test_data/
"""
import os
import random
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side


OUTPUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'test_data')
os.makedirs(OUTPUT_DIR, exist_ok=True)


# ---------- 通用样式 ----------
HEADER_FONT = Font(name='宋体', size=10, bold=True)
HEADER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)
CELL_ALIGN = Alignment(horizontal='center', vertical='center')
TITLE_FILL = PatternFill(start_color='DCEEFB', end_color='DCEEFB', fill_type='solid')
SUBTITLE_FILL = PatternFill(start_color='F0F7E8', end_color='F0F7E8', fill_type='solid')
THIN_BORDER = Border(
    left=Side(style='thin', color='BFBFBF'),
    right=Side(style='thin', color='BFBFBF'),
    top=Side(style='thin', color='BFBFBF'),
    bottom=Side(style='thin', color='BFBFBF'),
)


def apply_style(ws, row_range, col_range, font=None, fill=None, alignment=None, border=None):
    for r in row_range:
        for c in col_range:
            cell = ws.cell(row=r, column=c)
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if alignment:
                cell.alignment = alignment
            if border:
                cell.border = border


def set_col_widths(ws, widths):
    for col_idx, w in enumerate(widths, 1):
        from openpyxl.utils import get_column_letter
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def save_wb(wb, filename):
    path = os.path.join(OUTPUT_DIR, filename)
    wb.save(path)
    print(f'✅ 已生成: {filename}')
    return path


# ======================================================================
# 场景 1：单 Sheet 拆分测试 —— 按部门拆分
# ======================================================================
def gen_single_sheet_split():
    wb = Workbook()
    ws = wb.active
    ws.title = '员工台账'

    # 单表头
    headers = ['序号', '姓名', '部门', '岗位', '入职日期', '基础工资', '绩效奖金', '补贴', '备注']
    ws.append(headers)
    apply_style(ws, [1], range(1, len(headers) + 1),
                font=HEADER_FONT, fill=TITLE_FILL, alignment=HEADER_ALIGN, border=THIN_BORDER)

    departments = ['研发部', '市场部', '行政部', '财务部', '人力资源部']
    positions = {
        '研发部': ['后端工程师', '前端工程师', '测试工程师', '架构师'],
        '市场部': ['市场专员', '品牌经理', '渠道经理'],
        '行政部': ['行政专员', '前台', '后勤主管'],
        '财务部': ['会计', '出纳', '财务经理'],
        '人力资源部': ['HRBP', '招聘专员', '培训主管'],
    }
    names = ['张三', '李四', '王五', '赵六', '孙七', '周八', '吴九', '郑十',
             '钱伟', '冯敏', '陈静', '褚强', '卫华', '蒋磊', '沈悦', '韩雪',
             '杨帆', '朱琳', '秦鹏', '许婷', '何军', '吕芳', '施涛', '张颖']

    start_date = datetime(2020, 1, 1)
    for i in range(60):
        dept = departments[i % len(departments)]
        pos = positions[dept][i % len(positions[dept])]
        name = names[i % len(names)] + (str(i // len(names) + 1) if i >= len(names) else '')
        join_date = start_date + timedelta(days=random.randint(0, 1500))
        base = random.randint(5000, 20000)
        bonus = random.randint(500, 8000)
        subsidy = random.choice([200, 500, 800, 1000])
        ws.append([
            i + 1,
            name,
            dept,
            pos,
            join_date.strftime('%Y-%m-%d'),
            base,
            bonus,
            subsidy,
            ''
        ])

    apply_style(ws, range(2, 62), range(1, len(headers) + 1),
                alignment=CELL_ALIGN, border=THIN_BORDER)
    set_col_widths(ws, [8, 14, 16, 20, 14, 12, 12, 10, 16])

    save_wb(wb, '01_单Sheet拆分_员工台账.xlsx')


# ======================================================================
# 场景 2：多 Sheet 拆分测试 —— 按季度多 Sheet，都有"记录人"字段
# ======================================================================
def gen_multi_sheet_split():
    wb = Workbook()
    wb.remove(wb.active)

    recorders = ['张伟', '李娜', '王强', '刘敏', '陈杰']
    sites = ['北京', '上海', '广州', '深圳', '杭州', '成都']
    items = ['笔记本电脑', '台式机', '显示器', '打印机', '服务器', '交换机', '路由器']

    seasons = [
        ('春季', ['2026-01', '2026-02', '2026-03']),
        ('夏季', ['2026-04', '2026-05', '2026-06']),
        ('秋季', ['2026-07', '2026-08', '2026-09']),
        ('冬季', ['2026-10', '2026-11', '2026-12']),
    ]

    headers = ['记录编号', '记录日期', '记录人', '地点', '资产名称', '资产型号',
               '数量', '单价', '总价', '使用状态', '备注']

    seq = 1
    for season_name, months in seasons:
        ws = wb.create_sheet(season_name)
        ws.append(headers)
        apply_style(ws, [1], range(1, len(headers) + 1),
                    font=HEADER_FONT, fill=TITLE_FILL, alignment=HEADER_ALIGN, border=THIN_BORDER)
        row = 2
        for month in months:
            for i in range(random.randint(8, 15)):
                day = random.randint(1, 28)
                site = random.choice(sites)
                item = random.choice(items)
                model = f'{item[:2]}-{random.randint(100, 999)}'
                qty = random.randint(1, 20)
                price = random.randint(500, 15000)
                state = random.choice(['在用', '闲置', '维修中'])
                ws.append([
                    seq,
                    f'{month}-{day:02d}',
                    random.choice(recorders),
                    site,
                    item,
                    model,
                    qty,
                    price,
                    qty * price,  # 公式列演示位，此处用值
                    state,
                    ''
                ])
                seq += 1
                row += 1

        apply_style(ws, range(2, row), range(1, len(headers) + 1),
                    alignment=CELL_ALIGN, border=THIN_BORDER)
        set_col_widths(ws, [12, 14, 12, 10, 16, 16, 8, 12, 12, 10, 18])

    save_wb(wb, '02_多Sheet拆分_四季资产记录.xlsx')


# ======================================================================
# 场景 3：多文件合并测试 —— 生成5个结构相同的分公司销售数据
# ======================================================================
def gen_multi_file_merge():
    subdirs = {
        '北京分公司': ['朝阳门店', '海淀门店', '国贸门店'],
        '上海分公司': ['浦东门店', '徐汇门店', '静安门店'],
        '广州分公司': ['天河门店', '越秀门店', '海珠门店'],
        '深圳分公司': ['南山门店', '福田门店', '罗湖门店'],
        '成都分公司': ['高新门店', '武侯门店', '锦江门店'],
    }
    products = ['产品A', '产品B', '产品C', '产品D', '产品E', '产品F']
    managers = ['王经理', '李经理', '张经理', '赵经理', '刘经理', '陈经理']

    for company, stores in subdirs.items():
        wb = Workbook()
        ws = wb.active
        ws.title = '销售明细'

        headers = ['订单编号', '订单日期', '分公司', '门店', '店长',
                   '产品名称', '规格', '数量', '单价', '金额', '备注']
        ws.append(headers)
        apply_style(ws, [1], range(1, len(headers) + 1),
                    font=HEADER_FONT, fill=TITLE_FILL, alignment=HEADER_ALIGN, border=THIN_BORDER)

        order_no = 1
        for m in range(1, 4):  # 3个月数据
            month_str = f'2026-{m:02d}'
            for _ in range(random.randint(12, 20)):
                day = random.randint(1, 28)
                store = random.choice(stores)
                manager = random.choice(managers)
                prod = random.choice(products)
                spec = random.choice(['标准版', '高级版', '专业版'])
                qty = random.randint(1, 30)
                price = random.randint(100, 5000)
                ws.append([
                    f'{company[:2]}{order_no:05d}',
                    f'{month_str}-{day:02d}',
                    company,
                    store,
                    manager,
                    prod,
                    spec,
                    qty,
                    price,
                    qty * price,
                    ''
                ])
                order_no += 1

        apply_style(ws, range(2, order_no + 1), range(1, len(headers) + 1),
                    alignment=CELL_ALIGN, border=THIN_BORDER)
        set_col_widths(ws, [14, 12, 14, 14, 12, 14, 10, 8, 12, 14, 16])
        save_wb(wb, f'03_合并源_{company}_销售明细.xlsx')


# ======================================================================
# 场景 4：带公式的场景 —— 含计算列
# ======================================================================
def gen_with_formulas():
    wb = Workbook()

    # Sheet1: 销售报表（含公式：金额 = 数量 * 单价，提成 = 金额 * 比例）
    ws1 = wb.active
    ws1.title = '销售提成表'
    headers1 = ['序号', '姓名', '部门', '产品', '数量', '单价', '金额', '提成比例', '提成金额', '实发合计']
    ws1.append(headers1)
    apply_style(ws1, [1], range(1, len(headers1) + 1),
                font=HEADER_FONT, fill=TITLE_FILL, alignment=HEADER_ALIGN, border=THIN_BORDER)

    names = ['周涛', '吴丽', '郑飞', '孙浩', '马琳', '黄俊', '徐娜', '朱强']
    depts = ['销售一部', '销售二部', '销售三部']
    products = ['套餐X', '套餐Y', '套餐Z', '增值包', '年度服务']

    for i in range(30):
        name = names[i % len(names)]
        dept = depts[i % len(depts)]
        prod = products[i % len(products)]
        qty = random.randint(2, 50)
        price = random.randint(200, 5000)
        ratio = random.choice([0.03, 0.05, 0.08, 0.1, 0.12])
        row_idx = i + 2
        ws1.append([
            i + 1,
            name,
            dept,
            prod,
            qty,
            price,
            f'=E{row_idx}*F{row_idx}',          # 金额公式
            ratio,
            f'=G{row_idx}*H{row_idx}',          # 提成金额公式
            f'=G{row_idx}+I{row_idx}'           # 实发合计公式
        ])

    apply_style(ws1, range(2, 32), range(1, len(headers1) + 1),
                alignment=CELL_ALIGN, border=THIN_BORDER)
    # 提成比例列百分比格式
    for r in range(2, 32):
        ws1.cell(row=r, column=8).number_format = '0%'
    set_col_widths(ws1, [8, 12, 14, 14, 10, 10, 14, 10, 14, 14])

    # Sheet2: 库存汇总（含 SUMIF / VLOOKUP 演示）
    ws2 = wb.create_sheet('库存汇总')
    ws2.append(['仓库编号', '仓库名称', '所在城市', 'SKU数', '库存总量', '库存价值'])
    apply_style(ws2, [1], range(1, 7),
                font=HEADER_FONT, fill=TITLE_FILL, alignment=HEADER_ALIGN, border=THIN_BORDER)
    cities = ['北京', '上海', '广州', '成都', '武汉', '西安']
    for i in range(6):
        sku_count = random.randint(50, 300)
        stock = random.randint(1000, 10000)
        r = i + 2
        ws2.append([
            f'WH{i + 1:03d}',
            f'{cities[i]}中心仓',
            cities[i],
            sku_count,
            stock,
            f'=D{r}*E{r}*100'  # 简化的估值公式
        ])
    apply_style(ws2, range(2, 8), range(1, 7),
                alignment=CELL_ALIGN, border=THIN_BORDER)
    set_col_widths(ws2, [12, 16, 12, 10, 12, 16])

    save_wb(wb, '04_带公式_销售与库存.xlsx')


# ======================================================================
# 场景 5：多行表头演示 —— 2行 + 合并单元格
# ======================================================================
def gen_multi_row_header():
    wb = Workbook()
    ws = wb.active
    ws.title = '项目预算执行'

    # 第1行：一级表头（含合并）
    row1 = ['', '', '基本信息', '', '', '', '', '预算数据', '', '', '', '执行数据', '', '', '']
    ws.append(row1)
    # 第2行：二级表头
    row2 = ['序号', '项目编码', '项目名称', '负责人', '部门', '立项时间', '项目类型',
            '年初预算', '调整金额', '调整后预算', '预算累计',
            '本月支出', '本年支出', '执行率', '备注']
    ws.append(row2)

    # 合并单元格：第1行的基本信息、预算数据、执行数据
    ws.merge_cells(start_row=1, start_column=3, end_row=1, end_column=7)  # 基本信息
    ws.merge_cells(start_row=1, start_column=8, end_row=1, end_column=11)  # 预算数据
    ws.merge_cells(start_row=1, start_column=12, end_row=1, end_column=15)  # 执行数据
    # 序号和项目编码各自合并两行
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)
    ws.merge_cells(start_row=1, start_column=2, end_row=2, end_column=2)

    # 样式
    apply_style(ws, [1, 2], range(1, 16),
                font=HEADER_FONT, alignment=HEADER_ALIGN, border=THIN_BORDER)
    ws.cell(1, 3).fill = TITLE_FILL
    ws.cell(1, 8).fill = SUBTITLE_FILL
    ws.cell(1, 12).fill = TITLE_FILL
    for c in range(1, 16):
        ws.cell(2, c).fill = PatternFill(start_color='EEF3FB', end_color='EEF3FB', fill_type='solid')

    # 数据
    project_types = ['系统建设', '硬件采购', '软件开发', '咨询服务', '运维服务']
    depts = ['信息中心', '财务部', '运维部', '综合部']
    leaders = ['马总', '牛总', '杨总', '黄总', '周总']

    start_date = datetime(2026, 1, 1)
    for i in range(25):
        ptype = project_types[i % len(project_types)]
        dept = depts[i % len(depts)]
        leader = leaders[i % len(leaders)]
        start_d = start_date + timedelta(days=random.randint(0, 180))
        budget0 = random.randint(100000, 1000000)
        adjust = random.choice([0, 0, 0, random.randint(-50000, 200000)])
        adjusted_budget = max(budget0 + adjust, 0)
        spent_m = random.randint(0, min(300000, adjusted_budget))
        spent_y = random.randint(spent_m, adjusted_budget)
        r = i + 3
        ws.append([
            i + 1,
            f'P{2026000 + i}',
            f'{ptype}项目_{i + 1}',
            leader,
            dept,
            start_d.strftime('%Y-%m-%d'),
            ptype,
            budget0,
            adjust,
            f'=H{r}+I{r}',               # 调整后预算
            f'=J{r}',                     # 预算累计 = 调整后预算
            spent_m,
            spent_y,
            f'=IF(J{r}=0,0,M{r}/J{r})',   # 执行率
            ''
        ])

    apply_style(ws, range(3, 28), range(1, 16),
                alignment=CELL_ALIGN, border=THIN_BORDER)
    # 执行率百分比格式
    for r in range(3, 28):
        ws.cell(row=r, column=14).number_format = '0.00%'
    set_col_widths(ws, [8, 12, 22, 10, 14, 12, 12, 12, 12, 14, 12, 12, 12, 10, 14])

    save_wb(wb, '05_多行表头_项目预算执行.xlsx')


# ======================================================================
# 场景 6：复杂多表头演示（3行表头 + 多层合并）
# ======================================================================
def gen_complex_multi_header():
    wb = Workbook()
    ws = wb.active
    ws.title = '经营数据看板'

    # 第1行：超级表头
    row1 = ['公司经营数据看板', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '']
    ws.append(row1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
    ws.cell(1, 1).font = Font(name='宋体', size=14, bold=True)
    ws.cell(1, 1).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(1, 1).fill = PatternFill(start_color='BCD9F0', end_color='BCD9F0', fill_type='solid')

    # 第2行：一级分组
    row2 = ['', '', '', '', '销售指标', '', '', '', '', '利润指标', '', '', '', '', '']
    ws.append(row2)
    ws.merge_cells(start_row=2, start_column=1, end_row=3, end_column=1)   # 月份
    ws.merge_cells(start_row=2, start_column=2, end_row=3, end_column=2)   # 门店数
    ws.merge_cells(start_row=2, start_column=3, end_row=3, end_column=3)   # 客单价
    ws.merge_cells(start_row=2, start_column=4, end_row=3, end_column=4)   # 订单数
    ws.merge_cells(start_row=2, start_column=5, end_row=2, end_column=9)   # 销售指标
    ws.merge_cells(start_row=2, start_column=10, end_row=2, end_column=13)  # 利润指标
    ws.merge_cells(start_row=2, start_column=14, end_row=3, end_column=14)  # 备注

    # 第3行：二级分组
    row3 = ['月份', '门店数', '客单价', '订单数',
            '线上销售', '线下销售', '总销售', '目标完成率', '环比',
            '毛利', '费用', '净利润', '利润率',
            '备注']
    ws.append(row3)

    # 样式
    for r in [2, 3]:
        apply_style(ws, [r], range(1, 15),
                    font=HEADER_FONT, alignment=HEADER_ALIGN, border=THIN_BORDER)
    for c in range(5, 10):
        ws.cell(2, c).fill = TITLE_FILL
    for c in range(10, 14):
        ws.cell(2, c).fill = SUBTITLE_FILL
    for c in range(1, 15):
        ws.cell(3, c).fill = PatternFill(start_color='EEF3FB', end_color='EEF3FB', fill_type='solid')

    # 数据
    months = [f'2026-{m:02d}' for m in range(1, 9)]
    for i, m in enumerate(months):
        stores = random.randint(12, 20)
        avg_price = random.randint(150, 400)
        orders = random.randint(2000, 8000)
        online = random.randint(200000, 800000)
        offline = random.randint(100000, 500000)
        target = online + offline + random.randint(-100000, 300000)
        gross = int((online + offline) * random.uniform(0.25, 0.45))
        expense = int(gross * random.uniform(0.4, 0.7))
        net_p = gross - expense
        r = i + 4
        ws.append([
            m,
            stores,
            avg_price,
            orders,
            online,
            offline,
            f'=E{r}+F{r}',                      # 总销售
            f'=IF({target}=0,0,G{r}/{target})',  # 目标完成率
            '' if i == 0 else f'=IF(G{r-1}=0,0,(G{r}-G{r-1})/G{r-1})',  # 环比
            gross,
            expense,
            f'=J{r}-K{r}',                      # 净利润
            f'=IF(G{r}=0,0,L{r}/G{r})',         # 利润率
            ''
        ])

    apply_style(ws, range(4, 12), range(1, 15),
                alignment=CELL_ALIGN, border=THIN_BORDER)
    # 百分比格式
    for r in range(4, 12):
        ws.cell(row=r, column=8).number_format = '0.00%'
        ws.cell(row=r, column=9).number_format = '0.00%'
        ws.cell(row=r, column=13).number_format = '0.00%'

    set_col_widths(ws, [10, 10, 10, 10, 14, 14, 14, 12, 12, 14, 12, 14, 12, 20])
    ws.row_dimensions[1].height = 30

    save_wb(wb, '06_复杂多表头_经营数据看板.xlsx')


# ======================================================================
# 主函数
# ======================================================================
def main():
    print(f'\n📁 测试文件输出目录: {OUTPUT_DIR}\n')
    gen_single_sheet_split()        # 01
    gen_multi_sheet_split()         # 02
    gen_multi_file_merge()          # 03 生成5个文件
    gen_with_formulas()             # 04
    gen_multi_row_header()          # 05
    gen_complex_multi_header()      # 06
    print(f'\n🎉 全部生成完毕！共 {len(os.listdir(OUTPUT_DIR))} 个文件\n')


if __name__ == '__main__':
    main()
