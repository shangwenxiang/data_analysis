import xlrd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
import os
from datetime import datetime
import sys
import glob

# 设置中文字体 - 使用系统字体
try:
    # macOS 系统字体
    font_path = '/System/Library/Fonts/PingFang.ttc'
    if os.path.exists(font_path):
        zhfont = fm.FontProperties(fname=font_path)
    else:
        # 备选字体
        zhfont = fm.FontProperties(family='Apple Color Emoji')
except:
    zhfont = None

plt.rcParams['font.sans-serif'] = ['PingFang SC', 'SimHei', 'Helvetica Neue', 'Arial']
plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['figure.dpi'] = 100

def get_excel_file():
    """
    获取Excel文件路径
    优先级:
    1. 命令行参数
    2. 自动检测
    """
    # 1. 检查命令行参数
    if len(sys.argv) > 1:
        excel_file = sys.argv[1]
        if os.path.exists(excel_file):
            return excel_file
        else:
            print(f"❌ 错误: 文件不存在 - {excel_file}")
            return None
    
    # 2. 自动检测
    search_dirs = [
        os.path.dirname(os.path.abspath(__file__)),  # 脚本目录
        os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),  # 项目根目录
        os.getcwd(),  # 当前目录
    ]
    
    for search_dir in search_dirs:
        for pattern in ['*.xls', '*.xlsx']:
            files = glob.glob(os.path.join(search_dir, pattern))
            if files:
                return files[0]
    
    print("❌ 错误: 无法找到Excel文件")
    print("\n使用方法: python3 generate_charts_improved.py /path/to/file.xls")
    return None

file_path = get_excel_file()
if not file_path:
    sys.exit(1)

try:
    book = xlrd.open_workbook(file_path)
    
    # 创建图表 - 增大尺寸，改进布局
    fig = plt.figure(figsize=(16, 10))
    fig.suptitle('丁香园商铺数据分析报告', fontsize=18, fontweight='bold', y=0.98)
    
    # ===== 第一个图表: 商铺浏览量趋势 =====
    sheet1 = book.sheet_by_name('商铺浏览量')
    
    # 提取数据 (跳过前4行)
    dates = []
    visits = []
    
    for i in range(4, sheet1.nrows):
        row = sheet1.row_values(i)
        if row[0] and row[1]:
            dates.append(row[0])
            try:
                visits.append(int(float(row[1])))
            except:
                pass
    
    print("=" * 70)
    print("1. 商铺浏览量分析")
    print("=" * 70)
    print(f"数据时间范围: {dates[0]} 至 {dates[-1]}")
    print(f"共{len(dates)}个月份的数据")
    
    max_visit = max(visits)
    min_visit = min(visits)
    max_idx = visits.index(max_visit)
    min_idx = visits.index(min_visit)
    
    print(f"最高访问量: {max_visit:.0f} (日期: {dates[max_idx]})")
    print(f"最低访问量: {min_visit:.0f} (日期: {dates[min_idx]})")
    print(f"平均访问量: {sum(visits)/len(visits):.0f}")
    print(f"总访问量: {sum(visits):.0f}")
    
    # 分析异常点
    print("\n" + "=" * 70)
    print("异常时间分析")
    print("=" * 70)
    
    # 计算月环比
    for i in range(1, len(visits)):
        change_rate = ((visits[i] - visits[i-1]) / visits[i-1]) * 100
        if abs(change_rate) > 20:  # 环比变化超过20%
            trend = "↑ 上升" if change_rate > 0 else "↓ 下降"
            print(f"{dates[i-1]} → {dates[i]}: {trend} {abs(change_rate):.1f}% "
                  f"({visits[i-1]:.0f} → {visits[i]:.0f})")
    
    # 绘制第一个图表
    ax1 = plt.subplot(2, 1, 1)
    x_pos = range(len(dates))
    bars1 = ax1.bar(x_pos, visits, color='steelblue', alpha=0.8, edgecolor='darkblue', linewidth=1.5)
    
    # 添加数值标签到柱子上
    for i, (bar, value) in enumerate(zip(bars1, visits)):
        height = bar.get_height()
        # 每隔2个柱子显示一个标签，避免拥挤
        if i % 2 == 0:
            ax1.text(bar.get_x() + bar.get_width()/2., height + 1000,
                    f'{int(value):,}',
                    ha='center', va='bottom', fontsize=8, fontweight='bold')
    
    # 突出最高和最低点
    ax1.bar(max_idx, max_visit, color='red', alpha=0.7, edgecolor='darkred', linewidth=2)
    ax1.bar(min_idx, min_visit, color='orange', alpha=0.7, edgecolor='darkorange', linewidth=2)
    
    ax1.set_xlabel('日期 (年-月)', fontsize=11, fontweight='bold')
    ax1.set_ylabel('访问量 (次)', fontsize=11, fontweight='bold')
    ax1.set_title('商铺浏览量趋势（按月）', fontsize=13, fontweight='bold', pad=15)
    ax1.set_xticks(x_pos)
    ax1.set_xticklabels([d[:7] for d in dates], rotation=45, ha='right', fontsize=9)
    ax1.grid(axis='y', alpha=0.3, linestyle='--')
    ax1.set_axisbelow(True)
    
    # 添加平均线
    avg_visit = sum(visits) / len(visits)
    ax1.axhline(y=avg_visit, color='green', linestyle='--', linewidth=2, alpha=0.5, label=f'平均值: {avg_visit:.0f}')
    ax1.legend(loc='upper left', fontsize=10)
    
    # ===== 第二个图表: 访问来源分析 =====
    sheet2 = book.sheet_by_name('访问来源')
    
    sources = []
    source_visits = []
    
    for i in range(6, sheet2.nrows):
        row = sheet2.row_values(i)
        if row[1] and row[2]:
            sources.append(row[1])
            try:
                source_visits.append(int(float(row[2])))
            except:
                pass
    
    print("\n" + "=" * 70)
    print("2. 流量访问来源分析")
    print("=" * 70)
    print(f"来源渠道数: {len(sources)}")
    print(f"总访问量: {sum(source_visits):.0f}")
    print("\n访问来源排序:")
    for j, (source, visit_count) in enumerate(zip(sources, source_visits), 1):
        percentage = (visit_count / sum(source_visits)) * 100
        print(f"  {j:2d}. {source:15s}: {visit_count:7d} ({percentage:5.2f}%)")
    
    # 绘制第二个图表
    ax2 = plt.subplot(2, 1, 2)
    colors = plt.cm.Set3(range(len(sources)))
    bars2 = ax2.barh(range(len(sources)), source_visits, color=colors, edgecolor='black', 
                      alpha=0.8, linewidth=1.5)
    
    # 添加数值标签
    for i, (bar, value) in enumerate(zip(bars2, source_visits)):
        width = bar.get_width()
        percentage = (value / sum(source_visits)) * 100
        ax2.text(width, bar.get_y() + bar.get_height()/2.,
                f' {int(value):,} ({percentage:.2f}%)',
                ha='left', va='center', fontsize=10, fontweight='bold')
    
    ax2.set_yticks(range(len(sources)))
    ax2.set_yticklabels(sources, fontsize=11)
    ax2.set_xlabel('访问量 (次)', fontsize=11, fontweight='bold')
    ax2.set_title('流量访问来源排名', fontsize=13, fontweight='bold', pad=15)
    ax2.grid(axis='x', alpha=0.3, linestyle='--')
    ax2.set_axisbelow(True)
    ax2.invert_yaxis()
    
    plt.tight_layout()
    
    # 生成输出目录和文件路径
    file_dir = os.path.dirname(file_path)
    file_name = os.path.basename(file_path)
    dir_name = os.path.splitext(file_name)[0]
    output_dir = os.path.join(file_dir, dir_name)
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    # 保存图表
    output_path = os.path.join(output_dir, '丁香园数据分析图表_改进版.png')
    plt.savefig(output_path, dpi=300, bbox_inches='tight')
    print("\n" + "=" * 70)
    print(f"✓ 改进版图表已保存到: {output_path}")
    print("=" * 70)
    
except Exception as e:
    print(f"错误: {e}")
    import traceback
    traceback.print_exc()
