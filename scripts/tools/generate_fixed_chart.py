import xlrd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np
import os
import sys
import glob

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
    print("\n使用方法: python3 generate_fixed_chart.py /path/to/file.xls")
    return None

file_path = get_excel_file()
if not file_path:
    sys.exit(1)

try:
    book = xlrd.open_workbook(file_path)
    
    # 创建图表 - 使用英文标签避免字体问题
    fig = plt.figure(figsize=(18, 11))
    fig.suptitle('Dingxianggyuan Store Data Analysis Report', 
                 fontsize=20, fontweight='bold', y=0.98)
    
    # ===== 第一个图表: 商铺浏览量趋势 =====
    sheet1 = book.sheet_by_name('商铺浏览量')
    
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
    
    # 创建日期标签（月份）
    month_labels = [f"{d[:7].replace('-', '/')}" for d in dates]
    
    # 绘制第一个图表
    ax1 = plt.subplot(2, 1, 1)
    x_pos = np.arange(len(dates))
    bars1 = ax1.bar(x_pos, visits, color='steelblue', alpha=0.8, 
                    edgecolor='darkblue', linewidth=1.5, width=0.7)
    
    # 添加数值标签到柱子上
    for i, (bar, value) in enumerate(zip(bars1, visits)):
        height = bar.get_height()
        # 每个柱子都显示数值
        if i % 2 == 0:  # 避免拥挤，每隔一个显示
            ax1.text(bar.get_x() + bar.get_width()/2., height + 1500,
                    f'{int(value):,}',
                    ha='center', va='bottom', fontsize=8, fontweight='bold',
                    color='darkblue')
    
    # 突出最高和最低点
    max_visit = max(visits)
    min_visit = min(visits)
    max_idx = visits.index(max_visit)
    min_idx = visits.index(min_visit)
    
    # 重新着色最高和最低点
    bars1[max_idx].set_color('red')
    bars1[max_idx].set_alpha(0.9)
    bars1[min_idx].set_color('orange')
    bars1[min_idx].set_alpha(0.9)
    
    # 添加数值标签到特殊点
    ax1.text(max_idx, max_visit + 2500, f'MAX\n{int(max_visit):,}',
            ha='center', va='bottom', fontsize=9, fontweight='bold',
            color='red', bbox=dict(boxstyle='round,pad=0.3', 
            facecolor='yellow', alpha=0.7))
    
    ax1.text(min_idx, min_visit - 3000, f'MIN\n{int(min_visit):,}',
            ha='center', va='top', fontsize=9, fontweight='bold',
            color='darkred', bbox=dict(boxstyle='round,pad=0.3',
            facecolor='lightyellow', alpha=0.7))
    
    ax1.set_xlabel('Date (YYYY-MM)', fontsize=12, fontweight='bold')
    ax1.set_ylabel('Visits (counts)', fontsize=12, fontweight='bold')
    ax1.set_title('Store Browse Volume Trend (Monthly)', 
                  fontsize=13, fontweight='bold', pad=15)
    ax1.set_xticks(x_pos)
    ax1.set_xticklabels(month_labels, rotation=45, ha='right', fontsize=9)
    ax1.grid(axis='y', alpha=0.3, linestyle='--', linewidth=0.7)
    ax1.set_axisbelow(True)
    
    # 添加平均线
    avg_visit = sum(visits) / len(visits)
    ax1.axhline(y=avg_visit, color='green', linestyle='--', linewidth=2, 
               alpha=0.5, label=f'Average: {avg_visit:,.0f}')
    ax1.legend(loc='upper left', fontsize=11, framealpha=0.9)
    
    # 设置Y轴范围
    ax1.set_ylim(0, max(visits) * 1.15)
    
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
    
    # 转换中文标签为英文（主要来源）
    source_labels = []
    for source in sources:
        if '直接' in source:
            source_labels.append('Direct Visit')
        elif '丁香通' in source:
            source_labels.append('DingxiangHub')
        elif '百度' in source:
            source_labels.append('Baidu')
        elif '360' in source:
            source_labels.append('360 Search')
        elif '必应' in source:
            source_labels.append('Bing')
        elif '其他' in source:
            source_labels.append('Others')
        elif '神马' in source:
            source_labels.append('Shenma')
        elif '谷歌' in source:
            source_labels.append('Google')
        elif '腾讯' in source:
            source_labels.append('QQ/Tencent')
        elif '文献' in source:
            source_labels.append('Literature')
        else:
            source_labels.append(source)
    
    # 绘制第二个图表
    ax2 = plt.subplot(2, 1, 2)
    colors = plt.cm.Set3(np.arange(len(sources)))
    # 为最大值特殊着色
    colors_list = list(colors)
    max_source_idx = source_visits.index(max(source_visits))
    colors_list[max_source_idx] = [0.2, 0.8, 0.2, 1.0]  # 亮绿色
    colors = colors_list
    
    y_pos = np.arange(len(sources))
    bars2 = ax2.barh(y_pos, source_visits, color=colors, 
                     edgecolor='black', alpha=0.85, linewidth=1.5)
    
    # 添加数值标签
    for i, (bar, value) in enumerate(zip(bars2, source_visits)):
        width = bar.get_width()
        percentage = (value / sum(source_visits)) * 100
        label_text = f' {int(value):,} ({percentage:.1f}%)'
        
        ax2.text(width, bar.get_y() + bar.get_height()/2.,
                label_text,
                ha='left', va='center', fontsize=10, fontweight='bold')
    
    ax2.set_yticks(y_pos)
    ax2.set_yticklabels(source_labels, fontsize=11)
    ax2.set_xlabel('Visits (counts)', fontsize=12, fontweight='bold')
    ax2.set_title('Traffic Source Distribution', fontsize=13, fontweight='bold', pad=15)
    ax2.grid(axis='x', alpha=0.3, linestyle='--', linewidth=0.7)
    ax2.set_axisbelow(True)
    ax2.invert_yaxis()
    
    # 设置X轴范围
    ax2.set_xlim(0, max(source_visits) * 1.15)
    
    plt.tight_layout()
    
    # 生成输出目录和文件路径
    file_dir = os.path.dirname(file_path)
    file_name = os.path.basename(file_path)
    dir_name = os.path.splitext(file_name)[0]
    output_dir = os.path.join(file_dir, dir_name)
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    # 保存图表
    output_path = os.path.join(output_dir, 'Store_Analysis_Chart_Fixed.png')
    plt.savefig(output_path, dpi=300, bbox_inches='tight')
    
    print("=" * 70)
    print("Chart Generation Report")
    print("=" * 70)
    print(f"✓ High-quality chart saved to: {output_path}")
    print(f"✓ Chart size: {fig.get_figwidth():.1f}x{fig.get_figheight():.1f} inches")
    print(f"✓ Resolution: 300 DPI")
    print(f"✓ Language: English labels (avoids font issues)")
    print("=" * 70)
    
except Exception as e:
    print(f"Error: {e}")
    import traceback
    traceback.print_exc()
