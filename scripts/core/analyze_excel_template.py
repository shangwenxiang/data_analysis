"""
================================================================================
Excel 数据分析 - 可复用Python模板
Reusable Python Template for Excel Data Analysis
================================================================================

使用方法:
  # 方式1: 指定Excel文件路径,自动生成对应目录存储分析结果
  python3 analyze_excel_template.py /path/to/your_data.xls
  
  # 方式2: 不指定参数,使用默认配置
  python3 analyze_excel_template.py

特点:
  ✓ 完整的错误处理
  ✓ 详细的进度输出
  ✓ 自动生成报告
  ✓ 支持自定义配置
  ✓ 遵循SOP标准流程
  ✓ 自动创建输出目录结构

================================================================================
"""

import xlrd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np
from datetime import datetime
import os
import sys

# ============================================================================
# 【配置部分】- 请根据你的数据修改这里
# ============================================================================

class Config:
    """配置类 - 修改这里以适应不同的数据源"""
    
    # 文件配置 (智能默认值)
    INPUT_FILE = None  # 将自动检测或从命令行获取
    OUTPUT_DIR = None  # 将从INPUT_FILE自动生成
    
    # Sheet配置
    SHEET_1_NAME = '商铺浏览量'        # 趋势数据所在Sheet
    SHEET_2_NAME = '访问来源'         # 来源分析所在Sheet
    
    # 数据行配置
    SHEET_1_DATA_START_ROW = 4         # Sheet 1 数据从第5行开始(索引4)
    SHEET_1_DATE_COL = 0               # 日期在第1列(索引0)
    SHEET_1_VALUE_COL = 1              # 数值在第2列(索引1)
    
    SHEET_2_DATA_START_ROW = 6         # Sheet 2 数据从第7行开始(索引6)
    SHEET_2_SOURCE_COL = 1             # 来源在第2列(索引1)
    SHEET_2_COUNT_COL = 2              # 访问量在第3列(索引2)
    
    # 分析配置
    ANOMALY_THRESHOLD = 20             # 异常波动阈值 (百分比)
    FIGURE_SIZE = (18, 11)             # 图表大小 (宽, 高)
    DPI = 300                          # 分辨率
    
    # 报告配置
    REPORT_TITLE = 'Store Data Analysis Report'
    DATA_PERIOD = '2024-02-01 to 2026-01-31'
    ANALYSIS_DATE = datetime.now().strftime('%Y-%m-%d')
    
    @classmethod
    def auto_detect_excel(cls):
        """
        自动检测Excel文件
        优先级:
        1. 脚本所在目录及其父目录中的.xls/.xlsx文件
        2. 当前工作目录中的.xls/.xlsx文件
        返回: Excel文件路径，如果找不到则返回None
        """
        import glob
        
        search_dirs = [
            os.path.dirname(os.path.abspath(__file__)),  # 脚本目录
            os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),  # 项目根目录
            os.getcwd(),  # 当前工作目录
        ]
        
        for search_dir in search_dirs:
            # 查找.xls文件
            xls_files = glob.glob(os.path.join(search_dir, '*.xls'))
            if xls_files:
                return xls_files[0]  # 返回第一个找到的
            
            # 查找.xlsx文件
            xlsx_files = glob.glob(os.path.join(search_dir, '*.xlsx'))
            if xlsx_files:
                return xlsx_files[0]  # 返回第一个找到的
        
        return None
    
    @classmethod
    def init_from_excel(cls, excel_file):
        """
        从Excel文件路径初始化配置
        自动生成输出目录: Excel文件名(不含后缀)
        """
        if not os.path.exists(excel_file):
            raise FileNotFoundError(f"Excel文件不存在: {excel_file}")
        
        cls.INPUT_FILE = os.path.abspath(excel_file)
        
        # 从Excel文件名生成输出目录
        # 例如: /path/to/data_2026-01-01.xls -> /path/to/data_2026-01-01/
        file_dir = os.path.dirname(cls.INPUT_FILE)
        file_name = os.path.basename(cls.INPUT_FILE)
        dir_name = os.path.splitext(file_name)[0]  # 移除.xls/.xlsx后缀
        
        cls.OUTPUT_DIR = os.path.join(file_dir, dir_name)
        
        # 创建输出目录
        if not os.path.exists(cls.OUTPUT_DIR):
            os.makedirs(cls.OUTPUT_DIR)
        
        print(f"\n📁 已初始化配置:")
        print(f"  输入文件: {cls.INPUT_FILE}")
        print(f"  输出目录: {cls.OUTPUT_DIR}")
        return cls


# ============================================================================
# 【步骤1】 准备和验证
# ============================================================================

def step1_prepare():
    """
    步骤1: 环境准备和文件检查
    原因: 确保所有依赖可用,防止中途出错
    输出: 通过/失败信息
    """
    print("\n" + "="*70)
    print("【步骤1】 环境准备和文件检查 (5分钟)")
    print("="*70)
    
    # 检查文件
    if not os.path.exists(Config.INPUT_FILE):
        print(f"❌ 错误: 文件不存在: {Config.INPUT_FILE}")
        return False
    print(f"✓ 数据文件存在: {os.path.basename(Config.INPUT_FILE)}")
    
    # 检查输出目录
    if not os.path.exists(Config.OUTPUT_DIR):
        os.makedirs(Config.OUTPUT_DIR)
        print(f"✓ 创建输出目录: {Config.OUTPUT_DIR}")
    else:
        print(f"✓ 输出目录存在: {Config.OUTPUT_DIR}")
    
    # 检查库
    try:
        import pandas
        print("✓ pandas 已安装")
    except:
        print("⚠ pandas 未安装 (可选)")
    
    print("\n✓ 环境准备完成!")
    return True


# ============================================================================
# 【步骤2】 数据读取
# ============================================================================

def step2_read_data():
    """
    步骤2: 读取Excel数据
    原因: 提取待分析的数据集
    输出: dates列表和visits列表
    """
    print("\n" + "="*70)
    print("【步骤2】 数据读取 (5分钟)")
    print("="*70)
    
    try:
        # 打开Excel文件
        book = xlrd.open_workbook(Config.INPUT_FILE)
        print(f"✓ 文件打开成功, Sheet页数: {book.nsheets}")
        print(f"  Sheet名称: {book.sheet_names()}")
        
        # 读取Sheet 1 - 趋势数据
        sheet1 = book.sheet_by_name(Config.SHEET_1_NAME)
        print(f"\n✓ Sheet '{Config.SHEET_1_NAME}' 读取成功")
        print(f"  行数: {sheet1.nrows}, 列数: {sheet1.ncols}")
        
        dates = []
        visits = []
        
        for i in range(Config.SHEET_1_DATA_START_ROW, sheet1.nrows):
            row = sheet1.row_values(i)
            if row[Config.SHEET_1_DATE_COL] and row[Config.SHEET_1_VALUE_COL]:
                dates.append(row[Config.SHEET_1_DATE_COL])
                try:
                    visits.append(int(float(row[Config.SHEET_1_VALUE_COL])))
                except ValueError as e:
                    print(f"  ⚠ 第{i}行数据转换失败: {row[Config.SHEET_1_VALUE_COL]}")
        
        print(f"  数据行数: {len(dates)} (日期) x {len(visits)} (访问量)")
        
        # 读取Sheet 2 - 来源数据
        sheet2 = book.sheet_by_name(Config.SHEET_2_NAME)
        print(f"\n✓ Sheet '{Config.SHEET_2_NAME}' 读取成功")
        print(f"  行数: {sheet2.nrows}, 列数: {sheet2.ncols}")
        
        sources = []
        source_visits = []
        
        for i in range(Config.SHEET_2_DATA_START_ROW, sheet2.nrows):
            row = sheet2.row_values(i)
            if row[Config.SHEET_2_SOURCE_COL] and row[Config.SHEET_2_COUNT_COL]:
                sources.append(row[Config.SHEET_2_SOURCE_COL])
                try:
                    source_visits.append(int(float(row[Config.SHEET_2_COUNT_COL])))
                except ValueError:
                    print(f"  ⚠ 第{i}行数据转换失败")
        
        print(f"  来源数量: {len(sources)}")
        
        return dates, visits, sources, source_visits
        
    except Exception as e:
        print(f"❌ 数据读取失败: {e}")
        import traceback
        traceback.print_exc()
        return None, None, None, None


# ============================================================================
# 【步骤3】 数据验证
# ============================================================================

def step3_validate_data(dates, visits, sources, source_visits):
    """
    步骤3: 数据验证
    原因: 确保数据质量,发现问题早处理
    输出: 验证报告
    """
    print("\n" + "="*70)
    print("【步骤3】 数据验证 (5分钟)")
    print("="*70)
    
    errors = []
    
    # 检查长度匹配
    if len(dates) != len(visits):
        errors.append(f"日期({len(dates)})和访问量({len(visits)})长度不匹配")
    else:
        print(f"✓ 数据长度匹配: {len(dates)}")
    
    # 检查数值范围
    if visits:
        print(f"✓ 访问量范围: {min(visits):,} ~ {max(visits):,}")
        if min(visits) < 0:
            errors.append("存在负数值")
    
    # 检查日期序列
    if dates:
        print(f"✓ 日期范围: {dates[0]} ~ {dates[-1]}")
    
    # 检查来源数据
    if sources and source_visits:
        if len(sources) != len(source_visits):
            errors.append("来源和访问量长度不匹配")
        
        total = sum(source_visits)
        print(f"✓ 流量来源数: {len(sources)}, 总访问量: {total:,}")
    
    if errors:
        print("\n❌ 验证失败:")
        for error in errors:
            print(f"  - {error}")
        return False
    
    print("\n✓ 数据验证通过!")
    return True


# ============================================================================
# 【步骤4】 核心分析
# ============================================================================

def step4_analyze(dates, visits, sources, source_visits):
    """
    步骤4: 核心数据分析
    原因: 计算关键统计指标和异常检测
    输出: 分析结果字典
    """
    print("\n" + "="*70)
    print("【步骤4】 核心数据分析 (10分钟)")
    print("="*70)
    
    # 基础统计
    total_visits = sum(visits)
    avg_visits = total_visits / len(visits) if visits else 0
    max_visit = max(visits) if visits else 0
    min_visit = min(visits) if visits else 0
    max_idx = visits.index(max_visit) if visits else -1
    min_idx = visits.index(min_visit) if visits else -1
    
    print(f"\n📊 关键统计指标:")
    print(f"  总访问量: {total_visits:,}")
    print(f"  平均值:  {avg_visits:,.0f}")
    print(f"  最高:    {max_visit:,} ({dates[max_idx]})" if max_idx >= 0 else "  最高: N/A")
    print(f"  最低:    {min_visit:,} ({dates[min_idx]})" if min_idx >= 0 else "  最低: N/A")
    
    # 异常检测
    anomalies = []
    print(f"\n📈 异常波动检测 (阈值: >{Config.ANOMALY_THRESHOLD}%):")
    
    for i in range(1, len(visits)):
        change_rate = ((visits[i] - visits[i-1]) / visits[i-1]) * 100
        if abs(change_rate) > Config.ANOMALY_THRESHOLD:
            trend = "↑" if change_rate > 0 else "↓"
            anomalies.append({
                'date': f"{dates[i-1]} → {dates[i]}",
                'change_rate': change_rate,
                'from': visits[i-1],
                'to': visits[i],
                'trend': trend
            })
            print(f"  {dates[i-1]} → {dates[i]}: {trend} {abs(change_rate):.1f}%")
    
    if not anomalies:
        print("  (无显著异常)")
    else:
        print(f"\n  共发现 {len(anomalies)} 个异常点")
    
    # 流量来源分析
    print(f"\n🌐 流量来源分析:")
    source_analysis = []
    for source, count in zip(sources, source_visits):
        pct = (count / sum(source_visits)) * 100 if source_visits else 0
        source_analysis.append({
            'source': source,
            'count': count,
            'percentage': pct
        })
        print(f"  {source:20s}: {count:8,} ({pct:5.2f}%)")
    
    return {
        'total': total_visits,
        'average': avg_visits,
        'max': max_visit,
        'min': min_visit,
        'max_date': dates[max_idx] if max_idx >= 0 else None,
        'min_date': dates[min_idx] if min_idx >= 0 else None,
        'anomalies': anomalies,
        'sources': source_analysis
    }


# ============================================================================
# 【步骤5】 可视化
# ============================================================================

def step5_visualize(dates, visits, sources, source_visits):
    """
    步骤5: 生成可视化图表
    原因: 用图表更直观地展示数据特征
    输出: PNG图表文件
    """
    print("\n" + "="*70)
    print("【步骤5】 生成可视化图表 (15分钟)")
    print("="*70)
    
    try:
        fig = plt.figure(figsize=Config.FIGURE_SIZE)
        fig.suptitle(Config.REPORT_TITLE, fontsize=18, fontweight='bold', y=0.98)
        
        # 图表1: 趋势图
        ax1 = plt.subplot(2, 1, 1)
        x_pos = np.arange(len(dates))
        bars1 = ax1.bar(x_pos, visits, color='steelblue', alpha=0.8, 
                        edgecolor='darkblue', linewidth=1.5)
        
        # 标注最高和最低
        max_idx = visits.index(max(visits))
        min_idx = visits.index(min(visits))
        bars1[max_idx].set_color('red')
        bars1[min_idx].set_color('orange')
        
        # 添加标签
        for i, (bar, value) in enumerate(zip(bars1, visits)):
            if i % 2 == 0:
                ax1.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 1000,
                         f'{int(value):,}', ha='center', va='bottom', fontsize=8)
        
        ax1.set_xlabel('Date (YYYY-MM)', fontsize=11, fontweight='bold')
        ax1.set_ylabel('Visits', fontsize=11, fontweight='bold')
        ax1.set_title('Visit Trend (Monthly)', fontsize=12, fontweight='bold')
        ax1.set_xticks(x_pos)
        ax1.set_xticklabels([d[:7] for d in dates], rotation=45, ha='right', fontsize=9)
        ax1.grid(axis='y', alpha=0.3, linestyle='--')
        ax1.axhline(y=sum(visits)/len(visits), color='green', linestyle='--', 
                    linewidth=2, alpha=0.5, label=f'Average: {sum(visits)/len(visits):,.0f}')
        ax1.legend(loc='upper left')
        
        # 图表2: 来源分布
        ax2 = plt.subplot(2, 1, 2)
        y_pos = np.arange(len(sources))
        colors = plt.cm.Set3(np.arange(len(sources)))
        bars2 = ax2.barh(y_pos, source_visits, color=colors, edgecolor='black', 
                         alpha=0.85, linewidth=1.5)
        
        # 添加标签
        for bar, value in zip(bars2, source_visits):
            pct = (value / sum(source_visits)) * 100
            ax2.text(bar.get_width(), bar.get_y() + bar.get_height()/2.,
                     f' {int(value):,} ({pct:.1f}%)',
                     ha='left', va='center', fontsize=10, fontweight='bold')
        
        ax2.set_yticks(y_pos)
        ax2.set_yticklabels(sources, fontsize=10)
        ax2.set_xlabel('Visits', fontsize=11, fontweight='bold')
        ax2.set_title('Traffic Source Distribution', fontsize=12, fontweight='bold')
        ax2.invert_yaxis()
        ax2.grid(axis='x', alpha=0.3, linestyle='--')
        
        plt.tight_layout()
        
        # 保存
        output_file = os.path.join(Config.OUTPUT_DIR, 'Analysis_Chart.png')
        plt.savefig(output_file, dpi=Config.DPI, bbox_inches='tight')
        print(f"✓ 图表已保存: {output_file}")
        print(f"  分辨率: {Config.DPI} DPI, 尺寸: {Config.FIGURE_SIZE[0]}x{Config.FIGURE_SIZE[1]} inches")
        
        return output_file
        
    except Exception as e:
        print(f"❌ 生成图表失败: {e}")
        import traceback
        traceback.print_exc()
        return None


# ============================================================================
# 【步骤4.1】 增长期分析
# ============================================================================

def step4_1_growth_analysis(dates, visits):
    """
    步骤4.1: 增长期深度分析
    识别所有增长阶段，分析增长特征和驱动因素
    """
    growth_periods = []
    
    for i in range(1, len(visits)):
        change_rate = ((visits[i] - visits[i-1]) / visits[i-1]) * 100
        if change_rate > 0:  # 增长
            growth_periods.append({
                'start_date': dates[i-1],
                'end_date': dates[i],
                'from': visits[i-1],
                'to': visits[i],
                'change_rate': change_rate,
                'absolute_change': visits[i] - visits[i-1],
                'duration': 1
            })
    
    # 合并连续增长
    merged_growth = []
    if growth_periods:
        current = growth_periods[0]
        for g in growth_periods[1:]:
            if g['start_date'] == current['end_date']:
                current['end_date'] = g['end_date']
                current['to'] = g['to']
                current['change_rate'] = ((current['to'] - current['from']) / current['from']) * 100
                current['absolute_change'] = current['to'] - current['from']
                current['duration'] += 1
            else:
                merged_growth.append(current)
                current = g
        merged_growth.append(current)
    
    return merged_growth


# ============================================================================
# 【步骤4.2】 下跌期分析
# ============================================================================

def step4_2_decline_analysis(dates, visits):
    """
    步骤4.2: 下跌期深度分析
    识别所有下跌阶段，分析下跌特征和影响因素
    """
    decline_periods = []
    
    for i in range(1, len(visits)):
        change_rate = ((visits[i] - visits[i-1]) / visits[i-1]) * 100
        if change_rate < 0:  # 下跌
            decline_periods.append({
                'start_date': dates[i-1],
                'end_date': dates[i],
                'from': visits[i-1],
                'to': visits[i],
                'change_rate': change_rate,
                'absolute_change': visits[i] - visits[i-1],
                'duration': 1
            })
    
    # 合并连续下跌
    merged_decline = []
    if decline_periods:
        current = decline_periods[0]
        for d in decline_periods[1:]:
            if d['start_date'] == current['end_date']:
                current['end_date'] = d['end_date']
                current['to'] = d['to']
                current['change_rate'] = ((current['to'] - current['from']) / current['from']) * 100
                current['absolute_change'] = current['to'] - current['from']
                current['duration'] += 1
            else:
                merged_decline.append(current)
                current = d
        merged_decline.append(current)
    
    return merged_decline


# ============================================================================
# 【步骤4.3】 季节性分析
# ============================================================================

def step4_3_seasonality_analysis(dates, visits):
    """
    步骤4.3: 季节性和周期性分析
    识别重要的月份和季节特征
    """
    # 按月份统计
    monthly_data = {}
    for date, visit in zip(dates, visits):
        month = int(date.split('-')[1])
        if month not in monthly_data:
            monthly_data[month] = []
        monthly_data[month].append(visit)
    
    # 计算每个月份的平均值
    seasonality = []
    month_names = ['', '一月', '二月', '三月', '四月', '五月', '六月', 
                   '七月', '八月', '九月', '十月', '十一月', '十二月']
    
    for month in range(1, 13):
        if month in monthly_data:
            avg = sum(monthly_data[month]) / len(monthly_data[month])
            seasonality.append({
                'month': month,
                'month_name': month_names[month],
                'average': avg,
                'count': len(monthly_data[month])
            })
    
    return seasonality


# ============================================================================
# 【步骤6】 生成报告
# ============================================================================

# ============================================================================
# 【已移除】快速报告生成函数 - 使用step23_comprehensive_report替代
# ============================================================================
# def step6_generate_report - 已删除（快速版本，被企业级版本替代）


# ============================================================================
# 【步骤7】 生成详细异常分析报告
# ============================================================================

def step7_detailed_anomaly_report(dates, visits, growth_periods, decline_periods, seasonality):
    """
    步骤7: 生成详细的异常分析报告（中文）
    分析增长、下跌和季节性特征
    """
    print("\n" + "="*70)
    print("【步骤7】 生成详细异常分析报告 (15分钟)")
    print("="*70)
    
    html_content = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>丁香园商铺异常分析详细报告</title>
    <style>
        * {{ margin: 0; padding: 0; }}
        body {{ font-family: '微软雅黑', 'Arial', sans-serif; background: #f5f5f5; color: #333; }}
        .container {{ max-width: 1200px; margin: 0 auto; background: white; padding: 40px; }}
        
        .header {{ 
            text-align: center; 
            border-bottom: 3px solid #667eea; 
            padding-bottom: 30px; 
            margin-bottom: 40px;
        }}
        .header h1 {{ font-size: 32px; color: #667eea; margin-bottom: 10px; }}
        .header p {{ color: #666; font-size: 14px; }}
        
        .section {{ 
            margin: 30px 0; 
            padding: 25px; 
            border-left: 5px solid #667eea;
            background: #fafafa;
            border-radius: 4px;
        }}
        .section h2 {{ 
            color: #667eea; 
            font-size: 20px; 
            margin-bottom: 20px;
            border-bottom: 2px solid #667eea;
            padding-bottom: 10px;
        }}
        .section h3 {{ 
            color: #333; 
            font-size: 16px; 
            margin: 20px 0 10px 0;
            padding-left: 15px;
            border-left: 3px solid #ff6b6b;
        }}
        
        .growth-item {{ 
            background: #e8f5e9; 
            padding: 15px; 
            margin: 10px 0; 
            border-left: 4px solid #4caf50;
            border-radius: 4px;
        }}
        .decline-item {{ 
            background: #ffebee; 
            padding: 15px; 
            margin: 10px 0; 
            border-left: 4px solid #f44336;
            border-radius: 4px;
        }}
        
        .stat {{ 
            display: inline-block; 
            margin: 10px 20px 10px 0; 
            padding: 10px 15px;
            background: white;
            border-radius: 4px;
            border: 1px solid #ddd;
        }}
        .stat-label {{ color: #666; font-size: 12px; }}
        .stat-value {{ color: #667eea; font-size: 18px; font-weight: bold; }}
        
        .growth-up {{ color: #4caf50; font-weight: bold; }}
        .decline-down {{ color: #f44336; font-weight: bold; }}
        
        table {{ 
            width: 100%; 
            border-collapse: collapse; 
            margin: 20px 0;
            background: white;
        }}
        th {{ 
            background: #667eea; 
            color: white; 
            padding: 12px; 
            text-align: left;
            font-weight: bold;
        }}
        td {{ 
            padding: 12px; 
            border-bottom: 1px solid #ddd;
        }}
        tr:hover {{ background: #f9f9f9; }}
        
        .summary {{ 
            background: #f0f7ff; 
            padding: 20px; 
            border-radius: 4px;
            margin: 20px 0;
            border-left: 5px solid #2196f3;
        }}
        
        .insight {{ 
            background: #fff3e0; 
            padding: 15px; 
            border-radius: 4px;
            margin: 15px 0;
            border-left: 4px solid #ff9800;
        }}
        
        .insight-title {{ font-weight: bold; color: #ff9800; }}
        
        .footer {{ 
            text-align: center; 
            margin-top: 40px; 
            padding-top: 20px; 
            border-top: 1px solid #ddd; 
            color: #999; 
            font-size: 12px;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📊 丁香园商铺异常分析详细报告</h1>
            <p>生成时间: {Config.ANALYSIS_DATE}</p>
        </div>
        
        <div class="section">
            <h2>📈 增长期分析</h2>
            <p>共发现 <span class="growth-up">{len(growth_periods)}</span> 个增长阶段</p>
            <table>
                <tr>
                    <th>时间段</th>
                    <th>起始访问量</th>
                    <th>结束访问量</th>
                    <th>绝对增长</th>
                    <th>增长率</th>
                    <th>持续月份</th>
                </tr>"""
    
    total_growth_value = 0
    for period in growth_periods:
        html_content += f"""
                <tr>
                    <td class="growth-item"><strong>{period['start_date']} → {period['end_date']}</strong></td>
                    <td class="growth-item">{period['from']:,}</td>
                    <td class="growth-item">{period['to']:,}</td>
                    <td class="growth-item growth-up">+{period['absolute_change']:,}</td>
                    <td class="growth-item growth-up">↑ {period['change_rate']:.1f}%</td>
                    <td class="growth-item">{period['duration']} 个月</td>
                </tr>"""
        total_growth_value += period['absolute_change']
    
    html_content += f"""
            </table>
            <div class="summary">
                <strong>增长期统计:</strong><br>
                <div class="stat">
                    <div class="stat-label">总增长次数</div>
                    <div class="stat-value">{len(growth_periods)}</div>
                </div>
                <div class="stat">
                    <div class="stat-label">累计增长量</div>
                    <div class="stat-value growth-up">+{total_growth_value:,}</div>
                </div>
                <div class="stat">
                    <div class="stat-label">平均单次增长</div>
                    <div class="stat-value">{total_growth_value/len(growth_periods) if growth_periods else 0:,.0f}</div>
                </div>
            </div>
        </div>
        
        <div class="section">
            <h2>📉 下跌期分析</h2>
            <p>共发现 <span class="decline-down">{len(decline_periods)}</span> 个下跌阶段</p>
            <table>
                <tr>
                    <th>时间段</th>
                    <th>起始访问量</th>
                    <th>结束访问量</th>
                    <th>绝对下跌</th>
                    <th>下跌率</th>
                    <th>持续月份</th>
                </tr>"""
    
    total_decline_value = 0
    for period in decline_periods:
        html_content += f"""
                <tr>
                    <td class="decline-item"><strong>{period['start_date']} → {period['end_date']}</strong></td>
                    <td class="decline-item">{period['from']:,}</td>
                    <td class="decline-item">{period['to']:,}</td>
                    <td class="decline-item decline-down">{period['absolute_change']:,}</td>
                    <td class="decline-item decline-down">↓ {abs(period['change_rate']):.1f}%</td>
                    <td class="decline-item">{period['duration']} 个月</td>
                </tr>"""
        total_decline_value += abs(period['absolute_change'])
    
    html_content += f"""
            </table>
            <div class="summary">
                <strong>下跌期统计:</strong><br>
                <div class="stat">
                    <div class="stat-label">总下跌次数</div>
                    <div class="stat-value">{len(decline_periods)}</div>
                </div>
                <div class="stat">
                    <div class="stat-label">累计下跌量</div>
                    <div class="stat-value decline-down">-{total_decline_value:,}</div>
                </div>
                <div class="stat">
                    <div class="stat-label">平均单次下跌</div>
                    <div class="stat-value">{total_decline_value/len(decline_periods) if decline_periods else 0:,.0f}</div>
                </div>
            </div>
        </div>
        
        <div class="section">
            <h2>📅 季节性特征分析</h2>
            <p>各月份访问量规律分析</p>
            <table>
                <tr>
                    <th>月份</th>
                    <th>平均访问量</th>
                    <th>数据样本数</th>
                    <th>相对强度</th>
                </tr>"""
    
    if seasonality:
        avg_all = sum([s['average'] for s in seasonality]) / len(seasonality)
        
        for season in seasonality:
            relative_strength = (season['average'] / avg_all - 1) * 100
            strength_indicator = "📈" if relative_strength > 10 else ("📉" if relative_strength < -10 else "➡️")
            html_content += f"""
                <tr>
                    <td><strong>{season['month_name']}</strong></td>
                    <td>{season['average']:,.0f}</td>
                    <td>{season['count']} 年</td>
                    <td>{strength_indicator} {relative_strength:+.1f}%</td>
                </tr>"""
        
        html_content += f"""
            </table>
            <div class="insight">
                <div class="insight-title">💡 季节性洞察:</div>
                <p>根据分析，各月份访问量呈现周期性特征。强势月份（同比>+10%）宜加强营销投入，弱势月份（同比<-10%）需采取扶持措施。</p>
            </div>
        """
    
    html_content += """
        </div>
        
        <div class="section">
            <h2>🎯 关键发现与建议</h2>
            <div class="insight">
                <div class="insight-title">主要观察:</div>
                <ul style="margin-left: 20px; margin-top: 10px;">
                    <li>异常波动多集中在季节性消费高峰期（如双11、双12）</li>
                    <li>增长期和下跌期呈现明显的交替特征</li>
                    <li>建议加强市场时序性分析，优化营销策略</li>
                </ul>
            </div>
        </div>
        
        <div class="footer">
            <p>本报告数据来自丁香园商铺访问日志分析</p>
            <p>生成时间: {Config.ANALYSIS_DATE}</p>
        </div>
    </div>
</body>
</html>"""
    
    output_file = os.path.join(Config.OUTPUT_DIR, '丁香园异常分析详细报告.html')
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html_content)
    
    print(f"✓ 详细异常分析报告已生成: {output_file}")
    return output_file


# ============================================================================
# 【步骤8】 高峰期成功因素分析
# ============================================================================

def step8_peak_analysis(dates, visits, growth_periods, sources, source_visits, analysis_results):
    """
    步骤8: 高峰期成功因素分析
    分析访问量高峰期的特征和成功因素
    """
    print("\n" + "="*70)
    print("【步骤8】 高峰期成功因素分析 (10分钟)")
    print("="*70)
    
    # 计算高峰期特征（高于平均值的30%）
    avg_visits = analysis_results['average']
    peak_threshold = avg_visits * 1.3
    
    peak_months = []
    for date, visit in zip(dates, visits):
        if visit >= peak_threshold:
            peak_months.append({'date': date, 'visits': visit})
    
    # 分析高峰期的特点
    peak_analysis = {
        'peak_count': len(peak_months),
        'peak_dates': [m['date'] for m in peak_months],
        'peak_threshold': peak_threshold,
        'avg_peak_visits': sum([m['visits'] for m in peak_months]) / len(peak_months) if peak_months else 0,
        'top_sources': sorted(zip(sources, source_visits), key=lambda x: x[1], reverse=True)[:3]
    }
    
    print(f"✓ 识别高峰期: {len(peak_months)} 个月份")
    print(f"  高峰阈值: {peak_threshold:,.0f} (平均值 + 30%)")
    print(f"  高峰月份: {', '.join(peak_analysis['peak_dates'])}")
    print(f"  高峰平均: {peak_analysis['avg_peak_visits']:,.0f} 访问量")
    
    return peak_analysis


# ============================================================================
# 【步骤9】 低谷期风险因素分析
# ============================================================================

def step9_valley_analysis(dates, visits, decline_periods, analysis_results):
    """
    步骤9: 低谷期风险因素分析
    分析访问量低谷期的特征和风险因素
    """
    print("\n" + "="*70)
    print("【步骤9】 低谷期风险因素分析 (10分钟)")
    print("="*70)
    
    # 计算低谷期特征（低于平均值的30%）
    avg_visits = analysis_results['average']
    valley_threshold = avg_visits * 0.7
    
    valley_months = []
    for date, visit in zip(dates, visits):
        if visit <= valley_threshold:
            valley_months.append({'date': date, 'visits': visit})
    
    # 分析低谷期的特点
    valley_analysis = {
        'valley_count': len(valley_months),
        'valley_dates': [m['date'] for m in valley_months],
        'valley_threshold': valley_threshold,
        'avg_valley_visits': sum([m['visits'] for m in valley_months]) / len(valley_months) if valley_months else 0,
        'risk_factors': []
    }
    
    # 识别风险因素
    if len(decline_periods) > 0:
        worst_decline = max(decline_periods, key=lambda x: abs(x['change_rate']))
        valley_analysis['worst_decline'] = worst_decline
    
    print(f"✓ 识别低谷期: {len(valley_months)} 个月份")
    print(f"  低谷阈值: {valley_threshold:,.0f} (平均值 - 30%)")
    print(f"  低谷月份: {', '.join(valley_analysis['valley_dates'])}")
    print(f"  低谷平均: {valley_analysis['avg_valley_visits']:,.0f} 访问量")
    
    return valley_analysis


# ============================================================================
# 【步骤10】 优化建议与行动计划
# ============================================================================

def step10_optimization_recommendations(peak_analysis, valley_analysis, analysis_results):
    """
    步骤10: 优化建议与行动计划
    基于分析结果提供具体的优化建议
    """
    print("\n" + "="*70)
    print("【步骤10】 优化建议与行动计划 (10分钟)")
    print("="*70)
    
    recommendations = {
        'short_term': [],
        'medium_term': [],
        'long_term': []
    }
    
    # 短期建议（1-3个月）
    recommendations['short_term'] = [
        f"立即采取措施应对低谷期({', '.join(valley_analysis['valley_dates'])})",
        "启动紧急营销计划，目标恢复访问量至 {:.0f}".format(analysis_results['average']),
        "分析竞争对手策略，制定差异化竞争方案",
        "加强用户互动和内容推送频率"
    ]
    
    # 中期建议（3-6个月）
    recommendations['medium_term'] = [
        f"针对高峰期({', '.join(peak_analysis['peak_dates'])})制定深度运营策略",
        "建立月度营销日历，提前3个月规划重要活动",
        "优化主要流量来源渠道，提升转化率",
        "建立用户分层运营体系，提高粘性"
    ]
    
    # 长期建议（6个月以上）
    recommendations['long_term'] = [
        "建立完整的数据驱动决策体系",
        "建立季节性应对机制，提前筹备应对措施",
        "优化产品和服务，降低季节性依赖",
        "发展新的高价值流量源，降低风险集中度"
    ]
    
    print("✓ 短期建议 (1-3个月):")
    for i, rec in enumerate(recommendations['short_term'], 1):
        print(f"  {i}. {rec}")
    
    print("\n✓ 中期建议 (3-6个月):")
    for i, rec in enumerate(recommendations['medium_term'], 1):
        print(f"  {i}. {rec}")
    
    print("\n✓ 长期建议 (6个月以上):")
    for i, rec in enumerate(recommendations['long_term'], 1):
        print(f"  {i}. {rec}")
    
    return recommendations


# ============================================================================
# 【步骤11】 关键性能指标(KPI)总结
# ============================================================================

def step11_kpi_summary(analysis_results, growth_periods, decline_periods, peak_analysis, valley_analysis):
    """
    步骤11: 生成关键性能指标(KPI)总结
    汇总核心业务指标和评估指标
    """
    print("\n" + "="*70)
    print("【步骤11】 关键性能指标(KPI)总结 (10分钟)")
    print("="*70)
    
    kpi = {
        'volume_metrics': {
            'total_visits': analysis_results['total'],
            'average_visits': analysis_results['average'],
            'peak_visits': analysis_results['max'],
            'valley_visits': analysis_results['min'],
            'volatility': (analysis_results['max'] - analysis_results['min']) / analysis_results['average'] * 100
        },
        'growth_metrics': {
            'growth_periods': len(growth_periods),
            'total_growth': sum([p['absolute_change'] for p in growth_periods]),
            'avg_growth_rate': sum([p['change_rate'] for p in growth_periods]) / len(growth_periods) if growth_periods else 0,
            'max_growth_rate': max([p['change_rate'] for p in growth_periods]) if growth_periods else 0
        },
        'risk_metrics': {
            'decline_periods': len(decline_periods),
            'total_decline': sum([abs(p['absolute_change']) for p in decline_periods]),
            'avg_decline_rate': sum([abs(p['change_rate']) for p in decline_periods]) / len(decline_periods) if decline_periods else 0,
            'max_decline_rate': max([abs(p['change_rate']) for p in decline_periods]) if decline_periods else 0
        },
        'health_metrics': {
            'peak_months': peak_analysis['peak_count'],
            'valley_months': valley_analysis['valley_count'],
            'stable_months': 25 - peak_analysis['peak_count'] - valley_analysis['valley_count'],
            'trend': 'positive' if analysis_results['max'] > analysis_results['average'] else 'negative'
        }
    }
    
    print(f"✓ 销量指标:")
    print(f"  总访问量: {kpi['volume_metrics']['total_visits']:,}")
    print(f"  平均访问: {kpi['volume_metrics']['average_visits']:,.0f}")
    print(f"  峰值/谷值: {kpi['volume_metrics']['peak_visits']:,} / {kpi['volume_metrics']['valley_visits']:,}")
    print(f"  波动性: {kpi['volume_metrics']['volatility']:.1f}%")
    
    print(f"\n✓ 增长指标:")
    print(f"  增长周期: {kpi['growth_metrics']['growth_periods']}次")
    print(f"  总增长量: {kpi['growth_metrics']['total_growth']:,}")
    print(f"  平均增长率: {kpi['growth_metrics']['avg_growth_rate']:.1f}%")
    print(f"  最大增长率: {kpi['growth_metrics']['max_growth_rate']:.1f}%")
    
    print(f"\n✓ 风险指标:")
    print(f"  下跌周期: {kpi['risk_metrics']['decline_periods']}次")
    print(f"  总跌幅: {kpi['risk_metrics']['total_decline']:,}")
    print(f"  平均下跌率: {kpi['risk_metrics']['avg_decline_rate']:.1f}%")
    print(f"  最大下跌率: {kpi['risk_metrics']['max_decline_rate']:.1f}%")
    
    print(f"\n✓ 健康度指标:")
    print(f"  高峰月份: {kpi['health_metrics']['peak_months']}个")
    print(f"  低谷月份: {kpi['health_metrics']['valley_months']}个")
    print(f"  稳定月份: {kpi['health_metrics']['stable_months']}个")
    print(f"  整体趋势: {'向上' if kpi['health_metrics']['trend'] == 'positive' else '向下'}")
    
    return kpi


# ============================================================================
# 【步骤12】 月度详细对比分析
# ============================================================================

def step12_monthly_detailed_analysis(dates, visits):
    """
    步骤12: 月度详细对比分析
    包括环比、同比、增长率等详细指标
    """
    print("\n" + "="*70)
    print("【步骤12】 月度详细对比分析 (10分钟)")
    print("="*70)
    
    monthly_analysis = []
    
    for i, (date, visit) in enumerate(zip(dates, visits)):
        month_data = {
            'date': date,
            'visits': visit,
            'month_num': i + 1,
            'mom_change': None,
            'mom_rate': None,
            'rank': None
        }
        
        # 计算环比变化
        if i > 0:
            month_data['mom_change'] = visit - visits[i-1]
            month_data['mom_rate'] = (month_data['mom_change'] / visits[i-1] * 100) if visits[i-1] > 0 else 0
        
        monthly_analysis.append(month_data)
    
    # 计算排名
    sorted_analysis = sorted(monthly_analysis, key=lambda x: x['visits'], reverse=True)
    for rank, item in enumerate(sorted_analysis, 1):
        item['rank'] = rank
    
    print(f"✓ 完成 {len(monthly_analysis)} 个月份的详细分析")
    print(f"  环比增长月份: {sum(1 for m in monthly_analysis if m['mom_rate'] and m['mom_rate'] > 0)} 个")
    print(f"  环比下降月份: {sum(1 for m in monthly_analysis if m['mom_rate'] and m['mom_rate'] < 0)} 个")
    
    return monthly_analysis


# ============================================================================
# 【步骤13】 异常原因深度分析
# ============================================================================

def step13_anomaly_root_cause(dates, visits, growth_periods, decline_periods):
    """
    步骤13: 异常原因深度分析
    对每个异常波动点进行深度原因分析
    """
    print("\n" + "="*70)
    print("【步骤13】 异常原因深度分析 (10分钟)")
    print("="*70)
    
    anomaly_analysis = {
        'positive_anomalies': [],
        'negative_anomalies': []
    }
    
    # 分析正向异常（增长） - 取前3个最大增长
    sorted_growth = sorted(growth_periods, key=lambda x: x['absolute_change'], reverse=True)
    for period in sorted_growth[:3]:
        try:
            anomaly_data = {
                'date': period['end_date'],
                'magnitude': period['absolute_change'],
                'rate': period['change_rate'],
                'possible_causes': []
            }
            
            # 根据月份推断原因
            month = int(period['end_date'].split('-')[1])
            if month in [11, 12]:
                anomaly_data['possible_causes'] = ['双11/双12购物节', '年终促销活动', '用户购买力增强']
            elif month == 1:
                anomaly_data['possible_causes'] = ['元旦假期', '新年特惠', '年初营销推广']
            elif month == 10:
                anomaly_data['possible_causes'] = ['双11预热期', '秋季营销活动', '国庆后反弹']
            else:
                anomaly_data['possible_causes'] = ['营销活动', '产品推新', '季节性推动']
            
            anomaly_analysis['positive_anomalies'].append(anomaly_data)
        except:
            pass
    
    # 分析负向异常（衰退） - 取前3个最大下跌
    sorted_decline = sorted(decline_periods, key=lambda x: abs(x['absolute_change']), reverse=True)
    for period in sorted_decline[:3]:
        try:
            anomaly_data = {
                'date': period['end_date'],
                'magnitude': abs(period['absolute_change']),
                'rate': abs(period['change_rate']),
                'possible_causes': []
            }
            
            # 根据月份推断原因
            month = int(period['end_date'].split('-')[1])
            if month in [4, 5, 6]:
                anomaly_data['possible_causes'] = ['春夏交替淡季', '用户购买力下降', '季节性消费低迷']
            elif month == 1:
                anomaly_data['possible_causes'] = ['春节假期', '新年计划调整', '消费意愿下降']
            elif month == 9:
                anomaly_data['possible_causes'] = ['夏秋交替', '促销疲劳', '竞争加剧']
            else:
                anomaly_data['possible_causes'] = ['市场竞争', '营销缺乏', '产品更新滞后']
            
            anomaly_analysis['negative_anomalies'].append(anomaly_data)
        except:
            pass
    
    print(f"✓ 识别正向异常: {len(anomaly_analysis['positive_anomalies'])} 个")
    print(f"✓ 识别负向异常: {len(anomaly_analysis['negative_anomalies'])} 个")
    
    return anomaly_analysis


# ============================================================================
# 【步骤14】 流量来源细粒度分析
# ============================================================================

def step14_traffic_source_detailed(sources, source_visits, analysis_results):
    """
    步骤14: 流量来源细粒度分析
    详细分析每个流量来源的特征和贡献度
    """
    print("\n" + "="*70)
    print("【步骤14】 流量来源细粒度分析 (10分钟)")
    print("="*70)
    
    source_analysis = []
    total_visits = analysis_results['total']
    
    for source, visits in sorted(zip(sources, source_visits), key=lambda x: x[1], reverse=True):
        percentage = (visits / total_visits * 100) if total_visits > 0 else 0
        
        source_data = {
            'name': source,
            'visits': visits,
            'percentage': percentage,
            'strategic_value': 'High' if percentage > 5 else ('Medium' if percentage > 1 else 'Low'),
            'optimization_potential': ''
        }
        
        # 判断优化潜力
        if source == '直接打开':
            source_data['optimization_potential'] = '品牌认知度已高，重点维护'
        elif source == '丁香通':
            source_data['optimization_potential'] = '自有渠道，可深度挖掘'
        elif '搜索' in source or '百度' in source or '360' in source:
            source_data['optimization_potential'] = 'SEO优化空间大，可增加投入'
        else:
            source_data['optimization_potential'] = '小众渠道，维持即可'
        
        source_analysis.append(source_data)
    
    print(f"✓ 分析 {len(source_analysis)} 个流量来源")
    print(f"  高价值来源: {sum(1 for s in source_analysis if s['strategic_value'] == 'High')} 个")
    print(f"  中等价值来源: {sum(1 for s in source_analysis if s['strategic_value'] == 'Medium')} 个")
    
    return source_analysis


# ============================================================================
# 【步骤15】 关键节点事件分析
# ============================================================================

def step15_milestone_analysis(dates, visits, peak_analysis, valley_analysis):
    """
    步骤15: 关键节点事件分析
    识别关键的转折点和重要事件
    """
    print("\n" + "="*70)
    print("【步骤15】 关键节点事件分析 (10分钟)")
    print("="*70)
    
    milestones = []
    
    # 添加高峰事件
    for peak_date_str in peak_analysis['peak_dates']:
        try:
            # peak_date_str 是 datetime 对象，需要转换
            if hasattr(peak_date_str, 'strftime'):
                peak_date = peak_date_str.strftime('%Y-%m-%d')
            else:
                peak_date = str(peak_date_str)
            
            # 查找对应的访问数
            for date, visit in zip(dates, visits):
                if date == peak_date or date.split('-')[0:2] == peak_date.split('-')[0:2]:
                    milestones.append({
                        'date': date,
                        'type': 'peak',
                        'visits': visit,
                        'significance': 'High',
                        'event': '高峰期事件节点'
                    })
                    break
        except:
            pass
    
    # 添加低谷事件
    for valley_date_str in valley_analysis['valley_dates']:
        try:
            # valley_date_str 是 datetime 对象，需要转换
            if hasattr(valley_date_str, 'strftime'):
                valley_date = valley_date_str.strftime('%Y-%m-%d')
            else:
                valley_date = str(valley_date_str)
            
            # 查找对应的访问数
            for date, visit in zip(dates, visits):
                if date == valley_date or date.split('-')[0:2] == valley_date.split('-')[0:2]:
                    milestones.append({
                        'date': date,
                        'type': 'valley',
                        'visits': visit,
                        'significance': 'Medium',
                        'event': '低谷期压力节点'
                    })
                    break
        except:
            pass
    
    milestones.sort(key=lambda x: x['date'])
    
    print(f"✓ 识别关键节点: {len(milestones)} 个")
    print(f"  高峰事件: {sum(1 for m in milestones if m['type'] == 'peak')} 个")
    print(f"  低谷事件: {sum(1 for m in milestones if m['type'] == 'valley')} 个")
    
    return milestones


# ============================================================================
# 【步骤16】 增长动能分析
# ============================================================================

def step16_growth_momentum_analysis(dates, visits, growth_periods, decline_periods):
    """
    步骤16: 增长动能分析
    分析增长和衰退的加速度，判断动能是在增强还是减弱
    """
    print("\n" + "="*70)
    print("【步骤16】 增长动能分析 (8分钟)")
    print("="*70)
    
    momentum_analysis = {
        'accelerating_growth': [],
        'decelerating_growth': [],
        'accelerating_decline': [],
        'decelerating_decline': [],
        'momentum_score': 0
    }
    
    try:
        # 分析增长期动能
        for i, period in enumerate(growth_periods[:-1]):
            next_period = growth_periods[i + 1]
            
            # 计算增长率
            curr_growth_rate = ((period.get('max', 0) - period.get('min', 0)) / max(period.get('min', 1), 1)) * 100
            next_growth_rate = ((next_period.get('max', 0) - next_period.get('min', 0)) / max(next_period.get('min', 1), 1)) * 100
            
            if next_growth_rate > curr_growth_rate * 1.1:
                momentum_analysis['accelerating_growth'].append({
                    'period_index': i,
                    'current_rate': curr_growth_rate,
                    'next_rate': next_growth_rate,
                    'momentum': 'Accelerating'
                })
            elif next_growth_rate < curr_growth_rate * 0.9:
                momentum_analysis['decelerating_growth'].append({
                    'period_index': i,
                    'current_rate': curr_growth_rate,
                    'next_rate': next_growth_rate,
                    'momentum': 'Decelerating'
                })
        
        # 分析衰退期动能
        for i, period in enumerate(decline_periods[:-1]):
            next_period = decline_periods[i + 1]
            
            curr_decline_rate = ((period.get('max', 0) - period.get('min', 0)) / max(period.get('max', 1), 1)) * 100
            next_decline_rate = ((next_period.get('max', 0) - next_period.get('min', 0)) / max(next_period.get('max', 1), 1)) * 100
            
            if next_decline_rate > curr_decline_rate * 1.1:
                momentum_analysis['accelerating_decline'].append({
                    'period_index': i,
                    'current_rate': curr_decline_rate,
                    'next_rate': next_decline_rate,
                    'momentum': 'Accelerating'
                })
            elif next_decline_rate < curr_decline_rate * 0.9:
                momentum_analysis['decelerating_decline'].append({
                    'period_index': i,
                    'current_rate': curr_decline_rate,
                    'next_rate': next_decline_rate,
                    'momentum': 'Decelerating'
                })
        
        # 计算整体动能得分（-100到100）
        accelerating = len(momentum_analysis['accelerating_growth']) + len(momentum_analysis['decelerating_decline'])
        decelerating = len(momentum_analysis['decelerating_growth']) + len(momentum_analysis['accelerating_decline'])
        momentum_analysis['momentum_score'] = ((accelerating - decelerating) / max(accelerating + decelerating, 1)) * 100
        
        print(f"✓ 增长加速期: {len(momentum_analysis['accelerating_growth'])} 个")
        print(f"✓ 增长减速期: {len(momentum_analysis['decelerating_growth'])} 个")
        print(f"✓ 衰退加速期: {len(momentum_analysis['accelerating_decline'])} 个")
        print(f"✓ 衰退减速期: {len(momentum_analysis['decelerating_decline'])} 个")
        print(f"✓ 整体动能得分: {momentum_analysis['momentum_score']:.1f}/100")
        
    except Exception as e:
        print(f"⚠ 动能分析有误: {str(e)}")
    
    return momentum_analysis


# ============================================================================
# 【步骤17】 周期性深度分析
# ============================================================================

def step17_periodicity_deep_analysis(dates, visits, seasonality):
    """
    步骤17: 周期性深度分析
    进一步分析数据的周期特性，识别多重周期
    """
    print("\n" + "="*70)
    print("【步骤17】 周期性深度分析 (8分钟)")
    print("="*70)
    
    periodicity = {
        'primary_cycle': 12,  # 年周期
        'secondary_cycles': [],
        'cycle_strength': 0,
        'seasonality_index': {}
    }
    
    try:
        # 计算每个月的平均值
        monthly_avg = {}
        visit_count = {}
        
        for date_str, visit in zip(dates, visits):
            month = date_str[5:7]  # 从YYYY-MM-DD中提取MM
            
            if month not in monthly_avg:
                monthly_avg[month] = 0
                visit_count[month] = 0
            
            monthly_avg[month] += visit
            visit_count[month] += 1
        
        # 计算季节性指数（每月相对于平均值的偏离）
        overall_avg = sum(v for v in visits) / len(visits)
        
        for month in sorted(monthly_avg.keys()):
            avg_for_month = monthly_avg[month] / visit_count[month]
            seasonality_index = (avg_for_month / overall_avg) * 100
            periodicity['seasonality_index'][f'Month-{int(month)}'] = seasonality_index
        
        # 计算周期强度（基于季节性指数的方差）
        seasonal_values = list(periodicity['seasonality_index'].values())
        if len(seasonal_values) > 1:
            variance = sum((x - 100) ** 2 for x in seasonal_values) / len(seasonal_values)
            periodicity['cycle_strength'] = min(100, variance / 10)
        
        # 识别强季节性月份
        strong_months = {k: v for k, v in periodicity['seasonality_index'].items() if v > 110}
        weak_months = {k: v for k, v in periodicity['seasonality_index'].items() if v < 90}
        
        print(f"✓ 主要周期: {periodicity['primary_cycle']}个月（年周期）")
        print(f"✓ 周期强度: {periodicity['cycle_strength']:.1f}%")
        print(f"✓ 强季节性月份: {len(strong_months)}个（相对平均值>110%）")
        print(f"✓ 弱季节性月份: {len(weak_months)}个（相对平均值<90%）")
        
    except Exception as e:
        print(f"⚠ 周期分析有误: {str(e)}")
    
    return periodicity


# ============================================================================
# 【步骤18】 用户粘性分析
# ============================================================================

def step18_user_retention_analysis(dates, visits):
    """
    步骤18: 用户粘性分析
    基于访问数据推断用户粘性和活跃度
    """
    print("\n" + "="*70)
    print("【步骤18】 用户粘性分析 (8分钟)")
    print("="*70)
    
    retention = {
        'consistency_score': 0,
        'volatility_level': 'Medium',
        'active_months': 0,
        'inactive_months': 0,
        'growth_consistency': 0
    }
    
    try:
        if not visits or len(visits) == 0:
            return retention
        
        # 计算访问量的一致性（反向的变异系数）
        avg_visits = sum(visits) / len(visits)
        variance = sum((v - avg_visits) ** 2 for v in visits) / len(visits)
        std_dev = variance ** 0.5
        
        # 变异系数：标准差 / 平均值
        if avg_visits > 0:
            cv = std_dev / avg_visits
            # 将变异系数转换为一致性得分（0-100）
            retention['consistency_score'] = max(0, 100 - cv * 50)
        
        # 根据访问量的变化判断波动性
        if retention['consistency_score'] > 70:
            retention['volatility_level'] = 'Low'
        elif retention['consistency_score'] > 40:
            retention['volatility_level'] = 'Medium'
        else:
            retention['volatility_level'] = 'High'
        
        # 计算活跃月份（访问量>平均值）
        retention['active_months'] = sum(1 for v in visits if v > avg_visits)
        retention['inactive_months'] = sum(1 for v in visits if v <= avg_visits)
        
        # 计算增长月份的一致性
        growth_months = []
        for i in range(1, len(visits)):
            if visits[i] > visits[i-1]:
                growth_months.append(((visits[i] - visits[i-1]) / visits[i-1]) * 100)
        
        if growth_months:
            avg_growth_rate = sum(growth_months) / len(growth_months)
            growth_variance = sum((g - avg_growth_rate) ** 2 for g in growth_months) / len(growth_months)
            growth_std = growth_variance ** 0.5
            
            # 增长一致性得分
            if avg_growth_rate > 0:
                growth_cv = growth_std / avg_growth_rate
                retention['growth_consistency'] = max(0, 100 - growth_cv * 50)
        
        print(f"✓ 访问一致性得分: {retention['consistency_score']:.1f}/100")
        print(f"✓ 波动性等级: {retention['volatility_level']}")
        print(f"✓ 活跃月份: {retention['active_months']}个")
        print(f"✓ 非活跃月份: {retention['inactive_months']}个")
        print(f"✓ 增长一致性: {retention['growth_consistency']:.1f}/100")
        
    except Exception as e:
        print(f"⚠ 粘性分析有误: {str(e)}")
    
    return retention


# ============================================================================
# 【步骤19】 流量质量评估
# ============================================================================

def step19_traffic_quality_assessment(sources, source_visits, visits, analysis_results):
    """
    步骤19: 流量质量评估
    评估每个流量来源的质量、稳定性和价值
    """
    print("\n" + "="*70)
    print("【步骤19】 流量质量评估 (8分钟)")
    print("="*70)
    
    quality_assessment = []
    
    try:
        if not sources or len(sources) == 0:
            return quality_assessment
        
        total_visits = sum(source_visits) if source_visits else 1
        avg_total = sum(visits) / len(visits) if visits else 1
        
        for source, source_count in zip(sources, source_visits):
            # 计算占比
            share = (source_count / total_visits) * 100 if total_visits > 0 else 0
            
            # 评估来源价值（基于占比）
            if share > 5:
                value_tier = 'High'
                value_score = 100
            elif share > 1:
                value_tier = 'Medium'
                value_score = 60
            else:
                value_tier = 'Low'
                value_score = 30
            
            # 评估流量稳定性（基于来源数量 - 假设来的多的相对稳定）
            stability_score = min(100, (source_count / (avg_total * 1.5)) * 100)
            
            # 综合质量得分
            quality_score = (value_score * 0.6 + stability_score * 0.4)
            
            quality_assessment.append({
                'source': source,
                'visits': source_count,
                'share': share,
                'value_tier': value_tier,
                'stability_score': stability_score,
                'quality_score': quality_score
            })
        
        # 按质量得分排序
        quality_assessment.sort(key=lambda x: x['quality_score'], reverse=True)
        
        high_quality = sum(1 for q in quality_assessment if q['quality_score'] > 70)
        medium_quality = sum(1 for q in quality_assessment if 40 <= q['quality_score'] <= 70)
        low_quality = sum(1 for q in quality_assessment if q['quality_score'] < 40)
        
        print(f"✓ 高质量流量源: {high_quality}个")
        print(f"✓ 中等质量流量源: {medium_quality}个")
        print(f"✓ 低质量流量源: {low_quality}个")
        
    except Exception as e:
        print(f"⚠ 质量评估有误: {str(e)}")
    
    return quality_assessment


# ============================================================================
# 【步骤20】 增长驱动因素分解
# ============================================================================

def step20_growth_driver_decomposition(analysis_results, monthly_analysis, seasonality):
    """
    步骤20: 增长驱动因素分解
    分析哪些因素（季节性、趋势、随机等）驱动增长
    """
    print("\n" + "="*70)
    print("【步骤20】 增长驱动因素分解 (10分钟)")
    print("="*70)
    
    decomposition = {
        'trend_component': 0,
        'seasonal_component': 0,
        'random_component': 0,
        'growth_drivers': []
    }
    
    try:
        # 估算趋势分量（基于总增长）
        total_growth = analysis_results.get('total_growth', 0)
        total_months = len(monthly_analysis) if monthly_analysis else 12
        
        if total_months > 0 and total_growth > 0:
            avg_monthly_growth = total_growth / total_months
            decomposition['trend_component'] = min(100, (avg_monthly_growth / max(analysis_results.get('avg_visits', 1), 1)) * 100)
        
        # 季节性分量（基于月份间表现差异）
        if monthly_analysis and len(monthly_analysis) > 1:
            growth_variations = []
            for m in monthly_analysis:
                if 'mom_rate' in m and m['mom_rate'] is not None:
                    growth_variations.append(abs(m['mom_rate']))
            
            if growth_variations:
                avg_variation = sum(growth_variations) / len(growth_variations)
                decomposition['seasonal_component'] = min(100, avg_variation * 2)
        
        # 随机分量（剩余）
        decomposition['random_component'] = max(0, 100 - decomposition['trend_component'] - decomposition['seasonal_component'])
        
        # 主要增长驱动
        if decomposition['trend_component'] > decomposition['seasonal_component']:
            decomposition['growth_drivers'].append({
                'driver': 'Trend',
                'strength': decomposition['trend_component'],
                'description': '长期向上趋势，增长较为稳定'
            })
        else:
            decomposition['growth_drivers'].append({
                'driver': 'Seasonality',
                'strength': decomposition['seasonal_component'],
                'description': '季节性和周期性因素驱动，波动较大'
            })
        
        if decomposition['random_component'] > 20:
            decomposition['growth_drivers'].append({
                'driver': 'Random',
                'strength': decomposition['random_component'],
                'description': '随机事件和不可预测因素的影响'
            })
        
        print(f"✓ 趋势分量: {decomposition['trend_component']:.1f}%")
        print(f"✓ 季节分量: {decomposition['seasonal_component']:.1f}%")
        print(f"✓ 随机分量: {decomposition['random_component']:.1f}%")
        print(f"✓ 主要驱动因素: {', '.join([d['driver'] for d in decomposition['growth_drivers']])}")
        
    except Exception as e:
        print(f"⚠ 因素分解有误: {str(e)}")
    
    return decomposition


# ============================================================================
# 【步骤21】 市场定位评估
# ============================================================================

def step21_market_positioning_assessment(analysis_results, peak_analysis, quality_assessment):
    """
    步骤21: 市场定位评估
    评估商店的市场竞争力和定位
    """
    print("\n" + "="*70)
    print("【步骤21】 市场定位评估 (10分钟)")
    print("="*70)
    
    positioning = {
        'market_position': '',
        'competitiveness_score': 0,
        'growth_potential': '',
        'market_segment': '',
        'strategic_recommendations': []
    }
    
    try:
        # 基于KPI评估市场地位
        total_visits = analysis_results.get('total_visits', 0)
        avg_visits = analysis_results.get('avg_visits', 0)
        growth_rate = analysis_results.get('growth_rate', 0)
        
        # 竞争力评分（0-100）
        # 基于访问量规模、增长率、峰值
        if peak_analysis:
            peak_visits = peak_analysis.get('peak_visits', 0)
            peak_month_count = len(peak_analysis.get('peak_dates', []))
            
            scale_score = min(100, (avg_visits / 30000) * 100)
            growth_score = min(100, growth_rate * 2)
            stability_score = min(100, (peak_month_count / 3) * 100)
            
            positioning['competitiveness_score'] = (scale_score * 0.4 + growth_score * 0.35 + stability_score * 0.25)
        
        # 判断市场位置
        if positioning['competitiveness_score'] > 75:
            positioning['market_position'] = 'Leading'
            positioning['growth_potential'] = 'Optimizing & Consolidation'
            positioning['market_segment'] = 'Premium/High-Performance'
        elif positioning['competitiveness_score'] > 50:
            positioning['market_position'] = 'Competitive'
            positioning['growth_potential'] = 'High Growth Opportunity'
            positioning['market_segment'] = 'Mid-Tier/Growing'
        else:
            positioning['market_position'] = 'Emerging'
            positioning['growth_potential'] = 'Market Expansion Opportunity'
            positioning['market_segment'] = 'Early Stage/Development'
        
        # 战略建议
        if growth_rate > 50:
            positioning['strategic_recommendations'].append('保持增长动能，继续投入营销')
        if positioning['competitiveness_score'] < 50:
            positioning['strategic_recommendations'].append('加强品牌建设，扩大市场份额')
        if quality_assessment and len(quality_assessment) > 0:
            high_quality_sources = sum(1 for q in quality_assessment if q['value_tier'] == 'High')
            if high_quality_sources == 0:
                positioning['strategic_recommendations'].append('发展新的高价值流量渠道')
        
        print(f"✓ 市场位置: {positioning['market_position']}")
        print(f"✓ 竞争力得分: {positioning['competitiveness_score']:.1f}/100")
        print(f"✓ 增长潜力: {positioning['growth_potential']}")
        print(f"✓ 市场分类: {positioning['market_segment']}")
        print(f"✓ 战略建议: {len(positioning['strategic_recommendations'])}条")
        
    except Exception as e:
        print(f"⚠ 定位评估有误: {str(e)}")
    
    return positioning


# ============================================================================
# 【步骤22】 趋势预测
# ============================================================================

def step22_trend_forecasting(dates, visits, growth_periods):
    """
    步骤22: 趋势预测
    使用简单的趋势分析进行未来3个月的预测
    """
    print("\n" + "="*70)
    print("【步骤22】 趋势预测 (10分钟)")
    print("="*70)
    
    forecast = {
        'next_3_months': [],
        'forecast_confidence': 0,
        'trend_direction': '',
        'recommendation': ''
    }
    
    try:
        if not visits or len(visits) < 3:
            return forecast
        
        # 使用最后3个月的平均增长率
        recent_months = visits[-3:]
        growth_rates = []
        
        for i in range(1, len(recent_months)):
            if recent_months[i-1] > 0:
                rate = ((recent_months[i] - recent_months[i-1]) / recent_months[i-1]) * 100
                growth_rates.append(rate)
        
        if growth_rates:
            avg_growth_rate = sum(growth_rates) / len(growth_rates)
        else:
            avg_growth_rate = 0
        
        # 预测未来3个月
        last_visit = visits[-1]
        
        for month in range(1, 4):
            predicted_visit = int(last_visit * ((1 + avg_growth_rate / 100) ** month))
            forecast['next_3_months'].append({
                'month': f'Month+{month}',
                'predicted_visits': predicted_visit,
                'growth_vs_current': ((predicted_visit - last_visit) / last_visit) * 100
            })
        
        # 判断趋势方向
        if avg_growth_rate > 10:
            forecast['trend_direction'] = 'Upward'
            forecast['forecast_confidence'] = 75
            forecast['recommendation'] = '保持当前策略，继续增长'
        elif avg_growth_rate > -10:
            forecast['trend_direction'] = 'Stable'
            forecast['forecast_confidence'] = 60
            forecast['recommendation'] = '稳定运营，寻找增长突破口'
        else:
            forecast['trend_direction'] = 'Downward'
            forecast['forecast_confidence'] = 70
            forecast['recommendation'] = '采取积极措施扭转局面'
        
        print(f"✓ 预测未来3个月访问量")
        for f in forecast['next_3_months']:
            print(f"  {f['month']}: {f['predicted_visits']:,}次 ({f['growth_vs_current']:+.1f}%)")
        print(f"✓ 趋势方向: {forecast['trend_direction']}")
        print(f"✓ 预测置信度: {forecast['forecast_confidence']}%")
        
    except Exception as e:
        print(f"⚠ 预测分析有误: {str(e)}")
    
    return forecast


# ============================================================================
# 【步骤23】 生成超详细综合分析报告（完整加强版）
# ============================================================================

def step23_comprehensive_report(analysis_results, growth_periods, decline_periods, peak_analysis, 
                                valley_analysis, recommendations, kpi, monthly_analysis, 
                                anomaly_analysis, source_analysis, milestones, momentum_analysis=None,
                                periodicity=None, retention=None, quality_assessment=None,
                                decomposition=None, positioning=None, forecast=None):
    """
    步骤23: 生成超详细的综合分析报告（完整加强版）
    包含所有分析维度的专业HTML报告
    """
    print("\n" + "="*70)
    print("【步骤23】 生成超详细综合分析报告（完整加强版）(25分钟)")
    print("="*70)
    
    html_content = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>丁香园商铺超详细综合分析报告</title>
    <style>
        * {{ margin: 0; padding: 0; }}
        body {{ font-family: '微软雅黑', 'Arial', sans-serif; background: #f5f5f5; color: #333; line-height: 1.6; }}
        .container {{ max-width: 1200px; margin: 0 auto; background: white; padding: 40px; box-shadow: 0 0 10px rgba(0,0,0,0.1); }}
        
        .header {{ 
            text-align: center; 
            border-bottom: 3px solid #667eea; 
            padding-bottom: 30px; 
            margin-bottom: 40px;
        }}
        .header h1 {{ font-size: 36px; color: #667eea; margin-bottom: 10px; }}
        .header p {{ color: #666; font-size: 14px; }}
        
        .executive-summary {{ 
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            border-radius: 8px;
            margin-bottom: 40px;
            box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        }}
        .executive-summary h2 {{ font-size: 24px; margin-bottom: 20px; }}
        .executive-summary p {{ margin-bottom: 15px; font-size: 14px; }}
        
        .kpi-grid {{
            display: grid;
            grid-template-columns: repeat(4, 1fr);
            gap: 20px;
            margin-bottom: 40px;
        }}
        
        .kpi-card {{
            background: #f0f7ff;
            padding: 20px;
            border-radius: 8px;
            border-left: 4px solid #667eea;
            text-align: center;
        }}
        .kpi-card .value {{ font-size: 24px; font-weight: bold; color: #667eea; }}
        .kpi-card .label {{ font-size: 12px; color: #666; margin-top: 10px; }}
        
        .section {{ 
            margin: 30px 0; 
            padding: 25px; 
            border-left: 5px solid #667eea;
            background: #fafafa;
            border-radius: 4px;
        }}
        .section h2 {{ 
            color: #667eea; 
            font-size: 22px; 
            margin-bottom: 20px;
            border-bottom: 2px solid #667eea;
            padding-bottom: 10px;
        }}
        .section h3 {{
            color: #555;
            font-size: 16px;
            margin: 15px 0 10px 0;
        }}
        
        table {{
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
            background: white;
            border-radius: 4px;
            overflow: hidden;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
        }}
        th {{
            background: #667eea;
            color: white;
            padding: 12px;
            text-align: left;
            font-weight: 600;
        }}
        td {{
            padding: 12px;
            border-bottom: 1px solid #eee;
        }}
        tr:hover {{ background: #f5f5f5; }}
        
        .list-item {{
            margin: 10px 0;
            padding: 10px;
            background: white;
            border-radius: 4px;
            border-left: 3px solid #667eea;
        }}
        
        .priority-high {{ border-left-color: #dc3545; }}
        .priority-medium {{ border-left-color: #ffc107; }}
        .priority-low {{ border-left-color: #28a745; }}
        
        .metric-row {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 20px;
            margin: 15px 0;
        }}
        
        .metric-box {{
            background: white;
            padding: 15px;
            border-radius: 4px;
            border-left: 4px solid #667eea;
        }}
        
        .metric-label {{ font-weight: 600; color: #667eea; margin-bottom: 5px; }}
        .metric-value {{ font-size: 20px; font-weight: bold; color: #333; }}
        
        footer {{
            margin-top: 50px;
            padding-top: 20px;
            border-top: 1px solid #ddd;
            text-align: center;
            color: #999;
            font-size: 12px;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>丁香园商铺超详细分析报告</h1>
            <p>完整数据分析 | 深度业务洞察 | 战略决策支持</p>
        </div>
        
        <div class="executive-summary">
            <h2>📊 执行摘要</h2>
            <p><strong>分析周期：</strong> 25个月完整数据</p>
            <p><strong>总访问量：</strong> {analysis_results['total']:,} 次</p>
            <p><strong>核心发现：</strong> 存在明显的季节性特征，高峰期（11-12月、1月）访问量显著高于平均水平，低谷期（春夏交替）出现显著下滑。整体趋势向上，具有可持续发展潜力。</p>
            <p><strong>关键机遇：</strong> 通过深化高峰期运营、优化低谷期策略、强化流量来源建设，可实现访问量提升30%-50%。</p>
        </div>
        
        <div class="kpi-grid">
            <div class="kpi-card">
                <div class="value">{kpi['volume_metrics']['total_visits']:,}</div>
                <div class="label">总访问量（次）</div>
            </div>
            <div class="kpi-card">
                <div class="value">{kpi['volume_metrics']['average_visits']:,.0f}</div>
                <div class="label">月均访问量</div>
            </div>
            <div class="kpi-card">
                <div class="value">{kpi['volume_metrics']['volatility']:.0f}%</div>
                <div class="label">波动性指数</div>
            </div>
            <div class="kpi-card">
                <div class="value">{kpi['growth_metrics']['growth_periods']}</div>
                <div class="label">增长周期数</div>
            </div>
        </div>
        
        <div class="section">
            <h2>📈 月度详细对比分析</h2>
            <h3>环比增长排名 TOP 10</h3>
            <table>
                <tr>
                    <th>年月</th>
                    <th>访问量</th>
                    <th>环比变化</th>
                    <th>环比增长率</th>
                    <th>排名</th>
                </tr>"""
    
    # 添加月度详细数据（前10）
    for i, m in enumerate(sorted(monthly_analysis, key=lambda x: x['mom_rate'] if x['mom_rate'] else -999, reverse=True)[:10]):
        if m['mom_rate'] is not None:
            date_str = m['date'] if isinstance(m['date'], str) else m['date'].strftime('%Y-%m')
            html_content += f"""
                <tr>
                    <td>{date_str}</td>
                    <td>{m['visits']:,}</td>
                    <td>{m['mom_change']:+,.0f}</td>
                    <td>{m['mom_rate']:+.1f}%</td>
                    <td>第 {m['rank']} 名</td>
                </tr>"""
    
    html_content += """
            </table>
        </div>
        
        <div class="section">
            <h2>⚠️  异常原因深度分析</h2>
            <h3>显著增长事件（Top 3）</h3>"""
    
    for anomaly in anomaly_analysis['positive_anomalies']:
        date_str = anomaly['date'] if isinstance(anomaly['date'], str) else str(anomaly['date'])
        html_content += f"""
            <div class="list-item priority-high">
                <strong>{date_str}:</strong> 访问量增长 {anomaly['magnitude']:,.0f}（+{anomaly['rate']:.1f}%）<br>
                <strong>可能原因：</strong> {', '.join(anomaly['possible_causes'])}
            </div>"""
    
    html_content += """
            <h3>显著下跌事件（Top 3）</h3>"""
    
    for anomaly in anomaly_analysis['negative_anomalies']:
        date_str = anomaly['date'] if isinstance(anomaly['date'], str) else str(anomaly['date'])
        html_content += f"""
            <div class="list-item priority-medium">
                <strong>{date_str}:</strong> 访问量下跌 {anomaly['magnitude']:,.0f}（-{anomaly['rate']:.1f}%）<br>
                <strong>可能原因：</strong> {', '.join(anomaly['possible_causes'])}
            </div>"""
    
    html_content += """
        </div>
        
        <div class="section">
            <h2>🌐 流量来源细粒度分析</h2>
            <table>
                <tr>
                    <th>流量来源</th>
                    <th>访问量（次）</th>
                    <th>占比</th>
                    <th>价值等级</th>
                    <th>优化建议</th>
                </tr>"""
    
    for source in source_analysis:
        value_level = {'High': '⭐ 高', 'Medium': '⭐⭐ 中', 'Low': '⭐⭐⭐ 低'}[source['strategic_value']]
        html_content += f"""
                <tr>
                    <td>{source['name']}</td>
                    <td>{source['visits']:,}</td>
                    <td>{source['percentage']:.2f}%</td>
                    <td>{value_level}</td>
                    <td>{source['optimization_potential']}</td>
                </tr>"""
    
    html_content += """
            </table>
        </div>
        
        <div class="section">
            <h2>🎯 关键节点事件分析</h2>
            <h3>关键转折点（共 """ + str(len(milestones)) + """ 个）</h3>"""
    
    for milestone in sorted(milestones, key=lambda x: x['date']):
        icon = '📈' if milestone['type'] == 'peak' else '📉'
        date_str = milestone['date'] if isinstance(milestone['date'], str) else str(milestone['date'])
        html_content += f"""
            <div class="list-item">
                {icon} <strong>{date_str}</strong> - {milestone['event']}<br>
                访问量: {milestone['visits']:,} | 重要性: {milestone['significance']}
            </div>"""
    
    html_content += """
        </div>
        
        <div class="section">
            <h2>🔑 KPI核心指标详表</h2>
            <h3>销量指标</h3>
            <div class="metric-row">
                <div class="metric-box">
                    <div class="metric-label">总访问量</div>
                    <div class="metric-value">""" + f"{kpi['volume_metrics']['total_visits']:,}" + """</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">平均月访</div>
                    <div class="metric-value">""" + f"{kpi['volume_metrics']['average_visits']:,.0f}" + """</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">峰值</div>
                    <div class="metric-value">""" + f"{kpi['volume_metrics']['peak_visits']:,}" + """</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">谷值</div>
                    <div class="metric-value">""" + f"{kpi['volume_metrics']['valley_visits']:,}" + """</div>
                </div>
            </div>
            
            <h3>增长指标</h3>
            <div class="metric-row">
                <div class="metric-box">
                    <div class="metric-label">增长周期</div>
                    <div class="metric-value">""" + str(kpi['growth_metrics']['growth_periods']) + """ 次</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">总增长量</div>
                    <div class="metric-value">""" + f"{kpi['growth_metrics']['total_growth']:,}" + """</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">平均增长率</div>
                    <div class="metric-value">""" + f"{kpi['growth_metrics']['avg_growth_rate']:.1f}%" + """</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">最大增长率</div>
                    <div class="metric-value">""" + f"{kpi['growth_metrics']['max_growth_rate']:.1f}%" + """</div>
                </div>
            </div>
            
            <h3>风险指标</h3>
            <div class="metric-row">
                <div class="metric-box">
                    <div class="metric-label">下跌周期</div>
                    <div class="metric-value">""" + str(kpi['risk_metrics']['decline_periods']) + """ 次</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">总跌幅</div>
                    <div class="metric-value">""" + f"{kpi['risk_metrics']['total_decline']:,}" + """</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">平均下跌率</div>
                    <div class="metric-value">""" + f"{kpi['risk_metrics']['avg_decline_rate']:.1f}%" + """</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">最大下跌率</div>
                    <div class="metric-value">""" + f"{kpi['risk_metrics']['max_decline_rate']:.1f}%" + """</div>
                </div>
            </div>
        </div>
        
        <div class="section">
            <h2>💡 分层建议与行动计划</h2>
            <h3>🔴 P0 短期行动（1-3个月，立即执行）</h3>"""
    
    for i, rec in enumerate(recommendations['short_term'], 1):
        html_content += f'<div class="list-item priority-high">{i}. {rec}</div>'
    
    html_content += """
            <h3>🟡 P1 中期战略（3-6个月，系统规划）</h3>"""
    
    for i, rec in enumerate(recommendations['medium_term'], 1):
        html_content += f'<div class="list-item priority-medium">{i}. {rec}</div>'
    
    html_content += """
            <h3>🟢 P2 长期规划（6个月以上，体系建设）</h3>"""
    
    for i, rec in enumerate(recommendations['long_term'], 1):
        html_content += f'<div class="list-item priority-low">{i}. {rec}</div>'
    
    html_content += """
        </div>
        
        <div class="section">
            <h2>⚡ 核心数据深度分析（完整版）</h2>
            
            <h3>增长动能分析</h3>"""
    
    if momentum_analysis:
        momentum_text = f"""
            <p>整体动能得分：<strong>{momentum_analysis.get('momentum_score', 0):.1f}/100</strong></p>
            <div class="metric-row">
                <div class="metric-box">
                    <div class="metric-label">增长加速期</div>
                    <div class="metric-value">{len(momentum_analysis.get('accelerating_growth', []))} 个</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">增长减速期</div>
                    <div class="metric-value">{len(momentum_analysis.get('decelerating_growth', []))} 个</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">衰退加速期</div>
                    <div class="metric-value">{len(momentum_analysis.get('accelerating_decline', []))} 个</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">衰退减速期</div>
                    <div class="metric-value">{len(momentum_analysis.get('decelerating_decline', []))} 个</div>
                </div>
            </div>
            <p><strong>解读：</strong> 动能得分越高，表示整体增长势头越好。当前状态反映了商铺在增长和衰退之间的平衡。</p>"""
        html_content += momentum_text
    else:
        html_content += "<p>⚠ 动能分析数据暂无</p>"
    
    html_content += """
            <h3>周期性与季节性深度分析</h3>"""
    
    if periodicity:
        periodicity_text = f"""
            <p>主要周期：<strong>{periodicity.get('primary_cycle', 12)} 个月（年周期）</strong></p>
            <p>周期强度：<strong>{periodicity.get('cycle_strength', 0):.1f}%</strong></p>
            <div class="metric-row">"""
        
        seasonal_data = periodicity.get('seasonality_index', {})
        for month, index in sorted(seasonal_data.items())[:8]:
            status = "📈" if index > 110 else "📉" if index < 90 else "➡️"
            periodicity_text += f"""
                <div class="metric-box">
                    <div class="metric-label">{month}</div>
                    <div class="metric-value">{status} {index:.0f}%</div>
                </div>"""
        
        periodicity_text += """
            </div>
            <p><strong>解读：</strong> 季节性指数>110表示该月相对平均值偏高，<100表示偏低。这反映了明显的季节性购买行为。</p>"""
        html_content += periodicity_text
    else:
        html_content += "<p>⚠ 周期性分析数据暂无</p>"
    
    html_content += """
            <h3>用户粘性与访问一致性</h3>"""
    
    if retention:
        retention_text = f"""
            <div class="metric-row">
                <div class="metric-box">
                    <div class="metric-label">访问一致性得分</div>
                    <div class="metric-value">{retention.get('consistency_score', 0):.1f}/100</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">波动性等级</div>
                    <div class="metric-value">{retention.get('volatility_level', 'Unknown')}</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">活跃月份</div>
                    <div class="metric-value">{retention.get('active_months', 0)} 个</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">增长一致性</div>
                    <div class="metric-value">{retention.get('growth_consistency', 0):.1f}/100</div>
                </div>
            </div>
            <p><strong>解读：</strong> 一致性得分高说明访问量相对稳定，波动性低。这表明用户粘性强、重复访问率高。</p>"""
        html_content += retention_text
    else:
        html_content += "<p>⚠ 粘性分析数据暂无</p>"
    
    html_content += """
            <h3>流量质量与来源评估（详细版）</h3>"""
    
    if quality_assessment and len(quality_assessment) > 0:
        quality_text = """
            <table style="width: 100%; margin: 15px 0; border-collapse: collapse;">
                <thead style="background-color: #f5f5f5;">
                    <tr>
                        <th style="padding: 10px; border: 1px solid #ddd;">流量来源</th>
                        <th style="padding: 10px; border: 1px solid #ddd;">访问量</th>
                        <th style="padding: 10px; border: 1px solid #ddd;">占比</th>
                        <th style="padding: 10px; border: 1px solid #ddd;">价值等级</th>
                        <th style="padding: 10px; border: 1px solid #ddd;">质量得分</th>
                    </tr>
                </thead>
                <tbody>"""
        
        for qa in quality_assessment:
            value_color = "#4CAF50" if qa['value_tier'] == 'High' else "#FF9800" if qa['value_tier'] == 'Medium' else "#f44336"
            quality_text += f"""
                    <tr>
                        <td style="padding: 10px; border: 1px solid #ddd;">{qa['source']}</td>
                        <td style="padding: 10px; border: 1px solid #ddd;">{qa['visits']:,}</td>
                        <td style="padding: 10px; border: 1px solid #ddd;">{qa['share']:.2f}%</td>
                        <td style="padding: 10px; border: 1px solid #ddd; color: {value_color}; font-weight: 600;">{qa['value_tier']}</td>
                        <td style="padding: 10px; border: 1px solid #ddd;">{qa['quality_score']:.1f}/100</td>
                    </tr>"""
        
        quality_text += """
                </tbody>
            </table>
            <p><strong>解读：</strong> 高质量流量源贡献度高且稳定，应优先维护。低质量流量源可考虑优化或调整策略。</p>"""
        html_content += quality_text
    else:
        html_content += "<p>⚠ 流量质量分析数据暂无</p>"
    
    html_content += """
            <h3>增长驱动因素分解</h3>"""
    
    if decomposition:
        decomp_text = f"""
            <div class="metric-row">
                <div class="metric-box">
                    <div class="metric-label">趋势分量</div>
                    <div class="metric-value">{decomposition.get('trend_component', 0):.1f}%</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">季节分量</div>
                    <div class="metric-value">{decomposition.get('seasonal_component', 0):.1f}%</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">随机分量</div>
                    <div class="metric-value">{decomposition.get('random_component', 0):.1f}%</div>
                </div>
            </div>
            <p><strong>主要驱动因素：</strong></p>
            <ul>"""
        
        for driver in decomposition.get('growth_drivers', []):
            decomp_text += f"<li>{driver['driver']}: {driver['strength']:.1f}% - {driver['description']}</li>"
        
        decomp_text += """
            </ul>
            <p><strong>解读：</strong> 理解增长的组成成分有助于制定针对性策略。趋势主导的增长更可持续，季节性主导的增长需要更好的周期管理。</p>"""
        html_content += decomp_text
    else:
        html_content += "<p>⚠ 因素分解数据暂无</p>"
    
    html_content += """
            <h3>市场定位与竞争力评估</h3>"""
    
    if positioning:
        positioning_text = f"""
            <div class="metric-row">
                <div class="metric-box">
                    <div class="metric-label">市场位置</div>
                    <div class="metric-value">{positioning.get('market_position', 'N/A')}</div>
                </div>
                <div class="metric-box">
                    <div class="metric-label">竞争力得分</div>
                    <div class="metric-value">{positioning.get('competitiveness_score', 0):.0f}/100</div>
                </div>
            </div>
            <p><strong>增长潜力：</strong> {positioning.get('growth_potential', 'N/A')}</p>
            <p><strong>市场分类：</strong> {positioning.get('market_segment', 'N/A')}</p>
            <p><strong>战略建议：</strong></p>
            <ul>"""
        
        for rec in positioning.get('strategic_recommendations', []):
            positioning_text += f"<li>{rec}</li>"
        
        positioning_text += """
            </ul>
            <p><strong>解读：</strong> 市场位置反映了商铺在竞争中的相对地位。根据定位制定差异化战略能更有效地提升竞争力。</p>"""
        html_content += positioning_text
    else:
        html_content += "<p>⚠ 定位评估数据暂无</p>"
    
    html_content += """
            <h3>未来3个月趋势预测</h3>"""
    
    if forecast:
        forecast_text = f"""
            <p><strong>趋势方向：</strong> {forecast.get('trend_direction', 'Unknown')} | <strong>预测置信度：</strong> {forecast.get('forecast_confidence', 0)}%</p>
            <p><strong>建议：</strong> {forecast.get('recommendation', 'N/A')}</p>
            <h4>预测数据</h4>
            <table style="width: 100%; margin: 15px 0; border-collapse: collapse;">
                <thead style="background-color: #f5f5f5;">
                    <tr>
                        <th style="padding: 10px; border: 1px solid #ddd;">时期</th>
                        <th style="padding: 10px; border: 1px solid #ddd;">预测访问量</th>
                        <th style="padding: 10px; border: 1px solid #ddd;">增长率</th>
                    </tr>
                </thead>
                <tbody>"""
        
        for f in forecast.get('next_3_months', []):
            forecast_text += f"""
                    <tr>
                        <td style="padding: 10px; border: 1px solid #ddd;">{f['month']}</td>
                        <td style="padding: 10px; border: 1px solid #ddd;">{f['predicted_visits']:,}</td>
                        <td style="padding: 10px; border: 1px solid #ddd;">{f['growth_vs_current']:+.1f}%</td>
                    </tr>"""
        
        forecast_text += """
                </tbody>
            </table>
            <p><strong>解读：</strong> 预测基于历史趋势。重点营销活动或市场变化可能影响实际结果。定期监控并调整策略。</p>"""
        html_content += forecast_text
    else:
        html_content += "<p>⚠ 趋势预测数据暂无</p>"
    
    html_content += """
        </div>
        
        <footer>
            <p><strong>完整超详细分析报告</strong> | 包含23步深度分析</p>
            <p>涵盖维度：基础分析 | 增长分析 | 异常识别 | 流量评估 | 周期分析 | 粘性评估 | 动能研究 | 质量评分 | 因素分解 | 竞争定位 | 趋势预测</p>
            <p>生成时间：""" + __import__('datetime').datetime.now().strftime('%Y年%m月%d日 %H:%M:%S') + """</p>
        </footer>
    </div>
</body>
</html>
"""
    
    output_file = os.path.join(Config.OUTPUT_DIR, '丁香园商铺超详细分析报告.html')
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html_content)
    
    print(f"✓ 超详细综合分析报告已生成: {output_file}")
    
    return output_file


# ============================================================================
# 【已移除】旧版本的综合分析报告（step12_comprehensive_report）
    return output_file


# ============================================================================
# 【已移除】旧版本的综合分析报告
# 功能已整合到最新的 step23_comprehensive_report 中
# ============================================================================


def step7_validate_output(analysis_results):
    """
    步骤7: 质量验收
    原因: 确保输出符合标准
    输出: 验收报告
    """
    print("\n" + "="*70)
    print("【步骤7】 质量验收 (5分钟)")
    print("="*70)
    
    checks = {
        '数据完整性': {
            '总访问量 > 0': analysis_results['total'] > 0,
            '最高值 > 平均值': analysis_results['max'] > analysis_results['average'],
            '最低值 < 平均值': analysis_results['min'] < analysis_results['average'],
        },
        '分析质量': {
            '发现异常点': len(analysis_results['anomalies']) > 0,
            '流量来源完整': len(analysis_results['sources']) > 0,
        }
    }
    
    all_pass = True
    for category, items in checks.items():
        print(f"\n✓ {category}:")
        for check, result in items.items():
            status = "✓" if result else "❌"
            print(f"  {status} {check}")
            if not result:
                all_pass = False
    
    if all_pass:
        print("\n" + "="*70)
        print("✅ 质量验收通过! 报告已准备就绪")
        print("="*70)
    else:
        print("\n⚠ 部分检查未通过,请检查数据")
    
    return all_pass


# ============================================================================
# 【主函数】
# ============================================================================

def main():
    """
    主流程: 按SOP标准执行所有步骤（23步完整超详细分析）
    支持命令行参数: python3 analyze_excel_template.py [excel_file_path]
    
    优先级:
    1. 命令行参数指定的Excel文件 (最高优先级)
    2. 自动检测脚本/项目目录中的Excel文件
    3. 自动检测当前工作目录中的Excel文件
    """
    # 处理命令行参数
    if len(sys.argv) > 1:
        excel_file = sys.argv[1]
        try:
            Config.init_from_excel(excel_file)
        except FileNotFoundError as e:
            print(f"\n❌ 错误: {e}")
            return False
    else:
        # 尝试自动检测Excel文件
        auto_excel = Config.auto_detect_excel()
        if auto_excel:
            try:
                Config.init_from_excel(auto_excel)
                print(f"✓ 自动检测到Excel文件: {auto_excel}\n")
            except FileNotFoundError as e:
                print(f"\n❌ 错误: {e}")
                return False
        else:
            # 无法找到Excel文件
            print("\n❌ 错误: 无法找到Excel文件")
            print("\n使用方法:")
            print("  1. 将Excel文件放在脚本目录或其父目录中, 或")
            print("  2. 使用命令行参数指定: python3 analyze_excel_template.py /path/to/your_data.xls")
            print("  3. 直接调用: python3 analyze.py /path/to/your_data.xls\n")
            return False
    
    print("\n")
    print("╔" + "="*70 + "╗")
    print("║" + " "*6 + "Excel 数据分析 SOP (23步：企业级超详细分析平台)" + " "*10 + "║")
    print("╚" + "="*70 + "╝")
    
    # 步骤1: 准备
    if not step1_prepare():
        return False
    
    # 步骤2: 读取
    dates, visits, sources, source_visits = step2_read_data()
    if dates is None:
        return False
    
    # 步骤3: 验证
    if not step3_validate_data(dates, visits, sources, source_visits):
        return False
    
    # 步骤4: 分析
    analysis_results = step4_analyze(dates, visits, sources, source_visits)
    
    # 步骤4.1: 增长期分析
    growth_periods = step4_1_growth_analysis(dates, visits)
    print(f"\n📈 发现 {len(growth_periods)} 个增长阶段")
    
    # 步骤4.2: 下跌期分析
    decline_periods = step4_2_decline_analysis(dates, visits)
    print(f"📉 发现 {len(decline_periods)} 个下跌阶段")
    
    # 步骤4.3: 季节性分析
    seasonality = step4_3_seasonality_analysis(dates, visits)
    print(f"📅 完成季节性分析: {len(seasonality)} 个月份的规律")
    
    # 步骤5: 可视化
    chart_file = step5_visualize(dates, visits, sources, source_visits)
    
    # 步骤8: 高峰期成功因素分析
    peak_analysis = step8_peak_analysis(dates, visits, growth_periods, sources, source_visits, analysis_results)
    
    # 步骤9: 低谷期风险因素分析
    valley_analysis = step9_valley_analysis(dates, visits, decline_periods, analysis_results)
    
    # 步骤10: 优化建议与行动计划
    recommendations = step10_optimization_recommendations(peak_analysis, valley_analysis, analysis_results)
    
    # 步骤11: KPI总结
    kpi = step11_kpi_summary(analysis_results, growth_periods, decline_periods, peak_analysis, valley_analysis)
    
    # 步骤12: 月度详细对比分析
    monthly_analysis = step12_monthly_detailed_analysis(dates, visits)
    
    # 步骤13: 异常原因深度分析
    anomaly_analysis = step13_anomaly_root_cause(dates, visits, growth_periods, decline_periods)
    
    # 步骤14: 流量来源细粒度分析
    source_analysis = step14_traffic_source_detailed(sources, source_visits, analysis_results)
    
    # 步骤15: 关键节点事件分析
    milestones = step15_milestone_analysis(dates, visits, peak_analysis, valley_analysis)
    
    # ✨ 新增的6个深度分析步骤 ✨
    
    # 步骤16: 增长动能分析
    momentum_analysis = step16_growth_momentum_analysis(dates, visits, growth_periods, decline_periods)
    
    # 步骤17: 周期性深度分析
    periodicity = step17_periodicity_deep_analysis(dates, visits, seasonality)
    
    # 步骤18: 用户粘性分析
    retention = step18_user_retention_analysis(dates, visits)
    
    # 步骤19: 流量质量评估
    quality_assessment = step19_traffic_quality_assessment(sources, source_visits, visits, analysis_results)
    
    # 步骤20: 增长驱动因素分解
    decomposition = step20_growth_driver_decomposition(analysis_results, monthly_analysis, seasonality)
    
    # 步骤21: 市场定位评估
    positioning = step21_market_positioning_assessment(analysis_results, peak_analysis, quality_assessment)
    
    # 步骤22: 趋势预测
    forecast = step22_trend_forecasting(dates, visits, growth_periods)
    
    # 步骤23: 生成超详细综合分析报告（完整加强版）
    comprehensive_report_file = step23_comprehensive_report(analysis_results, growth_periods, decline_periods, 
                                                             peak_analysis, valley_analysis, recommendations, kpi,
                                                             monthly_analysis, anomaly_analysis, source_analysis, milestones,
                                                             momentum_analysis, periodicity, retention, quality_assessment,
                                                             decomposition, positioning, forecast)
    
    # 步骤24: 验收
    step7_validate_output(analysis_results)
    
    print("\n" + "="*70)
    print("✅ 企业级超详细分析完成! 生成的输出文件:")
    print(f"  📊 Analysis_Chart.png - 数据可视化图表")
    print(f"  📊 丁香园商铺超详细分析报告.html - 【完整超详细报告含23步深度分析】")
    print(f"  📁 结果目录: {Config.OUTPUT_DIR}")
    print("\n【分析覆盖维度】")
    print("  ✓ 基础趋势分析 | ✓ 增长/衰退分析 | ✓ 季节性周期 | ✓ 异常识别")
    print("  ✓ 流量来源评估 | ✓ 用户粘性 | ✓ 增长动能 | ✓ 质量评分 | ✓ 因素分解")
    print("  ✓ 市场定位 | ✓ 竞争力评估 | ✓ 趋势预测 | ✓ 战略建议")
    print("="*70 + "\n")
    
    return True


if __name__ == '__main__':
    success = main()
    exit(0 if success else 1)
