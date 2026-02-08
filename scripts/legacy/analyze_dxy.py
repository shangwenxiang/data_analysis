import pandas as pd
import matplotlib.pyplot as plt
import os
import sys
import glob

# 设置中文字体
plt.rcParams['font.sans-serif'] = ['SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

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
    print("\n使用方法: python3 analyze_dxy.py /path/to/file.xls")
    return None

# 读取xls文件
file_path = get_excel_file()
if not file_path:
    sys.exit(1)

try:
    # 读取Excel文件所有sheet
    excel_file = pd.ExcelFile(file_path)
    print("=" * 60)
    print(f"文件: {os.path.basename(file_path)}")
    print("=" * 60)
    print(f"\n包含的Sheet页数: {len(excel_file.sheet_names)}")
    print(f"Sheet名称: {excel_file.sheet_names}\n")
    
    # 读取并显示每个sheet的数据
    for sheet_name in excel_file.sheet_names:
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        print(f"\n{'='*60}")
        print(f"Sheet: {sheet_name}")
        print(f"{'='*60}")
        print(f"数据形状: {df.shape}")
        print(f"\n数据预览:")
        print(df.head(20))
        print(f"\n数据概览:")
        print(df.info())
        print(f"\n数据统计:")
        print(df.describe())
        
except Exception as e:
    print(f"错误: {e}")
    import traceback
    traceback.print_exc()
