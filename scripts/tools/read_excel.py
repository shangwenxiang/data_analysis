import openpyxl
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
    print("\n使用方法: python3 read_excel.py /path/to/file.xls")
    return None

file_path = get_excel_file()
if not file_path:
    sys.exit(1)

try:
    # 尝试用openpyxl读取
    wb = openpyxl.load_workbook(file_path)
    print("=" * 60)
    print(f"文件: {os.path.basename(file_path)}")
    print("=" * 60)
    print(f"\nSheet页数: {len(wb.sheetnames)}")
    print(f"Sheet名称: {wb.sheetnames}\n")
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"\n{'='*60}")
        print(f"Sheet: {sheet_name}")
        print(f"{'='*60}")
        print(f"数据范围: {ws.dimensions}")
        print(f"\n前20行数据:")
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            if i <= 20:
                print(row)
            else:
                break
        
except Exception as e:
    print(f"openpyxl读取失败: {e}")
    # 尝试用xlrd读取
    try:
        import xlrd
        book = xlrd.open_workbook(file_path)
        print(f"\n使用xlrd读取成功")
        print(f"Sheet数: {book.nsheets}")
        print(f"Sheet名称: {book.sheet_names()}\n")
        
        for sheet_name in book.sheet_names():
            sheet = book.sheet_by_name(sheet_name)
            print(f"\n{'='*60}")
            print(f"Sheet: {sheet_name}")
            print(f"{'='*60}")
            print(f"行数: {sheet.nrows}, 列数: {sheet.ncols}")
            print(f"\n前20行数据:")
            for i in range(min(20, sheet.nrows)):
                print(sheet.row_values(i))
    except Exception as e2:
        print(f"xlrd读取也失败: {e2}")
