#!/usr/bin/env python3
"""
================================================================================
Excel 数据分析 - 便利启动脚本
Convenient Launcher for Excel Data Analysis
================================================================================

用途: 从任何位置快速启动分析
使用: python3 analyze.py /path/to/your_data.xls
      或: ./analyze.py /path/to/your_data.xls

特点:
  ✓ 自动定位核心分析脚本
  ✓ 支持相对和绝对路径
  ✓ 清晰的错误提示
  ✓ 支持所有核心脚本的参数透传

================================================================================
"""

import sys
import os
import subprocess

# 获取脚本目录
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CORE_SCRIPT = os.path.join(SCRIPT_DIR, 'scripts', 'core', 'analyze_excel_template.py')

def main():
    """主函数: 启动核心分析脚本"""
    
    # 检查核心脚本是否存在
    if not os.path.exists(CORE_SCRIPT):
        print(f"\n❌ 错误: 核心分析脚本不存在")
        print(f"   期望位置: {CORE_SCRIPT}")
        print(f"   当前工作目录: {os.getcwd()}")
        sys.exit(1)
    
    # 检查Python环境
    if sys.version_info < (3, 6):
        print("❌ 错误: 需要Python 3.6+")
        sys.exit(1)
    
    # 构建命令
    cmd = [sys.executable, CORE_SCRIPT] + sys.argv[1:]
    
    # 显示信息
    print("\n" + "="*70)
    print("📊 Excel 数据分析系统")
    print("="*70)
    print(f"✓ 脚本位置: {CORE_SCRIPT}")
    print(f"✓ 工作目录: {os.getcwd()}")
    print("="*70 + "\n")
    
    # 执行脚本
    try:
        result = subprocess.run(cmd, check=False)
        sys.exit(result.returncode)
    except KeyboardInterrupt:
        print("\n\n⚠️  分析被用户中断")
        sys.exit(130)
    except Exception as e:
        print(f"\n❌ 错误: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()
