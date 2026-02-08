================================================================================
          Scripts 目录说明
          Python Scripts Organization Guide
================================================================================

版本: 1.0
更新日期: 2026-02-08


================================================================================
【目录结构】
================================================================================

scripts/
│
├─ 📘 README.txt              (本文件)
├─ ⚙️  __init__.py             (Python包初始化)
│
├─ 📁 core/                    ⭐ 核心分析脚本
│  └─ analyze_excel_template.py   (完整的数据分析流程)
│
├─ 📁 tools/                   🔧 工具脚本 (参考用)
│  ├─ read_excel.py               (读取Excel文件)
│  ├─ generate_charts.py          (生成基础图表)
│  ├─ generate_charts_improved.py (生成改进图表)
│  └─ generate_fixed_chart.py     (生成修复版图表)
│
└─ 📁 legacy/                  📚 历史脚本 (参考用)
   └─ analyze_dxy.py              (旧版分析脚本)


================================================================================
【脚本说明】
================================================================================

🟢 【核心脚本】 - core/analyze_excel_template.py

用途:
  完整的Excel数据分析流程实现
  
特点:
  ✓ 智能自动检测Excel文件（支持相对路径）
  ✓ 支持命令行参数指定Excel文件
  ✓ 自动创建输出目录
  ✓ 按SOP标准执行7步分析
  ✓ 自动生成图表和报告
  ✓ 完善的错误处理
  ✓ 可在不同位置调用（可移植性强）

✨ 新增特性: 完全可移植的路径处理
  • 移除了硬编码的绝对路径
  • 支持自动检测脚本目录及其父目录中的Excel文件
  • 支持放置在当前工作目录中的Excel文件
  • 完全支持相对和绝对路径

使用方式 (按优先级):

  1️⃣  【通过启动器】推荐方式
      cd /Users/yeqin/xls_analysis
      python3 analyze.py /path/to/file.xls
      或
      ./analyze.sh /path/to/file.xls

  2️⃣  【自动检测】 - 如果Excel文件在项目目录中
      cd /Users/yeqin/xls_analysis
      python3 scripts/core/analyze_excel_template.py
      # 脚本会自动查找并使用找到的第一个.xls/.xlsx文件

  3️⃣  【指定路径】 - 处理不同位置的Excel文件
      python3 scripts/core/analyze_excel_template.py /absolute/path/to/data.xls
      或从任何目录运行：
      /Users/yeqin/xls_analysis/analyze.py ~/Documents/mydata.xls

  4️⃣  【Bash启动器】
      从项目根目录运行:
      ./analyze.sh /path/to/file.xls

✅ 自动检测文件搜索顺序:
   1. 脚本所在目录 (scripts/core/)
   2. 项目根目录 (通常包含analyze.py)
   3. 当前工作目录

📌 重要提示:
   • 推荐在项目根目录运行脚本
   • 批量处理建议使用启动器 (analyze.py / analyze.sh)
   • 不需要修改脚本中的路径配置

主要函数:
  step1_prepare()          - 环境准备
  step2_read_data()        - 数据读取
  step3_validate_data()    - 数据验证
  step4_analyze()          - 核心分析
  step5_visualize()        - 可视化
  step6_generate_report()  - 报告生成
  step7_validate_output()  - 质量验收
  main()                   - 主流程


🟡 【工具脚本】 - tools/

📜 read_excel.py
   用途: 读取并探索Excel文件
   特点:
     ✓ 支持命令行参数指定文件
     ✓ 自动检测本地Excel文件
     ✓ 显示Sheet信息和数据预览
   
   使用方式:
     python3 scripts/tools/read_excel.py
     python3 scripts/tools/read_excel.py /path/to/file.xls
   
   应用: 数据格式探索,Sheet信息查看

📜 generate_charts.py
   用途: 生成基础的可视化图表
   特点:
     ✓ 支持命令行参数指定文件
     ✓ 自动检测本地Excel文件
     ✓ 输出目录自动创建
     ✓ 中文标签支持
   
   使用方式:
     python3 scripts/tools/generate_charts.py
     python3 scripts/tools/generate_charts.py /path/to/file.xls
   
   输出: 丁香园数据分析图表.png (保存到Excel文件同名目录)
   应用: 简单的趋势可视化

📜 generate_charts_improved.py
   用途: 改进的图表生成(添加异常检测)
   特点:
     ✓ 支持命令行参数指定文件
     ✓ 自动检测本地Excel文件
     ✓ 输出目录自动创建
     ✓ macOS系统字体支持
     ✓ 异常点高亮显示
   
   使用方式:
     python3 scripts/tools/generate_charts_improved.py
     python3 scripts/tools/generate_charts_improved.py /path/to/file.xls
   
   输出: 丁香园数据分析图表_改进版.png (保存到Excel文件同名目录)
   应用: 异常点可视化

📜 generate_fixed_chart.py
   用途: 修复版本图表(英文标签,高清)
   特点:
     ✓ 支持命令行参数指定文件
     ✓ 自动检测本地Excel文件
     ✓ 输出目录自动创建
     ✓ 英文标签避免字体问题
     ✓ 高分辨率(300 DPI)
     ✓ 数值标注完整
   
   使用方式:
     python3 scripts/tools/generate_fixed_chart.py
     python3 scripts/tools/generate_fixed_chart.py /path/to/file.xls
   
   输出: Store_Analysis_Chart_Fixed.png (保存到Excel文件同名目录)
   应用: 演示和报告用图表


🔵 【历史脚本】 - legacy/

📜 analyze_dxy.py
   说明: 旧版分析脚本
   用途: 历史参考,学习早期实现
   状态: 不推荐使用(已被core脚本替代)
   特点:
     ✓ 支持命令行参数指定文件
     ✓ 自动检测本地Excel文件


================================================================================
【导入和调用模式】
================================================================================

【模式1】直接运行脚本 (推荐)

  $ python3 scripts/core/analyze_excel_template.py /path/to/data.xls
  
  优点:
    • 直接、明确
    • 无需导入
    • 脚本可独立复用


【模式2】通过启动器运行 (便捷)

  $ python3 analyze.py /path/to/data.xls
  
  优点:
    • 命令简短
    • 自动定位脚本
    • 适合自动化调用


【模式3】在Python代码中导入 (集成)

  ```python
  import sys
  sys.path.insert(0, '/Users/yeqin/xls_analysis')
  
  from scripts.core.analyze_excel_template import Config, step1_prepare, step2_read_data
  
  # 配置
  Config.init_from_excel('/path/to/file.xls')
  
  # 执行分析
  if step1_prepare():
      dates, visits, sources, source_visits = step2_read_data()
      # ...
  ```
  
  优点:
    • 充分灵活
    • 支持定制
    • 便于集成


================================================================================
【自动化调用示例】
================================================================================

【批量分析脚本】

  #!/bin/bash
  
  INPUT_DIR="/path/to/excel/files"
  SCRIPT="/Users/yeqin/xls_analysis/analyze.py"
  
  for file in "$INPUT_DIR"/*.xls; do
    if [ -f "$file" ]; then
      echo "📊 分析: $file"
      python3 "$SCRIPT" "$file"
      echo "✓ 完成\n"
    fi
  done


【定时分析脚本】

  #!/bin/bash
  
  # crontab -e
  # 每天下午3点运行分析
  # 0 15 * * * /Users/yeqin/xls_analysis/batch_analyze.sh
  
  SCRIPT="/Users/yeqin/xls_analysis/analyze.py"
  DATA_FILE="/data/daily_report.xls"
  
  python3 "$SCRIPT" "$DATA_FILE"


【Python集成脚本】

  import subprocess
  import os
  
  def analyze_excel(file_path):
      """调用分析脚本"""
      script = "/Users/yeqin/xls_analysis/analyze.py"
      result = subprocess.run(
          ["/usr/bin/python3", script, file_path],
          capture_output=True,
          text=True
      )
      return result.returncode == 0, result.stdout, result.stderr


================================================================================
【脚本配置】
================================================================================

所有可配置参数都在 scripts/core/analyze_excel_template.py 中的 Config 类:

  # 文件路径
  INPUT_FILE = '/path/to/file.xls'
  OUTPUT_DIR = '/path/to/output'
  
  # Sheet配置
  SHEET_1_NAME = '商铺浏览量'
  SHEET_2_NAME = '访问来源'
  
  # 数据行号 (0-indexed)
  SHEET_1_DATA_START_ROW = 4    # 从第5行开始
  SHEET_1_DATE_COL = 0          # A列
  SHEET_1_VALUE_COL = 1         # B列
  
  # 分析参数
  ANOMALY_THRESHOLD = 20        # 异常阈值 (%)
  FIGURE_SIZE = (18, 11)        # 图表尺寸
  DPI = 300                     # 分辨率


修改配置:
  1. 打开脚本: vi scripts/core/analyze_excel_template.py
  2. 定位 Config 类 (约第30行)
  3. 调整参数
  4. 重新运行分析


================================================================================
【故障排除】
================================================================================

❌ "脚本不存在" 错误
  原因: 脚本路径不正确或文件未移到scripts目录
  解决: 运行整理命令 (见后面的维护部分)

❌ "权限拒绝" 错误  
  原因: 脚本没有执行权限
  解决: chmod +x scripts/core/analyze_excel_template.py

❌ "模块导入错误"
  原因: 依赖库未安装
  解决: pip3 install xlrd matplotlib numpy pandas

❌ "Excel格式不支持"
  原因: 使用了.xlsx格式,但脚本期望.xls
  解决: 用LibreOffice/Excel另存为.xls格式


================================================================================
【维护和更新】
================================================================================

【检查脚本完整性】

  $ ls -la scripts/*/
  
  应该看到:
    core/analyze_excel_template.py
    tools/read_excel.py
    tools/generate_charts*.py
    legacy/analyze_dxy.py


【更新脚本】

  1. 修改 scripts/core/analyze_excel_template.py
  2. 也要更新分析结果目录中的副本:
     cp scripts/core/analyze_excel_template.py \
        丁香通商铺数据统计_2026-02-08/scripts/core/
     或使用 sync_scripts.sh 自动同步


【创建同步脚本】 (可选)

  #!/bin/bash
  # sync_scripts.sh
  
  SCRIPT_DIR="/Users/yeqin/xls_analysis/scripts"
  RESULT_DIR="/Users/yeqin/xls_analysis/丁香通商铺数据统计_2026-02-08/scripts"
  
  rsync -av "$SCRIPT_DIR/" "$RESULT_DIR/"
  echo "✓ 脚本已同步"


================================================================================
【最佳实践】
================================================================================

✅ DO:
  • 修改参数后在核心脚本中修改
  • 使用analyze.py启动器简化命令
  • 定期备份修改后的脚本
  • 为定制脚本创建版本说明

❌ DONT:
  • 直接修改分析结果目录中的脚本副本
  • 删除tools中的参考脚本
  • 改变scripts的目录结构
  • 在脚本中硬编码绝对路径


================================================================================
【脚本架构图】
================================================================================

用户输入
    ↓
analyze.py (启动器)
    ↓
scripts/core/analyze_excel_template.py (核心)
    ├─ Config (配置类)
    ├─ step1_prepare() 
    ├─ step2_read_data() → (使用 xlrd)
    ├─ step3_validate_data()
    ├─ step4_analyze()
    ├─ step5_visualize() → (使用 matplotlib)
    ├─ step6_generate_report()
    └─ step7_validate_output()
    ↓
输出目录 (自动创建)
    ├─ Analysis_Chart.png
    ├─ Analysis_Report.html
    └─ scripts/ (分析脚本副本)


================================================================================
【下一步】
================================================================================

推荐顺序:
  1. 确认脚本目录完整: ls -la scripts/*/
  2. 测试启动器: python3 analyze.py --help (或直接运行)
  3. 运行分析: python3 analyze.py /path/to/data.xls
  4. 根据需要自定义配置
  5. 考虑创建自动化脚本


================================================================================
【常见命令】
================================================================================

测试脚本可用性:
  $ python3 -c "import sys; sys.path.insert(0, 'scripts/core'); \
    from analyze_excel_template import Config; print('✓ 脚本正常')"

查看脚本帮助:
  $ python3 scripts/core/analyze_excel_template.py --help

分析指定文件:
  $ python3 analyze.py /path/to/your_data.xls

同步脚本到结果目录:
  $ cp -r scripts /path/to/result_dir/

查看脚本统计:
  $ wc -l scripts/{core,tools,legacy}/*.py


================================================================================
【总结】
================================================================================

核心思想:
  • 脚本分离 - 区分、工具、历史
  • 便捷启动 - 通过analyze.py
  • 自动化友好 - 支持多种调用模式
  • 易于维护 - 清晰的目录结构

现在你可以:
  ✓ 快速分析: python3 analyze.py file.xls
  ✓ 批量分析: 循环调用analyze.py
  ✓ 自定义分析: 修改Config后运行
  ✓ 集成分析: 在其他程序中导入模块

大功告成! 📊✨

================================================================================
