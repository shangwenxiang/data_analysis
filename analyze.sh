#!/bin/bash
################################################################################
#                   Excel 数据分析 - Bash 启动器
#                   Bash Launcher for Excel Analysis
################################################################################
#
# 用途: 快速启动数据分析
# 使用: ./analyze.sh /path/to/your_data.xls
#       或: bash analyze.sh /path/to/your_data.xls
#
# 特点:
#   ✓ 自动定位Python脚本
#   ✓ 检查依赖和环境
#   ✓ 清晰的进度提示
#   ✓ 完整的错误处理
#
################################################################################

set -e

# 颜色定义
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
NC='\033[0m' # No Color

# 配置
SCRIPT_DIR="$( cd "$( dirname "${BASH_SOURCE[0]}" )" && pwd )"
PYTHON_SCRIPT="$SCRIPT_DIR/scripts/core/analyze_excel_template.py"
PYTHON_LAUNCHER="$SCRIPT_DIR/analyze.py"
PYTHON_CMD="${PYTHON_CMD:-python3}"

################################################################################
# 函数定义
################################################################################

print_header() {
    echo -e "\n${BLUE}════════════════════════════════════════════════════════════${NC}"
    echo -e "${BLUE}           📊 Excel 数据分析系统${NC}"
    echo -e "${BLUE}════════════════════════════════════════════════════════════${NC}\n"
}

print_success() {
    echo -e "${GREEN}✓ $1${NC}"
}

print_error() {
    echo -e "${RED}❌ $1${NC}"
}

print_warning() {
    echo -e "${YELLOW}⚠️  $1${NC}"
}

print_info() {
    echo -e "${BLUE}ℹ️  $1${NC}"
}

check_python() {
    if ! command -v "$PYTHON_CMD" &> /dev/null; then
        print_error "找不到 $PYTHON_CMD 命令"
        echo "请确保已安装Python 3.6+"
        exit 1
    fi
    
    PYTHON_VERSION=$("$PYTHON_CMD" --version 2>&1 | awk '{print $2}')
    print_success "Python 检查通过 (版本: $PYTHON_VERSION)"
}

check_script() {
    if [ ! -f "$PYTHON_SCRIPT" ]; then
        print_error "核心分析脚本不存在"
        echo "期望位置: $PYTHON_SCRIPT"
        exit 1
    fi
    print_success "脚本位置: $PYTHON_SCRIPT"
}

check_deps() {
    print_info "检查Python依赖..."
    
    REQUIRED_MODULES=("xlrd" "matplotlib" "numpy")
    MISSING=()
    
    for module in "${REQUIRED_MODULES[@]}"; do
        if ! "$PYTHON_CMD" -c "import $module" 2>/dev/null; then
            MISSING+=("$module")
        fi
    done
    
    if [ ${#MISSING[@]} -gt 0 ]; then
        print_warning "缺少依赖: ${MISSING[*]}"
        echo ""
        echo "安装方法:"
        echo "  pip3 install ${MISSING[*]}"
        echo ""
        read -p "是否现在安装? (y/n) " -n 1 -r
        echo ""
        if [[ $REPLY =~ ^[Yy]$ ]]; then
            pip3 install "${MISSING[@]}"
            print_success "依赖安装完成"
        else
            print_warning "请手动安装依赖后重试"
            exit 1
        fi
    else
        print_success "所有依赖已安装"
    fi
}

validate_input() {
    if [ $# -eq 0 ]; then
        print_warning "未指定Excel文件"
        echo ""
        echo "用法: $0 /path/to/your_data.xls"
        echo ""
        echo "示例:"
        echo "  ./analyze.sh ~/data/sales_2026-02.xls"
        echo "  bash analyze.sh /data/report.xls"
        exit 1
    fi
    
    EXCEL_FILE="$1"
    
    if [ ! -f "$EXCEL_FILE" ]; then
        print_error "文件不存在: $EXCEL_FILE"
        exit 1
    fi
    
    if [ ! -r "$EXCEL_FILE" ]; then
        print_error "文件不可读: $EXCEL_FILE"
        exit 1
    fi
    
    print_success "输入文件: $EXCEL_FILE"
}

run_analysis() {
    echo ""
    print_info "启动分析脚本..."
    echo ""
    
    if [ -f "$PYTHON_LAUNCHER" ]; then
        # 使用Python启动器
        "$PYTHON_CMD" "$PYTHON_LAUNCHER" "$EXCEL_FILE"
    else
        # 直接调用脚本
        "$PYTHON_CMD" "$PYTHON_SCRIPT" "$EXCEL_FILE"
    fi
    
    return $?
}

print_summary() {
    echo ""
    echo -e "${BLUE}════════════════════════════════════════════════════════════${NC}"
    echo -e "${GREEN}✅ 分析完成!${NC}"
    echo -e "${BLUE}════════════════════════════════════════════════════════════${NC}"
    echo ""
    print_info "关键输出文件:"
    echo "  📊 图表: */Analysis_Chart.png"
    echo "  📄 报告: */Analysis_Report.html"
    echo ""
}

print_usage() {
    cat << EOF

用法: $0 [OPTIONS] <excel_file>

参数:
  <excel_file>    Excel文件路径 (.xls 格式)
  -h, --help      显示帮助信息
  -v, --version   显示版本信息
  --no-deps       跳过依赖检查 (加快启动)

示例:
  $0 data.xls
  $0 ~/Downloads/report_2026-02.xls
  $0 --no-deps /data/sales.xls

更多信息:
  查看: README.md 或 scripts/README.txt

EOF
}

################################################################################
# 主流程
################################################################################

main() {
    # 解析参数
    while [[ $# -gt 0 ]]; do
        case $1 in
            -h|--help)
                print_usage
                exit 0
                ;;
            -v|--version)
                echo "Excel 数据分析系统 v2.0"
                exit 0
                ;;
            --no-deps)
                NO_DEPS=true
                shift
                ;;
            *)
                EXCEL_FILE="$1"
                shift
                ;;
        esac
    done
    
    # 执行检查
    print_header
    
    print_info "环境检查..."
    check_python
    
    if [ "$NO_DEPS" != "true" ]; then
        check_deps
    else
        print_info "(跳过依赖检查)"
    fi
    
    check_script
    validate_input "$EXCEL_FILE"
    
    # 运行分析
    if run_analysis "$EXCEL_FILE"; then
        print_summary
        exit 0
    else
        print_error "分析失败"
        exit 1
    fi
}

# 捕获错误
trap 'print_error "发生错误,分析中止"; exit 1' ERR
trap 'echo ""; print_warning "分析被用户中断"; exit 130' INT

# 运行主函数
main "$@"
