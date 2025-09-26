#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel筛选工具使用示例
演示如何使用excel_filter.py脚本的各种功能
"""

import subprocess
import sys
import os
from pathlib import Path

def run_command(cmd, description):
    """运行命令并显示结果"""
    print(f"\n{'='*60}")
    print(f"示例: {description}")
    print(f"命令: {cmd}")
    print(f"{'='*60}")
    
    try:
        result = subprocess.run(cmd, shell=True, capture_output=True, text=True)
        if result.returncode == 0:
            print("✅ 执行成功")
            if result.stdout:
                print("输出:")
                print(result.stdout)
        else:
            print("❌ 执行失败")
            if result.stderr:
                print("错误信息:")
                print(result.stderr)
    except Exception as e:
        print(f"❌ 执行异常: {e}")

def main():
    """主函数，展示各种使用示例"""
    
    print("Excel筛选工具使用示例")
    print("=" * 60)
    
    # 首先创建示例数据
    print("正在创建示例数据...")
    try:
        subprocess.run([sys.executable, "create_sample_data.py"], check=True)
        print("✅ 示例数据创建成功")
    except subprocess.CalledProcessError as e:
        print(f"❌ 创建示例数据失败: {e}")
        return
    
    # 检查文件是否存在
    if not os.path.exists("sample_data.xlsx"):
        print("❌ 示例数据文件不存在")
        return
    
    # 示例1: 基本用法 - 搜索"技术部"并提取姓名、职位、薪资
    run_command(
        f'{sys.executable} excel_filter.py sample_data.xlsx output1.xlsx "技术部" --columns "姓名" "职位" "薪资"',
        "在所有列中搜索'技术部'，提取姓名、职位、薪资列"
    )
    
    # 示例2: 指定列搜索 - 在"职位"列中搜索"经理"
    run_command(
        f'{sys.executable} excel_filter.py sample_data.xlsx output2.xlsx "经理" --columns "姓名" "部门" "薪资" "电话" --search-column "职位"',
        "在'职位'列中搜索'经理'，提取相关信息"
    )
    
    # 示例3: 搜索姓名并提取联系信息
    run_command(
        f'{sys.executable} excel_filter.py sample_data.xlsx output3.xlsx "张三" --columns "姓名" "电话" "邮箱"',
        "搜索'张三'，提取联系信息"
    )
    
    # 示例4: 搜索部门信息
    run_command(
        f'{sys.executable} excel_filter.py sample_data.xlsx output4.xlsx "销售" --columns "姓名" "职位" "薪资" "入职日期"',
        "搜索包含'销售'的记录，提取详细信息"
    )
    
    # 示例5: 包含索引的输出
    run_command(
        f'{sys.executable} excel_filter.py sample_data.xlsx output5.xlsx "工程师" --columns "姓名" "部门" "薪资" --include-index',
        "搜索'工程师'，输出包含行索引"
    )
    
    print("\n" + "=" * 60)
    print("所有示例执行完成！")
    print("生成的输出文件:")
    for i in range(1, 6):
        output_file = f"output{i}.xlsx"
        if os.path.exists(output_file):
            print(f"✅ {output_file}")
        else:
            print(f"❌ {output_file} (未生成)")
    print("=" * 60)

def show_help():
    """显示帮助信息"""
    print("\n" + "=" * 60)
    print("Excel筛选工具帮助信息")
    print("=" * 60)
    
    help_cmd = f'{sys.executable} excel_filter.py --help'
    subprocess.run(help_cmd, shell=True)

if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--help":
        show_help()
    else:
        main()