#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
验证Excel筛选结果
"""

import pandas as pd

def verify_output(filename, description):
    """验证输出文件内容"""
    print(f"\n{'='*50}")
    print(f"验证文件: {filename}")
    print(f"描述: {description}")
    print(f"{'='*50}")
    
    try:
        df = pd.read_excel(filename)
        print(f"数据形状: {df.shape}")
        print(f"列名: {list(df.columns)}")
        print("\n数据内容:")
        print(df.to_string(index=False))
    except Exception as e:
        print(f"读取文件失败: {e}")

def main():
    """主函数"""
    print("Excel筛选结果验证")
    
    # 验证原始数据
    verify_output("sample_data.xlsx", "原始示例数据")
    
    # 验证输出1：搜索"技术部"
    verify_output("output1.xlsx", '搜索"技术部"的结果')
    
    # 验证输出2：在职位列搜索"经理"
    verify_output("output2.xlsx", '在"职位"列中搜索"经理"的结果')

if __name__ == "__main__":
    main()