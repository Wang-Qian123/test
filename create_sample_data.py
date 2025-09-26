#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
创建示例Excel数据文件
"""

import pandas as pd
import os

def create_sample_excel():
    """创建示例Excel文件"""
    
    # 创建示例数据
    data = {
        '姓名': ['张三', '李四', '王五', '赵六', '钱七', '孙八', '周九', '吴十'],
        '部门': ['销售部', '技术部', '人事部', '销售部', '财务部', '技术部', '市场部', '技术部'],
        '职位': ['销售经理', '软件工程师', '人事专员', '销售代表', '会计', '技术经理', '市场专员', '前端工程师'],
        '薪资': [8000, 12000, 6000, 5000, 7000, 15000, 6500, 10000],
        '电话': ['13800138001', '13800138002', '13800138003', '13800138004', 
                '13800138005', '13800138006', '13800138007', '13800138008'],
        '邮箱': ['zhangsan@company.com', 'lisi@company.com', 'wangwu@company.com', 
                'zhaoliu@company.com', 'qianqi@company.com', 'sunba@company.com',
                'zhoujiu@company.com', 'wushi@company.com'],
        '入职日期': ['2020-01-15', '2019-03-20', '2021-05-10', '2022-02-01',
                   '2020-08-12', '2018-11-05', '2021-09-18', '2022-07-25']
    }
    
    # 创建DataFrame
    df = pd.DataFrame(data)
    
    # 保存为Excel文件
    output_file = '/workspace/sample_data.xlsx'
    df.to_excel(output_file, index=False, engine='openpyxl')
    
    print(f"✅ 成功创建示例Excel文件: {output_file}")
    print(f"数据形状: {df.shape}")
    print("\n数据预览:")
    print(df.to_string(index=False))
    
    return output_file

if __name__ == "__main__":
    create_sample_excel()