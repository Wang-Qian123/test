#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel文本筛选工具
从Excel表格中筛选包含指定文本的行，并将这些行中指定列的数据写入新的Excel文件
"""

import pandas as pd
import argparse
import sys
import os
from pathlib import Path


class ExcelFilter:
    """Excel筛选器类"""
    
    def __init__(self, input_file, output_file):
        """
        初始化Excel筛选器
        
        Args:
            input_file (str): 输入Excel文件路径
            output_file (str): 输出Excel文件路径
        """
        self.input_file = input_file
        self.output_file = output_file
        self.df = None
    
    def load_excel(self, sheet_name=None):
        """
        加载Excel文件
        
        Args:
            sheet_name (str, optional): 工作表名称，默认为第一个工作表
        
        Returns:
            bool: 加载成功返回True，失败返回False
        """
        try:
            if sheet_name:
                self.df = pd.read_excel(self.input_file, sheet_name=sheet_name)
            else:
                self.df = pd.read_excel(self.input_file)
            print(f"成功加载Excel文件: {self.input_file}")
            print(f"数据形状: {self.df.shape}")
            print(f"列名: {list(self.df.columns)}")
            return True
        except Exception as e:
            print(f"加载Excel文件失败: {e}")
            return False
    
    def filter_by_text(self, search_text, search_column=None, case_sensitive=False):
        """
        根据文本筛选数据
        
        Args:
            search_text (str): 要搜索的文本
            search_column (str, optional): 指定搜索的列名，如果为None则在所有列中搜索
            case_sensitive (bool): 是否区分大小写，默认False
        
        Returns:
            pd.DataFrame: 筛选后的数据框
        """
        if self.df is None:
            print("错误: 请先加载Excel文件")
            return None
        
        try:
            if search_column:
                # 在指定列中搜索
                if search_column not in self.df.columns:
                    print(f"错误: 列 '{search_column}' 不存在")
                    print(f"可用列: {list(self.df.columns)}")
                    return None
                
                if case_sensitive:
                    mask = self.df[search_column].astype(str).str.contains(search_text, na=False)
                else:
                    mask = self.df[search_column].astype(str).str.contains(search_text, case=False, na=False)
                
                filtered_df = self.df[mask]
                print(f"在列 '{search_column}' 中搜索 '{search_text}'，找到 {len(filtered_df)} 行")
            else:
                # 在所有列中搜索
                mask = pd.Series([False] * len(self.df))
                for col in self.df.columns:
                    if case_sensitive:
                        col_mask = self.df[col].astype(str).str.contains(search_text, na=False)
                    else:
                        col_mask = self.df[col].astype(str).str.contains(search_text, case=False, na=False)
                    mask = mask | col_mask
                
                filtered_df = self.df[mask]
                print(f"在所有列中搜索 '{search_text}'，找到 {len(filtered_df)} 行")
            
            return filtered_df
        
        except Exception as e:
            print(f"筛选数据时出错: {e}")
            return None
    
    def extract_columns(self, filtered_df, columns_to_extract):
        """
        从筛选后的数据中提取指定列
        
        Args:
            filtered_df (pd.DataFrame): 筛选后的数据框
            columns_to_extract (list): 要提取的列名列表
        
        Returns:
            pd.DataFrame: 提取指定列后的数据框
        """
        if filtered_df is None or filtered_df.empty:
            print("没有数据可以提取")
            return None
        
        try:
            # 检查列是否存在
            missing_columns = [col for col in columns_to_extract if col not in filtered_df.columns]
            if missing_columns:
                print(f"错误: 以下列不存在: {missing_columns}")
                print(f"可用列: {list(filtered_df.columns)}")
                return None
            
            extracted_df = filtered_df[columns_to_extract].copy()
            print(f"成功提取 {len(columns_to_extract)} 列: {columns_to_extract}")
            return extracted_df
        
        except Exception as e:
            print(f"提取列时出错: {e}")
            return None
    
    def save_to_excel(self, data_df, include_index=False):
        """
        将数据保存到Excel文件
        
        Args:
            data_df (pd.DataFrame): 要保存的数据框
            include_index (bool): 是否包含索引，默认False
        
        Returns:
            bool: 保存成功返回True，失败返回False
        """
        if data_df is None or data_df.empty:
            print("没有数据可以保存")
            return False
        
        try:
            # 确保输出目录存在
            output_path = Path(self.output_file)
            output_path.parent.mkdir(parents=True, exist_ok=True)
            
            data_df.to_excel(self.output_file, index=include_index, engine='openpyxl')
            print(f"成功保存数据到: {self.output_file}")
            print(f"保存的数据形状: {data_df.shape}")
            return True
        
        except Exception as e:
            print(f"保存Excel文件失败: {e}")
            return False
    
    def process(self, search_text, columns_to_extract, search_column=None, 
                case_sensitive=False, sheet_name=None, include_index=False):
        """
        完整的处理流程
        
        Args:
            search_text (str): 要搜索的文本
            columns_to_extract (list): 要提取的列名列表
            search_column (str, optional): 指定搜索的列名
            case_sensitive (bool): 是否区分大小写
            sheet_name (str, optional): 工作表名称
            include_index (bool): 是否在输出中包含索引
        
        Returns:
            bool: 处理成功返回True，失败返回False
        """
        print("=" * 50)
        print("开始Excel筛选处理...")
        print("=" * 50)
        
        # 1. 加载Excel文件
        if not self.load_excel(sheet_name):
            return False
        
        # 2. 筛选数据
        filtered_df = self.filter_by_text(search_text, search_column, case_sensitive)
        if filtered_df is None or filtered_df.empty:
            print("没有找到匹配的数据")
            return False
        
        # 3. 提取指定列
        extracted_df = self.extract_columns(filtered_df, columns_to_extract)
        if extracted_df is None:
            return False
        
        # 4. 保存到新的Excel文件
        if self.save_to_excel(extracted_df, include_index):
            print("=" * 50)
            print("处理完成！")
            print("=" * 50)
            return True
        else:
            return False


def main():
    """主函数，处理命令行参数"""
    parser = argparse.ArgumentParser(
        description="从Excel表格中筛选指定文本，并将匹配行的指定列数据写入新的Excel文件",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  # 基本用法：在所有列中搜索"张三"，提取"姓名"和"电话"列
  python excel_filter.py input.xlsx output.xlsx "张三" --columns "姓名" "电话"
  
  # 在指定列中搜索
  python excel_filter.py input.xlsx output.xlsx "经理" --columns "姓名" "部门" "薪资" --search-column "职位"
  
  # 区分大小写搜索
  python excel_filter.py input.xlsx output.xlsx "Manager" --columns "Name" "Department" --case-sensitive
  
  # 指定工作表
  python excel_filter.py input.xlsx output.xlsx "数据" --columns "列1" "列2" --sheet "Sheet2"
        """
    )
    
    parser.add_argument("input_file", help="输入的Excel文件路径")
    parser.add_argument("output_file", help="输出的Excel文件路径")
    parser.add_argument("search_text", help="要搜索的文本")
    parser.add_argument("--columns", nargs="+", required=True, 
                       help="要提取的列名（用空格分隔）")
    parser.add_argument("--search-column", help="指定搜索的列名（默认在所有列中搜索）")
    parser.add_argument("--case-sensitive", action="store_true", 
                       help="区分大小写搜索（默认不区分）")
    parser.add_argument("--sheet", help="指定工作表名称（默认使用第一个工作表）")
    parser.add_argument("--include-index", action="store_true", 
                       help="在输出文件中包含行索引")
    
    args = parser.parse_args()
    
    # 检查输入文件是否存在
    if not os.path.exists(args.input_file):
        print(f"错误: 输入文件 '{args.input_file}' 不存在")
        sys.exit(1)
    
    # 创建筛选器并处理
    filter_tool = ExcelFilter(args.input_file, args.output_file)
    success = filter_tool.process(
        search_text=args.search_text,
        columns_to_extract=args.columns,
        search_column=args.search_column,
        case_sensitive=args.case_sensitive,
        sheet_name=args.sheet,
        include_index=args.include_index
    )
    
    if success:
        print(f"\n✅ 成功完成！结果已保存到: {args.output_file}")
        sys.exit(0)
    else:
        print("\n❌ 处理失败！")
        sys.exit(1)


if __name__ == "__main__":
    main()