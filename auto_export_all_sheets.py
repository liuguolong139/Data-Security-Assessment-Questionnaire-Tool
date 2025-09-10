#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
自动导出所有Excel工作表
"""

from excel_reader import SimpleExcelReader
import os

def auto_export_all():
    """自动导出所有工作表"""
    excel_path = r"G:\work\鄂尔多斯\网络数据安全检查项.xlsx"
    
    print("自动导出所有Excel工作表")
    print("=" * 40)
    
    if not os.path.exists(excel_path):
        print(f"Excel文件不存在: {excel_path}")
        return False
    
    reader = SimpleExcelReader(excel_path)
    
    if reader.read_xlsx():
        print(f"\n✓ Excel文件读取成功")
        
        # 显示所有sheet信息
        sheet_info = reader.get_sheet_info()
        print(f"找到 {len(sheet_info)} 个工作表")
        
        # 导出所有工作表
        count = reader.to_csv_all_sheets("questionnaire_data")
        print(f"\n✓ 成功导出 {count} 个工作表为单独的CSV文件")
        
        # 导出第一个sheet作为默认文件
        if reader.to_csv("questionnaire_data.csv"):
            first_sheet = list(reader.data.keys())[0]
            print(f"✓ 默认文件: questionnaire_data.csv (使用 '{first_sheet}' 数据)")
        
        # 显示导出的文件列表
        print("\n已创建的文件:")
        for sheet_name in reader.data.keys():
            safe_name = ''.join(c for c in sheet_name if c.isalnum() or c in '-_')
            filename = f"questionnaire_data_{safe_name}.csv"
            if os.path.exists(filename):
                print(f"  - {filename}")
        
        return True
    else:
        print("读取Excel文件失败")
        return False

if __name__ == "__main__":
    auto_export_all()
    print("\n导出完成！")