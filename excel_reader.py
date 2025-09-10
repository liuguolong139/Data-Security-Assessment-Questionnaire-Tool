#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
简单Excel读取器
不依赖任何第三方库的Excel文件读取工具
"""

import zipfile
import xml.etree.ElementTree as ET
import os

class SimpleExcelReader:
    def __init__(self, file_path):
        self.file_path = file_path
        self.data = {}
        self.sheet_names = []
    
    def read_xlsx(self):
        """读取xlsx文件的所有工作表"""
        try:
            with zipfile.ZipFile(self.file_path, 'r') as zip_file:
                # 读取工作簿信息，获取所有sheet
                workbook_xml = zip_file.read('xl/workbook.xml')
                self.sheet_names = self._parse_sheet_names(workbook_xml)
                
                # 读取共享字符串
                shared_strings_xml = zip_file.read('xl/sharedStrings.xml')
                shared_strings = self._parse_shared_strings(shared_strings_xml)
                
                # 读取每个工作表
                for i, sheet_name in enumerate(self.sheet_names, 1):
                    try:
                        worksheet_xml = zip_file.read(f'xl/worksheets/sheet{i}.xml')
                        sheet_data = self._parse_worksheet(worksheet_xml, shared_strings)
                        self.data[sheet_name] = sheet_data
                        print(f"✓ 读取工作表: {sheet_name} ({len(sheet_data)}行数据)")
                    except KeyError:
                        print(f"× 无法读取工作表: {sheet_name}")
                
                return len(self.data) > 0
        except Exception as e:
            print(f"读取Excel文件失败: {e}")
            return False
    
    def _parse_sheet_names(self, xml_data):
        """解析工作表名称"""
        root = ET.fromstring(xml_data)
        sheet_names = []
        
        for sheet in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet'):
            name = sheet.get('name')
            if name:
                sheet_names.append(name)
        
        return sheet_names
    
    def _parse_shared_strings(self, xml_data):
        """解析共享字符串"""
        root = ET.fromstring(xml_data)
        shared_strings = []
        
        for si in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si'):
            t = si.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t')
            if t is not None:
                shared_strings.append(t.text or '')
            else:
                shared_strings.append('')
        
        return shared_strings
    
    def _parse_worksheet(self, xml_data, shared_strings):
        """解析工作表数据"""
        root = ET.fromstring(xml_data)
        rows = []
        
        for row in root.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
            row_data = []
            for cell in row.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c'):
                cell_value = ""
                v = cell.find('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                
                if v is not None:
                    if cell.get('t') == 's':  # 共享字符串
                        try:
                            idx = int(v.text)
                            if idx < len(shared_strings):
                                cell_value = shared_strings[idx]
                        except (ValueError, IndexError):
                            cell_value = v.text or ""
                    else:
                        cell_value = v.text or ""
                
                row_data.append(cell_value)
            
            if row_data:  # 只添加非空行
                rows.append(row_data)
        
        return rows
    
    def to_csv(self, output_path, sheet_name=None):
        """导出sheet为CSV文件"""
        try:
            import csv
            
            if sheet_name and sheet_name in self.data:
                # 导出指定sheet
                with open(output_path, 'w', newline='', encoding='utf-8-sig') as csvfile:
                    writer = csv.writer(csvfile)
                    for row in self.data[sheet_name]:
                        writer.writerow(row)
                return True
            elif not sheet_name and self.data:
                # 导出第一个sheet
                first_sheet = list(self.data.keys())[0]
                with open(output_path, 'w', newline='', encoding='utf-8-sig') as csvfile:
                    writer = csv.writer(csvfile)
                    for row in self.data[first_sheet]:
                        writer.writerow(row)
                return True
            else:
                return False
        except Exception as e:
            print(f"导出CSV失败: {e}")
            return False
    
    def to_csv_all_sheets(self, base_filename):
        """导出所有sheet为单独的CSV文件"""
        success_count = 0
        for sheet_name, sheet_data in self.data.items():
            # 创建安全的文件名
            safe_name = ''.join(c for c in sheet_name if c.isalnum() or c in '-_')
            output_path = f"{base_filename}_{safe_name}.csv"
            
            try:
                import csv
                with open(output_path, 'w', newline='', encoding='utf-8-sig') as csvfile:
                    writer = csv.writer(csvfile)
                    for row in sheet_data:
                        writer.writerow(row)
                print(f"✓ 导出: {output_path}")
                success_count += 1
            except Exception as e:
                print(f"× 导出失败 {sheet_name}: {e}")
        
        return success_count
    
    def get_sheet_info(self):
        """获取所有sheet信息"""
        info = []
        for sheet_name, sheet_data in self.data.items():
            info.append({
                'name': sheet_name,
                'rows': len(sheet_data),
                'cols': len(sheet_data[0]) if sheet_data else 0
            })
        return info

def convert_excel_to_csv():
    """转换Excel文件为多个CSV"""
    excel_path = r"G:\work\鄂尔多斯\网络数据安全检查项.xlsx"
    csv_path = "questionnaire_data.csv"
    
    print("Excel多工作表读取工具")
    print("=" * 40)
    
    if not os.path.exists(excel_path):
        print(f"Excel文件不存在: {excel_path}")
        return False
    
    reader = SimpleExcelReader(excel_path)
    
    if reader.read_xlsx():
        print(f"\n✓ Excel文件读取成功")
        
        # 显示所有sheet信息
        sheet_info = reader.get_sheet_info()
        print(f"\n找到 {len(sheet_info)} 个工作表:")
        for i, info in enumerate(sheet_info, 1):
            print(f"{i}. {info['name']} - {info['rows']}行 x {info['cols']}列")
        
        # 让用户选择要导出的sheet
        print("\n请选择要导出的工作表:")
        print("0. 导出所有工作表")
        for i, info in enumerate(sheet_info, 1):
            print(f"{i}. 仅导出 '{info['name']}'")
        
        try:
            choice = input("\n请输入选择 (0-{0}): ".format(len(sheet_info)))
            choice = int(choice)
            
            if choice == 0:
                # 导出所有sheet
                count = reader.to_csv_all_sheets("questionnaire_data")
                print(f"\n✓ 成功导出 {count} 个工作表")
                
                # 同时导出第一个sheet作为默认文件
                if reader.to_csv(csv_path):
                    first_sheet = list(reader.data.keys())[0]
                    print(f"✓ 默认文件: {csv_path} (使用 '{first_sheet}' 数据)")
                
            elif 1 <= choice <= len(sheet_info):
                # 导出指定sheet
                selected_sheet = sheet_info[choice-1]['name']
                if reader.to_csv(csv_path, selected_sheet):
                    print(f"\n✓ 成功导出 '{selected_sheet}' 到: {csv_path}")
                    print(f"数据行数: {sheet_info[choice-1]['rows']}")
                else:
                    print(f"\n× 导出 '{selected_sheet}' 失败")
            else:
                print("无效选择")
                return False
                
        except (ValueError, KeyboardInterrupt):
            print("\n操作取消")
            return False
            
        return True
    else:
        print("读取Excel文件失败")
        return False

if __name__ == "__main__":
    convert_excel_to_csv()
    input("按Enter键退出...")