#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
简化版数据安全问卷调查软件
仅使用Python内置模块，无需额外依赖
"""

import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
import json
import os
import csv
import glob
from datetime import datetime
from typing import Dict, List

class SimpleQuestionnaireSurvey:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("数据安全评估问卷调查系统 v1.0")
        self.root.geometry("900x700")
        self.root.configure(bg='#f0f0f0')
        
        # 数据存储
        self.questions = []
        self.current_answers = {}
        self.results_file = "survey_results.json"
        self.default_excel_path = r"G:\work\鄂尔多斯\网络数据安全检查项.xlsx"
        
        # 尝试加载Excel文件，如果失败则使用内置问卷
        if not self.load_excel_questionnaire() and not self.load_csv_questionnaire():
            # 内置数据安全问卷
            self.init_default_questions()
        
        # 创建界面
        self.create_widgets()
        
        # 加载历史结果
        self.load_results()
    
    def load_csv_questionnaire(self):
        """加载CSV问卷文件（支持多工作表）"""
        csv_path = "questionnaire_data.csv"
        
        # 检查是否有多个工作表CSV文件
        import glob
        csv_files = glob.glob("questionnaire_data_*.csv")
        
        if csv_files:
            return self.load_multiple_csv_sheets(csv_files)
        elif os.path.exists(csv_path):
            return self.load_single_csv(csv_path)
        else:
            return False
    
    def load_multiple_csv_sheets(self, csv_files):
        """加载多个工作表CSV文件"""
        try:
            questions = []
            question_id = 1
            
            # 按文件名排序，优先加载重要的模块
            priority_keywords = ['总览', '管理', '分类', '访问权限', '接口安全']
            
            def sort_key(filename):
                for i, keyword in enumerate(priority_keywords):
                    if keyword in filename:
                        return i
                return len(priority_keywords)
            
            csv_files.sort(key=sort_key)
            
            sheets_loaded = 0
            for csv_file in csv_files[:10]:  # 限制加载数量，避免问卷过长
                sheet_name = self.extract_sheet_name(csv_file)
                sheet_questions = self.load_sheet_questions(csv_file, sheet_name, question_id)
                
                if sheet_questions:
                    questions.extend(sheet_questions)
                    question_id += len(sheet_questions)
                    sheets_loaded += 1
                    print(f"✓ 加载工作表: {sheet_name} ({len(sheet_questions)}道题目)")
            
            if questions:
                self.questions = questions
                print(f"✓ 成功加载 {sheets_loaded} 个工作表，共{len(questions)}道题目")
                return True
            return False
            
        except Exception as e:
            print(f"加载多工作表CSV失败: {str(e)}")
            return False
    
    def extract_sheet_name(self, filename):
        """从文件名提取工作表名称"""
        # questionnaire_data_总览.csv -> 总览
        name = filename.replace('questionnaire_data_', '').replace('.csv', '')
        # 翻译一些常见的缩写
        name_mapping = {
            '51管理策略': '5.1数据安全策略',
            '52管理机构': '5.2管理机构',
            '53管理制度': '5.3管理制度',
            '54人员管理改': '5.4人员管理',
            '55教育培训改': '5.5教育培训'
        }
        return name_mapping.get(name, name)
    
    def get_standard_options(self):
        """获取按照Excel表F列的标准选项"""
        return ['是', '否', '部分', '不适用']
    
    def load_sheet_questions(self, csv_file, sheet_name, start_id):
        """加载单个工作表的问题"""
        try:
            questions = []
            with open(csv_file, 'r', encoding='utf-8-sig') as f:
                reader = csv.reader(f)
                rows = list(reader)
                
                # 跳过标题行
                data_rows = rows[1:] if len(rows) > 1 else rows
                
                question_id = start_id
                for row in data_rows:
                    if len(row) >= 1:  # 至少有一列
                        # 获取最有意义的列作为检查项
                        check_item = ""
                        for cell in row:
                            if cell and str(cell).strip() and len(str(cell).strip()) > len(check_item):
                                check_item = str(cell).strip()
                        
                        # 只添加有意义的问题
                        if (check_item and len(check_item) > 5 and 
                            '合计' not in check_item and 
                            '章节' not in check_item and
                            '检查项数量' not in check_item):
                            
                            question_text = f"[检查项目] {sheet_name} - {check_item}"
                            
                            questions.append({
                                'id': question_id,
                                'question': question_text,
                                'type': 'radio',
                                'options': self.get_standard_options(),
                                'required': True
                            })
                            question_id += 1
            
            return questions
            
        except Exception as e:
            print(f"加载工作表 {sheet_name} 失败: {str(e)}")
            return []
    
    def load_single_csv(self, csv_path):
        """加载单个CSV文件"""
        try:
            questions = []
            with open(csv_path, 'r', encoding='utf-8-sig') as f:
                reader = csv.reader(f)
                rows = list(reader)
                
                # 跳过标题行
                data_rows = rows[1:] if len(rows) > 1 else rows
                
                question_id = 1
                for row in data_rows:
                    if len(row) >= 2:  # 至少有两列
                        # 第一列是大类，第二列是具体检查项
                        category = str(row[0]).strip() if row[0] else ""
                        check_item = str(row[1]).strip() if row[1] else ""
                        
                        # 构造问题文本
                        if check_item and check_item != "章节":  # 跳过表头
                            if category:  # 有大类时
                                question_text = f"{category} - {check_item}"
                            else:
                                question_text = check_item
                            
                            # 只添加有意义的问题
                            if len(question_text) > 5 and "合计" not in question_text:
                                questions.append({
                                    'id': question_id,
                                    'question': f"请评估以下项目的符合情况：{question_text}",
                                    'type': 'radio',
                                    'options': self.get_standard_options(),
                                    'required': True
                                })
                                question_id += 1
            
            if questions:
                self.questions = questions
                print(f"✓ 成功加载网络数据安全检查项，共{len(questions)}道题目")
                return True
            return False
            
        except Exception as e:
            print(f"加载CSV文件失败: {str(e)}")
            return False
    
    def load_excel_questionnaire(self):
        """加载Excel问卷文件"""
        if not os.path.exists(self.default_excel_path):
            return False
            
        try:
            # 尝试使用openpyxl直接读取
            try:
                import openpyxl
                return self.load_excel_with_openpyxl()
            except ImportError:
                print("提示：请先将Excel文件转换为CSV格式")
                return False
                    
        except Exception as e:
            print(f"加载Excel文件失败: {str(e)}")
            return False
    
    def load_excel_with_openpyxl(self):
        """使用openpyxl加载Excel文件"""
        try:
            import openpyxl
            wb = openpyxl.load_workbook(self.default_excel_path)
            ws = wb.active
            
            questions = []
            headers = []
            
            # 读取表头
            for col in range(1, ws.max_column + 1):
                header = ws.cell(row=1, column=col).value
                if header:
                    headers.append(str(header).strip())
                else:
                    headers.append(f'Column{col}')
            
            # 读取数据行
            for row in range(2, ws.max_row + 1):
                row_data = {}
                for col in range(1, len(headers) + 1):
                    cell_value = ws.cell(row=row, column=col).value
                    row_data[headers[col-1]] = cell_value if cell_value is not None else ''
                
                # 检查是否有有效数据
                if any(str(v).strip() for v in row_data.values()):
                    questions.append(row_data)
            
            if questions:
                return self.convert_raw_data_to_questions(questions)
            return False
            
        except Exception as e:
            print(f"使用openpyxl加载失败: {str(e)}")
            return False
    
    def convert_excel_to_questions(self, df):
        """将pandas DataFrame转换为问卷格式"""
        try:
            questions = []
            
            # 检查常见的列名
            possible_columns = {
                'id': ['题号', '序号', '编号', 'NO', 'ID', '题号'],
                'question': ['题目', '问题', '检查项', '检查内容', '内容'],
                'options': ['选项', '答案', '选择项', '备选答案'],
                'type': ['类型', '题型', '问题类型', 'TYPE']
            }
            
            # 查找匹配的列
            column_map = {}
            for key, candidates in possible_columns.items():
                for candidate in candidates:
                    if candidate in df.columns:
                        column_map[key] = candidate
                        break
            
            for index, row in df.iterrows():
                # 获取问题内容
                question_text = ""
                if 'question' in column_map:
                    question_text = str(row[column_map['question']]) if pd.notna(row[column_map['question']]) else ""
                else:
                    # 如果没有明确的问题列，尝试从最长的列获取
                    for col in df.columns:
                        if pd.notna(row[col]) and len(str(row[col])) > len(question_text):
                            question_text = str(row[col])
                
                if question_text.strip():
                    # 获取题号
                    question_id = index + 1
                    if 'id' in column_map and pd.notna(row[column_map['id']]):
                        try:
                            question_id = int(row[column_map['id']])
                        except:
                            question_id = index + 1
                    
                    # 获取选项
                    options = ['是', '否', '部分符合', '不符合']  # 默认选项
                    if 'options' in column_map and pd.notna(row[column_map['options']]):
                        option_text = str(row[column_map['options']])
                        if '|' in option_text:
                            options = [opt.strip() for opt in option_text.split('|')]
                        elif ',' in option_text:
                            options = [opt.strip() for opt in option_text.split(',')]
                    
                    # 获取类型
                    question_type = 'radio'  # 默认为单选
                    if 'type' in column_map and pd.notna(row[column_map['type']]):
                        type_text = str(row[column_map['type']]).lower()
                        if '多选' in type_text or 'checkbox' in type_text:
                            question_type = 'checkbox'
                        elif '文本' in type_text or 'text' in type_text:
                            question_type = 'text'
                        elif '评分' in type_text or 'scale' in type_text:
                            question_type = 'scale'
                    
                    questions.append({
                        'id': question_id,
                        'question': question_text,
                        'type': question_type,
                        'options': options if question_type != 'text' else [],
                        'required': True  # 默认都为必填
                    })
            
            if questions:
                self.questions = questions
                return True
            return False
            
        except Exception as e:
            print(f"转换Excel数据失败: {str(e)}")
            return False
    
    def convert_raw_data_to_questions(self, raw_data):
        """将原始数据转换为问卷格式"""
        try:
            questions = []
            
            for i, row_data in enumerate(raw_data):
                # 查找最长的文本作为问题内容
                question_text = ""
                for key, value in row_data.items():
                    if value and str(value).strip() and len(str(value)) > len(question_text):
                        question_text = str(value).strip()
                
                if question_text and len(question_text) > 5:  # 问题文本应该有一定长度
                    questions.append({
                        'id': i + 1,
                        'question': question_text,
                        'type': 'radio',
                        'options': self.get_standard_options(),
                        'required': True
                    })
            
            if questions:
                self.questions = questions
                return True
            return False
            
        except Exception as e:
            print(f"转换原始数据失败: {str(e)}")
            return False
    
    def init_default_questions(self):
        """初始化默认的数据安全问卷"""
        self.questions = [
            {
                'id': 1,
                'question': '您对公司当前的数据安全政策了解程度如何？',
                'type': 'radio',
                'options': self.get_standard_options(),
                'required': True
            },
            {
                'id': 2,
                'question': '您认为以下哪些是数据安全的主要威胁？（多选）',
                'type': 'checkbox',
                'options': ['恶意软件攻击', '内部人员泄露', '系统漏洞', '物理安全', '社会工程学攻击', '第三方服务风险'],
                'required': True
            },
            {
                'id': 3,
                'question': '您是否定期更新工作设备的安全补丁？',
                'type': 'radio',
                'options': self.get_standard_options(),
                'required': True
            },
            {
                'id': 4,
                'question': '您对密码安全管理的重视程度如何？(1-5分)',
                'type': 'scale',
                'options': ['1', '2', '3', '4', '5'],
                'required': True
            },
            {
                'id': 5,
                'question': '您是否使用双因素认证来保护重要账户？',
                'type': 'radio',
                'options': self.get_standard_options(),
                'required': True
            },
            {
                'id': 6,
                'question': '您在工作中是否遇到过以下数据安全问题？（多选）',
                'type': 'checkbox',
                'options': ['钓鱼邮件', '恶意链接', '可疑文件下载', '未授权访问尝试', '数据泄露事件', '系统异常'],
                'required': False
            },
            {
                'id': 7,
                'question': '您认为公司应该如何改进数据安全培训？',
                'type': 'text',
                'options': [],
                'required': False
            },
            {
                'id': 8,
                'question': '您对公司数据备份策略的信心程度如何？(1-5分)',
                'type': 'scale',
                'options': ['1', '2', '3', '4', '5'],
                'required': True
            },
            {
                'id': 9,
                'question': '您是否了解数据分类和标记的重要性？',
                'type': 'radio',
                'options': self.get_standard_options(),
                'required': True
            },
            {
                'id': 10,
                'question': '您认为远程办公环境下最需要注意的安全问题有哪些？（多选）',
                'type': 'checkbox',
                'options': ['网络安全', '设备安全', '数据传输安全', '身份认证', '环境安全', '家庭网络安全'],
                'required': True
            },
            {
                'id': 11,
                'question': '您对当前使用的安全软件满意度如何？(1-5分)',
                'type': 'scale',
                'options': ['1', '2', '3', '4', '5'],
                'required': False
            },
            {
                'id': 12,
                'question': '您希望公司在数据安全方面采取哪些额外措施？',
                'type': 'text',
                'options': [],
                'required': False
            },
            {
                'id': 13,
                'question': '您是否参加过数据安全相关的培训？',
                'type': 'radio',
                'options': self.get_standard_options(),
                'required': True
            },
            {
                'id': 14,
                'question': '您认为以下哪些数据需要特殊保护？（多选）',
                'type': 'checkbox',
                'options': ['客户信息', '财务数据', '员工信息', '技术文档', '商业机密', '供应商信息'],
                'required': True
            },
            {
                'id': 15,
                'question': '您对公司整体数据安全水平的评价和建议？',
                'type': 'text',
                'options': [],
                'required': False
            }
        ]
    
    def create_widgets(self):
        """创建主界面组件"""
        # 主标题
        title_frame = tk.Frame(self.root, bg='#2c3e50', height=60)
        title_frame.pack(fill='x')
        title_frame.pack_propagate(False)
        
        title_label = tk.Label(title_frame, text="数据安全评估问卷调查系统", 
                              font=('微软雅黑', 16, 'bold'), 
                              fg='white', bg='#2c3e50')
        title_label.pack(expand=True)
        
        # 工具栏
        toolbar = tk.Frame(self.root, bg='#ecf0f1', height=50)
        toolbar.pack(fill='x')
        toolbar.pack_propagate(False)
        
        tk.Button(toolbar, text="加载问卷", command=self.manual_load_excel, 
                 font=('微软雅黑', 10), bg='#9b59b6', fg='white').pack(side='left', padx=5, pady=5)
        tk.Button(toolbar, text="查看结果", command=self.show_results_window, 
                 font=('微软雅黑', 10), bg='#3498db', fg='white').pack(side='left', padx=5, pady=5)
        tk.Button(toolbar, text="导出CSV", command=self.export_csv, 
                 font=('微软雅黑', 10), bg='#27ae60', fg='white').pack(side='left', padx=5, pady=5)
        tk.Button(toolbar, text="清空数据", command=self.clear_data, 
                 font=('微软雅黑', 10), bg='#e74c3c', fg='white').pack(side='left', padx=5, pady=5)
        
        # 个人信息框架
        info_frame = tk.LabelFrame(self.root, text="个人信息", font=('微软雅黑', 12, 'bold'), bg='#f0f0f0')
        info_frame.pack(fill='x', padx=20, pady=10)
        
        info_grid = tk.Frame(info_frame, bg='#f0f0f0')
        info_grid.pack(fill='x', padx=10, pady=10)
        
        # 姓名
        tk.Label(info_grid, text="姓名:", font=('微软雅黑', 10), bg='#f0f0f0').grid(row=0, column=0, sticky='w', padx=5, pady=5)
        self.name_entry = tk.Entry(info_grid, font=('微软雅黑', 10), width=15)
        self.name_entry.grid(row=0, column=1, padx=5, pady=5)
        
        # 部门
        tk.Label(info_grid, text="部门:", font=('微软雅黑', 10), bg='#f0f0f0').grid(row=0, column=2, sticky='w', padx=5, pady=5)
        self.dept_entry = tk.Entry(info_grid, font=('微软雅黑', 10), width=15)
        self.dept_entry.grid(row=0, column=3, padx=5, pady=5)
        
        # 职位
        tk.Label(info_grid, text="职位:", font=('微软雅黑', 10), bg='#f0f0f0').grid(row=0, column=4, sticky='w', padx=5, pady=5)
        self.position_entry = tk.Entry(info_grid, font=('微软雅黑', 10), width=15)
        self.position_entry.grid(row=0, column=5, padx=5, pady=5)
        
        # 问卷内容区域
        self.questions_container = tk.Frame(self.root, bg='#f0f0f0')
        self.questions_container.pack(fill='both', expand=True, padx=20, pady=(0, 10))
        
        # 滚动区域
        self.canvas = tk.Canvas(self.questions_container, bg='white')
        self.scrollbar = tk.Scrollbar(self.questions_container, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = tk.Frame(self.canvas, bg='white')
        
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        
        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        
        # 显示问卷
        self.display_questions()
        
        # 提交按钮
        submit_frame = tk.Frame(self.root, bg='#f0f0f0')
        submit_frame.pack(fill='x', padx=20, pady=10)
        
        tk.Button(submit_frame, text="提交问卷", command=self.submit_survey, 
                 font=('微软雅黑', 12, 'bold'), bg='#27ae60', fg='white', height=2).pack(side='right', padx=5)
        tk.Button(submit_frame, text="重置答案", command=self.clear_answers, 
                 font=('微软雅黑', 10), bg='#95a5a6', fg='white').pack(side='right', padx=5)
        
        # 状态栏
        status_text = "数据安全评估问卷调查系统已就绪"
        csv_files = glob.glob("questionnaire_data_*.csv")
        if csv_files:
            status_text += f" - 已加载 {len(csv_files)} 个工作表"
        elif os.path.exists("questionnaire_data.csv"):
            status_text += " - 已加载: 鄂尔多斯\\\u7f51络数据安全检查项.xlsx"
        elif os.path.exists(self.default_excel_path):
            status_text += " - Excel文件存在，可转换为CSV"
        else:
            status_text += " - 使用内置问卷"
            
        self.status_bar = tk.Label(self.root, text=status_text, 
                                  bg='#34495e', fg='white', anchor='w', padx=10)
        self.status_bar.pack(fill='x', side='bottom')
    
    def manual_load_excel(self):
        """手动加载Excel文件"""
        file_path = filedialog.askopenfilename(
            title="选择问卷Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
            initialdir=os.path.dirname(self.default_excel_path) if os.path.exists(os.path.dirname(self.default_excel_path)) else None
        )
        
        if file_path:
            old_path = self.default_excel_path
            self.default_excel_path = file_path
            
            if self.load_excel_questionnaire():
                # 重新显示问卷
                self.refresh_questions_display()
                self.status_bar.config(text=f"已加载: {os.path.basename(file_path)}")
                messagebox.showinfo("成功", f"成功加载问卷文件，共 {len(self.questions)} 道题目")
            else:
                self.default_excel_path = old_path
                messagebox.showerror("错误", "加载文件失败，请检查文件格式")
    
    def refresh_questions_display(self):
        """刷新问卷显示"""
        # 清空现有组件
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()
        
        # 重新显示问卷
        self.display_questions()
        
        # 清空个人信息
        self.clear_answers()
    
    def display_questions(self):
        """显示问卷题目"""
        self.question_widgets = {}
        
        for i, question in enumerate(self.questions):
            # 问题容器
            question_frame = tk.Frame(self.scrollable_frame, bg='white', relief='solid', bd=1)
            question_frame.pack(fill='x', padx=10, pady=5)
            
            # 题目标题
            title_text = f"{question['id']}. {question['question']}"
            if question['required']:
                title_text += " *"
                
            title_label = tk.Label(question_frame, 
                                 text=title_text, 
                                 font=('微软雅黑', 11, 'bold'), 
                                 bg='white', fg='#2c3e50',
                                 wraplength=800, justify='left')
            title_label.pack(anchor='w', padx=15, pady=(15, 5))
            
            # 根据题目类型创建不同的输入组件
            if question['type'] == 'radio':
                self.create_radio_question(question_frame, question, i)
            elif question['type'] == 'checkbox':
                self.create_checkbox_question(question_frame, question, i)
            elif question['type'] == 'text':
                self.create_text_question(question_frame, question, i)
            elif question['type'] == 'scale':
                self.create_scale_question(question_frame, question, i)
    
    def create_radio_question(self, parent, question, index):
        """创建单选题"""
        var = tk.StringVar()
        self.question_widgets[index] = var
        
        options_frame = tk.Frame(parent, bg='white')
        options_frame.pack(anchor='w', padx=25, pady=(0, 15))
        
        for option in question['options']:
            rb = tk.Radiobutton(options_frame, text=option, variable=var, 
                              value=option, font=('微软雅黑', 10), bg='white')
            rb.pack(anchor='w', pady=2)
    
    def create_checkbox_question(self, parent, question, index):
        """创建多选题"""
        self.question_widgets[index] = {}
        
        options_frame = tk.Frame(parent, bg='white')
        options_frame.pack(anchor='w', padx=25, pady=(0, 15))
        
        for option in question['options']:
            var = tk.BooleanVar()
            cb = tk.Checkbutton(options_frame, text=option, variable=var, 
                              font=('微软雅黑', 10), bg='white')
            cb.pack(anchor='w', pady=2)
            self.question_widgets[index][option] = var
    
    def create_text_question(self, parent, question, index):
        """创建文本题"""
        text_frame = tk.Frame(parent, bg='white')
        text_frame.pack(fill='x', padx=25, pady=(0, 15))
        
        text_widget = tk.Text(text_frame, height=4, font=('微软雅黑', 10), wrap='word')
        text_widget.pack(fill='x')
        
        self.question_widgets[index] = text_widget
    
    def create_scale_question(self, parent, question, index):
        """创建评分题"""
        var = tk.StringVar()
        self.question_widgets[index] = var
        
        scale_frame = tk.Frame(parent, bg='white')
        scale_frame.pack(anchor='w', padx=25, pady=(0, 15))
        
        tk.Label(scale_frame, text="评分:", font=('微软雅黑', 10), bg='white').pack(anchor='w')
        
        buttons_frame = tk.Frame(scale_frame, bg='white')
        buttons_frame.pack(anchor='w', pady=5)
        
        for option in question['options']:
            rb = tk.Radiobutton(buttons_frame, text=f"{option}分", variable=var, 
                              value=option, font=('微软雅黑', 10), bg='white')
            rb.pack(side='left', padx=10)
    
    def collect_answers(self):
        """收集问卷答案"""
        answers = {}
        
        for index, widget in self.question_widgets.items():
            question = self.questions[index]
            question_text = question['question']
            
            if question['type'] in ['radio', 'scale']:
                answers[question_text] = widget.get()
            elif question['type'] == 'checkbox':
                selected = [option for option, var in widget.items() if var.get()]
                answers[question_text] = '; '.join(selected)
            elif question['type'] == 'text':
                answers[question_text] = widget.get('1.0', 'end-1c')
        
        return answers
    
    def submit_survey(self):
        """提交问卷"""
        # 验证个人信息
        if not all([self.name_entry.get().strip(), self.dept_entry.get().strip(), self.position_entry.get().strip()]):
            messagebox.showwarning("警告", "请填写完整的个人信息！")
            return
        
        # 收集答案
        answers = self.collect_answers()
        
        # 验证必填题
        for index, question in enumerate(self.questions):
            if question['required']:
                answer = answers.get(question['question'], '')
                if not answer or answer.strip() == '':
                    messagebox.showwarning("警告", f"请回答必填题目：{question['question']}")
                    return
        
        # 保存结果
        result = {
            'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'name': self.name_entry.get().strip(),
            'department': self.dept_entry.get().strip(),
            'position': self.position_entry.get().strip(),
            'answers': answers
        }
        
        self.save_result(result)
        
        messagebox.showinfo("成功", "问卷提交成功！感谢您的参与。")
        self.clear_answers()
        self.status_bar.config(text=f"问卷提交成功 - {result['timestamp']}")
    
    def clear_answers(self):
        """清空答案"""
        # 清空个人信息
        self.name_entry.delete(0, 'end')
        self.dept_entry.delete(0, 'end')
        self.position_entry.delete(0, 'end')
        
        # 清空问卷答案
        for index, widget in self.question_widgets.items():
            question = self.questions[index]
            
            if question['type'] in ['radio', 'scale']:
                widget.set('')
            elif question['type'] == 'checkbox':
                for var in widget.values():
                    var.set(False)
            elif question['type'] == 'text':
                widget.delete('1.0', 'end')
    
    def save_result(self, result):
        """保存调查结果"""
        results = self.load_results()
        results.append(result)
        
        try:
            with open(self.results_file, 'w', encoding='utf-8') as f:
                json.dump(results, f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror("错误", f"保存结果失败：{str(e)}")
    
    def load_results(self):
        """加载历史结果"""
        if os.path.exists(self.results_file):
            try:
                with open(self.results_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return []
        return []
    
    def show_results_window(self):
        """显示结果查看窗口"""
        results = self.load_results()
        if not results:
            messagebox.showinfo("提示", "暂无调查数据")
            return
        
        # 创建结果窗口
        results_window = tk.Toplevel(self.root)
        results_window.title("调查结果查看")
        results_window.geometry("800x600")
        
        # 结果列表
        list_frame = tk.Frame(results_window)
        list_frame.pack(fill='both', expand=True, padx=10, pady=10)
        
        # 列标题
        columns = ('时间', '姓名', '部门', '职位')
        tree = ttk.Treeview(list_frame, columns=columns, show='headings', height=15)
        
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=150)
        
        # 滚动条
        scrollbar = ttk.Scrollbar(list_frame, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        
        tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        
        # 填充数据
        for result in results:
            tree.insert('', 'end', values=(
                result['timestamp'],
                result['name'],
                result['department'],
                result['position']
            ))
        
        # 双击查看详情
        def view_detail(event):
            selection = tree.selection()
            if selection:
                item = tree.item(selection[0])
                timestamp = item['values'][0]
                
                for result in results:
                    if result['timestamp'] == timestamp:
                        self.show_result_detail(result)
                        break
        
        tree.bind('<Double-1>', view_detail)
        
        # 统计信息
        stats_frame = tk.Frame(results_window)
        stats_frame.pack(fill='x', padx=10, pady=(0, 10))
        
        tk.Label(stats_frame, text=f"总计：{len(results)} 份问卷", 
                font=('微软雅黑', 12, 'bold')).pack(side='left')
    
    def show_result_detail(self, result):
        """显示结果详情窗口"""
        detail_window = tk.Toplevel(self.root)
        detail_window.title(f"问卷详情 - {result['name']}")
        detail_window.geometry("700x600")
        
        # 基本信息
        info_frame = tk.LabelFrame(detail_window, text="基本信息", font=('微软雅黑', 10, 'bold'))
        info_frame.pack(fill='x', padx=10, pady=5)
        
        info_text = f"姓名: {result['name']}    部门: {result['department']}    职位: {result['position']}    时间: {result['timestamp']}"
        tk.Label(info_frame, text=info_text, font=('微软雅黑', 10)).pack(padx=10, pady=10)
        
        # 答案详情
        answers_frame = tk.LabelFrame(detail_window, text="答案详情", font=('微软雅黑', 10, 'bold'))
        answers_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        text_widget = scrolledtext.ScrolledText(answers_frame, font=('微软雅黑', 10), wrap='word')
        text_widget.pack(fill='both', expand=True, padx=5, pady=5)
        
        # 显示答案
        for i, (question, answer) in enumerate(result['answers'].items(), 1):
            text_widget.insert('end', f"{i}. {question}\n")
            text_widget.insert('end', f"答案: {answer}\n\n")
        
        text_widget.config(state='disabled')
    
    def export_csv(self):
        """导出结果到CSV"""
        results = self.load_results()
        if not results:
            messagebox.showinfo("提示", "暂无数据可导出")
            return
        
        file_path = filedialog.asksaveasfilename(
            title="保存CSV文件",
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        
        if file_path:
            try:
                with open(file_path, 'w', newline='', encoding='utf-8-sig') as csvfile:
                    # 准备表头
                    fieldnames = ['提交时间', '姓名', '部门', '职位']
                    
                    # 添加所有问题作为列标题
                    if results:
                        for question in results[0]['answers'].keys():
                            fieldnames.append(question)
                    
                    writer = csv.DictWriter(csvfile, fieldnames=fieldnames)
                    writer.writeheader()
                    
                    # 写入数据
                    for result in results:
                        row = {
                            '提交时间': result['timestamp'],
                            '姓名': result['name'],
                            '部门': result['department'],
                            '职位': result['position']
                        }
                        row.update(result['answers'])
                        writer.writerow(row)
                
                messagebox.showinfo("成功", f"结果已导出到: {file_path}")
                
            except Exception as e:
                messagebox.showerror("错误", f"导出失败: {str(e)}")
    
    def clear_data(self):
        """清空所有数据"""
        if messagebox.askyesno("确认", "确定要清空所有调查数据吗？此操作不可恢复！"):
            try:
                if os.path.exists(self.results_file):
                    os.remove(self.results_file)
                messagebox.showinfo("成功", "数据已清空")
                self.status_bar.config(text="数据已清空")
            except Exception as e:
                messagebox.showerror("错误", f"清空数据失败: {str(e)}")
    
    def run(self):
        """运行应用程序"""
        # 绑定鼠标滚轮事件
        def _on_mousewheel(event):
            self.canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        
        self.canvas.bind_all("<MouseWheel>", _on_mousewheel)
        
        # 运行主循环
        self.root.mainloop()

if __name__ == "__main__":
    app = SimpleQuestionnaireSurvey()
    app.run()