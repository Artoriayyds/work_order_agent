import pandas as pd
import os
import glob
import time
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

from agent_logger import send_static_log

class WorkOrderProcessor:
    def __init__(self, file_config=None, logger=None, progress_callback=None):
        self.file_config = file_config if file_config else {}
        # Backward compatibility for base_dir usage in older tests, though file_config is preferred
        self.base_dir = os.path.dirname(list(file_config.values())[0]) if file_config else None
        
        self.logger = logger
        self.progress_callback = progress_callback # func(step, total, msg)
        self.agent_name = "实物工单处理智能体"
        self.stats = {
            "txt_count": 0,
            "txt_rows": 0,
            "iot_rows_raw": 0,
            "iot_rows_filtered": 0,
            "offline_rows": 0,
            "final_rows": 0,
            "start_time": None,
            "end_time": None
        }
        
        # Target Columns (A-Z)
        self.target_cols = [
            '所属区县', '业务父订单', '业务订单编号', '工单编码', '业务类型', '集团编码', 
            '产品类型', '产品号码', '创建时间', '创建人', '申请人', '归档时间', 
            '备注', '发展代理商', '发展人工号', '发展人姓名', '维护人工号', '维护人姓名', 
            '甩单编码', '一键甩单的业务类型', '一键甩单的创建人姓名', '一键甩单的创建人电话', 
            '一键甩单的代理商', '一键甩单的代理商编码', '电子签名流程', '是否小额电签业务'
        ]

    def log(self, message, level="INFO"):
        """
        Log with timestamp and level.
        Levels: INFO, SUCCESS, WARN, ERROR, STEP
        """
        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted_msg = f"[{timestamp}] [{level}] {message}"
        
        if self.logger:
            self.logger(formatted_msg, level)
        else:
            print(formatted_msg)

    def report_progress(self, step, total, message):
        self.log(f"步骤 {step}/{total}: {message}", level="STEP")
        if self.progress_callback:
            self.progress_callback(step, total, message)

    def validate_files(self):
        """Check if all required files are provided and exist"""
        if not self.file_config:
            return ["未选择任何文件"]

        required_keys = [
            'brm_txt', 'group_txt', 'auth_txt', 'asp_txt',
            'iot_xlsx', 'offline_xlsx', 'group_xlsx', 'emp_xlsx'
        ]
        
        missing = []
        for key in required_keys:
            path = self.file_config.get(key)
            if not path or not os.path.exists(path):
                missing.append(key)
        
        return missing

    def find_column(self, df, candidates):
        """
        在 df.columns 中查找 candidates 列表中的任意一个列名。
        优先返回第一个匹配项。匹配时去除首尾空格。
        """
        # 创建 {去除空格后的列名: 原始列名} 的映射
        col_map = {str(c).strip(): c for c in df.columns}
        
        for cand in candidates:
            # 尝试直接匹配（去除空格后）
            if cand in col_map:
                return col_map[cand]
        return None

    def load_txt_files(self):
        self.log("正在加载 IT 工单 TXT 文件...")
        all_data = []
        
        # Map file keys to their logic type
        txt_map = {
            'brm_txt': '1BRM',
            'group_txt': '2集团类',
            'auth_txt': '3账务授权书',
            'asp_txt': '4ASP'
        }
        
        processed_count = 0
        
        for key, type_label in txt_map.items():
            f = self.file_config.get(key)
            if not f or not os.path.exists(f):
                self.log(f"跳过缺失文件: {type_label}", level="WARN")
                continue
                
            try:
                fname = os.path.basename(f)
                with open(f, 'r', encoding='utf-8') as file:
                    lines = file.readlines()
                
                start_idx = 0
                # Skip garbage lines (e.g. command line artifacts)
                # Look for first line containing '|'
                for idx, line in enumerate(lines):
                    if '|' in line and len(line.split('|')) > 5:
                        start_idx = idx
                        break
                
                file_rows = 0
                for line in lines[start_idx:]:
                    line = line.strip()
                    if not line: continue
                    parts = line.split('|')
                    
                    # 定义映射关系：target_col -> parts_index
                    mapping = {}
                    
                    if type_label == '1BRM':
                        # 根据取数字段说明.txt
                        # 0:所属区县, 1:业务父订单, 2:业务订单编号, 3:工单编码, 4:业务类型, 5:集团编码, 
                        # 6:产品类型, 7:产品号码, 8:创建时间, 9:创建人, 10:申请人, 11:归档时间, 12:备注, 
                        # 13:发展人代理商, 14:集团产品发展人工号, 15:集团产品发展人姓名, 16:集团产品维护人工号, 17:集团产品维护人姓名,
                        # 18:甩单编码, 19:一键甩单的业务类型, 20:一键甩单的创建人姓名, 21:一键甩单的创建人电话, 
                        # 22:一键甩单的代理商名称, 23:一键甩单的代理商编码, 24:电子签名流程, 25:备注说明, 26:是否小额电签业务
                        
                        mapping = {
                            '所属区县': 0, '业务父订单': 1, '业务订单编号': 2, '工单编码': 3, '业务类型': 4, '集团编码': 5,
                            '产品类型': 6, '产品号码': 7, '创建时间': 8, '创建人': 9, '申请人': 10, '归档时间': 11,
                            '备注': 12, '发展代理商': 13, '发展人工号': 14, '发展人姓名': 15, '维护人工号': 16, '维护人姓名': 17,
                            '甩单编码': 18, '一键甩单的业务类型': 19, '一键甩单的创建人姓名': 20, '一键甩单的创建人电话': 21,
                            '一键甩单的代理商': 22, '一键甩单的代理商编码': 23, '电子签名流程': 24, '是否小额电签业务': 26
                        }
                    elif type_label == '2集团类':
                        # 0:所属区县, 1:业务订单编号, 2:工单编码, 3:业务类型, 4:集团编码, 5:创建时间, 6:创建人工号, 7:归档时间
                        mapping = {
                            '所属区县': 0, '业务订单编号': 1, '工单编码': 2, '业务类型': 3, '集团编码': 4,
                            '创建时间': 5, '创建人': 6, '归档时间': 7
                        }
                    elif type_label == '3账务授权书':
                        # 0:集团编码, 1:订单编号, 2:合同编码, 3:业务类型, 4:创建人, 5:归档时间
                        # 注意：这里只有 6 列，缺少工单编码等，需要根据实际数据微调
                        # 假设 "订单编号" -> 业务订单编号
                        mapping = {
                            '集团编码': 0, '业务订单编号': 1, '业务类型': 3, '创建人': 4, '归档时间': 5
                        }
                    elif type_label == '4ASP':
                        # 0:归档时间, 1:父订单编码, 2:集团编码, 3:所属区县, 4:业务类型, 5:产品类型, 6:订单编号, 
                        # 7:申请人, 8:申请人手机号码, 9:操作人, 10:一键甩单号, 11:合同编码, 12:集团产品编码, 
                        # 13:集团产品发展渠道, 14:发展代理商编码, 15:发展代理商, 16:集团产品维护渠道, 17:维护代理商编码, 
                        # 18:维护代理商, 19:集团产品发展人姓名, 20:集团产品发展人工号, 21:集团产品维护人姓名, 22:集团产品维护人工号,
                        # 23:一键甩单的业务类型, 24:一键甩单的创建人姓名, 25:一键甩单的创建人电话, 26:一键甩单的代理商名称, 27:一键甩单的代理商编码
                        
                        mapping = {
                            '归档时间': 0, '业务父订单': 1, '集团编码': 2, '所属区县': 3, '业务类型': 4, '产品类型': 5,
                            '业务订单编号': 6, '申请人': 7, '一键甩单的创建人电话': 8, '创建人': 9, '甩单编码': 10,
                            '发展代理商': 15, '维护代理商': 18, '发展人姓名': 19, '发展人工号': 20, 
                            '维护人姓名': 21, '维护人工号': 22, '一键甩单的业务类型': 23, '一键甩单的创建人姓名': 24, 
                            '一键甩单的代理商': 26, '一键甩单的代理商编码': 27
                        }
                    
                    # 应用映射
                    row_data = {col: '' for col in self.target_cols}
                    
                    valid_row = True
                    for col, idx in mapping.items():
                        if idx < len(parts):
                            val = parts[idx].strip()
                            row_data[col] = val
                    
                    # 必填校验: 对于账务授权书等可能没有工单编码，也允许通过，后续可能为空
                    # 但按之前逻辑，工单编码为空要跳过。
                    # 如果某些文件确实没有工单编码列（如账务授权书），可能需要放宽或用其他字段替代。
                    # 现阶段保持严格校验，若文件确实缺列，则该文件所有行都会被跳过（需注意）
                    # 修正：账务授权书确实没有工单编码列，只有订单编号。
                    # 暂时允许工单编码为空，或者用业务订单编号填充工单编码？
                    # 需求说“删除工单编码为空的数据行”，那如果没有工单编码列，岂不是全删？
                    # 观察 ASP 映射，Index 2 是工单编码？不，ASP Index 2 是集团编码，Index 6 是订单编号。
                    # 重新检查 ASP 定义：Index 6 是 订单编号。没有明确的 "工单编码"。
                    # 假设 业务订单编号 = 工单编码？或者 业务订单编号 和 工单编码 是同一回事？
                    # 在 BRM 中，Index 2 是业务订单编号，Index 3 是工单编码。
                    # 在 集团类 中，Index 1 是业务订单编号，Index 2 是工单编码。
                    # 看起来是两个不同字段。
                    # 如果 ASP 和 账务授权书 没有工单编码，那这一列就是空。
                    # 既然需求说要删除工单编码为空的，那意味着这些表的数据都会被删掉？
                    # 这显然不对。可能是 "如果该表有工单编码列，则删除为空的"。
                    # 或者用 业务订单编号 填充 工单编码。
                    # 策略：如果映射里没有 '工单编码'，则不进行该字段的空值检查。
                    
                    has_order_code_col = '工单编码' in mapping
                    if has_order_code_col and not row_data.get('工单编码'): 
                        continue

                    all_data.append(row_data)
                    file_rows += 1
                
                self.log(f"读取文件: {fname} (行数: {file_rows})")
                processed_count += 1
                
            except Exception as e:
                self.log(f"读取文件失败 {os.path.basename(f)}: {str(e)}", level="WARN")
                
        self.stats["txt_rows"] = len(all_data)
        self.log(f"TXT 加载完毕，累计数据: {self.stats['txt_rows']} 条", level="SUCCESS")
        return pd.DataFrame(all_data)

    def load_iot_ledger(self):
        self.log("正在加载物联网台账...")
        f = self.file_config.get('iot_xlsx')
        if not f or not os.path.exists(f):
            self.log("未找到物联网台账", level="WARN")
            return pd.DataFrame(columns=self.target_cols)
        
        try:
            df = pd.read_excel(f)
            self.stats["iot_rows_raw"] = len(df)
            col_m = df.columns[12] # 线下工单数量/BRM系统单号
            
            def keep_row(val):
                s_val = str(val).strip()
                if s_val == 'nan' or s_val == 'None': return False
                if len(s_val) > 10 and s_val.isdigit(): return False
                return True

            df_filtered = df[df[col_m].apply(keep_row)].copy()
            self.stats["iot_rows_filtered"] = len(df_filtered)
            self.log(f"物联网台账过滤: {self.stats['iot_rows_raw']} -> {self.stats['iot_rows_filtered']} 条", level="SUCCESS")
            
            mapped_df = pd.DataFrame(columns=self.target_cols)
            mapped_df['集团编码'] = df_filtered['集团编号']
            mapped_df['产品号码'] = df_filtered['产品编号']
            mapped_df['业务类型'] = df_filtered['业务类型']
            mapped_df['创建时间'] = df_filtered['操作日期']
            mapped_df['发展人姓名'] = df_filtered['拓展人/客户经理']
            mapped_df['发展代理商'] = df_filtered['代理商名称（代理商全称）']
            col_n = df_filtered.columns[13]
            mapped_df['工单编码'] = df_filtered[col_n]
            mapped_df['所属区县'] = df_filtered['网格']
            mapped_df['甩单编码'] = df_filtered['甩单号']
            mapped_df['备注'] = df_filtered['备注']
            mapped_df['产品类型'] = df_filtered['产品名称']
            
            return mapped_df
        except Exception as e:
            self.log(f"加载物联网台账出错: {str(e)}", level="ERROR")
            return pd.DataFrame(columns=self.target_cols)

    def load_offline_ledger(self):
        self.log("正在加载线下台账...")
        f = self.file_config.get('offline_xlsx')
        if not f or not os.path.exists(f):
            self.log("未找到线下台账", level="WARN")
            return pd.DataFrame(columns=self.target_cols)
        
        try:
            df = pd.read_excel(f)
            self.stats["offline_rows"] = len(df)
            self.log(f"线下台账加载: {self.stats['offline_rows']} 条", level="SUCCESS")
            
            mapped_df = pd.DataFrame(columns=self.target_cols)
            mapped_df['所属区县'] = df['生产单元']
            mapped_df['业务订单编号'] = df['业务订单编号（子单号）']
            mapped_df['工单编码'] = df['审批单关联单号（工单编码）']
            mapped_df['业务类型'] = df['办理类型']
            mapped_df['集团编码'] = df['集团编码']
            mapped_df['产品类型'] = df['产品类型']
            mapped_df['产品号码'] = df['产品号']
            mapped_df['创建时间'] = df['创建时间']
            mapped_df['创建人'] = df['创建人（需求人）']
            mapped_df['归档时间'] = df['归档时间']
            return mapped_df
        except Exception as e:
            self.log(f"加载线下台账出错: {str(e)}", level="ERROR")
            return pd.DataFrame(columns=self.target_cols)

    def process(self):
        self.stats["start_time"] = datetime.now()
        start_ts = time.time()
        
        # Log Start Upload Feedback
        self.log("正在上报启动日志...", level="INFO")
        upload_start = time.time()
        success = send_static_log(self.agent_name, "数据处理", "开始", 0, internal=False)
        upload_cost = (time.time() - upload_start) * 1000
        status_msg = "成功" if success else "失败"
        self.log(f"日志上报{status_msg} (耗时: {upload_cost:.2f}ms)", level="INFO" if success else "WARN")

        try:
            # === Step 1: Environment & Load ===
            self.report_progress(1, 4, "检查环境与加载源数据")
            df_txt = self.load_txt_files()
            df_iot = self.load_iot_ledger()
            df_off = self.load_offline_ledger()
            
            # === Step 2: Merge & Clean ===
            self.report_progress(2, 4, "合并多源数据与初步清洗")
            self.log("正在执行全量数据合并...")
            master_df = pd.concat([df_txt, df_iot, df_off], ignore_index=True)
            self.stats["final_rows"] = len(master_df)
            self.log(f"数据合并完成，总行数: {self.stats['final_rows']}", level="SUCCESS")
            
            # === Step 3: Business Logic ===
            self.report_progress(3, 4, "关联业务规则与字段补全")
            
            # 3.1 Fill Product No
            master_df['产品号码'] = master_df['产品号码'].fillna(master_df['集团编码'])
            
            # 3.2 Load Aux Tables
            self.log("加载辅助维度表...")
            path_group = self.file_config.get('group_xlsx')
            path_emp = self.file_config.get('emp_xlsx')
            
            if not path_group or not os.path.exists(path_group):
                self.log("未找到集团关系表", level="ERROR")
                raise FileNotFoundError("未找到集团关系表")
            if not path_emp or not os.path.exists(path_emp):
                self.log("未找到工号信息表", level="ERROR")
                raise FileNotFoundError("未找到工号信息表")
            
            df_group = pd.read_excel(path_group)
            df_emp = pd.read_excel(path_emp)
            
            # 3.3 Enrich Group Name
            self.log("关联集团名称 (逻辑更新: F列编码 -> B列编码匹配D列名称)...")
            
            # Clean Master DF Group Code (F Column equivalent)
            # Strategy: Strip 'FS_' prefix from Group Table codes for normalization
            master_df['集团编码'] = master_df['集团编码'].astype(str).str.replace(r'\.0$', '', regex=True).str.strip().replace('nan', '')
            
            # Group Table Logic
            # Use integer-based indexing (iloc) to avoid column name ambiguity
            # Column B (index 1) = Group Code
            # Column D (index 3) = Group Name
            try:
                # Check if we have enough columns (at least 4: A, B, C, D)
                if df_group.shape[1] > 3:
                    # Extract columns by position
                    group_codes = df_group.iloc[:, 1].astype(str).str.replace(r'\.0$', '', regex=True).str.strip().replace('nan', '')
                    group_names = df_group.iloc[:, 3].astype(str).str.strip().replace('nan', '')
                    
                    # Create mapping dictionary
                    group_map = dict(zip(group_codes, group_names))
                    master_df['集团名称'] = master_df['集团编码'].map(group_map)
                    
                    self.log(f"已建立集团关系映射 (Map Size: {len(group_map)})")
                else:
                    self.log(f"集团关系表列数不足 (Current: {df_group.shape[1]}), 无法执行位置映射", level="ERROR")
            except Exception as e:
                self.log(f"建立集团关系映射失败: {str(e)}", level="ERROR")
            
            # 3.4 Convert Employee ID to Name (Pre-processing for Owner Calculation)
            self.log("正在将工号转换为姓名...")
            
            # 定义候选列名（同义词）
            id_candidates = ["账号ID", "工号", "人员工号", "ID", "账号"]
            name_candidates = ["姓名", "人员姓名", "用户姓名", "名称"]
            
            # 使用 find_column 查找列
            emp_id_col = self.find_column(df_emp, id_candidates)
            emp_name_col = self.find_column(df_emp, name_candidates)
            
            if emp_id_col and emp_name_col:
                self.log(f"工号表匹配到列: ID='{emp_id_col}', Name='{emp_name_col}'", level="INFO")
                
                # Ensure strings and strip
                df_emp[emp_id_col] = df_emp[emp_id_col].astype(str).str.strip()
                df_emp[emp_name_col] = df_emp[emp_name_col].astype(str).str.strip()
                id_to_name = dict(zip(df_emp[emp_id_col], df_emp[emp_name_col]))
                
                # Columns to clean
                name_cols = ['创建人', '申请人', '发展人姓名', '维护人姓名', '一键甩单的创建人姓名']
                
                def replace_id_with_name(val):
                    s_val = str(val).strip()
                    if not s_val or s_val == 'nan': return val
                    # If it's in our map (meaning it's a known ID), replace it
                    return id_to_name.get(s_val, val)
                
                for col in name_cols:
                    if col in master_df.columns:
                        master_df[col] = master_df[col].apply(replace_id_with_name)
            else:
                missing = []
                if not emp_id_col: missing.append(f"工号列(候选: {id_candidates})")
                if not emp_name_col: missing.append(f"姓名列(候选: {name_candidates})")
                self.log(f"工号表缺少 {', '.join(missing)}，跳过工号转姓名步骤", level="WARN")

            # 3.5 Enrich Owner & District
            self.log("计算工单归属人与区县...")
            emp_map = dict(zip(df_emp['人员姓名'], df_emp['归属部门']))
            
            def get_owner(row):
                for col in ['一键甩单的创建人姓名', '申请人', '维护人姓名', '发展人姓名']:
                    val = row.get(col)
                    if pd.notna(val) and str(val).strip(): return val
                return None

            master_df['工单实际归属人'] = master_df.apply(get_owner, axis=1)
            
            def clean_dept(dept):
                if not isinstance(dept, str): return dept
                for area in ['顺德', '南海', '禅城', '三水', '高明', '省公司']:
                    if area in dept: return area
                return dept

            master_df['实际归属人所在区县'] = master_df['工单实际归属人'].map(emp_map).apply(clean_dept)
            
            # === Step 3.6: Fallback Logic (字段回退补全) ===
            self.log("执行字段回退补全逻辑 (Rule 1-3)...")
            
            # 预处理：确保相关列为字符串并去除首尾空格，以便准确判断空值
            fallback_cols = ['实际归属人所在区县', '所属区县', '创建人', '申请人', '工单实际归属人', '发展人姓名', '维护人姓名']
            for col in fallback_cols:
                if col in master_df.columns:
                    # 将 nan/None 统一替换为空字符串
                    master_df[col] = master_df[col].astype(str).replace(['nan', 'None'], '').str.strip()

            # Rule 1: If "Actual Owner District" is empty -> use "District"
            if '所属区县' in master_df.columns:
                mask_no_actual_dist = master_df['实际归属人所在区县'] == ''
                mask_has_source_dist = master_df['所属区县'] != ''
                master_df.loc[mask_no_actual_dist & mask_has_source_dist, '实际归属人所在区县'] = master_df.loc[mask_no_actual_dist & mask_has_source_dist, '所属区县']

            # Rule 2: If "Creator" exists, fill empty "Applicant", "Actual Owner", "Developer", "Maintainer"
            if '创建人' in master_df.columns:
                mask_creator_valid = master_df['创建人'] != ''
                targets_r2 = ['申请人', '工单实际归属人', '发展人姓名', '维护人姓名']
                for target in targets_r2:
                    if target in master_df.columns:
                        mask_target_empty = master_df[target] == ''
                        # 仅填充目标为空的行
                        master_df.loc[mask_creator_valid & mask_target_empty, target] = master_df.loc[mask_creator_valid & mask_target_empty, '创建人']

            # Rule 3: If "Applicant" exists, fill empty "Actual Owner", "Developer", "Maintainer"
            # 注意：Rule 2 已经运行过，这里是对剩余空的进行填充，且不包含 '创建人'
            if '申请人' in master_df.columns:
                mask_applicant_valid = master_df['申请人'] != ''
                targets_r3 = ['工单实际归属人', '发展人姓名', '维护人姓名']
                for target in targets_r3:
                    if target in master_df.columns:
                        mask_target_empty = master_df[target] == ''
                        # 仅填充目标为空的行
                        master_df.loc[mask_applicant_valid & mask_target_empty, target] = master_df.loc[mask_applicant_valid & mask_target_empty, '申请人']

            # === Step 3.6.5: Final Check - District Lookup from Employee Table (Post-Processing) ===
            # 目标: 填充 '实际归属人所在区县' (AD列) 为空的行
            # 来源: '工单实际归属人' (AC列)
            # 逻辑: 匹配 AC列值 -> 工号表 B列(姓名) -> 取 C列(部门) -> 填入 AD列
            
            if '实际归属人所在区县' in master_df.columns and '工单实际归属人' in master_df.columns:
                self.log("执行最终区县补全 (基于工号表姓名-部门映射)...")
                
                # 检查 df_emp 是否有效且列数足够 (至少3列: A, B, C)
                if df_emp is not None and df_emp.shape[1] > 2:
                    # 使用 iloc 严格锁定位置: B列(索引1)为姓名, C列(索引2)为部门
                    # 预处理：转字符串并去除首尾空格
                    emp_names_b = df_emp.iloc[:, 1].astype(str).str.strip()
                    emp_depts_c = df_emp.iloc[:, 2].astype(str).str.strip()
                    
                    # 建立映射字典: 姓名 -> 归属部门
                    name_to_dept_map = dict(zip(emp_names_b, emp_depts_c))
                    
                    # 锁定目标行: AD列为空 AND AC列不为空
                    mask_missing_ad = master_df['实际归属人所在区县'] == ''
                    mask_has_ac = master_df['工单实际归属人'] != ''
                    target_mask = mask_missing_ad & mask_has_ac
                    
                    if target_mask.any():
                        # 执行映射查找
                        mapped_depts = master_df.loc[target_mask, '工单实际归属人'].map(name_to_dept_map)
                        
                        # 应用清洗逻辑 (复用前文定义的 clean_dept 函数，提取 '禅城' 等短名)
                        mapped_depts_cleaned = mapped_depts.apply(clean_dept)
                        
                        # 填充值 (未匹配到的维持原样或填空)
                        master_df.loc[target_mask, '实际归属人所在区县'] = mapped_depts_cleaned.fillna('')
                        
                        filled_count = target_mask.sum()
                        self.log(f"已通过工号表补全区县: {filled_count} 条")
                else:
                    self.log("工号表不可用或列数不足(需至少3列)，跳过最终区县补全", level="WARN")

            # 3.7 Enrich Agent Status
            self.log("判定是否代理商业务...")
            def is_agent(row):
                is_opening = str(row.get('业务类型', '')).strip() == '业务开通'
                has_agent = pd.notna(row.get('发展代理商')) and str(row.get('发展代理商', '')).strip()
                return '是' if (is_opening or has_agent) else '否'
                
            master_df['是否代理商'] = master_df.apply(is_agent, axis=1)
            
            # === Step 4: Formatting & Output ===
            self.report_progress(4, 4, "格式化输出与样式渲染")
            
            text_cols = ['实际归属人所在区县', '业务订单编号', '工单编码', '产品号码', '创建人', '归档时间']
            for col in text_cols:
                if col in master_df.columns:
                    master_df[col] = master_df[col].astype(str).replace('nan', '')
            
            # Generate dynamic filename based on current year and month
            current_date = datetime.now().strftime("%Y%m")
            output_filename = f'{current_date}预处理_Result.xlsx'
            # Use the directory of the BRM file as the output directory
            output_dir = os.path.dirname(self.file_config.get('brm_txt')) if self.file_config.get('brm_txt') else self.base_dir
            output_path = os.path.join(output_dir, output_filename)
            
            # Save
            self.log(f"正在保存文件: {output_path}")
            master_df.to_excel(output_path, index=False)
            
            # Style
            self.apply_excel_styles(output_path)
            
            # Final Report
            self.stats["end_time"] = datetime.now()
            duration = int(time.time() - start_ts)
            
            summary = (
                f"\n{'='*30}\n"
                f"处理结果摘要:\n"
                f"- 总耗时: {duration} 秒\n"
                f"- TXT源文件数: {self.stats['txt_count']}\n"
                f"- 物联网有效行: {self.stats['iot_rows_filtered']}\n"
                f"- 线下台账行: {self.stats['offline_rows']}\n"
                f"- 最终输出行数: {self.stats['final_rows']}\n"
                f"{'='*30}"
            )
            self.log(summary, level="SUCCESS")
            
            # Log End Upload Feedback
            self.log("正在上报结束日志...", level="INFO")
            send_static_log(self.agent_name, "数据处理", "成功", duration, internal=False)
            self.log("结束日志上报完成", level="INFO")
            
            return output_path
            
        except Exception as e:
            duration = int(time.time() - start_ts)
            self.log("正在上报错误日志...", level="WARN")
            send_static_log(self.agent_name, "数据处理", "失败", duration, internal=False)
            self.log(f"处理过程中发生错误: {str(e)}", level="ERROR")
            raise e

    def apply_excel_styles(self, file_path):
        self.log("正在应用 Excel 美化样式 (字体/边框/列宽)...")
        wb = load_workbook(file_path)
        ws = wb.active
        
        # Styles
        font_content = Font(name='Calibri', size=11)
        font_header = Font(name='Calibri', size=11, bold=True)
        fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        align_left = Alignment(horizontal='left', vertical='center')
        align_right = Alignment(horizontal='right', vertical='center')
        
        # Header
        for cell in ws[1]:
            cell.font = font_header
            cell.fill = fill_header
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Content
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = font_content
                cell.border = border
                if isinstance(cell.value, (int, float)):
                    cell.alignment = align_right
                else:
                    cell.alignment = align_left
                    
        # Auto Width
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2) * 1.2
            ws.column_dimensions[column].width = min(adjusted_width, 50)

        wb.save(file_path)
