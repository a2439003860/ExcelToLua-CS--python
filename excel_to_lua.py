#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel转Lua转换器
功能：
1. 转换当前目录下excel文件夹内的xlsx文件为lua文件
2. 跳过文件名包含$或#的文件
3. 跳过首单元格以/或?开头的行
4. 支持数据类型标记和数组类型（用[]表示一维数组，用{}表示二维数组）
5. 检测并提醒重复的ID
6. 跳过第三行参数为空的列
7. 第四行使用C/S/CS/SC区分字段导出到客户端、服务器或两者
"""

import os
import sys
import re
import shutil
from datetime import datetime
from typing import Dict, List, Any, Tuple, Optional
import warnings

# 尝试导入openpyxl，如果未安装则提示
try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
except ImportError:
    print("错误: 未找到openpyxl库。请使用以下命令安装：")
    print("pip install openpyxl")
    sys.exit(1)


class TeeLogger:
    def __init__(self, *streams):
        self.streams = streams

    def write(self, text):
        for stream in self.streams:
            stream.write(text)

    def flush(self):
        for stream in self.streams:
            stream.flush()


class ExcelToLuaConverter:
    def __init__(self):
        self.base_dir = os.path.dirname(__file__)
        self.excel_dir = os.path.join(self.base_dir, "excel")
        self.lua_dir = os.path.join(self.base_dir, "lua")
        self.client_lua_dir = os.path.join(self.lua_dir, "Client")
        self.server_lua_dir = os.path.join(self.lua_dir, "Server")
        self.config_path = os.path.join(self.base_dir, "config.txt")
        self.generated_lua_paths = {
            "client": [],
            "server": [],
        }
        self.duplicate_ids = {}  # 存储重复ID信息
        self.skipped_columns = {}  # 存储跳过的列信息[6](@ref)
        self.skipped_column_details = {}
        self.skipped_row_details = {}
        
    def ensure_dirs(self):
        """确保必要的目录存在"""
        if not os.path.exists(self.excel_dir):
            os.makedirs(self.excel_dir)
            print(f"创建excel目录: {self.excel_dir}")
            
        for lua_dir in (self.lua_dir, self.client_lua_dir, self.server_lua_dir):
            if not os.path.exists(lua_dir):
                os.makedirs(lua_dir)
                print(f"创建lua目录: {lua_dir}")

    def read_config_values(self) -> Dict[str, str]:
        """Read key=value pairs from config.txt."""
        values = {}
        if not os.path.exists(self.config_path):
            return values

        try:
            with open(self.config_path, 'r', encoding='utf-8') as f:
                for line in f:
                    config_line = line.strip()
                    if not config_line or config_line.startswith('#') or '=' not in config_line:
                        continue

                    key, value = config_line.split('=', 1)
                    values[key.strip().lower()] = value.strip().strip('"').strip("'")
        except Exception as e:
            print(f"警告: 读取config.txt失败 - {str(e)}")

        return values

    def get_config_bool(self, keys: Tuple[str, ...], default: bool = False) -> bool:
        values = self.read_config_values()
        for key in keys:
            value = values.get(key.lower())
            if value is not None:
                return value == "1"
        return default

    def should_show_skip_details(self) -> bool:
        return self.get_config_bool(("show_skip_details", "show_skipped_details", "skip_details", "显示跳过详情"))

    def should_write_log(self) -> bool:
        return self.get_config_bool(("output_log", "write_log", "log", "输出日志", "输入日志"))

    def setup_logging(self):
        if not self.should_write_log():
            return None

        log_dir = os.path.join(self.base_dir, "log")
        os.makedirs(log_dir, exist_ok=True)
        log_path = os.path.join(log_dir, datetime.now().strftime("%Y%m%d_%H%M%S.log"))
        log_file = open(log_path, 'w', encoding='utf-8')
        sys.stdout = TeeLogger(sys.__stdout__, log_file)
        sys.stderr = TeeLogger(sys.__stderr__, log_file)
        print(f"日志输出到: {log_path}")
        return log_file

    def read_copy_config(self) -> Dict[str, Tuple[bool, Optional[str]]]:
        """Read client/server lua copy switches and targets from config.txt."""
        result = {
            "client": (False, None),
            "server": (False, None),
        }

        try:
            values = self.read_config_values()
            copy_enabled = {
                "client": values.get("client_copy", values.get("copy_client", values.get("client_copy_enabled", values.get("客户端复制", "0")))) == "1",
                "server": values.get("server_copy", values.get("copy_server", values.get("server_copy_enabled", values.get("服务器复制", values.get("服务端复制", "0"))))) == "1",
            }
            target_dirs = {
                "client": None,
                "server": None,
            }

            for key in ("client_target", "client_target_dir", "client_copy_target", "客户端复制目录"):
                if key in values:
                    target_dirs["client"] = values[key]
                    break
            for key in ("server_target", "server_target_dir", "server_copy_target", "服务器复制目录", "服务端复制目录"):
                if key in values:
                    target_dirs["server"] = values[key]
                    break

            for side in ("client", "server"):
                if not copy_enabled[side]:
                    continue

                target_dir = target_dirs[side]
                if not target_dir:
                    side_name = "客户端" if side == "client" else "服务器"
                    print(f"警告: config.txt 中 {side}_copy=1，但未配置 {side}_target {side_name}复制目录")
                    continue

                if not os.path.isabs(target_dir):
                    target_dir = os.path.join(self.base_dir, target_dir)
                result[side] = (True, os.path.abspath(target_dir))

            return result
        except Exception as e:
            print(f"警告: 读取config.txt失败 - {str(e)}")
            return result

    def copy_generated_lua_files(self):
        """Copy generated lua files to the configured target directory."""
        copy_config = self.read_copy_config()
        for side, side_name in (("client", "客户端"), ("server", "服务器")):
            copy_enabled, target_dir = copy_config[side]
            if not copy_enabled:
                print(f"{side_name}Lua复制开关未开启，跳过额外复制")
                continue

            try:
                os.makedirs(target_dir, exist_ok=True)
            except Exception as e:
                print(f"警告: 创建{side_name}Lua复制目标目录失败 - {str(e)}")
                continue

            copied_count = 0
            lua_paths = self.generated_lua_paths[side]
            for lua_path in lua_paths:
                try:
                    shutil.copy2(lua_path, os.path.join(target_dir, os.path.basename(lua_path)))
                    copied_count += 1
                except Exception as e:
                    print(f"警告: 复制 {os.path.basename(lua_path)} 失败 - {str(e)}")

            print(f"{side_name}Lua文件已复制到: {target_dir} ({copied_count}/{len(lua_paths)})")
    
    def should_skip_file(self, filename: str) -> bool:
        """判断是否需要跳过文件"""
        # 跳过包含$或#的文件
        if '$' in filename or '#' in filename:
            return True
        
        # 只处理.xlsx文件
        if not filename.lower().endswith('.xlsx'):
            return True
            
        return False
    
    def should_skip_row(self, first_cell_value) -> bool:
        """判断是否需要跳过的行"""
        if first_cell_value is None:
            return True
            
        cell_str = str(first_cell_value).strip()
        if cell_str.startswith('/') or cell_str.startswith('?'):
            return True
            
        return False
    
    def is_column_empty(self, key_cell_value) -> bool:
        """判断列是否需要跳过（第三行参数为空）"""
        if key_cell_value is None:
            return True
            
        key_str = str(key_cell_value).strip()
        return len(key_str) == 0

    def parse_export_tag(self, tag_value) -> Optional[Tuple[bool, bool]]:
        """解析第四行导出标签，返回(导出客户端, 导出服务器)。"""
        if tag_value is None:
            return None

        tag = str(tag_value).strip().upper()
        if tag == "C":
            return True, False
        if tag == "S":
            return False, True
        if tag in ("CS", "SC"):
            return True, True
        return None
    
    def parse_data_type(self, type_str: str) -> Tuple[str, int]:
        """解析数据类型，返回(类型, 数组维度)
        0: 非数组, 1: 一维数组, 2: 二维数组
        """
        if not type_str:
            return "string", 0
            
        type_str = str(type_str).strip().lower()
        array_dimension = 0
        
        # 检查是否为二维数组类型 {type}
        match_2d = re.match(r'\{(.*?)\}', type_str)
        if match_2d:
            type_str = match_2d.group(1)
            array_dimension = 2
        else:
            # 检查是否为一维数组类型 [type]
            match_1d = re.match(r'\[(.*?)\]', type_str)
            if match_1d:
                type_str = match_1d.group(1)
                array_dimension = 1
        
        # 标准化类型名
        if type_str in ['int', 'integer', 'number']:
            return "int", array_dimension
        elif type_str in ['float', 'double', 'decimal']:
            return "float", array_dimension
        elif type_str in ['bool', 'boolean']:
            return "bool", array_dimension
        elif type_str in ['str', 'string']:
            return "string", array_dimension
        else:
            # 默认为string类型
            return "string", array_dimension
    
    def convert_value(self, value, data_type: str, array_dimension: int):
        """根据数据类型和数组维度转换值"""
        if array_dimension == 0:
            # 非数组类型
            return self._convert_single_value(value, data_type)
        elif array_dimension == 1:
            # 一维数组：使用逗号分割
            return self._convert_1d_array(value, data_type)
        elif array_dimension == 2:
            # 二维数组：一维用逗号分割，二维用分号分割
            return self._convert_2d_array(value, data_type)
        else:
            return self._convert_single_value(value, data_type)
    
    def _convert_1d_array(self, value, data_type: str) -> List:
        """转换一维数组（使用逗号分割）"""
        if value is None:
            return []
        
        str_value = str(value).strip()
        if not str_value:
            return []
        
        # 按逗号分割，过滤空值
        parts = [part.strip() for part in str_value.split(',') if part.strip()]
        
        # 转换每个元素
        converted_parts = []
        for part in parts:
            converted_parts.append(self._convert_single_value(part, data_type))
        
        return converted_parts
    
    def _convert_2d_array(self, value, data_type: str) -> List[List]:
        """转换二维数组（一维逗号分割，二维分号分割）"""
        if value is None:
            return []
        
        str_value = str(value).strip()
        if not str_value:
            return []
        
        # 按分号分割二维，过滤空值
        # 支持数据尾部无论是否用分号结尾都能正确转换
        lines = [line.strip() for line in str_value.split(';') if line.strip()]
        
        converted_array = []
        for line in lines:
            # 按逗号分割一维，过滤空值
            parts = [part.strip() for part in line.split(',') if part.strip()]
            
            # 转换每个元素
            converted_line = []
            for part in parts:
                converted_line.append(self._convert_single_value(part, data_type))
            
            if converted_line:  # 只添加非空行
                converted_array.append(converted_line)
        
        return converted_array
    
    def _convert_single_value(self, value, data_type: str):
        """转换单个值"""
        if value is None:
            if data_type == "string":
                return ""
            elif data_type == "bool":
                return False
            else:
                return 0
        
        str_value = str(value).strip()
        
        if data_type == "int":
            try:
                # 尝试转换为整数
                if '.' in str_value:
                    return int(float(str_value))
                return int(str_value)
            except:
                # 转换失败，尝试提取数字
                numbers = re.findall(r'-?\d+', str_value)
                return int(numbers[0]) if numbers else 0
                
        elif data_type == "float":
            try:
                return float(str_value)
            except:
                numbers = re.findall(r'-?\d+\.?\d*', str_value)
                return float(numbers[0]) if numbers else 0.0
                
        elif data_type == "bool":
            str_lower = str_value.lower()
            if str_lower in ['true', 'yes', 'y', '1', '是', '真']:
                return True
            elif str_lower in ['false', 'no', 'n', '0', '否', '假']:
                return False
            else:
                # 尝试数值转换
                try:
                    num = float(str_value)
                    return bool(num)
                except:
                    return False
                    
        elif data_type == "string":
            # 处理字符串，转义特殊字符
            str_value = str_value.replace('\\', '\\\\')
            str_value = str_value.replace('"', '\\"')
            str_value = str_value.replace('\n', '\\n')
            str_value = str_value.replace('\r', '\\r')
            return str_value
            
        else:
            return str_value
    
    def convert_excel_to_lua(self, excel_path: str) -> bool:
        """转换单个Excel文件为Lua"""
        try:
            # 加载工作簿
            wb = load_workbook(filename=excel_path, data_only=True)
            ws = wb.active  # 获取第一个工作表
            
            print(f"处理文件: {os.path.basename(excel_path)}")
            
            # 获取列数
            max_column = ws.max_column
            max_row = ws.max_row
            filename = os.path.basename(excel_path)
            
            if max_row < 4:
                print(f"  警告: 文件行数不足4行，跳过")
                return False
            
            # 读取数据类型行（第2行）、key行（第3行）、导出标签行（第4行）
            data_types = []
            keys = []
            export_tags = []
            valid_columns = []  # 记录有效列的索引[6](@ref)
            is_id_col = -1  # ID列的索引
            invalid_tags = []
            skipped_column_details = []
            
            for col in range(1, max_column + 1):
                # 检查第三行参数是否为空[6](@ref)
                key_cell = ws.cell(row=3, column=col).value
                if self.is_column_empty(key_cell):
                    skipped_column_details.append((col, get_column_letter(col)))
                    continue  # 跳过该列[7](@ref)
                
                # 记录有效列
                valid_columns.append(col)
                
                # 数据类型
                type_cell = ws.cell(row=2, column=col).value
                data_type, array_dimension = self.parse_data_type(type_cell)
                data_types.append((data_type, array_dimension))
                
                # key
                key = str(key_cell).strip() if key_cell else f"col_{col}"
                keys.append(key)

                # 第四行导出标签
                tag_cell = ws.cell(row=4, column=col).value
                export_tag = self.parse_export_tag(tag_cell)
                if export_tag is None:
                    tag_text = "" if tag_cell is None else str(tag_cell).strip()
                    invalid_tags.append((col, key, tag_text))
                export_tags.append(export_tag)
                
                # 检查是否为ID列
                if key.lower() == 'id':
                    is_id_col = len(keys) - 1  # 更新为有效列中的索引
            
            # 记录跳过的列信息[6](@ref)
            skipped_count = max_column - len(valid_columns)
            if skipped_count > 0:
                self.skipped_columns[filename] = skipped_count
                self.skipped_column_details[filename] = skipped_column_details
            
            if len(valid_columns) == 0:
                print(f"  警告: 没有有效的列，跳过文件")
                return False

            if invalid_tags:
                print("  错误: 第四行导出标签只能填写 C、S、CS、SC，本表跳过")
                for col, key, tag_text in invalid_tags:
                    print(f"    列 {get_column_letter(col)} 字段 {key}: '{tag_text}'")
                return False
            
            # 收集数据行
            data_rows = []
            client_data_rows = []
            server_data_rows = []
            id_values = []  # 存储ID值用于重复检查
            skipped_row_details = []
            
            for row in range(5, max_row + 1):
                # 检查第一列是否需要跳过
                first_cell = ws.cell(row=row, column=1).value
                if self.should_skip_row(first_cell):
                    skipped_row_details.append((row, "" if first_cell is None else str(first_cell).strip()))
                    continue
                
                # 读取该行数据（只读取有效列）
                row_data = {}
                client_row_data = {}
                server_row_data = {}
                for idx, col in enumerate(valid_columns):
                    key = keys[idx]
                    data_type, array_dimension = data_types[idx]
                    export_to_client, export_to_server = export_tags[idx]
                    cell_value = ws.cell(row=row, column=col).value
                    
                    # 转换值
                    converted_value = self.convert_value(cell_value, data_type, array_dimension)
                    row_data[key] = converted_value
                    if export_to_client:
                        client_row_data[key] = converted_value
                    if export_to_server:
                        server_row_data[key] = converted_value
                
                # 如果是有效行，添加到数据列表
                if row_data:
                    data_rows.append(row_data)
                    if client_row_data:
                        client_data_rows.append(client_row_data)
                    if server_row_data:
                        server_data_rows.append(server_row_data)
                    
                    # 记录ID值用于重复检查
                    if is_id_col >= 0 and is_id_col < len(keys):
                        id_key = keys[is_id_col]
                        if id_key in row_data:
                            id_value = row_data[id_key]
                            id_values.append(id_value)

            if skipped_row_details:
                self.skipped_row_details[filename] = skipped_row_details
            
            # 检查重复ID
            if is_id_col >= 0:
                id_counts = {}
                for id_val in id_values:
                    id_counts[id_val] = id_counts.get(id_val, 0) + 1
                
                duplicate_ids = [id_val for id_val, count in id_counts.items() if count > 1]
                if duplicate_ids:
                    if filename not in self.duplicate_ids:
                        self.duplicate_ids[filename] = []
                    self.duplicate_ids[filename].extend(duplicate_ids)
            
            # 保存Lua文件
            excel_name = os.path.basename(excel_path)
            lua_filename = os.path.splitext(excel_name)[0] + '.lua'
            client_lua_path = os.path.join(self.client_lua_dir, lua_filename)
            server_lua_path = os.path.join(self.server_lua_dir, lua_filename)
            generated_sides = []

            if client_data_rows:
                client_lua_content = self.generate_lua_content(client_data_rows, os.path.basename(excel_path))
                with open(client_lua_path, 'w', encoding='utf-8') as f:
                    f.write(client_lua_content)
                self.generated_lua_paths["client"].append(client_lua_path)
                generated_sides.append(f"Client/{lua_filename}")
            elif os.path.exists(client_lua_path):
                os.remove(client_lua_path)

            if server_data_rows:
                server_lua_content = self.generate_lua_content(server_data_rows, os.path.basename(excel_path))
                with open(server_lua_path, 'w', encoding='utf-8') as f:
                    f.write(server_lua_content)
                self.generated_lua_paths["server"].append(server_lua_path)
                generated_sides.append(f"Server/{lua_filename}")
            elif os.path.exists(server_lua_path):
                os.remove(server_lua_path)
            
            if not generated_sides:
                print(f"  警告: 没有客户端或服务器字段，未生成Lua文件")
                return False

            print(f"  成功: 生成 {', '.join(generated_sides)} ({len(data_rows)}行数据, 客户端{len(client_data_rows)}行, 服务器{len(server_data_rows)}行)")
            return True
            
        except Exception as e:
            print(f"  错误: 处理文件失败 - {str(e)}")
            return False
    
    def generate_lua_content(self, data_rows: List[Dict], excel_filename: str) -> str:
        """生成Lua文件内容"""
        # 使用文件名（去掉扩展名）作为表名
        table_name = os.path.splitext(excel_filename)[0]
        
        lua_lines = [f"-- 自动生成的Lua配置文件", f"-- 源文件: {excel_filename}", ""]
        
        # 创建命名表
        lua_lines.append(f"{table_name} = {{")
        
        for i, row in enumerate(data_rows):
            # 使用自增索引作为key值，从1开始
            key_line = f"    [{i+1}] = {{"
            lua_lines.append(key_line)
            
            # 添加数据字段
            field_lines = []
            for key_name, value in row.items():
                if isinstance(value, bool):
                    value_str = "true" if value else "false"
                elif isinstance(value, (int, float)):
                    value_str = str(value)
                elif isinstance(value, str):
                    value_str = f'"{value}"'
                elif isinstance(value, list):
                    # 判断是否为二维数组（嵌套列表）
                    if value and isinstance(value[0], list):
                        # 二维数组处理
                        array_lines = []
                        for sub_array in value:
                            sub_items = []
                            for item in sub_array:
                                if isinstance(item, bool):
                                    sub_items.append("true" if item else "false")
                                elif isinstance(item, (int, float)):
                                    sub_items.append(str(item))
                                elif isinstance(item, str):
                                    sub_items.append(f'"{item}"')
                                else:
                                    sub_items.append(f'"{str(item)}"')
                            array_lines.append("{" + ", ".join(sub_items) + "}")
                        value_str = "{" + ", ".join(array_lines) + "}"
                    else:
                        # 一维数组处理
                        array_items = []
                        for item in value:
                            if isinstance(item, bool):
                                array_items.append("true" if item else "false")
                            elif isinstance(item, (int, float)):
                                array_items.append(str(item))
                            elif isinstance(item, str):
                                array_items.append(f'"{item}"')
                            else:
                                array_items.append(f'"{str(item)}"')
                        value_str = "{" + ", ".join(array_items) + "}"
                else:
                    value_str = f'"{str(value)}"'
                
                field_lines.append(f"        {key_name} = {value_str}")
            
            lua_lines.append(",\n".join(field_lines))
            lua_lines.append("    },")
        
        lua_lines.append("}")
        lua_lines.append("")
        lua_lines.append(f"return {table_name}")
        
        return "\n".join(lua_lines)
    
    def print_duplicate_warnings(self):
        """打印重复ID的警告信息"""
        if not self.duplicate_ids:
            return
        
        print("\n" + "="*60)
        print("警告: 发现重复的ID值")
        print("="*60)
        
        for filename, ids in self.duplicate_ids.items():
            print(f"\n文件: {filename}")
            for dup_id in set(ids):
                print(f"  重复ID: {dup_id}")
        
        print("\n注意: 请检查上述重复的ID，这可能导致数据覆盖问题！")
        print("="*60)
    
    def print_skipped_columns_info(self):
        """打印跳过的列/行信息"""
        if not self.skipped_columns and not self.skipped_row_details:
            return
        
        print("\n" + "="*60)
        print("跳过的列/行统计")
        print("="*60)

        show_details = self.should_show_skip_details()
        for filename, skipped_count in self.skipped_columns.items():
            print(f"文件: {filename} - 跳过了 {skipped_count} 列（第三行参数为空）")
            if show_details:
                for col_index, col_letter in self.skipped_column_details.get(filename, []):
                    print(f"  跳过列: {col_letter}列（第{col_index}列）")

        for filename, row_details in self.skipped_row_details.items():
            print(f"文件: {filename} - 跳过了 {len(row_details)} 行（第一列为空或以/、?开头）")
            if show_details:
                for row_index, first_cell in row_details:
                    reason = "第一列为空" if not first_cell else f"第一列内容为 '{first_cell}'"
                    print(f"  跳过行: 第{row_index}行（{reason}）")

        if not show_details:
            print("\n提示: 如需显示具体跳过了哪一列、哪一行，可在 config.txt 中设置 show_skip_details=1")

        print("\n注意: 空列因第三行参数为空而被跳过；行因第一列为空或以/、?开头而被跳过")
        print("="*60)
    
    def run_conversion(self):
        """运行转换过程"""
        print("Excel转Lua转换器")
        print("-" * 40)
        
        # 确保目录存在
        self.ensure_dirs()
        
        # 获取所有Excel文件
        if not os.path.exists(self.excel_dir):
            print(f"错误: 未找到excel目录: {self.excel_dir}")
            return
        
        excel_files = []
        for filename in os.listdir(self.excel_dir):
            if self.should_skip_file(filename):
                continue
            excel_files.append(os.path.join(self.excel_dir, filename))
        
        if not excel_files:
            print("未找到可转换的Excel文件")
            print(f"请将.xlsx文件放入: {self.excel_dir}")
            return
        
        print(f"找到 {len(excel_files)} 个Excel文件")
        print("-" * 40)
        
        # 转换每个文件
        success_count = 0
        for excel_path in excel_files:
            if self.convert_excel_to_lua(excel_path):
                success_count += 1
        
        # 显示跳过的列信息
        self.print_skipped_columns_info()
        
        # 显示重复ID警告
        self.print_duplicate_warnings()

        # 根据config复制本次生成的Lua文件
        self.copy_generated_lua_files()
        
        print("-" * 40)
        print(f"转换完成: {success_count}/{len(excel_files)} 个文件转换成功")
        print(f"Lua文件保存到: {self.lua_dir}")


def main():
    """主函数"""
    converter = ExcelToLuaConverter()
    log_file = converter.setup_logging()
    try:
        converter.run_conversion()
        
        # 等待用户按键（在批处理中运行时不等待）
        if sys.platform == "win32" and sys.stdin.isatty():
            try:
                input("\n按Enter键退出...")
            except EOFError:
                pass
    finally:
        if log_file:
            sys.stdout = sys.__stdout__
            sys.stderr = sys.__stderr__
            log_file.close()


if __name__ == "__main__":
    main()
