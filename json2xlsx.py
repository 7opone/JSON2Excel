import json
import argparse
import os
import sys
import subprocess
import re

def ensure_dependencies():
    required_packages = {'jsonpath_ng': 'jsonpath-ng', 'openpyxl': 'openpyxl', 'tqdm': 'tqdm'}
    missing = [pip_name for module_name, pip_name in required_packages.items() if not __import__('importlib').util.find_spec(module_name)]
    if missing:
        print(f"⚠️ 自动安装缺失依赖: {', '.join(missing)}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", *missing], stdout=subprocess.DEVNULL)
        print("✅ 依赖安装完成！\n")

ensure_dependencies()

from jsonpath_ng.ext import parse as parse_ext
from jsonpath_ng import parse as parse_basic
import openpyxl
from openpyxl.styles import Font, Alignment
from tqdm import tqdm

# ----------------- 引擎核心组件 -----------------

def normalize_path(path):
    """【智能语法修补】: 自动兼容用户随意输入的字段名"""
    path = path.strip()
    if not path.startswith('$'):
        if path.startswith('.'):
            path = '$' + path
        else:
            path = '$.' + path
    return path

def compile_paths(field_paths):
    """【强力预编译】: 兼容高级的 JSONPath 语法扩展"""
    compiled = []
    for p in field_paths:
        norm_p = normalize_path(p)
        try:
            compiled.append(parse_ext(norm_p))
        except Exception:
            try:
                compiled.append(parse_basic(norm_p))
            except Exception as e:
                print(f"❌ 字段语法错误，无法解析: {p} ({e})")
                sys.exit(1)
    return compiled

def load_smart_records(filepath):
    """【自适应装甲读取引擎】: 智能判定文件格式与核心节点"""
    records = []
    print("📂 [探测阶段] 正在分析文件结构并加载数据...")
    
    try:
        with open(filepath, 'r', encoding='utf-8-sig') as f:
            data = json.load(f)
        
        print("✅ 成功按 [标准 JSON] 格式加载！")
        if isinstance(data, list):
            return data
        elif isinstance(data, dict):
            # 智能探测：如果是一个字典，里面包裹了唯一的一个列表
            list_keys = [k for k, v in data.items() if isinstance(v, list)]
            if len(list_keys) == 1 and len(data[list_keys[0]]) > 0:
                print(f"💡 探测到根节点为字典，自动提取内部核心数组 [{list_keys[0]}]")
                return data[list_keys[0]]
            else:
                return [data]
    except json.JSONDecodeError:
        pass  
    except MemoryError:
        pass

    print("🔄 转为尝试 [JSONL / 多行独立结构] 解析模式...")
    valid_count = 0
    with open(filepath, 'r', encoding='utf-8-sig') as f:
        for line in f:
            line = line.strip()
            if not line: continue
            if line.endswith(','): line = line[:-1]
            try:
                records.append(json.loads(line))
                valid_count += 1
            except:
                continue

    if valid_count > 0:
        print(f"✅ 成功按 [JSONL] 格式加载！提取了 {valid_count} 个顶级项。")
        return records

    print("❌ 灾难性错误：无法解析任何合法数据！请检查 JSON 格式。")
    sys.exit(1)

def get_path_indices(path_obj):
    """
    【核心防御机制】：解析 JSON 绝对路径，提取所有数组层级的索引！
    示例：将 "data.openapi_app.[0].tags.[1]" 提取为 tuple: (0, 1)
    这就是数据的绝对身份证，绝不让不同索引的数据串门！
    """
    path_str = str(path_obj)
    # 替换各种可能的数组括弧，统一通过点号分割
    normalized = path_str.replace('[', '.').replace(']', '.')
    parts = normalized.split('.')
    # 取出所有纯数字层级，作为数据的绝对层级 ID
    return tuple(int(p) for p in parts if p.isdigit())

def extract_from_record(record, compiled_paths):
    """
    【真实索引绝对对齐引擎】：
    通过 `get_path_indices` 保证数据在任何情况下都不会“前移补位”。
    """
    col_matches = []
    all_indices = set()
    
    # 1. 抓取每个字段的所有结果，并绑定真实索引 ID
    for expr in compiled_paths:
        matches = expr.find(record)
        col_dict = {}
        for match in matches:
            # 获取这个数据真实的嵌套索引 (例如 (0,) 或者 (1, 2))
            idx_tuple = get_path_indices(match.full_path)
            
            val = match.value
            if val is None:
                val_str = ""
            elif isinstance(val, (dict, list)):
                val_str = json.dumps(val, ensure_ascii=False)
            else:
                val_str = str(val)
                
            # 保存到当前列的字典里，以真实索引为 Key
            if idx_tuple not in col_dict:
                col_dict[idx_tuple] = val_str
            all_indices.add(idx_tuple)
            
        col_matches.append(col_dict)
        
    if not all_indices:
        return [], False

    # 2. 筛选出有效的行级 ID (过滤掉只有顶层父节点的情况)
    leaf_indices = []
    for idx in all_indices:
        is_leaf = True
        for other_idx in all_indices:
            # 如果存在更深的层级包含了它（比如存在 (0,1) 则 (0,) 不算最终叶子行）
            if len(other_idx) > len(idx) and other_idx[:len(idx)] == idx:
                is_leaf = False
                break
        if is_leaf:
            leaf_indices.append(idx)
            
    # 按出现顺序（索引从小到大）排序，确保提取的数据和原数据顺序一致
    leaf_indices.sort()
    
    rows = []
    has_valid_data = False
    
    # 3. 按真实存在的索引 ID 生成行
    for row_idx in leaf_indices:
        row = []
        for col_dict in col_matches:
            best_val = ""
            # 【前缀回溯机制】: 如果找不到精确的索引(0, 1)，往上找(0,) 或 ()。
            # 这能保证顶层常量（如外层的单字段 $.id）能成功广播给内部所有数组行。
            for prefix_len in range(len(row_idx), -1, -1):
                prefix = row_idx[:prefix_len]
                if prefix in col_dict:
                    best_val = col_dict[prefix]
                    break
            row.append(best_val)
        rows.append(row)
        
    return rows, True

def json_to_xlsx(json_file_path, field_paths, output_xlsx_path):
    compiled_paths = compile_paths(field_paths)
    records = load_smart_records(json_file_path)
    if not records: return

    print("\n📝 初始化 Excel 写入引擎...")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data Extract"

    # 写入表头
    ws.append(field_paths)
    header_font = Font(bold=True, size=11)
    header_align = Alignment(horizontal="center", vertical="center")
    for cell in ws[1]:
        cell.font = header_font
        cell.alignment = header_align

    print(f"🚀 开始根据 JSON 真实节点索引进行绝对对齐...")
    valid_rows = 0
    
    for record in tqdm(records, desc="提取对齐进度"):
        rows, has_val = extract_from_record(record, compiled_paths)
        if has_val: 
            for row in rows:
                # 过滤掉完全为空的死行
                if any(v != "" for v in row):
                    ws.append(row)
                    valid_rows += 1

    # 自适应列宽
    for col_idx in range(1, len(field_paths) + 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = 20

    try:
        wb.save(output_xlsx_path)
        print(f"\n✅ 全部提取并对齐完毕！")
        print(f"📊 提取总结：共向表格绝对对齐写入 {valid_rows} 行数据。")
        print(f"💾 结果已保存至：{os.path.abspath(output_xlsx_path)}")
    except Exception as e:
        print(f"\n❌ 保存 Excel 失败: {e}")

def main():
    parser = argparse.ArgumentParser(description="🚀 JSON/JSONL 行级展开对齐工具 (绝对节点坐标系版)")
    parser.add_argument("--json", required=True, help="输入 JSON/JSONL 文件路径")
    parser.add_argument("--fields", required=True, help="字段名/路径（逗号分隔）")
    parser.add_argument("--output", default="result.xlsx", help="输出 XLSX 路径")
    
    args = parser.parse_args()
    field_list = [f.strip() for f in args.fields.split(",") if f.strip()]
    
    if not os.path.exists(args.json):
        print(f"❌ 找不到文件: {args.json}")
        sys.exit(1)
        
    json_to_xlsx(args.json, field_list, args.output)

if __name__ == "__main__":
    main()