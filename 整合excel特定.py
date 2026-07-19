import pandas as pd
from pathlib import Path
import os
import sys
import csv
from datetime import datetime

# ==================== 配置区域（你可以在这里修改关键词） ====================
CONFIG = {
    # 搜索Model和Lot#时，表头行包含这些词（满足一个即可）
    "header_clues": ["Model", "型号", "Lot", "批号"],
    # 数据区域的表头包含这些词（满足一个即可）
    "data_start_clues": ["序号", "编号", "结果", "状态", "正面", "背面", "扭曲"],
    # 需要跳过的行（包含这些词）
    "skip_row_clues": ["总计", "合计"],
}
# ======================================================================

def find_all_excel_files(root_folder: str):
    """递归查找文件夹中所有的excel文件"""
    excel_files = []
    root_path = Path(root_folder)
    print(f"正在搜索文件夹: {root_folder}")
    for file_path in root_path.rglob("*"):
        if file_path.is_file() and file_path.suffix.lower() in ['.xlsx', '.xls']:
            excel_files.append(str(file_path))
    print(f"找到 {len(excel_files)} 个excel文件")
    return excel_files

def process_single_excel_file(input_file_path, root_folder):
    """处理单个Excel文件，提取数据"""
    try:
        # 读取Excel，全部作为字符串
        try:
            excel_data = pd.read_excel(input_file_path, header=None, dtype=str, engine='openpyxl')
        except Exception:
            excel_data = pd.read_excel(input_file_path, header=None, dtype=str, engine='xlrd')

        # 转为列表
        data_list = []
        for i in range(len(excel_data)):
            row_values = []
            for j in range(len(excel_data.columns)):
                value = excel_data.iloc[i, j]
                row_values.append("" if pd.isna(value) else str(value))
            data_list.append(row_values)

        model = None
        lot_num = None
        start_time = None
        print(" 正在搜索基本信息...")

        # 使用配置的关键词查找表头行
        for i, row in enumerate(data_list):
            row_str = " ".join([str(x) for x in row if x])
            if any(clue in row_str for clue in CONFIG["header_clues"]):
                if i < len(data_list)-1:
                    data_row = data_list[i+1]
                    data_values = [str(x) for x in data_row if str(x)]
                    if len(data_values) >= 2:
                        model = str(data_values[0])
                        lot_num = str(data_values[1])
                        print(f"从数据行提取: Model:{model}, Lot:{lot_num}")
                        break
                break

        # 如果没找到，全局搜索（但不再暴力取前几个，而是查找特定格式）
        if model is None or lot_num is None:
            print(" 使用全局搜索方法...")
            for i, row in enumerate(data_list):
                for j, cell in enumerate(row):
                    cell_str = str(cell)
                    if "Start Time" in cell_str or "启动时间" in cell_str:
                        if i < len(data_list)-1 and j < len(data_list[i+1]):
                            start_time = str(data_list[i+1][j])
                            print(f"找到Start Time: {start_time}")
                    # 简单兜底：如果在某行看到类似编号，暂存
                    if model is None and cell_str and len(cell_str) >= 3 and cell_str not in ["Model", "Lot#"]:
                        # 如果这一行前面有"Model"字样，则取该值
                        if j > 0 and str(row[j-1]) in ["Model", "型号"]:
                            model = cell_str
                        if j > 0 and str(row[j-1]) in ["Lot#", "批号"]:
                            lot_num = cell_str

        # 终极兜底：使用文件名
        file_name = Path(input_file_path).stem
        if model is None:
            model = file_name
            print(f" 警告: Model未找到，使用文件名: {model}")
        if lot_num is None:
            lot_num = file_name
            print(f" 警告: Lot未找到，使用文件名: {lot_num}")

        print(f" 最终提取结果: Model:{model}, Lot:{lot_num}, Start Time:{start_time}")

        # 找到数据区域开始位置（使用配置的关键词）
        data_start_idx = None
        header_row = None
        for i, row in enumerate(data_list):
            row_str = " ".join([str(x) for x in row if x])
            if any(clue in row_str for clue in CONFIG["data_start_clues"]):
                header_row = row
                data_start_idx = i + 1
                break

        if data_start_idx is None:
            print(f" 警告: {Path(input_file_path).name} 无法找到数据区域")
            return None

        # 收集数据行
        data_rows = []
        for i in range(data_start_idx, len(data_list)):
            row = data_list[i]
            if not any([str(x) for x in row]):
                continue
            row_values = [str(x) for x in row]
            if row_values and row_values[0] and any(x in row_values[0] for x in CONFIG["skip_row_clues"]):
                continue
            data_rows.append(row_values)

        if not data_rows:
            print(f" 警告: {Path(input_file_path).name} 没有找到有效的数据行")
            return None

        print(f" 找到 {len(data_rows)} 行数据")

        # 构建DataFrame（保留原始表头）
        max_col_len = max(len(header_row), max(len(r) for r in data_rows))
        fix_header = header_row + [""] * (max_col_len - len(header_row))
        fixed_rows = []
        for r in data_rows:
            new_r = r + [""] * (max_col_len - len(r))
            fixed_rows.append(new_r[:max_col_len])

        df_raw = pd.DataFrame(fixed_rows, columns=fix_header[:max_col_len])

        # 拼接固定信息列
        new_df = df_raw.copy()
        file_path_obj = Path(input_file_path)
        new_df.insert(0, "文件名", str(file_path_obj.name))
        new_df.insert(1, "Model", str(model))
        new_df.insert(2, "Lot#", str(lot_num))
        if start_time:
            new_df.insert(3, "Start Time", str(start_time))

        print(f" 成功处理: {file_path_obj.name} ({len(new_df)} 行数据)")
        return new_df

    except Exception as e:
        print(f" 处理失败 {Path(input_file_path).name}: {e}")
        return None

def merge_all_excel_files(root_folder: str):
    """合并文件夹中所有Excel文件到一个DataFrame"""
    excel_files = find_all_excel_files(root_folder)
    if not excel_files:
        print("❌ 没有找到任何excel文件")
        return None

    all_data = []
    success_count = 0
    fail_count = 0
    print(f"\n{'='*80}")
    print(f"开始批量处理文件，根文件夹: {root_folder}")
    print(f"{'='*80}")

    for i, excel_file in enumerate(excel_files, 1):
        print(f"\n[{i}/{len(excel_files)}] 处理文件: {Path(excel_file).name}")
        result = process_single_excel_file(excel_file, root_folder)
        if result is not None and len(result) > 0:
            all_data.append(result)
            success_count += 1
        else:
            fail_count += 1

    if not all_data:
        print(f"\n❌ 没有成功处理任何文件")
        return None

    print(f"\n✅ 正在合并数据...")
    try:
        merged_df = pd.concat(all_data, ignore_index=True, sort=False)
        print(f"✅ 合并完成! 总文件数: {len(excel_files)} | 成功数: {success_count} | 失败数: {fail_count}")
        return merged_df
    except Exception as e:
        print(f"❌ 合并数据失败: {e}")
        return None

def save_merged_data(merged_df, output_dir=None):
    """保存合并后的数据到CSV（输出目录可自定义）"""
    if output_dir is None:
        output_dir = os.getcwd()  # 默认保存到当前运行目录
    
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)  # 自动创建文件夹
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = f"合并数据_{timestamp}.csv"
    final_path = output_path / output_filename

    # 防止覆盖，加时间戳
    if final_path.exists():
        final_path = output_path / f"合并数据_{timestamp}_副本.csv"

    # 格式化Lot和Model（保持Excel中的文本格式）
    merged_df["Lot#"] = "'" + merged_df["Lot#"].astype(str)
    merged_df["Model"] = "'" + merged_df["Model"].astype(str)
    for col in merged_df.columns:
        merged_df[col] = merged_df[col].astype(str)

    print(f"\n正在保存到: {final_path}")
    merged_df.to_csv(final_path, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_MINIMAL)
    print(f"✅ 已保存合并后的CSV文件 (大小: {final_path.stat().st_size:,} 字节)")
    
    # 预览
    print(f"\n数据预览（前5行）:")
    pd.set_option('display.max_columns', None)
    pd.set_option('display.width', None)
    print(merged_df.head(5))
    return final_path

def main():
    print("=" * 80)
    print("Excel文件批量合并工具 (通用配置版)")
    print("=" * 80)
    print("用法: python 整合excel.py [输入文件夹路径] [输出文件夹路径]")
    print("示例: python 整合excel.py ./data ./output")
    print("=" * 80)

    # 解析命令行参数
    if len(sys.argv) > 1:
        input_path = sys.argv[1]
    else:
        input_path = input("\n请输入要处理的文件夹路径: ").strip()

    if not os.path.exists(input_path):
        print(f"❌ 路径不存在: {input_path}")
        return

    # 输出路径（第二个参数）
    if len(sys.argv) > 2:
        output_dir = sys.argv[2]
    else:
        output_dir = os.path.join(os.getcwd(), "merged_results")  # 默认在当前目录下新建文件夹

    merged_df = merge_all_excel_files(input_path)
    if merged_df is not None:
        save_merged_data(merged_df, output_dir)
        print(f"\n🎉 处理完成！")
    else:
        print("\n❌ 没有数据可保存")

if __name__ == "__main__":
    main()