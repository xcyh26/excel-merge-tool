import pandas as pd
from pathlib import Path
import os
import sys
import csv
from datetime import datetime

def find_all_excel_files(root_folder: str):
    """递归查找所有Excel文件"""
    excel_files = []
    root_path = Path(root_folder)
    for file_path in root_path.rglob("*"):
        if file_path.is_file() and file_path.suffix.lower() in ['.xlsx', '.xls']:
            excel_files.append(str(file_path))
    return excel_files

def read_excel_safe(file_path):
    """安全读取Excel，自动选择引擎，只读第一个sheet，第一行为列名"""
    try:
        # 尝试用openpyxl读取
        df = pd.read_excel(file_path, engine='openpyxl', dtype=str)
        return df
    except Exception as e1:
        try:
            # 尝试用xlrd读取
            df = pd.read_excel(file_path, engine='xlrd', dtype=str)
            return df
        except Exception as e2:
            print(f"  ❌ 读取失败: {e2}")
            return None

def merge_all_excel_files_universal(root_folder: str):
    """通用合并：所有文件的第一行为列名，按列名自动对齐合并"""
    excel_files = find_all_excel_files(root_folder)
    if not excel_files:
        print("❌ 没有找到任何excel文件")
        return None

    all_dfs = []
    success_count = 0
    fail_count = 0

    print(f"找到 {len(excel_files)} 个Excel文件，开始处理...\n")

    for idx, file_path in enumerate(excel_files, 1):
        file_name = Path(file_path).name
        print(f"[{idx}/{len(excel_files)}] 读取: {file_name}")
        
        df = read_excel_safe(file_path)
        if df is None:
            fail_count += 1
            continue
        
        # 空DataFrame则跳过
        if df.empty:
            print(f"  ⚠️ 文件为空，跳过")
            fail_count += 1
            continue
        
        # 记录来源文件名（便于追溯）
        df.insert(0, "来源文件", file_name)
        all_dfs.append(df)
        success_count += 1
        print(f"  ✅ 读取成功，共 {len(df)} 行数据")

    if not all_dfs:
        print("\n❌ 没有成功读取任何文件")
        return None

    print(f"\n正在合并 {len(all_dfs)} 个DataFrame...")
    try:
        # 按列名自动对齐（不同文件列名不同则分列），缺失值填为空字符串
        merged_df = pd.concat(all_dfs, ignore_index=True, sort=False)
        # 将所有列转换为字符串，防止数字格式问题
        merged_df = merged_df.astype(str)
        print(f"✅ 合并完成！总行数: {len(merged_df)}")
        print(f"   成功文件: {success_count}，失败文件: {fail_count}")
        return merged_df
    except Exception as e:
        print(f"❌ 合并失败: {e}")
        return None

def save_merged_data(merged_df, output_dir=None):
    """保存为CSV，默认保存到当前目录下的 merged_results 文件夹"""
    if output_dir is None:
        output_dir = os.path.join(os.getcwd(), "merged_results")
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"合并结果_通用_{timestamp}.csv"
    final_path = output_path / filename

    merged_df.to_csv(final_path, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_MINIMAL)
    print(f"\n✅ 已保存至: {final_path}")
    print(f"   文件大小: {final_path.stat().st_size:,} 字节")
    return final_path

def main():
    print("=" * 80)
    print("通用Excel合并工具（按表头合并）")
    print("=" * 80)
    print("使用前提：所有Excel的列名（第一行）必须完全一致")
    print("=" * 80)

    if len(sys.argv) > 1:
        input_path = sys.argv[1]
    else:
        input_path = input("请输入要处理的文件夹路径: ").strip()

    if not os.path.exists(input_path):
        print(f"❌ 路径不存在: {input_path}")
        return

    merged_df = merge_all_excel_files_universal(input_path)
    if merged_df is not None:
        save_merged_data(merged_df)
        print("\n🎉 处理完成！")
    else:
        print("\n❌ 没有数据可保存")

if __name__ == "__main__":
    main()