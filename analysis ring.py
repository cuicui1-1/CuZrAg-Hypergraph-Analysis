

import os
import re
import glob
import networkx as nx
import pandas as pd
from collections import Counter


def extract_step_from_filename(filename):

    pattern = r'cluster_step_(\d+)\.graphml'
    match = re.search(pattern, filename)
    if match:
        return int(match.group(1))
    return None


def analyze_cycles_in_graph(G, graph_name):

    if G.is_directed():
        G = G.to_undirected()

    try:
        cycles = nx.cycle_basis(G)
    except Exception as e:
        print(f"  环计算失败: {e}")
        return pd.DataFrame(columns=['Cycle_ID', 'Cycle_Length', 'Atom_IDs']), set()

    if not cycles:
        return pd.DataFrame(columns=['Cycle_ID', 'Cycle_Length', 'Atom_IDs']), set()

    records = []
    nodes_in_cycles = set()
    for idx, cycle in enumerate(cycles, 1):
        length = len(cycle)
        atom_ids = ','.join(map(str, sorted(cycle)))
        records.append({
            'Cycle_ID': idx,
            'Cycle_Length': length,
            'Atom_IDs': atom_ids
        })
        nodes_in_cycles.update(cycle)
    df = pd.DataFrame(records)
    return df, nodes_in_cycles


def analyze_component(input_dir, output_excel):

    pattern = os.path.join(input_dir, "cluster_step_*.graphml")
    graphml_files = glob.glob(pattern)


    # 按步数排序
    file_step_pairs = []
    for fp in graphml_files:
        fname = os.path.basename(fp)
        step = extract_step_from_filename(fname)

        file_step_pairs.append((step, fp))
    file_step_pairs.sort(key=lambda x: x[0])



    cycle_dfs = []          # 元素为 (sheet_name, df)
    summary_records = []    # 汇总统计

    for step, file_path in file_step_pairs:
        file_name = os.path.basename(file_path)

        try:
            G = nx.read_graphml(file_path)
        except Exception as e:

            continue

        total_nodes = G.number_of_nodes()
        print(f"  节点总数: {total_nodes}")

        df_cycles, nodes_in_cycles = analyze_cycles_in_graph(G, file_name)
        nodes_in_cycles_count = len(nodes_in_cycles)
        percent_nodes_in_cycles = (nodes_in_cycles_count / total_nodes * 100) if total_nodes > 0 else 0


        sheet_name = f"Step_{step}"[:31]
        cycle_dfs.append((sheet_name, df_cycles))


        if df_cycles.empty:
            total_cycles = 0
            lengths = []
            cycles_by_len = {}
            min_len = max_len = avg_len = None
        else:
            total_cycles = len(df_cycles)
            lengths = df_cycles['Cycle_Length'].tolist()
            cycles_by_len = Counter(lengths)
            min_len = min(lengths)
            max_len = max(lengths)
            avg_len = round(sum(lengths) / total_cycles, 2)

        record = {
            'step': step,
            'file': file_name,
            'total_nodes': total_nodes,
            'nodes_in_cycles': nodes_in_cycles_count,
            'percent_nodes_in_cycles': round(percent_nodes_in_cycles, 2),
            'total_cycles': total_cycles,
            'min_cycle_length': min_len,
            'max_cycle_length': max_len,
            'avg_cycle_length': avg_len,
        }
        for length, count in cycles_by_len.items():
            record[f'len{length}_count'] = count

        summary_records.append(record)
        print(f"  环数量: {total_cycles}, 参与环节点: {nodes_in_cycles_count} ({percent_nodes_in_cycles:.2f}%)")
        if cycles_by_len:
            print(f"  环长分布: {dict(cycles_by_len)}")



    df_summary = pd.DataFrame(summary_records)
    df_summary = df_summary.sort_values('step').reset_index(drop=True)


    len_cols = [col for col in df_summary.columns if col.startswith('len') and col.endswith('_count')]
    if len_cols:
        df_summary[len_cols] = df_summary[len_cols].fillna(0).astype(int)

    base_cols = ['step', 'file', 'total_nodes', 'nodes_in_cycles', 'percent_nodes_in_cycles',
                 'total_cycles', 'min_cycle_length', 'max_cycle_length', 'avg_cycle_length']
    other_cols = [col for col in df_summary.columns if col not in base_cols]
    df_summary = df_summary[base_cols + other_cols]

    print(f"\n正在写入 Excel 文件: {output_excel}")
    with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
        for sheet_name, df in cycle_dfs:
            df.to_excel(writer, sheet_name=sheet_name, index=False)
        df_summary.to_excel(writer, sheet_name='summary', index=False)

    print(f"分析完成！结果已保存至: {output_excel}")


def main_batch_analysis(parent_input_dir, output_root_dir):

    if not os.path.isdir(parent_input_dir):
        print(f"错误：输入目录不存在 {parent_input_dir}")
        return

    os.makedirs(output_root_dir, exist_ok=True)

    # 获取所有子文件夹（排除非目录）
    subdirs = [d for d in os.listdir(parent_input_dir)
               if os.path.isdir(os.path.join(parent_input_dir, d))]
    if not subdirs:
        print(f"在 {parent_input_dir} 中没有找到子文件夹。")
        return

    print(f"找到 {len(subdirs)} 个成分文件夹：{subdirs}")

    for sub in subdirs:
        input_dir = os.path.join(parent_input_dir, sub)
        output_excel = os.path.join(output_root_dir, f"{sub}_cycle_analysis.xlsx")
        print(f"\n{'='*50}")
        print(f"正在处理成分: {sub}")
        print(f"输入目录: {input_dir}")
        print(f"输出文件: {output_excel}")
        analyze_component(input_dir, output_excel)

    print(f"\n所有成分处理完成！结果保存在: {output_root_dir}")


if __name__ == "__main__":

    cg_graph_root = r"C:\Users\"

    output_root = r"C:\Users\"

    main_batch_analysis(cg_graph_root, output_root)