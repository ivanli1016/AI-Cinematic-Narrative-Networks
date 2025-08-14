#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Created on Sun Jun  1 00:34:26 2025

@author: liyifan
"""

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Created on 2025-06-xx

批量处理“角色标注”文件夹中的所有 Excel，计算机器人角色的 SNA 指标，
并将结果写入桌面 sna_data.xlsx，同时生成每部电影的可视化 PNG 保存在桌面“可视化”文件夹中。
"""

import os
import pandas as pd
from collections import defaultdict
import networkx as nx
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from matplotlib.font_manager import FontProperties, fontManager
import numpy as np

# -----------------------------------------------------
# 全局配置
# -----------------------------------------------------
# 角色标注文件夹路径（存放多个 Excel）
ANNOTATION_DIR = "/Users/liyifan/Desktop/角色标注"
# 电影映射表路径（第一列: 编号，第二列: 电影名）
MAPPING_PATH = "/Users/liyifan/Desktop/ai_research_dic.xlsx"
# 输出 SNA 数据 Excel 路径
OUTPUT_SNA_PATH = "/Users/liyifan/Desktop/sna_data.xlsx"
# 可视化输出文件夹路径
VIS_DIR = "/Users/liyifan/Desktop/可视化"
os.makedirs(VIS_DIR, exist_ok=True)

# 加载电影编号→电影名映射表
try:
    map_df = pd.read_excel(MAPPING_PATH)
except FileNotFoundError:
    print(f"映射表未找到: {MAPPING_PATH}")
    map_df = pd.DataFrame(columns=["编号", "电影名"])

# 构造一个字典： { "tt0062622": "2001太空漫游", ... }
mapping = {str(row.iloc[0]): row.iloc[1] for _, row in map_df.iterrows()}

# 加载指定字体
FONT_PATH = "/Users/liyifan/Library/Fonts/方正清刻本悦宋简体.ttf"
font_prop = FontProperties(fname=FONT_PATH)
fontManager.addfont(FONT_PATH)
plt.rcParams['font.family'] = font_prop.get_name()
plt.rcParams['axes.unicode_minus'] = False

# 时间码转换函数
def time_to_seconds(time_str):
    h, m, rest = time_str.split(':')
    s, ms = rest.split(',')
    return int(h) * 3600 + int(m) * 60 + int(s)

# SNA 指标计算函数（输入 DataFrame，返回字典形式的各项指标）
def compute_sna(df):
    # 2. 定义 时间窗口 和 对应基础权重
    window_sizes = [30, 60, 90, 120]
    window_weights = [1.0, 0.7, 0.4, 0.2]

    # 3. 遍历所有台词，累加 “A→B” 边权（有向，加权次数）
    weight_dict = defaultdict(float)
    for idx, row in df.iterrows():
        A = row['character']
        t = row['start_seconds']
        for w, w_weight in zip(window_sizes, window_weights):
            candidates = df[
                (df['start_seconds'] >= t - w) &
                (df['start_seconds'] <= t + w) &
                (df.index != idx)
            ]
            raw_roles = candidates['character'].dropna().unique().tolist()
            listeners = [r for r in raw_roles if r != A]
            if listeners:
                for B in listeners:
                    weight_dict[(A, B)] += w_weight
                break

    # 4. 构建所有角色列表
    all_roles = sorted(df['character'].dropna().unique().tolist())

    # 6. 构建 NetworkX 有向图
    G = nx.DiGraph()
    G.add_nodes_from(all_roles)
    for (A, B), w in weight_dict.items():
        G.add_edge(A, B, weight=w)

    # 7. 计算网络指标
    # 7.1 入度和出度（加权）
    in_deg = dict(G.in_degree(weight='weight'))
    out_deg = dict(G.out_degree(weight='weight'))
    avg_in_degree = sum(in_deg.values()) / len(in_deg) if in_deg else 0.0
    avg_out_degree = sum(out_deg.values()) / len(out_deg) if out_deg else 0.0

    # 7.2 总度数 = 入度 + 出度
    degree = {node: in_deg.get(node, 0) + out_deg.get(node, 0) for node in all_roles}
    avg_degree = sum(degree.values()) / len(degree) if degree else 0.0

    # 7.3 Betweenness 中介中心性
    betweenness = nx.betweenness_centrality(G, weight='weight', normalized=True)
    avg_betweenness = sum(betweenness.values()) / len(betweenness) if betweenness else 0.0

    # 7.4 Closeness 接近中心性
    closeness = nx.closeness_centrality(G)
    avg_closeness = sum(closeness.values()) / len(closeness) if closeness else 0.0

    # 7.5 Eigenvector 特征向量中心性
    try:
        eigen_centrality = nx.eigenvector_centrality_numpy(G, weight='weight')
    except (nx.NetworkXException, nx.PowerIterationFailedConvergence):
        eigen_centrality = nx.eigenvector_centrality_numpy(G.to_undirected(), weight='weight')
    avg_eigen = sum(eigen_centrality.values()) / len(eigen_centrality) if eigen_centrality else 0.0

    # 7.6 PageRank
    page_rank = nx.pagerank(G, weight='weight')
    avg_pagerank = sum(page_rank.values()) / len(page_rank) if page_rank else 0.0

    # 7.7 Reciprocity（节点级 & 全局 & 加权）
    reciprocity_node = {}
    for node in all_roles:
        try:
            reciprocity_node[node] = nx.reciprocity(G, node)
        except nx.NetworkXError:
            # 对于孤立节点，reciprocity 不定义，置为 None
            reciprocity_node[node] = None
    valid_rec = [v for v in reciprocity_node.values() if v is not None]
    avg_reciprocity = sum(valid_rec) / len(valid_rec) if valid_rec else 0.0
    global_reciprocity = nx.reciprocity(G)

    weighted_reciprocity = {}
    for A in all_roles:
        total_out = sum(weight_dict.get((A, B), 0.0) for B in all_roles)
        if total_out == 0:
            weighted_reciprocity[A] = 0.0
        else:
            mutual_sum = 0.0
            for B in all_roles:
                w_ab = weight_dict.get((A, B), 0.0)
                w_ba = weight_dict.get((B, A), 0.0)
                mutual_sum += min(w_ab, w_ba)
            weighted_reciprocity[A] = mutual_sum / total_out
    avg_weighted_reciprocity = (
        sum(weighted_reciprocity.values()) / len(weighted_reciprocity)
        if weighted_reciprocity else 0.0
    )

    # 7.8 K-shell (基于无向图)
    core_numbers = nx.core_number(G.to_undirected())
    max_core = max(core_numbers.values()) if core_numbers else 0
    avg_k_shell = sum(core_numbers.values()) / len(core_numbers) if core_numbers else 0.0

    # 7.9 Clustering Coefficient （基于无向图节点级和平均值）
    undirected_G = G.to_undirected()
    clustering_node = nx.clustering(undirected_G, weight='weight')
    avg_clustering = nx.average_clustering(undirected_G, weight='weight')

    return {
        "G": G,
        "weight_dict": weight_dict,
        "all_roles": all_roles,
        "in_deg": in_deg,
        "out_deg": out_deg,
        "avg_in_degree": avg_in_degree,
        "avg_out_degree": avg_out_degree,
        "degree": degree,
        "avg_degree": avg_degree,
        "betweenness": betweenness,
        "avg_betweenness": avg_betweenness,
        "closeness": closeness,
        "avg_closeness": avg_closeness,
        "eigen_centrality": eigen_centrality,
        "avg_eigen": avg_eigen,
        "page_rank": page_rank,
        "avg_pagerank": avg_pagerank,
        "reciprocity_node": reciprocity_node,
        "avg_reciprocity": avg_reciprocity,
        "global_reciprocity": global_reciprocity,
        "weighted_reciprocity": weighted_reciprocity,
        "avg_weighted_reciprocity": avg_weighted_reciprocity,
        "core_numbers": core_numbers,
        "max_core": max_core,
        "avg_k_shell": avg_k_shell,
        "clustering_node": clustering_node,
        "avg_clustering": avg_clustering,
    }

# 可视化函数
def visualize_movie(G, weight_dict, all_roles, degree, focus_roles, movie_title, output_path):
    # —— 使用对数缩放参数
    NODE_SCALE = 100      # 可调整：300、200、100 等
    EDGE_SCALE = 1        # 可调整：2、1.5、1 等
    ARROW_SCALE = 2       # 可调整：10、8、6 等

    # 计算 node_size 和 edge_widths
    node_sizes = {node: np.log2(degree.get(node, 0) + 1) * 3 * NODE_SCALE for node in all_roles}
    edge_widths = { (u, v): np.log2(w + 1) * EDGE_SCALE for (u, v), w in weight_dict.items() }
    arrow_sizes = { (u, v): np.log2(w + 1) * ARROW_SCALE for (u, v), w in weight_dict.items() }

    pos = nx.spring_layout(G, k=0.5, iterations=200, seed=42)
    plt.figure(figsize=(14, 12))

    non_focus = [n for n in all_roles if n not in focus_roles]
    focus_set = set(focus_roles)

    # 绘制非机器人节点
    nx.draw_networkx_nodes(
        G, pos,
        nodelist=non_focus,
        node_size=[node_sizes[n] for n in non_focus],
        node_color='black',
        node_shape='o',
        alpha=0.7
    )
    nx.draw_networkx_labels(
        G, pos,
        labels={n: n for n in non_focus},
        font_family=font_prop.get_name(),
        font_size=8,
        font_color='lightgray'
    )

    # 绘制机器人节点
    nx.draw_networkx_nodes(
        G, pos,
        nodelist=focus_roles,
        node_size=[node_sizes[n] for n in focus_roles],
        node_color='darkblue',
        node_shape='o',
        alpha=0.9
    )
    nx.draw_networkx_labels(
        G, pos,
        labels={n: n for n in focus_roles},
        font_family=font_prop.get_name(),
        font_size=10,
        font_color='orange'
    )

    # 绘制权重大于 3 的边，使用对数缩放后的宽度和箭头大小
    edges_to_draw = [(u, v) for (u, v), w in weight_dict.items() if w > 3.0]
    handled_pairs = set()
    for u, v in edges_to_draw:
        pair_key = tuple(sorted((u, v)))
        if pair_key in handled_pairs:
            continue
        if (v, u) in weight_dict and weight_dict[(v, u)] > 3.0:
            handled_pairs.add(pair_key)
            # A→B
            nx.draw_networkx_edges(
                G, pos,
                edgelist=[(u, v)],
                arrowstyle='->',
                arrowsize=arrow_sizes[(u, v)],
                edge_color='gray',
                width=edge_widths[(u, v)],
                alpha=0.6,
                connectionstyle='arc3,rad=0.5',
                min_source_margin=15,
                min_target_margin=15
            )
            # B→A
            nx.draw_networkx_edges(
                G, pos,
                edgelist=[(v, u)],
                arrowstyle='->',
                arrowsize=arrow_sizes[(v, u)],
                edge_color='gray',
                width=edge_widths[(v, u)],
                alpha=0.6,
                connectionstyle='arc3,rad=0.5',
                min_source_margin=15,
                min_target_margin=15
            )
        else:
            # 单向
            nx.draw_networkx_edges(
                G, pos,
                edgelist=[(u, v)],
                arrowstyle='->',
                arrowsize=arrow_sizes[(u, v)],
                edge_color='gray',
                width=edge_widths[(u, v)],
                alpha=0.6,
                connectionstyle='arc3,rad=0.5',
                min_source_margin=15,
                min_target_margin=15
            )

    # 图例
    legend_elements = [
        Line2D([0], [0], marker='s', color='w', label='机器人角色',
               markerfacecolor='darkblue', markersize=10),
        Line2D([0], [0], marker='o', color='w', label='非机器人角色',
               markerfacecolor='black', markersize=8)
    ]
    plt.legend(handles=legend_elements, loc='upper right',
               ncol=2, fontsize=12, title="节点类型", title_fontproperties=font_prop)

    plt.axis('off')
    plt.title(movie_title, fontfamily=font_prop.get_name(), fontsize=18, color='navy')

    plt.text(0.5, -0.06,
             "仅绘制权重大于 3 的边；所有边均以弧线呈现：\n"
             "若两点仅单向连线，则同侧弧；若双向连线则对称两侧弧",
             fontproperties=font_prop, fontsize=10,
             ha='center', va='top', transform=plt.gca().transAxes)

    plt.savefig(output_path, format='png', dpi=300, bbox_inches='tight')
    plt.close()

# -----------------------------------------------------
# 主流程：遍历所有 Excel 文件
# -----------------------------------------------------
sna_records = []  # 存储所有电影中机器人角色的 SNA 结果

for filename in os.listdir(ANNOTATION_DIR):
    if not filename.endswith(".xlsx"):
        continue

    # 假设文件名格式为 "tt0062622_with_characters_full_with_cast.xlsx" 或 "tt0062622.xlsx"
    movie_id = os.path.splitext(filename)[0]
    movie_id_clean = movie_id.split("_")[0]  # 提取前缀 ID

    # 读取当前电影的标注 Excel
    path = os.path.join(ANNOTATION_DIR, filename)
    try:
        df_movie = pd.read_excel(path)
    except Exception as e:
        print(f"无法读取文件 {filename}：{e}")
        continue

    # 过滤 confidence_level < 5
    df_movie = df_movie[df_movie['confidence_level'] >= 5].reset_index(drop=True)
    if df_movie.empty:
        continue

    # 提取开始时间
    df_movie['start_time'] = df_movie['time'].apply(lambda x: x.split(' --> ')[0])
    df_movie['start_seconds'] = df_movie['start_time'].apply(time_to_seconds)

    # 计算 SNA
    sna = compute_sna(df_movie)
    G = sna["G"]
    weight_dict = sna["weight_dict"]
    all_roles = sna["all_roles"]
    in_deg = sna["in_deg"]
    out_deg = sna["out_deg"]
    degree = sna["degree"]
    betweenness = sna["betweenness"]
    closeness = sna["closeness"]
    eigen_centrality = sna["eigen_centrality"]
    page_rank = sna["page_rank"]
    reciprocity_node = sna["reciprocity_node"]
    avg_reciprocity = sna["avg_reciprocity"]
    global_reciprocity = sna["global_reciprocity"]
    weighted_reciprocity = sna["weighted_reciprocity"]
    avg_weighted_reciprocity = sna["avg_weighted_reciprocity"]
    core_numbers = sna["core_numbers"]
    avg_k_shell = sna["avg_k_shell"]
    max_core = sna["max_core"]
    clustering_node = sna["clustering_node"]
    avg_clustering = sna["avg_clustering"]

    # 找出机器人角色列表
    focus_roles = df_movie[df_movie['focus'] == 1]['character'].dropna().unique().tolist()

    # 读取电影名
    movie_name = mapping.get(movie_id_clean, None)
    if movie_name:
        movie_title = f"{movie_name} 角色网络"
    else:
        movie_title = f"{movie_id_clean} 角色网络"

    # 可视化输出路径
    vis_output = os.path.join(VIS_DIR, f"{movie_id_clean}_角色网络.png")
    visualize_movie(
        G, weight_dict, all_roles, degree,
        focus_roles, movie_title, vis_output
    )

    # 对每个机器人角色记录 SNA 数据
    for role in focus_roles:
        record = {
            "电影名": movie_name or movie_id_clean,
            "机器人角色": role,
            "in_degree": f"in_degree({role}) = {in_deg.get(role, 0):.4f} ; 平均值: {sna['avg_in_degree']:.4f}",
            "out_degree": f"out_degree({role}) = {out_deg.get(role, 0):.4f} ; 平均值: {sna['avg_out_degree']:.4f}",
            "degree": f"degree({role}) = {degree.get(role, 0):.4f} ; 平均值: {sna['avg_degree']:.4f}",
            "betweenness": f"betweenness({role}) = {betweenness.get(role, 0):.6f} ; 平均值: {sna['avg_betweenness']:.6f}",
            "closeness": f"closeness({role}) = {closeness.get(role, 0):.6f} ; 平均值: {sna['avg_closeness']:.6f}",
            "eigen_centrality": f"eigen_centrality({role}) = {eigen_centrality.get(role, 0):.6f} ; 平均值: {sna['avg_eigen']:.6f}",
            "page_rank": f"page_rank({role}) = {page_rank.get(role, 0):.6f} ; 平均值: {sna['avg_pagerank']:.6f}",
            "reciprocity(orig)": (
                f"reciprocity(orig)({role}) = "
                f"{reciprocity_node.get(role, 'NA')} ; 平均值: {avg_reciprocity:.6f} ; 全局: {global_reciprocity:.6f}"
            ),
            "reciprocity(weighted)": (
                f"reciprocity(weighted)({role}) = "
                f"{weighted_reciprocity.get(role, 0):.6f} ; 平均值: {avg_weighted_reciprocity:.6f}"
            ),
            "k-shell": (
                f"k-shell({role}) = {core_numbers.get(role, 0)} ; "
                f"平均值: {avg_k_shell:.4f} ; 全局: {max_core}"
            ),
            "clustering_coefficient": (
                f"clustering_coefficient({role}) = {clustering_node.get(role, 0):.6f} ; 平均值: {avg_clustering:.6f}"
            )
        }
        sna_records.append(record)
        print(f"完成: {role} 的 SNA 数据")

# 将所有记录写入 Excel
if sna_records:
    sna_df = pd.DataFrame(sna_records)
    sna_df.to_excel(OUTPUT_SNA_PATH, index=False)
    print(f"\n所有电影的 SNA 数据已保存至: {OUTPUT_SNA_PATH}")
else:
    print("未找到任何 focus=1 的角色或未生成记录。")
