#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Created on 2025-06-01

@author: liyifan
"""

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from matplotlib.font_manager import FontProperties, fontManager

# -----------------------------------------------------
# 全局配置
# -----------------------------------------------------
# 角色标注文件夹路径（存放多个 Excel）
ANNOTATION_DIR = "/Users/liyifan/Desktop/角色标注"

# 电影映射表路径（第一列: 编号，第二列: 电影名）
MAPPING_PATH = "/Users/liyifan/Desktop/ai_research_dic.xlsx"

# 输出所有电影机器人角色最终分数的 Excel 路径
OUTPUT_ALL_ROBOTS_EXCEL = "/Users/liyifan/Desktop/all_movies_robot_scores.xlsx"

# 可视化输出文件夹路径
VIS_DIR = "/Users/liyifan/Desktop/叙事得分可视化"
os.makedirs(VIS_DIR, exist_ok=True)

# “明细”Excel所在文件夹路径
DETAIL_DIR = "/Users/liyifan/Desktop/叙事得分明细"
os.makedirs(DETAIL_DIR, exist_ok=True)

# 加载电影编号→电影名映射表
try:
    map_df = pd.read_excel(MAPPING_PATH, sheet_name="Sheet2")
except FileNotFoundError:
    print(f"映射表未找到: {MAPPING_PATH}")
    map_df = pd.DataFrame(columns=["编号", "电影名"])

# 构造一个字典： { "tt0062622": "2001太空漫游", ... }
mapping = {str(row.iloc[0]): row.iloc[1] for _, row in map_df.iterrows()}

# 加载指定字体（可根据需求更改）
FONT_PATH = "/Users/liyifan/Library/Fonts/方正清刻本悦宋简体.ttf"
font_prop = FontProperties(fname=FONT_PATH)
fontManager.addfont(FONT_PATH)
plt.rcParams['font.family'] = font_prop.get_name()
plt.rcParams['axes.unicode_minus'] = False

# 时间码转换函数
def time_to_seconds(time_str):
    try:
        h, m, rest = time_str.split(':')
        s, ms = rest.split(',')
        return int(h) * 3600 + int(m) * 60 + int(s)
    except Exception:
        return 0

# -----------------------------------------------------
# 结果列表（存放所有电影机器人角色的最终分数及统计指标）
# -----------------------------------------------------
all_robot_records = []

# -----------------------------------------------------
# 遍历所有 Excel 文件
# -----------------------------------------------------
for filename in os.listdir(ANNOTATION_DIR):
    if not filename.endswith(".xlsx"):
        continue

    # 提取 movie_id
    movie_id = os.path.splitext(filename)[0]
    movie_id_clean = movie_id.split("_")[0]

    # 读取当前电影的标注 Excel
    path = os.path.join(ANNOTATION_DIR, filename)
    try:
        df = pd.read_excel(path)
    except Exception as e:
        print(f"无法读取文件 {filename}：{e}")
        continue

    # 过滤 confidence_level < 5
    if 'confidence_level' in df.columns:
        df = df[df['confidence_level'] >= 5].reset_index(drop=True)
    if df.empty:
        continue

    # 提取开始时间并转换为秒数
    df['start_time'] = df['time'].apply(lambda x: x.split(' --> ')[0])
    df['start_seconds'] = df['start_time'].apply(time_to_seconds)

    # 推测听众（基于滑窗）
    window_sizes = [30, 60, 90, 120]
    listeners_list = []
    for idx, row in df.iterrows():
        A = row['character']
        t = row['start_seconds']
        listeners = []
        for w in window_sizes:
            candidates = df[
                (df['start_seconds'] >= t - w) &
                (df['start_seconds'] <= t + w) &
                (df.index != idx)
            ]
            raw_roles = candidates['character'].dropna().unique().tolist()
            current_listeners = [r for r in raw_roles if r != A]
            if current_listeners:
                listeners = current_listeners
                break
        listeners_list.append(listeners)
    df['listeners'] = listeners_list

    # 构建角色列表
    all_roles = sorted(df['character'].dropna().unique().tolist())
    n_lines = df.shape[0]

    # 初始化 DataFrame 和累积分数字典（从 1 开始）
    speaking_df = pd.DataFrame(0.0, index=all_roles, columns=range(n_lines))
    spoken_df = pd.DataFrame(0.0, index=all_roles, columns=range(n_lines))
    C_out = {role: 1.0 for role in all_roles}
    C_in = {role: 1.0 for role in all_roles}

    # λ 和 α 
    LAMBDA = 0.02
    ALPHA = 1.0

    # 逐行计算累积分数
    for t in range(n_lines):
        speaker = df.at[t, 'character']
        recipients = df.at[t, 'listeners']

        if recipients:
            mean_out_prev = np.mean([C_out[j] for j in recipients if j in C_out])
        else:
            mean_out_prev = 0.0

        prev_out = C_out[speaker]
        C_out[speaker] += ALPHA + LAMBDA * mean_out_prev

        for j in recipients:
            if j in C_in:
                C_in[j] += LAMBDA * prev_out

        for role in all_roles:
            speaking_df.at[role, t] = C_out[role]
            spoken_df.at[role, t] = C_in[role]

    # 计算归一化占比
    speaking_norm_df = speaking_df.copy()
    spoken_norm_df = spoken_df.copy()
    for t in range(n_lines):
        col_sum_out = speaking_df.iloc[:, t].sum()
        col_sum_in = spoken_df.iloc[:, t].sum()
        if col_sum_out > 0:
            speaking_norm_df.iloc[:, t] = speaking_df.iloc[:, t] / col_sum_out
        else:
            speaking_norm_df.iloc[:, t] = 0.0
        if col_sum_in > 0:
            spoken_norm_df.iloc[:, t] = spoken_df.iloc[:, t] / col_sum_in
        else:
            spoken_norm_df.iloc[:, t] = 0.0

    # 获取电影名
    movie_name = mapping.get(movie_id_clean, movie_id_clean)

    # -----------------------------------------------------
    # 保存“叙事得分明细”到单部电影的 Excel（四个 Sheet）
    # -----------------------------------------------------
    detail_filepath = os.path.join(DETAIL_DIR, f"{movie_name}_scores_detail.xlsx")
    with pd.ExcelWriter(detail_filepath) as writer:
        speaking_df.to_excel(writer, sheet_name='speaking_raw')
        spoken_df.to_excel(writer, sheet_name='spoken_to_raw')
        speaking_norm_df.to_excel(writer, sheet_name='speaking_norm')
        spoken_norm_df.to_excel(writer, sheet_name='spoken_to_norm')
    print(f"已保存电影“{movie_name}”的得分明细至: {detail_filepath}")

    # 找出机器人角色列表（focus 列=1）
    focus_roles = df[df['focus'] == 1]['character'].dropna().unique().tolist()
    if not focus_roles:
        continue

    # -----------------------------------------------------
    # 计算机器人角色的最终分数及统计指标
    # -----------------------------------------------------
    for role in focus_roles:
        raw_speaking_final = speaking_df.at[role, n_lines - 1]
        raw_spoken_final = spoken_df.at[role, n_lines - 1]
        norm_speaking_final = speaking_norm_df.at[role, n_lines - 1]
        norm_spoken_final = spoken_norm_df.at[role, n_lines - 1]

        # 额外统计：均值、最大、最小、极差、标准差
        spk_vals = speaking_norm_df.loc[role].values
        spo_vals = spoken_norm_df.loc[role].values

        mean_speaking_norm = spk_vals.mean()
        max_speaking_norm = spk_vals.max()
        min_speaking_norm = spk_vals.min()
        range_speaking_norm = max_speaking_norm - min_speaking_norm
        std_speaking_norm = spk_vals.std()

        mean_spoken_norm = spo_vals.mean()
        max_spoken_norm = spo_vals.max()
        min_spoken_norm = spo_vals.min()
        range_spoken_norm = max_spoken_norm - min_spoken_norm
        std_spoken_norm = spo_vals.std()

        all_robot_records.append({
            "电影名": movie_name,
            "机器人角色": role,
            "final_speaking_raw": raw_speaking_final,
            "final_spoken_raw": raw_spoken_final,
            "final_speaking_norm": norm_speaking_final,
            "final_spoken_norm": norm_spoken_final,
            "mean_speaking_norm": mean_speaking_norm,
            "max_speaking_norm": max_speaking_norm,
            "min_speaking_norm": min_speaking_norm,
            "range_speaking_norm": range_speaking_norm,
            "std_speaking_norm": std_speaking_norm,
            "mean_spoken_norm": mean_spoken_norm,
            "max_spoken_norm": max_spoken_norm,
            "min_spoken_norm": min_spoken_norm,
            "range_spoken_norm": range_spoken_norm,
            "std_spoken_norm": std_spoken_norm
        })

    # -----------------------------------------------------
    # 可视化：绘制归一化后的折线图并添加标签（只标注最高一名机器人）
    # -----------------------------------------------------
    non_focus_roles = [r for r in all_roles if r not in focus_roles]

    # Speaking 占比折线图
    plt.figure(figsize=(12, 6))
    for role in all_roles:
        color = 'blue' if role in focus_roles else 'black'
        lw = 1.5 if role in focus_roles else 1
        alpha = 0.9 if role in focus_roles else 0.6
        plt.plot(range(n_lines), speaking_norm_df.loc[role],
                 color=color, linewidth=lw, alpha=alpha)

    plt.title(f"{movie_name} Speaking Score (Normalized, λ = 0.02)", fontsize=16)
    plt.xlabel("Sequence", fontsize=12)
    plt.ylabel("Normalized Speaking Score", fontsize=12)

    # 找出 speaking_norm 最高的机器人
    top_speaking = []
    if focus_roles:
        last_vals = speaking_norm_df.loc[focus_roles, n_lines - 1]
        top_speaking = [last_vals.sort_values(ascending=False).index[0]]

    # 在曲线末端标注这一个机器人
    x_pos = n_lines - 1 + 5
    for role in top_speaking:
        y_pos = speaking_norm_df.at[role, n_lines - 1]
        y_pos_adj = max(y_pos, 0)
        plt.text(x_pos, y_pos_adj, role,
                 fontproperties=font_prop, fontsize=10, color='blue', va='center')

    legend_elements = [
        Line2D([0], [0], color='blue', lw=2, label='机器人角色'),
        Line2D([0], [0], color='black', lw=2, label='其他角色')
    ]
    plt.legend(handles=legend_elements, loc='upper left', fontsize=10)
    plt.tight_layout()
    speaking_plot_path = os.path.join(VIS_DIR, f"{movie_name}_speaking_norm.png")
    plt.savefig(speaking_plot_path, dpi=300)
    plt.close()
    print(f"Saved speaking plot: {speaking_plot_path}")

    # Spoken-to 占比折线图
    plt.figure(figsize=(12, 6))
    for role in all_roles:
        color = 'blue' if role in focus_roles else 'black'
        lw = 1.5 if role in focus_roles else 1
        alpha = 0.9 if role in focus_roles else 0.6
        plt.plot(range(n_lines), spoken_norm_df.loc[role],
                 color=color, linewidth=lw, alpha=alpha)

    plt.title(f"{movie_name} Spoken-to Score (Normalized, λ = 0.02)", fontsize=16)
    plt.xlabel("Sequence", fontsize=12)
    plt.ylabel("Normalized Spoken-to Score", fontsize=12)

    # 找出 spoken_norm 最高的机器人
    top_spoken = []
    if focus_roles:
        last_vals_in = spoken_norm_df.loc[focus_roles, n_lines - 1]
        top_spoken = [last_vals_in.sort_values(ascending=False).index[0]]

    # 在曲线末端标注这一个机器人
    for role in top_spoken:
        y_pos = spoken_norm_df.at[role, n_lines - 1]
        y_pos_adj = max(y_pos, 0)
        plt.text(x_pos, y_pos_adj, role,
                 fontproperties=font_prop, fontsize=10, color='blue', va='center')

    plt.legend(handles=legend_elements, loc='upper left', fontsize=10)
    plt.tight_layout()
    spoken_plot_path = os.path.join(VIS_DIR, f"{movie_name}_spoken_norm.png")
    plt.savefig(spoken_plot_path, dpi=300)
    plt.close()
    print(f"Saved spoken-to plot: {spoken_plot_path}")

# -----------------------------------------------------
# 将所有电影机器人角色的最终分数及统计指标写入 一个汇总 Excel
# -----------------------------------------------------
if all_robot_records:
    robot_df = pd.DataFrame(all_robot_records)
    robot_df.to_excel(OUTPUT_ALL_ROBOTS_EXCEL, index=False)
    print(f"已保存所有电影机器人角色最终分数至: {OUTPUT_ALL_ROBOTS_EXCEL}")
else:
    print("未找到任何机器人角色记录。")
