#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Created on Sat May 24 16:26:19 2025

@author: liyifan
"""

# -*- coding: utf-8 -*-
import requests
from bs4 import BeautifulSoup
import csv
import os
import glob

# 定义爬取IMDb角色列表函数

def fetch_imdb_full_cast(imdb_id: str, top_n: int = None):
    """
    爬取 IMDb “In credits order” 和 “Rest of cast listed alphabetically” 两个区块，返回完整角色名称列表
    imdb_id: 电影的 IMDb ID，例如 "tt0062622"
    top_n: 如果不为 None，只取前 top_n 个角色
    """
    url = f"https://www.imdb.com/title/{imdb_id}/fullcredits/"
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/108.0.0.0 Safari/537.36"
        )
    }
    resp = requests.get(url, headers=headers, timeout=10)
    resp.raise_for_status()

    soup = BeautifulSoup(resp.text, "html.parser")
    characters = []

    # 1) "In credits order" 主 Cast
    main_div = soup.find("div", {"data-testid": "sub-section-cast"})
    if main_div:
        ul = main_div.find("ul")
        if ul:
            for li in ul.find_all("li", recursive=False):
                a = li.find("a", href=lambda x: x and "/characters/" in x)
                if a:
                    characters.append(a.get_text(strip=True))
                    if top_n and len(characters) >= top_n:
                        return characters

    # 2) "Rest of cast listed alphabetically"
    rest_div = soup.find("div", {"data-testid": "second-sub-section-cast"})
    if rest_div:
        ul = rest_div.find("ul")
        if ul:
            for li in ul.find_all("li", recursive=False):
                a = li.find("a", href=lambda x: x and "/characters/" in x)
                if a:
                    characters.append(a.get_text(strip=True))
                    if top_n and len(characters) >= top_n:
                        return characters

    return characters


# 保存角色列表到 CSV

def save_cast_list_to_csv(characters, imdb_id, output_dir):
    filename = f"{imdb_id}_cast_list.csv"
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    path = os.path.join(output_dir, filename)

    with open(path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(['index', 'character'])
        for idx, name in enumerate(characters, 1):
            writer.writerow([idx, name])
    return path


if __name__ == '__main__':
    # 桌面字幕文件夹和保存目录
    subtitle_dir = os.path.join(os.path.expanduser("~"), 'Desktop', '字幕')
    output_dir = os.path.join(os.path.expanduser("~"), 'Desktop', 'cast')

    # 获取所有 .srt 文件
    srt_files = glob.glob(os.path.join(subtitle_dir, '*.srt'))
    failed_ids = []

    print(f"Found {len(srt_files)} subtitle files, starting batch fetch...")
    # 第一轮尝试
    for srt in srt_files:
        imdb_id = os.path.splitext(os.path.basename(srt))[0]
        try:
            cast = fetch_imdb_full_cast(imdb_id)
            save_path = save_cast_list_to_csv(cast, imdb_id, output_dir)
            print(f"✅ [{imdb_id}] saved {len(cast)} characters to {save_path}")
        except Exception as e:
            print(f"⚠️ [{imdb_id}] failed: {e}")
            failed_ids.append(imdb_id)

    # 重试失败的 ID
    if failed_ids:
        print(f"Retrying {len(failed_ids)} failed IDs...")
        permanent_failures = []
        for imdb_id in failed_ids:
            try:
                cast = fetch_imdb_full_cast(imdb_id)
                save_path = save_cast_list_to_csv(cast, imdb_id, output_dir)
                print(f"🔄 Retry success [{imdb_id}] saved {len(cast)} characters to {save_path}")
            except Exception as e:
                print(f"❌ Permanent failure [{imdb_id}]: {e}")
                permanent_failures.append(imdb_id)

        if permanent_failures:
            print("The following IDs failed permanently:")
            for pid in permanent_failures:
                print(f" - {pid}")
    else:
        print("All IDs processed successfully on first attempt.")
