from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from bs4 import BeautifulSoup
import pandas as pd
import re
import os

URL = (
    "https://www.imdb.com/search/title/"
    "?title_type=feature"
    "&count=19180"
    "&interests=in0000162"
    "&sort=popularity,asc"
)

def fetch_with_selenium():
    # 1. 启动 Chrome（确保你装了 chromedriver，且在 PATH 里）
    driver = webdriver.Chrome()
    driver.get(URL)

    # 2. 最多等 10 秒，直到页面上真的出现所有电影条目的容器
    WebDriverWait(driver, 10).until(
        EC.presence_of_all_elements_located((By.CSS_SELECTOR, "div.dli-parent"))
    )

    # 3. 拿到渲染完毕的 HTML
    html = driver.page_source
    driver.quit()

    # 4. 用 BeautifulSoup 解析
    soup = BeautifulSoup(html, "html.parser")
    items = soup.select("div.dli-parent")
    print(f"🔍 共找到 {len(items)} 部电影\n")

    records = []
    for item in items:
        raw_title = item.select_one("h3.ipc-title__text").get_text(strip=True)
        # 去掉可能的序号前缀，比如 '195. 195. Log In'
        title = re.sub(r'^(?:\d+\.\s*)+', '', raw_title)

        meta_spans = item.select("div.sc-4b408797-7.fUdAcX span.sc-4b408797-8.iurwGb")
        year        = meta_spans[0].get_text(strip=True) if len(meta_spans)>0 else "N/A"
        runtime     = meta_spans[1].get_text(strip=True) if len(meta_spans)>1 else "N/A"
        certificate = meta_spans[2].get_text(strip=True) if len(meta_spans)>2 else "N/A"
        metascore   = item.select_one("span.sc-ae9e80c5-0.gXcoKx")
        metascore   = metascore.get_text(strip=True) if metascore else "N/A"
        imdb_score  = item.select_one("span.ipc-rating-star--rating")
        imdb_score  = imdb_score.get_text(strip=True) if imdb_score else "N/A"
        votes       = item.select_one("span.ipc-rating-star--voteCount")
        votes       = votes.get_text(strip=True).strip("()") if votes else "N/A"
        desc        = item.select_one("div.sttd-plot-container div.ipc-html-content-inner-div")
        desc        = desc.get_text(strip=True) if desc else "N/A"

        records.append({
            "Title":       title,
            "Year":        year,
            "Runtime":     runtime,
            "Certificate": certificate,
            "Metascore":   metascore,
            "IMDb Rating": imdb_score,
            "Votes":       votes,
            "Description": desc
        })

    # 5. 存入桌面 Excel
    desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
    output_file  = os.path.join(desktop_path, "imdb_movies_scifi.xlsx")
    df = pd.DataFrame(records)
    df.to_excel(output_file, index=False)
    print(f"✅ 已将数据保存到 {output_file}")

if __name__ == "__main__":
    fetch_with_selenium()
