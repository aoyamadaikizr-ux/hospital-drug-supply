import json
import os
import re
from datetime import datetime, timezone, timedelta
from urllib.parse import urljoin
import requests
from bs4 import BeautifulSoup
import openpyxl

MHLW_INDEX_URL = "https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/kenkou_iryou/iryou/kouhatu-iyaku/04_00003.html"
OUTPUT_JSON_PATH = "docs/mhlw_supply.json"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
}


def find_latest_excel_url(index_url: str) -> str:
    res = requests.get(index_url, headers=HEADERS, timeout=30)
    res.raise_for_status()
    res.encoding = res.apparent_encoding
    soup = BeautifulSoup(res.text, "html.parser")

    xlsx_links = []
    for idx_pos, a in enumerate(soup.find_all("a", href=True)):
        href = a["href"].strip()
        text = a.get_text(" ", strip=True)
        if ".xlsx" in href.lower():
            full_url = urljoin(index_url, href)
            score = 0
            if "供給状況" in text or "出荷状況" in text:
                score += 15
            if "一覧" in text or "調査" in text:
                score += 8
            if "00" in href:
                score += 5
            # ページ上部にある最新掲載リンクをわずかに優先
            score += max(0, 5 - min(idx_pos, 5))
            xlsx_links.append((score, idx_pos, full_url, text))

    if not xlsx_links:
        raise RuntimeError("厚労省ページから .xlsx リンクが見つかりませんでした。")

    xlsx_links.sort(key=lambda x: (-x[0], x[1]))
    print(f"検出されたExcel: {xlsx_links[0][3]} -> {xlsx_links[0][2]}")
    return xlsx_links[0][2]


def normalize_str(val) -> str:
    if val is None:
        return ""
    return re.sub(r"[\s\u3000]+", " ", str(val)).strip()


def parse_excel_to_records(xlsx_path: str) -> list:
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    best_sheet = max(wb.worksheets, key=lambda ws: ws.max_row or 0)
    print(f"対象シート: {best_sheet.title} (最大行: {best_sheet.max_row})")

    header_keywords = [
        "薬価基準収載医薬品コード",
        "yjコード",
        "品名",
        "販売名",
        "出荷対応",
        "製造販売業者",
        "成分名",
        "一般名",
    ]
    header_row_idx = None
    col_map = {}

    rows_iter = best_sheet.iter_rows(values_only=True)
    buffer_rows = []
    for idx, row in enumerate(rows_iter):
        if idx < 20:
            buffer_rows.append(row)
            cleaned = [normalize_str(c).lower().replace(" ", "") for c in row]
            hits = sum(1 for c in cleaned if any(kw in c for kw in header_keywords))
            if hits >= 2:
                header_row_idx = idx
                for col_i, cell_val in enumerate(cleaned):
                    if ("yj" in cell_val or "薬価基準収載医薬品コード" in cell_val) and "yj" not in col_map:
                        col_map["yj"] = col_i
                    elif ("成分名" in cell_val or "一般名" in cell_val) and "generic" not in col_map:
                        col_map["generic"] = col_i
                    elif ("薬効" in cell_val) and "class" not in col_map:
                        col_map["class"] = col_i
                    elif ("品名" in cell_val or "販売名" in cell_val) and "name" not in col_map:
                        col_map["name"] = col_i
                    elif ("製造販売業者" in cell_val or "メーカー" in cell_val) and "maker" not in col_map:
                        col_map["maker"] = col_i
                    elif ("出荷対応" in cell_val or "供給状況" in cell_val) and "status" not in col_map:
                        col_map["status"] = col_i
                    elif ("理由" in cell_val) and "reason" not in col_map:
                        col_map["reason"] = col_i
                    elif ("見込み" in cell_val or "解消" in cell_val or "解除" in cell_val) and "expected" not in col_map:
                        col_map["expected"] = col_i
                break
        else:
            break

    if header_row_idx is None or "name" not in col_map or "status" not in col_map:
        raise RuntimeError(f"見出し行の解析に失敗しました: {col_map}")

    print(f"検出列マップ: {col_map}")
    remaining_rows = buffer_rows[header_row_idx + 1 :]
    records = []

    def process_row(row):
        if not row:
            return
        name = normalize_str(row[col_map["name"]]) if col_map["name"] < len(row) else ""
        status = normalize_str(row[col_map["status"]]) if col_map["status"] < len(row) else ""
        if not name or not status:
            return

        yj = normalize_str(row[col_map["yj"]]) if "yj" in col_map and col_map["yj"] < len(row) else ""
        generic = normalize_str(row[col_map["generic"]]) if "generic" in col_map and col_map["generic"] < len(row) else ""
        drug_class = normalize_str(row[col_map["class"]]) if "class" in col_map and col_map["class"] < len(row) else ""
        maker = normalize_str(row[col_map["maker"]]) if "maker" in col_map and col_map["maker"] < len(row) else ""
        reason = normalize_str(row[col_map["reason"]]) if "reason" in col_map and col_map["reason"] < len(row) else ""
        expected = (
            normalize_str(row[col_map["expected"]]) if "expected" in col_map and col_map["expected"] < len(row) else ""
        )

        records.append(
            {
                "y": yj,
                "g": generic,
                "c": drug_class,
                "n": name,
                "m": maker,
                "s": status,
                "r": reason,
                "e": expected,
            }
        )

    for r in remaining_rows:
        process_row(r)
    for r in rows_iter:
        process_row(r)

    wb.close()
    return records


def main():
    xlsx_url = find_latest_excel_url(MHLW_INDEX_URL)
    tmp_xlsx = "/tmp/mhlw_latest.xlsx"

    res = requests.get(xlsx_url, headers=HEADERS, timeout=60)
    res.raise_for_status()
    with open(tmp_xlsx, "wb") as f:
        f.write(res.content)

    records = parse_excel_to_records(tmp_xlsx)
    if len(records) < 1000:
        raise RuntimeError(f"抽出件数が少なすぎます ({len(records)}件)。構造変更の可能性があります。")

    jst = timezone(timedelta(hours=9))
    now_jst = datetime.now(jst).strftime("%Y-%m-%d %H:%M")

    os.makedirs(os.path.dirname(OUTPUT_JSON_PATH), exist_ok=True)
    payload = {
        "source": "MHLW",
        "fetchedAt": now_jst,
        "sourceUrl": xlsx_url,
        "count": len(records),
        "records": records,
    }

    with open(OUTPUT_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))

    print(f"完了: {len(records)}件を {OUTPUT_JSON_PATH} に保存しました。")


if __name__ == "__main__":
    main()
