# -*- coding: utf-8 -*-
"""讀數：掃描輸入目錄裡的所有 Excel/CSV，自動定位表頭，統一成規範列。"""
from pathlib import Path
import pandas as pd
import numpy as np
from .config import norm_key


def find_files(input_dir, exts):
    files = []
    for p in sorted(Path(input_dir).iterdir()):
        if p.is_file() and p.suffix.lower() in exts and not p.name.startswith("~$"):
            files.append(p)
    return files


def _read_raw(path):
    """原樣讀入（不做表頭處理），返回 {sheet名: DataFrame}。"""
    if path.suffix.lower() == ".csv":
        for enc in ("utf-8-sig", "utf-8", "gbk", "big5"):
            try:
                return {"CSV": pd.read_csv(path, header=None, dtype=object, encoding=enc)}
            except UnicodeDecodeError:
                continue
        raise ValueError(f"CSV 編碼無法識別：{path.name}（請另存為 UTF-8）")
    engine = None
    try:
        xls = pd.ExcelFile(path)
    except Exception as e:
        raise ValueError(f"無法打開 {path.name}：{e}（.xls 老格式請另存為 .xlsx）")
    out = {}
    for sh in xls.sheet_names:
        out[sh] = xls.parse(sh, header=None, dtype=object)
    return out


def _locate_header(raw, aliases, scan_rows):
    """在前 N 行裡找表頭行：必須同時命中 date 與 amount，且總命中 >= 3。"""
    best = None
    for i in range(min(scan_rows, len(raw))):
        row = [norm_key(v) for v in raw.iloc[i].tolist()]
        hits = {}
        for key, vals in aliases.items():
            for pos, cell in enumerate(row):
                if cell and cell in vals:
                    hits.setdefault(key, pos)
                    break
        if "date" in hits and "amount" in hits:
            score = len(hits)
            if best is None or score > best[1]:
                best = (i, score, hits)
    return best


def _build(raw, header_idx, hits, aliases):
    """按命中的列位置構造規範 DataFrame，其餘列保留為 extra_*。"""
    header = [str(v).strip() if v is not None else f"列{j+1}"
              for j, v in enumerate(raw.iloc[header_idx].tolist())]
    body = raw.iloc[header_idx + 1:].copy()

    used = set(hits.values())
    col_map, extras = {}, []
    for key, pos in hits.items():
        col_map[pos] = key
    for pos, name in enumerate(header):
        if pos not in used:
            extras.append((pos, f"extra_{norm_key(name) or f'列{pos+1}'}"))

    data = {}
    for pos, key in col_map.items():
        data[key] = body.iloc[:, pos].values if pos < body.shape[1] else np.nan
    for pos, name in extras:
        data[name] = body.iloc[:, pos].values if pos < body.shape[1] else np.nan

    df = pd.DataFrame(data)
    # 去掉整行皆空的記錄
    df = df.dropna(how="all").reset_index(drop=True)
    return df


def load_all(cfg):
    """返回 (合併後的原始 DataFrame, 讀取筆記 list)。"""
    aliases = cfg.aliases()
    files = find_files(cfg.input_dir, cfg.get("input_ext", [".xlsx"]))
    notes, frames = [], []
    if not files:
        raise FileNotFoundError(f"輸入目錄沒有可讀文件：{cfg.input_dir}")

    for path in files:
        try:
            sheets = _read_raw(path)
        except Exception as e:
            notes.append({"檔案": path.name, "結果": "跳過", "說明": str(e)})
            continue
        for sheet_name, raw in sheets.items():
            if raw.empty:
                continue
            found = _locate_header(raw, aliases, cfg.get("header_scan_rows", 8))
            if found is None:
                notes.append({"檔案": path.name, "結果": "跳過（未識別表頭）",
                              "說明": f"工作表 {sheet_name}：前 {cfg.get('header_scan_rows',8)} 行找不到「日期＋金額」列"})
                continue
            header_idx, score, hits = found
            df = _build(raw, header_idx, hits, aliases)
            df["_source_file"] = path.name
            df["_source_sheet"] = sheet_name
            df["_header_row"] = header_idx + 1
            frames.append(df)
            notes.append({"檔案": path.name, "結果": "已讀取",
                          "說明": f"工作表 {sheet_name}，表頭在第 {header_idx+1} 行，{len(df)} 筆"})

    if not frames:
        raise ValueError("所有文件都沒識別出有效表頭，請檢查列名或調整 config.json 的 column_aliases")

    return pd.concat(frames, ignore_index=True, sort=False), notes
