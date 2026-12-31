# -*- coding: utf-8 -*-
"""配置加载：把 config.json 读成对象，并统一解析路径。"""
import json
from pathlib import Path


class Config:
    def __init__(self, path="config.json"):
        self.path = Path(path).resolve()
        self.root = self.path.parent
        with open(self.path, "r", encoding="utf-8") as f:
            self.data = json.load(f)

    def get(self, key, default=None):
        return self.data.get(key, default)

    def __getitem__(self, key):
        return self.data[key]

    @property
    def input_dir(self):
        d = (self.root / self.data["input_dir"]).resolve()
        d.mkdir(parents=True, exist_ok=True)   # 目錄不存在時先建空目錄，讓錯誤訊息落回「沒有可讀文件」而不是 FileNotFoundError
        return d

    @property
    def output_dir(self):
        d = (self.root / self.data["output_dir"]).resolve()
        d.mkdir(parents=True, exist_ok=True)
        return d

    def aliases(self):
        """返回 {规范字段: [别名...]}，统一转小写去空格。"""
        out = {}
        for key, vals in self.data["column_aliases"].items():
            out[key] = [norm_key(v) for v in vals]
        return out


# 常見繁簡異體字映射（只覆蓋列名/表頭高頻字，避免引入額外依賴）
_T2S = {
    "訂": "订", "單": "单", "編": "编", "號": "号", "門": "门", "類": "类", "數": "数",
    "實": "实", "額": "额", "狀": "状", "態": "态", "銷": "销", "營": "营", "業": "业",
    "總": "总", "別": "别", "價": "价", "產": "产", "幣": "币", "檔": "档", "資": "资",
    "訊": "讯", "據": "据", "統": "统", "計": "计", "週": "周", "麗": "丽", "貨": "货",
    "個": "个", "開": "开", "關": "关", "點": "点", "線": "线", "區": "区", "應": "应",
    "會": "会", "銀": "银", "額": "额", "轉": "转", "換": "换", "種": "种", "筆": "笔",
}


def norm_key(s):
    """列名歸一化：繁轉簡 → 去空格/全角空格/標點/括號 → 英文小寫。"""
    if s is None:
        return ""
    s = str(s).strip().replace("\u3000", " ")
    s = "".join(_T2S.get(ch, ch) for ch in s)
    s = s.replace(" ", "")
    for ch in ["（", "）", "(", ")", "：", ":", "*", "＊", "\n", "\r", "\t"]:
        s = s.replace(ch, "")
    return s.lower()
