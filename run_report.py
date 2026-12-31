# -*- coding: utf-8 -*-
"""一鍵生成月度經營報表。

用法：
    python run_report.py                     # 依 config.json 自動取最新月份
    python run_report.py --month 2026-10     # 指定月份
    python run_report.py --no-word           # 只出 Excel
    python run_report.py --config 其他配置.json
"""
import argparse
import logging
import shutil
import sys
import traceback
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from core.config import Config
from core.loader import load_all
from core.cleaner import clean
from core.metrics import build, conclusions
from core.render import build_excel, build_word


def setup_log(log_dir):
    log_dir.mkdir(parents=True, exist_ok=True)
    logfile = log_dir / f"運行日誌_{datetime.now():%Y%m%d_%H%M}.log"
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%Y-%m-%d %H:%M:%S")
    logger = logging.getLogger("report")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    fh = logging.FileHandler(logfile, encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(sh)
    return logger, logfile


def main():
    ap = argparse.ArgumentParser(description="月度經營報表一鍵生成")
    ap.add_argument("--config", default="config.json")
    ap.add_argument("--month", default=None, help="YYYY-MM，留空則自動取數據中的最新月份")
    ap.add_argument("--no-word", action="store_true")
    args = ap.parse_args()

    cfg = Config(args.config)
    log, logfile = setup_log(cfg.output_dir / "log")

    try:
        log.info("=" * 60)
        log.info("開始生成：%s", cfg.get("company", ""))
        if args.month:
            cfg.data["month"] = args.month

        raw, notes = load_all(cfg)
        log.info("讀取完成：%d 筆，來自 %d 個工作表", len(raw), len(notes))

        res = clean(raw, cfg)
        log.info("清洗完成：有效 %d 筆，異常 %d 條", res.summary["有效筆數"], res.summary["異常條目"])

        m = build(res.df, cfg)
        log.info("指標完成：%s 淨營收 %.0f", m.month, m.cur["net"])

        notes_text = conclusions(m, res.issues)
        for c in notes_text:
            log.info("要點：%s", c)

        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        xlsx = cfg.output_dir / f"經營月報_{m.month}_{stamp}.xlsx"
        build_excel(xlsx, cfg, m, res.issues, notes_text, notes, res.summary)
        log.info("已輸出 Excel：%s", xlsx)

        if not args.no_word:
            docx = cfg.output_dir / f"經營月報摘要_{m.month}_{stamp}.docx"
            build_word(docx, cfg, m, notes_text, res.issues, res.summary)
            log.info("已輸出 Word：%s", docx)

        if cfg.get("keep_raw_copy", True):
            arc = cfg.output_dir / "_原始數據存檔" / m.month
            arc.mkdir(parents=True, exist_ok=True)
            for p in cfg.input_dir.iterdir():
                if p.is_file() and p.suffix.lower() in cfg.get("input_ext", []) and not p.name.startswith("~$"):
                    shutil.copy2(p, arc / p.name)
            log.info("原始文件已存檔：%s（%d 個）", arc, len(list(arc.iterdir())))

        res.issues.to_csv(cfg.output_dir / f"異常清單_{m.month}_{stamp}.csv", index=False, encoding="utf-8-sig")

        print("\n" + "=" * 52)
        print(f" 期間        {m.period_start:%Y-%m-%d} ~ {m.period_end:%Y-%m-%d}")
        print(f" 淨營收      {m.cur['net']:>14,.0f}")
        print(f" 訂單數      {m.cur['orders']:>14,}")
        print(f" 客單價      {m.cur['aov']:>14,.0f}")
        print(f" 退款率      {m.cur['refund_rate']:>14.1%}")
        print(f" 異常條目    {len(res.issues):>14,}（高 {int((res.issues['嚴重度']=='高').sum())} 條）")
        print(f" 輸出目錄    {cfg.output_dir}")
        print("=" * 52 + "\n")
        log.info("完成。日誌：%s", logfile)
        return 0
    except Exception as e:
        log.error("生成失敗：%s", e)
        log.error(traceback.format_exc())
        print(f"\n[失敗] {e}\n請看日誌：{logfile}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
