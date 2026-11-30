#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""FGO 活动材料计算工具

按活动结束日期与当前时间计算剩余 AP，并根据商店兑换需求、已持有数量、
掉落加成与单局收益，测算活动期间是否能够完成兑换。
"""

from __future__ import annotations

import base64
import json
import math
import os
import queue
import re
import sys
import threading
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from datetime import date, datetime, time
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

import tkinter as tk
from tkinter import font as tkfont


# ---------------------------------------------------------------------------
# 基础配置
# ---------------------------------------------------------------------------

APP_TITLE = "FGO活动材料计算工具"
APP_VERSION = "1.1.4"
ITEM_ROWS = 29
COLUMNS = ("金", "银", "铜", "点数")
CHANGELOG_TEXT = """v1.1.4 · 2026-11-30
· 「活动页面」更名为「Mooncell活动页面」
· 新增中文 / English / 日本語界面切换
· 语言切换只影响软件预设文字，抓取到的物品名称不翻译，AP 保持原文

v1.1.3 · 2026-11-05
· 版本号调整为 1.x.x 系列
· 期望完成局数恢复为向上取整，其余结果继续向下取整
· 缩小软件默认窗口尺寸
· 金 / 银 / 铜 / 点数四列自动扩展，填满「商店材料与兑换测算」区域

v1.1.2 · 2026-11-05
· 商店物品列扩展至可容纳 15 个汉字，金 / 银 / 铜 / 点数四列以 8 位带千分位数字为最小宽度
· 计算类结果统一向下取整
· 选择或编辑单元格时，高亮对应的行与列
· 点击软件空白区域可结束单元格编辑并取消高亮
· 「期望收益」更名为「活动期间期望收益」
· 窗口标题增加版本号
· 新增「更新日志」按钮

v1.1.1 · 2026-10-31
· 新增 Mooncell 活动页面抓取：读取「活动道具兑换」并按金 / 银 / 铜填入
· 支持兑换次数 × 单价计算消耗量，忽略无限兑换项
· 支持狗粮、银芙芙、金芙芙、饼干、银棋子、金棋子自动合并
· 商店物品扩展到 29 行
· 新增一键清除按钮
· 网址随输入数据一起保存，刷新不会重复抓取

v1.1.0 · 2026-10-26
· 重新设计表格配色、网格线与汇总区样式
· 表头与首列文字居中
· 首列收窄，为金银铜点数让出空间

v1.0.0 · 2026-10-26
· 根据 Excel 表格完成初版计算工具
· 支持剩余 AP、商店需求、已持有、加成与完成判定
· 支持手动刷新、关闭记忆和浅色主题界面
"""

LANGUAGE_ORDER = ("zh", "en", "ja")
LANGUAGE_LABELS = {
    "zh": "语言：中文",
    "en": "Language: English",
    "ja": "言語：日本語",
}
WEEKDAY_LABELS = {
    "zh": ("一", "二", "三", "四", "五", "六", "日"),
    "en": ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"),
    "ja": ("月", "火", "水", "木", "金", "土", "日"),
}

# 中文原文作为查表键；抓取到的物品名称不经过此表，因此不会被翻译。
I18N = {
    "en": {
        "FGO活动材料计算工具": "FGO Material Calculator",
        "计算活动剩余 AP、商店材料缺口与完成可行性  ·  v1.1.4":
            "Remaining AP, shop gaps & completion estimate  ·  v1.1.4",
        "更新日志": "Changelog",
        "当前时间": "Current time",
        "活动结束日期": "Event end date",
        "YYYY.MM.DD · 结束当天 14:00 截止": "YYYY.MM.DD · Ends at 14:00 that day",
        "倒计时": "Countdown",
        " 小时": " hours",
        "剩余 AP": "Remaining AP",
        " 点": " pts",
        "↻  刷新计算": "↻  Refresh",
        "按当前时间重新计算 · Ctrl+R": "Recalculate with current time · Ctrl+R",
        "商店材料与兑换测算": "Shop & Estimate",
        "  29 行可填写": "  29 rows",
        "一键清除": "Clear all",
        "Mooncell活动页面": "Mooncell Event Page",
        "抓取网页": "Fetch page",
        "商店物品": "Shop item",
        "金": "Gold",
        "银": "Silver",
        "铜": "Bronze",
        "点数": "Points",
        "已持有": "Owned",
        "还需要": "Still needed",
        "加成数量": "Bonus count",
        "加成倍率": "Bonus rate",
        "基础掉落": "Base drops",
        "单局堆数": "Stacks / run",
        "单局期望收益": "Yield / run",
        "期望完成局数": "Runs needed",
        "活动期间期望收益": "Event income",
        "是否可完成": "Completable?",
        "单局期望收益 = 基础掉落 + 加成数量 × 加成倍率 × 单局堆数（点数：基础掉落 × (1 + 加成数量 × 加成倍率)）\n"
        "活动期间期望收益 = 剩余 AP ÷ 40 × 单局收益；期望局数向上取整，其余向下取整；绿 = 可完成，红 = 不可完成。":
            "Yield / run = Base drops + Bonus count × Bonus rate × Stacks / run "
            "(Points: Base drops × (1 + Bonus count × Bonus rate))\n"
            "Event income = Remaining AP ÷ 40 × Yield / run; runs needed round up, "
            "all other results round down; green = yes, red = no.",
        "上次刷新：{time}": "Last refresh: {time}",
        "按小时向下取整": "Rounded down to hours",
        "每小时恢复 12 AP": "12 AP restored each hour",
        "活动已结束": "Event ended",
        "按 0 AP 计算": "Calculated with 0 AP",
        "每 40 AP 一局 · 约 {runs} 局": "40 AP / run · approx. {runs} runs",
        "是": "Yes",
        "否": "No",
        "语言已切换": "Language switched",
        "抓取中…": "Fetching…",
        "未知错误": "Unknown error",
        "自动保存失败：{error}": "Auto-save failed: {error}",
        "输入已修改 · 点击「刷新计算」更新结果": "Inputs changed · Click Refresh",
        "已恢复上次关闭时的数据 · 点击刷新可按当前时间重算":
            "Restored saved data · Refresh to recalculate",
        "已按当前时间完成首次计算 · 数据已自动保存":
            "Initial calculation completed · Data saved",
        "刷新完成 · 结果已自动保存": "Refresh complete · Results saved",
        "刷新完成 · 活动已结束，剩余 AP 按 0 计算":
            "Refresh complete · Event ended; remaining AP is 0",
        "刷新完成，但自动保存失败；结果仅在本次运行中有效。":
            "Refresh complete, but auto-save failed; results are session-only.",
        "正在抓取活动页面，请稍候…": "Fetching event page, please wait…",
        "抓取失败：{error}": "Fetch failed: {error}",
        "网页共解析到 {count} 项，超过当前 {rows} 行，未写入数据。请减少网页条目或扩展表格。":
            "Parsed {count} items, more than {rows} rows. No data was written.",
        "抓取完成：{count} 项已按金 / 银 / 铜填入，已忽略 {skipped} 个无限兑换项，并已刷新计算。":
            "Fetched {count} items into Gold / Silver / Bronze; ignored {skipped} unlimited items. Results refreshed.",
        "抓取完成：{count} 项已按金 / 银 / 铜填入，并已刷新计算。":
            "Fetched {count} items into Gold / Silver / Bronze. Results refreshed.",
        "已清除商店物品、材料需求、已持有和加成数量；日期与掉落参数保持不变。":
            "Cleared items, requirements, owned and bonus counts; date and drop settings kept.",
        "请填写活动结束日期。": "Please enter the event end date.",
        "活动结束日期格式应为「年.月.日」，例如 2026.11.12。":
            "Use YYYY.MM.DD for the event end date, e.g. 2026.11.12.",
        "活动结束日期不是有效日期，请检查年、月、日。":
            "Invalid event end date. Check the year, month and day.",
        "「{field}」需要填写数字。": '"{field}" must be a number.',
        "「{field}」需要填写有限数字。": '"{field}" must be a finite number.',
        "「{field}」不能是负数。": '"{field}" cannot be negative.',
        "「{col}」的单局堆数必须大于 0，才能计算单局期望收益。":
            'Stacks per run for "{col}" must be greater than 0.',
        "请先填写活动页面网址。": "Please enter the event page URL first.",
        "网址只支持 http:// 或 https://。": "Only http:// or https:// URLs are supported.",
        "网址格式不完整，请检查后再试。": "The URL is incomplete. Please check it.",
        "网页请求失败：HTTP {code}。": "Page request failed: HTTP {code}.",
        "无法连接网页：{reason}": "Cannot connect to the page: {reason}",
        "网页请求超时，请稍后重试。": "The page request timed out. Please try again.",
        "网页中没有找到「活动道具兑换」栏目。": "The event shop section was not found on the page.",
        "无法定位「活动道具兑换」栏目。": "Could not locate the event shop section.",
        "没有找到活动兑换的素材标签页。": "No shop material tabs were found.",
        "没有找到活动兑换表格。": "No event shop table was found.",
        "网页中没有解析到可兑换道具，请确认页面结构是否已变化。":
            "No exchangeable items were parsed. The page layout may have changed.",
        "更新日志 · {title} v{version}": "Changelog · {title} v{version}",
        "{title}  ·  当前版本 v{version}": "{title}  ·  Current version v{version}",
        "关闭": "Close",
    },
    "ja": {
        "FGO活动材料计算工具": "FGO 素材計算ツール",
        "计算活动剩余 AP、商店材料缺口与完成可行性  ·  v1.1.4":
            "残りAP・ショップ素材不足・達成見込み  ·  v1.1.4",
        "更新日志": "更新履歴",
        "当前时间": "現在時刻",
        "活动结束日期": "イベント終了日",
        "YYYY.MM.DD · 结束当天 14:00 截止": "YYYY.MM.DD · 当日14:00まで",
        "倒计时": "カウントダウン",
        " 小时": " 時間",
        "剩余 AP": "残り AP",
        " 点": " ポイント",
        "↻  刷新计算": "↻  再計算",
        "按当前时间重新计算 · Ctrl+R": "現在時刻で再計算 · Ctrl+R",
        "商店材料与兑换测算": "ショップ交換試算",
        "  29 行可填写": "  29 行",
        "一键清除": "一括クリア",
        "Mooncell活动页面": "Mooncellイベントページ",
        "抓取网页": "ページ取得",
        "商店物品": "ショップアイテム",
        "金": "金",
        "银": "銀",
        "铜": "銅",
        "点数": "ポイント",
        "已持有": "所持数",
        "还需要": "必要数",
        "加成数量": "ボーナス数",
        "加成倍率": "ボーナス倍率",
        "基础掉落": "基礎ドロップ",
        "单局堆数": "1周の山数",
        "单局期望收益": "1周期待収益",
        "期望完成局数": "必要周回数",
        "活动期间期望收益": "期間期待収益",
        "是否可完成": "達成可能?",
        "单局期望收益 = 基础掉落 + 加成数量 × 加成倍率 × 单局堆数（点数：基础掉落 × (1 + 加成数量 × 加成倍率)）\n"
        "活动期间期望收益 = 剩余 AP ÷ 40 × 单局收益；期望局数向上取整，其余向下取整；绿 = 可完成，红 = 不可完成。":
            "1周期待収益 = 基礎ドロップ + ボーナス数 × ボーナス倍率 × 1周の山数"
            "（ポイント：基礎ドロップ × (1 + ボーナス数 × ボーナス倍率)）\n"
            "期間期待収益 = 残りAP ÷ 40 × 1周期待収益；必要周回数は切り上げ、"
            "その他は切り捨て；緑 = 達成可、赤 = 不可。",
        "上次刷新：{time}": "最終更新：{time}",
        "按小时向下取整": "時間単位で切り捨て",
        "每小时恢复 12 AP": "1時間で12 AP回復",
        "活动已结束": "イベント終了",
        "按 0 AP 计算": "0 APで計算",
        "每 40 AP 一局 · 约 {runs} 局": "40 AP / 周 · 約{runs}周",
        "是": "はい",
        "否": "いいえ",
        "语言已切换": "言語を切り替えました",
        "抓取中…": "取得中…",
        "未知错误": "不明なエラー",
        "自动保存失败：{error}": "自動保存に失敗：{error}",
        "输入已修改 · 点击「刷新计算」更新结果": "入力変更 · 「再計算」を押してください",
        "已恢复上次关闭时的数据 · 点击刷新可按当前时间重算":
            "前回のデータを復元しました · 「再計算」で現在時刻に更新",
        "已按当前时间完成首次计算 · 数据已自动保存":
            "初回計算が完了しました · データを自動保存しました",
        "刷新完成 · 结果已自动保存": "再計算完了 · 結果を自動保存しました",
        "刷新完成 · 活动已结束，剩余 AP 按 0 计算":
            "再計算完了 · イベント終了のため残り AP は 0 です",
        "刷新完成，但自动保存失败；结果仅在本次运行中有效。":
            "再計算は完了しましたが、自動保存に失敗しました；結果は今回のみ有効です。",
        "正在抓取活动页面，请稍候…": "イベントページを取得中です…",
        "抓取失败：{error}": "取得失敗：{error}",
        "网页共解析到 {count} 项，超过当前 {rows} 行，未写入数据。请减少网页条目或扩展表格。":
            "{count} 件を解析しましたが、{rows} 行を超えたため書き込みませんでした。",
        "抓取完成：{count} 项已按金 / 银 / 铜填入，已忽略 {skipped} 个无限兑换项，并已刷新计算。":
            "{count} 件を金 / 銀 / 銅に反映し、無限交換 {skipped} 件を除外して再計算しました。",
        "抓取完成：{count} 项已按金 / 银 / 铜填入，并已刷新计算。":
            "{count} 件を金 / 銀 / 銅に反映し、再計算しました。",
        "已清除商店物品、材料需求、已持有和加成数量；日期与掉落参数保持不变。":
            "ショップアイテム・必要数・所持数・ボーナス数を消去しました；日付とドロップ設定は保持されます。",
        "请填写活动结束日期。": "イベント終了日を入力してください。",
        "活动结束日期格式应为「年.月.日」，例如 2026.11.12。":
            "終了日は YYYY.MM.DD 形式で入力してください（例：2026.11.12）。",
        "活动结束日期不是有效日期，请检查年、月、日。":
            "終了日が正しくありません。年・月・日を確認してください。",
        "「{field}」需要填写数字。": "「{field}」は数値を入力してください。",
        "「{field}」需要填写有限数字。": "「{field}」は有限の数値を入力してください。",
        "「{field}」不能是负数。": "「{field}」は負の値にできません。",
        "「{col}」的单局堆数必须大于 0，才能计算单局期望收益。":
            "「{col}」の1周の山数は 0 より大きくしてください。",
        "请先填写活动页面网址。": "イベントページのURLを入力してください。",
        "网址只支持 http:// 或 https://。": "http:// または https:// のURLのみ対応しています。",
        "网址格式不完整，请检查后再试。": "URLの形式が正しくありません。",
        "网页请求失败：HTTP {code}。": "ページ取得に失敗：HTTP {code}。",
        "无法连接网页：{reason}": "ページに接続できません：{reason}",
        "网页请求超时，请稍后重试。": "ページ取得がタイムアウトしました。後でもう一度お試しください。",
        "网页中没有找到「活动道具兑换」栏目。": "「活動道具交換」セクションが見つかりません。",
        "无法定位「活动道具兑换」栏目。": "「活動道具交換」セクションを特定できません。",
        "没有找到活动兑换的素材标签页。": "交換素材のタブが見つかりません。",
        "没有找到活动兑换表格。": "イベントショップの表が見つかりません。",
        "网页中没有解析到可兑换道具，请确认页面结构是否已变化。":
            "交換可能なアイテムを解析できませんでした。ページ構成の変更を確認してください。",
        "更新日志 · {title} v{version}": "更新履歴 · {title} v{version}",
        "{title}  ·  当前版本 v{version}": "{title}  ·  現在のバージョン v{version}",
        "关闭": "閉じる",
    },
}

CHANGELOG_TEXTS = {
    "zh": CHANGELOG_TEXT,
    "en": """v1.1.4 · 2026-11-30
· Renamed the event page label to “Mooncell Event Page”
· Added Chinese / English / Japanese interface switching
· Only built-in text is translated; scraped item names are never translated and AP stays as AP

v1.1.3 · 2026-11-05
· Version series changed to 1.x.x
· Expected runs restored to round up; other calculated results round down
· Smaller default window
· Gold / Silver / Bronze / Points columns expand to fill the table area

v1.1.2 · 2026-11-05
· Shop item column fits 15 Chinese characters; numeric columns use 8-digit widths as a minimum
· Calculated results round down
· Row and column highlighting while editing cells
· Clicking blank space ends editing and clears the highlight
· Renamed “Expected income” to “Event income”
· Version number added to the window title
· Added the Changelog button

v1.1.1 · 2026-10-31
· Added Mooncell event shop scraping for Gold / Silver / Bronze
· Count × unit price is calculated and unlimited items are ignored
· Added automatic merging for EXP, Fou, gems, silver statues and gold statues
· Expanded to 29 shop item rows
· Added Clear all
· URL is saved with the data; Refresh never fetches the page again

v1.1.0 · 2026-10-26
· Redesigned table colors, grid lines and summary styling
· Centered table headers and first-column labels
· Narrowed the first column

v1.0.0 · 2026-10-26
· Initial Excel-based calculator
· Remaining AP, shop requirements, owned amounts, bonuses and completion check
· Manual refresh, restart memory and a soft-color interface
""",
    "ja": """v1.1.4 · 2026-11-30
· 「イベントページ」を「Mooncellイベントページ」に変更
· 中国語 / English / 日本語のUI切り替えを追加
· 切り替え対象はソフト内の固定文言のみ。取得したアイテム名は翻訳せず、APもそのまま表示

v1.1.3 · 2026-11-05
· バージョン番号を 1.x.x 系に変更
· 必要周回数を切り上げに戻し、その他の計算結果は切り捨て
· 既定ウィンドウサイズを縮小
· 金 / 銀 / 銅 / ポイント列が表の領域を埋めるよう自動拡張

v1.1.2 · 2026-11-05
· ショップアイテム列を漢字15文字分に拡張し、数値列は8桁の最小幅に調整
· 計算結果を切り捨て
· セル選択時に行と列をハイライト
· 空白部分のクリックで編集を終了し、ハイライトを解除
· 「期待収益」を「期間期待収益」に変更
· ウィンドウタイトルにバージョンを表示
· 「更新履歴」ボタンを追加

v1.1.1 · 2026-10-31
· Mooncellのイベントショップ取得に対応（金 / 銀 / 銅）
· 交換回数 × 単価を計算し、無限交換は除外
· 狗粮・フウ・ビスケット・銀棋子・金像の自動統合に対応
· ショップアイテムを29行に拡張
· 一括クリアを追加
· URLをデータと一緒に保存し、再計算ではページを再取得しない

v1.1.0 · 2026-10-26
· テーブルの配色・罫線・集計行を再設計
· ヘッダーと先頭列の文字を中央揃え
· 先頭列を縮小

v1.0.0 · 2026-10-26
· Excelをもとに初版を作成
· 残りAP、ショップ必要数、所持数、ボーナス、達成判定に対応
· 手動再計算、終了時の記憶、淡色テーマに対応
""",
}


BG = "#F4F1EB"
CARD = "#FFFDF9"
CARD_SOFT = "#FBF9F5"
INK = "#323733"
MUTED = "#747B74"
FAINT = "#9AA098"
ACCENT = "#71866F"
ACCENT_DARK = "#5C715A"
ACCENT_SOFT = "#E5EBE2"
HEADER_BG = "#E5E9E1"
SUMMARY_HEAD_BG = "#DFE6DA"
SUMMARY_LABEL_BG = "#E9ECE4"
GRID = "#DCD5C8"
INPUT_BG = "#F4E8E1"
INPUT_FOCUS_BG = "#FBF5EF"
INPUT_BORDER = "#E7D9D1"
OUTPUT_BG = "#FAF7F1"
BORDER = "#E1DCD2"
LINE = "#EEE9E0"
GREEN_BG = "#DCE8D8"
GREEN_TEXT = "#456244"
RED_BG = "#ECD9D6"
RED_TEXT = "#824C47"
WARN = "#9B7648"
BUTTON_TEXT = "#FFFFFF"
ROW_HIGHLIGHT_BG = "#FBF4EC"
COL_HIGHLIGHT_BG = "#EFF3EA"
CELL_HIGHLIGHT_BG = "#F3E2D2"
HEADER_HIGHLIGHT_BG = "#D5DFCF"

# 首次运行示例：对应原 Excel 的 A6:F16
DEFAULT_ITEMS = [
    ("狗粮", "", "", "1100", ""),
    ("芙芙", "", "", "800", ""),
    ("饼干", "1200", "1350", "1200", ""),
    ("棋子", "1800", "1200", "", ""),
    ("材料", "1500", "1400", "1000", ""),
    ("突破材料", "100", "50", "50", ""),
    ("从者币", "160", "160", "160", ""),
    ("结晶", "600", "300", "300", ""),
    ("金芙芙", "300", "150", "150", ""),
    ("叶子", "400", "300", "300", ""),
    ("点数进度", "", "", "", "3000000"),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
    ("", "", "", "", ""),
]
DEFAULT_HELD = ["406", "353", "452", "482490"]
DEFAULT_BONUS_COUNT = ["2", "1", "1", "2"]
DEFAULT_BONUS_RATE = ["1", "1", "1", "0.3"]
DEFAULT_BASE_DROP = ["39.6", "34.8", "36", "13000"]
DEFAULT_STACKS = ["13.2", "11.6", "12", ""]

WEEKDAYS = ("一", "二", "三", "四", "五", "六", "日")

# 程序图标（由 Pillow 生成后内嵌，运行时无需额外图片文件）
APP_ICON_B64 = """
iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAMAAADVRocKAAAAwFBMVEVxhm4AAAD58+kSFhKtu6d6kHcTKRNleGOVppHJuI3y
7eKHmYMmKSY8SjtIUT/k4dWlsZuIlnxvhG1nfmUrNivFybpwhW3LzsBXZlRLVUYaNhqsqIM5SDlug2xnemRtgmtkeGJDSUPY
2Mu2wa+goX9rgWheclpaaVgmJhZOYk5EU0RrfmdjdV5geF9FTUU5UTng3tKfsJs/Px9gb10AfwA6UDoAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAxjAoKAAAAQHRSTlP+A/8M//4Ob/////8QIRz///+t/w//0P8vFwn/FZBVbSoW////VUtBEBoj
kFr/IRb//whHAiMAAAAAAAAAAAAAr2rXFgAABCVJREFUeNrdmmt34iAQholIRKErSVPXeqm97m6799v//2sLSYwhYQYS8cvO
h56eo7wPMwwBZ0KSCxv5fwEyHWRyEED+ksOnKotNIKAo/77eansXZOabr+WojfQDzDTuD/mKDLRVvn/ZaT8kDtAfFwctzshg
M0P290lCMQBNNofVCPETRCM2MKBI1ufIV4gX2wdixeeFRLA8kdQJKJK7GPqE5QmlDoCMpF8SZB9Ao+kbgtx0ATRZk3jGZklq
A1K6W5GYdnfMVnJcgBmLClj9oRaA3vocYIJzNa2McyH8LhQtgM8BZrSV0TXGOTcUnLGq99txkTEHhOrLZQbJMcLHahVI9QRF
UkhoocztFoZg+2ozlIAUjhDTInD0NAIMVH57AhRJziCFn3h28amCPmotcvqwgoZ7s4WBTqzLZSblLv4GjQ1Jef7Egd0sG8CD
W7818HHpMHFMA+4GFA3gyqdPFhOHcYIQfABbnyz78osG4CT4AJ0hCxSgCWIggHfWFw1R+X3mfmQDgK5+DVjevD/ZzaPARqAA
1vN4UcZkeg1na3cZUEB/e9YA7JE4zYIBohfQAABRKhjgSLoAQMcFBOBwIATQcQEBKMe+DAHYE4MBbJqNA9ihhQHcJRMEsEbC
AFeEwgBZO0YggDkPkCCAFSMQIJwqNeAruW7MFaMQAFcQYDJ5vGkbQxcBBnAYYJtwJGoAQGGAxckmC4FuZhDgviS4DhyBrvL5
gMkFANad4kcWG+DfB+cDri8NiOIBHw/IWrMbsdH8AHHeTo4EQB92vou2CgJkl31cu1c5ECCCjkw1FiDCjkzXrSUMoMIOfWeM
QgD2YYsAXNeKEIA9Lv7VsXNbwAAOF5bmMMMBnVH49b3nQnXEPF1jDvBwQD+R6jpO+O3d8xNKdYMBXoXG/YTq+et7TG/nc5UN
ARDxJML11by05yGAkDpIR79D8AHCCdm8sUGAYML2BMigX/p/gcQIWumT/nwLAKCqrAghcABAvjT1Iv0PUFJjU1+YmJoqd4jI
VVPx0oDPSE1OYPVUXRMAFnn1nbYAH+AcUSCC1UXHrXON81ZZk9ICS0PlrJyacm1NfnYEqC7ZNaXlPUMry1NTWT4WrJmuLndq
y9l2253CrmqDkLq67+sesLJe3ZjiwttBkHZ5/3NAeT/jpQXtvwdK7QZFzAZIy4FWi2UWUz/fSdoBULB+Pcbemj5U04VKZRqP
sD510k59tE+UxiKstVi/UUcjRYlpfenqBBoCnUVY37XOSXez1PjwIT9z+ofE0rfbvZTqtb/LCRurTg67cppwR5ym+hz9vddu
sIFmmu6zK/1MsPV7PX1KSwffPs4G2pcrk/ldeddbCRpRpKPe0dCvYvT0ne9VmHSihazM+8ZGZUVajgp+M4Q25ps29XyVICOt
0ZglyDwu/vLMP13wRRX3mXzCAAAAAElFTkSuQmCC
"""


# ---------------------------------------------------------------------------
# 数据模型与计算
# ---------------------------------------------------------------------------


class InputError(ValueError):
    """用户输入有误。"""


@dataclass
class PlanningInput:
    end_date: date
    end_text: str
    names: list[str]
    needs: list[list[float]]
    held: list[float]
    bonus_count: list[float]
    bonus_rate: list[float]
    base_drop: list[float]
    stacks: list[float]


def parse_number(text: Any, field: str) -> float:
    """解析数字输入；空单元格按 0 处理。"""
    raw = "" if text is None else str(text)
    stripped = raw.strip()
    is_percent = stripped.endswith(("%", "％"))
    cleaned = (
        stripped
        .replace(",", "")
        .replace("，", "")
        .replace(" ", "")
        .replace("％", "")
        .replace("%", "")
    )
    if cleaned in ("", "-", "—", "–"):
        return 0.0
    try:
        value = float(cleaned)
    except (TypeError, ValueError):
        raise InputError(f"「{field}」需要填写数字。") from None
    if not math.isfinite(value):
        raise InputError(f"「{field}」需要填写有限数字。")
    if is_percent:
        value /= 100.0
    if value < 0:
        raise InputError(f"「{field}」不能是负数。")
    return value


def parse_date_text(text: str) -> date:
    """支持 2026.11.12、2026-11-12、2026/11/12 等写法。"""
    raw = re.sub(r"[年/.\-／．]", ".", str(text).strip()).replace("月", ".").replace("日", "")
    parts = [p for p in raw.split(".") if p.strip()]
    if len(parts) != 3:
        raise InputError("活动结束日期格式应为「年.月.日」，例如 2026.11.12。")
    try:
        year, month, day = (int(p) for p in parts)
        return date(year, month, day)
    except ValueError:
        raise InputError("活动结束日期不是有效日期，请检查年、月、日。") from None


def format_number(value: float | int | None, digits: int = 2) -> str:
    if value is None:
        return "—"
    if abs(float(value) - round(float(value))) < 1e-9:
        return f"{int(round(float(value))):,}"
    text = f"{float(value):,.{digits}f}".rstrip("0").rstrip(".")
    return text


def translate_text(language: str, text: str, **kwargs: Any) -> str:
    if language == "zh":
        template = text
    else:
        template = I18N.get(language, {}).get(text, text)
    if kwargs:
        try:
            return template.format(**kwargs)
        except (KeyError, IndexError, ValueError):
            return template
    return template


def calculate(data: PlanningInput, now: datetime | None = None) -> dict[str, Any]:
    """按原表格逻辑计算，时间差先向下取整，再乘以每小时恢复的 12 AP。"""
    now = now or datetime.now()
    end_dt = datetime.combine(data.end_date, time(14, 0, 0))
    raw_hours = math.floor((end_dt - now).total_seconds() / 3600.0)
    ended = raw_hours < 0
    countdown_hours = max(0, raw_hours)
    remaining_ap = countdown_hours * 12

    needs: list[int] = []
    per_run: list[int] = []
    expected_runs: list[int | None] = []
    expected: list[int] = []
    can_complete: list[bool] = []

    for j in range(4):
        need = math.floor(sum(row[j] for row in data.needs) - data.held[j])
        needs.append(need)

        if j == 3:
            unit_yield_raw = data.base_drop[j] * (1 + data.bonus_count[j] * data.bonus_rate[j])
        else:
            if data.stacks[j] > 0:
                unit_yield_raw = (
                    data.base_drop[j] / data.stacks[j] + data.bonus_count[j] * data.bonus_rate[j]
                ) * data.stacks[j]
            elif abs(data.base_drop[j]) < 1e-12:
                unit_yield_raw = 0.0
            else:
                raise InputError(
                    f"「{COLUMNS[j]}」的单局堆数必须大于 0，才能计算单局期望收益。"
                )
        unit_yield = math.floor(unit_yield_raw)
        per_run.append(unit_yield)

        if need <= 0:
            runs: int | None = 0
        elif unit_yield <= 0:
            runs = None
        else:
            runs = math.ceil(need / unit_yield)
        expected_runs.append(runs)

        income = math.floor((remaining_ap / 40.0) * unit_yield)
        expected.append(income)
        can_complete.append(income >= need)

    return {
        "countdown_hours": countdown_hours,
        "remaining_ap": remaining_ap,
        "ended": ended,
        "needs": needs,
        "per_run": per_run,
        "expected_runs": expected_runs,
        "expected": expected,
        "can_complete": can_complete,
        "last_refresh": now.isoformat(timespec="seconds"),
    }


def results_are_valid(results: Any) -> bool:
    if not isinstance(results, dict):
        return False
    try:
        int(results["countdown_hours"])
        int(results["remaining_ap"])
        for key, length in (
            ("needs", 4),
            ("per_run", 4),
            ("expected_runs", 4),
            ("expected", 4),
            ("can_complete", 4),
        ):
            if not isinstance(results[key], list) or len(results[key]) != length:
                return False
        datetime.fromisoformat(str(results["last_refresh"]))
        return True
    except (KeyError, TypeError, ValueError):
        return False


def default_state_path() -> Path:
    override = os.environ.get("FGO_STATE_DIR")
    if override:
        return Path(override).expanduser() / "state.json"
    base = os.environ.get("APPDATA")
    root = Path(base) if base else Path.home() / ".local" / "share"
    return root / "FGOActivityCalculator" / "state.json"


# ---------------------------------------------------------------------------
# 网页抓取：活动道具兑换
# ---------------------------------------------------------------------------

FETCH_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.6",
}

MERGE_RULES = (
    (("睿智的业火", "睿智的猛火", "睿智的大火"), "狗粮"),
    (("明星之芙芙", "太阳之芙芙"), "银芙芙"),
    (("流星之芙芙", "日轮之芙芙"), "金芙芙"),
    (("之秘石", "之魔石", "之辉石"), "饼干"),
    (("阶银棋",), "银棋子"),
    (("阶金像",), "金棋子"),
)

VOID_TAGS = {
    "area", "base", "br", "col", "embed", "hr", "img", "input", "link",
    "meta", "param", "source", "track", "wbr",
}
TEXT_SKIP_TAGS = {"script", "style"}


class ScrapeError(ValueError):
    """网页抓取或解析失败。"""


class _HtmlNode:
    def __init__(self, tag: str, attrs: dict[str, str], parent: "_HtmlNode | None" = None):
        self.tag = tag
        self.attrs = attrs
        self.parent = parent
        self.children: list[_HtmlNode | str] = []

    @property
    def classes(self) -> list[str]:
        return self.attrs.get("class", "").split()

    def text_content(self, skip_tags: set[str] | None = None) -> str:
        skip = set(TEXT_SKIP_TAGS)
        if skip_tags:
            skip |= skip_tags
        if self.tag in skip:
            return ""
        parts: list[str] = []
        for child in self.children:
            if isinstance(child, str):
                parts.append(child)
            else:
                parts.append(child.text_content(skip_tags))
        return "".join(parts)

    def iter_descendants(self):
        for child in self.children:
            if isinstance(child, _HtmlNode):
                yield child
                yield from child.iter_descendants()

    def find_all(self, tag: str | None = None, class_contains: str | None = None):
        for node in self.iter_descendants():
            if tag is not None and node.tag != tag:
                continue
            if class_contains is not None and class_contains not in node.attrs.get("class", ""):
                continue
            yield node

    def find_first(self, tag: str | None = None, class_contains: str | None = None):
        return next(self.find_all(tag, class_contains), None)

    def has_ancestor(self, tag: str) -> bool:
        node = self.parent
        while node is not None:
            if node.tag == tag:
                return True
            node = node.parent
        return False


class _DomBuilder(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.root = _HtmlNode("__root__", {})
        self.stack = [self.root]

    def handle_starttag(self, tag: str, attrs):
        tag = tag.lower()
        node = _HtmlNode(tag, {k: (v or "") for k, v in attrs}, self.stack[-1])
        self.stack[-1].children.append(node)
        if tag not in VOID_TAGS:
            self.stack.append(node)

    def handle_startendtag(self, tag: str, attrs):
        tag = tag.lower()
        node = _HtmlNode(tag, {k: (v or "") for k, v in attrs}, self.stack[-1])
        self.stack[-1].children.append(node)

    def handle_endtag(self, tag: str):
        tag = tag.lower()
        for i in range(len(self.stack) - 1, 0, -1):
            if self.stack[i].tag == tag:
                del self.stack[i:]
                return

    def handle_data(self, data: str):
        if data:
            self.stack[-1].children.append(data)


@dataclass
class ScrapedShop:
    items: list[tuple[str, list[float]]]
    tabs: list[str]
    skipped_unlimited: int


def normalize_shop_item_name(name: str) -> str:
    """按既定规则合并同类兑换素材。"""
    cleaned = re.sub(r"\s+", " ", str(name)).replace("\u200b", "").strip()
    for keywords, merged_name in MERGE_RULES:
        if any(keyword in cleaned for keyword in keywords):
            return merged_name
    return cleaned


def normalize_url(value: str) -> str:
    raw = str(value).strip()
    if not raw:
        raise ScrapeError("请先填写活动页面网址。")
    if not re.match(r"^[A-Za-z][A-Za-z0-9+.-]*://", raw):
        raw = "https://" + raw
    parsed = urllib.parse.urlsplit(raw)
    if parsed.scheme not in ("http", "https"):
        raise ScrapeError("网址只支持 http:// 或 https://。")
    if not parsed.netloc:
        raise ScrapeError("网址格式不完整，请检查后再试。")
    # 中文/空格路径需要编码；已经编码过的百分号保持原样。
    path = urllib.parse.quote(parsed.path, safe="/%:@!$&'()*+,;=")
    query = urllib.parse.quote(parsed.query, safe="=&?%/:+,;@!$'()*")
    return urllib.parse.urlunsplit((parsed.scheme, parsed.netloc, path, query, parsed.fragment))


def fetch_page(url: str, timeout: float = 30.0) -> str:
    safe_url = normalize_url(url)
    request = urllib.request.Request(safe_url, headers=FETCH_HEADERS)
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            raw = response.read()
            charset = response.headers.get_content_charset()
    except urllib.error.HTTPError as exc:
        raise ScrapeError(f"网页请求失败：HTTP {exc.code}。") from None
    except urllib.error.URLError as exc:
        reason = getattr(exc, "reason", exc)
        raise ScrapeError(f"无法连接网页：{reason}") from None
    except TimeoutError:
        raise ScrapeError("网页请求超时，请稍后重试。") from None

    if charset:
        try:
            return raw.decode(charset, errors="replace")
        except LookupError:
            pass
    head = raw[:2048].decode("ascii", errors="ignore")
    match = re.search(r"charset\s*=\s*[\"']?([\w-]+)", head, re.I)
    if match:
        try:
            return raw.decode(match.group(1), errors="replace")
        except LookupError:
            pass
    return raw.decode("utf-8", errors="replace")


def _extract_shop_section(document: str) -> str:
    marker = 'id="活动道具兑换"'
    index = document.find(marker)
    if index < 0:
        raise ScrapeError("网页中没有找到「活动道具兑换」栏目。")
    start = document.rfind("<h2", 0, index)
    if start < 0:
        start = max(0, index - 200)
    end = document.find("<h2", index + len(marker))
    if end < 0:
        end = len(document)
    return document[start:end]


def _next_element_sibling(node: _HtmlNode) -> _HtmlNode | None:
    parent = node.parent
    if parent is None:
        return None
    try:
        index = parent.children.index(node)
    except ValueError:
        return None
    for sibling in parent.children[index + 1:]:
        if isinstance(sibling, _HtmlNode):
            return sibling
    return None


def parse_shop_html(document: str) -> ScrapedShop:
    section = _extract_shop_section(document)
    builder = _DomBuilder()
    builder.feed(section)
    root = builder.root

    heading = root.find_first("h2")
    if heading is None:
        raise ScrapeError("无法定位「活动道具兑换」栏目。")

    tabber = None
    sibling = _next_element_sibling(heading)
    while sibling is not None:
        if "tabber" in sibling.classes:
            tabber = sibling
            break
        sibling = _next_element_sibling(sibling)
    if tabber is None:
        raise ScrapeError("没有找到活动兑换的素材标签页。")

    panels = list(tabber.find_all("div", class_contains="tabber__panel"))
    if not panels:
        raise ScrapeError("没有找到活动兑换表格。")

    tabs = []
    for panel in panels[:3]:
        panel_id = panel.attrs.get("id", "")
        tabs.append(panel_id.removeprefix("tabber-") or f"素材{len(tabs) + 1}")

    merged: dict[str, list[float]] = {}
    skipped_unlimited = 0
    column_count = min(3, len(panels))

    for column, panel in enumerate(panels[:3]):
        table = panel.find_first("table")
        if table is None:
            continue
        rows = list(table.find_all("tr"))
        for row in rows:
            cells = [
                child for child in row.children
                if isinstance(child, _HtmlNode) and child.tag in ("td", "th")
            ]
            if len(cells) < 4:
                continue
            if "兑换次数" in cells[2].text_content() or "可兑换道具" in cells[1].text_content():
                continue

            name_anchors = [
                anchor for anchor in cells[1].find_all("a")
                if not anchor.has_ancestor("small")
            ]
            name = ""
            for anchor in reversed(name_anchors):
                candidate = re.sub(r"\s+", " ", anchor.text_content()).strip()
                if candidate and not candidate.startswith("文件:"):
                    name = candidate
                    break
            if not name:
                name = re.sub(
                    r"\s+", " ", cells[1].text_content(skip_tags={"small"})
                ).strip()
            if not name or "勾选素材总计需要" in name or "总计需要" in name:
                continue

            count_text = cells[2].text_content().strip()
            if "----" in count_text or "——" in count_text or "—" in count_text:
                skipped_unlimited += 1
                continue
            count_match = re.search(r"(\d[\d,]*)\s*次", count_text)
            if not count_match:
                continue
            count = int(count_match.group(1).replace(",", ""))

            prices = re.findall(r"\d[\d,]*(?:\.\d+)?", cells[3].text_content())
            if not prices:
                continue
            unit_price = float(prices[-1].replace(",", ""))
            if not math.isfinite(unit_price):
                continue

            amount = count * unit_price
            merged_name = normalize_shop_item_name(name)
            if not merged_name:
                continue
            costs = merged.setdefault(merged_name, [0.0, 0.0, 0.0])
            if column < column_count:
                costs[column] += amount

    items: list[tuple[str, list[float]]] = []
    for name, costs in merged.items():
        cleaned_costs = []
        for value in costs:
            rounded = round(float(value), 6)
            cleaned_costs.append(int(rounded) if abs(rounded - round(rounded)) < 1e-9 else rounded)
        items.append((name, cleaned_costs))

    if not items:
        raise ScrapeError("网页中没有解析到可兑换道具，请确认页面结构是否已变化。")

    return ScrapedShop(items=items, tabs=tabs, skipped_unlimited=skipped_unlimited)


def scrape_shop_from_url(url: str) -> ScrapedShop:
    return parse_shop_html(fetch_page(url))


# ---------------------------------------------------------------------------
# 滚动容器
# ---------------------------------------------------------------------------


class ScrollableFrame(tk.Frame):
    def __init__(self, master: tk.Misc):
        super().__init__(master, bg=BG)
        self.canvas = tk.Canvas(self, bg=BG, highlightthickness=0, bd=0)
        self.scrollbar = tk.Scrollbar(
            self,
            orient="vertical",
            command=self.canvas.yview,
            width=10,
            relief="flat",
            bd=0,
            troughcolor=BG,
            bg="#D8D3C9",
            activebackground="#BEB8AC",
        )
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")
        self._scrollbar_visible = True
        self._scroll_check_job: str | None = None
        self.inner = tk.Frame(self.canvas, bg=BG)
        self.window_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._on_inner_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

    def _on_inner_configure(self, _event: tk.Event) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self._schedule_scrollbar_check()

    def _on_canvas_configure(self, event: tk.Event) -> None:
        self.canvas.itemconfigure(self.window_id, width=event.width)
        self._schedule_scrollbar_check()

    def _schedule_scrollbar_check(self) -> None:
        if self._scroll_check_job is not None:
            return
        self._scroll_check_job = self.after_idle(self._sync_scrollbar)

    def _sync_scrollbar(self) -> None:
        self._scroll_check_job = None
        content_h = self.inner.winfo_reqheight()
        view_h = self.canvas.winfo_height()
        needed = content_h > view_h + 2
        if needed == self._scrollbar_visible:
            return
        self._scrollbar_visible = needed
        if needed:
            self.scrollbar.pack(side="right", fill="y")
        else:
            self.scrollbar.pack_forget()

    def _on_mousewheel(self, event: tk.Event) -> None:
        # 仅当鼠标位于本窗口且内容高于视口时滚动
        if self.canvas.winfo_containing(event.x_root, event.y_root) is None:
            return
        content_h = self.inner.winfo_reqheight()
        if content_h <= self.canvas.winfo_height():
            return
        self.canvas.yview_scroll(int(-event.delta / 120), "units")


# ---------------------------------------------------------------------------
# 主程序
# ---------------------------------------------------------------------------


class FgoCalculatorApp:
    def __init__(self, root: tk.Tk, state_path: Path | None = None):
        self.root = root
        self.state_path = state_path or default_state_path()
        self.root.title(f"{APP_TITLE} v{APP_VERSION}")
        self.root.configure(bg=BG)
        self._set_window_geometry()
        self._set_icon()

        self.language = "zh"
        self._i18n_widgets: list[tuple[tk.Widget, str]] = []

        self.family = "Microsoft YaHei UI"
        self.number_family = "Segoe UI"
        available = set(tkfont.families(root))
        if self.family not in available:
            self.family = "Microsoft YaHei" if "Microsoft YaHei" in available else "TkDefaultFont"
        if self.number_family not in available:
            self.number_family = self.family

        self.table_font = tkfont.Font(root=root, family=self.family, size=10)
        self.table_num_font = tkfont.Font(root=root, family=self.number_family, size=10)
        self.item_col_width = max(220, self.table_font.measure("测" * 15) + 24)
        self.num_col_width = max(100, self.table_num_font.measure("88,888,888") + 28)

        self._suspend_events = True
        self._dirty = False
        self._save_job: str | None = None
        self._clock_job: str | None = None
        self._last_results: dict[str, Any] | None = None
        self._save_failed = False
        self._scrollframe: ScrollableFrame | None = None
        self._closing = False
        self._scraping = False
        self._scrape_queue: queue.Queue[tuple[ScrapedShop | None, str | None]] = queue.Queue()

        self.item_vars: list[dict[str, Any]] = []
        self.held_vars: list[tk.StringVar] = []
        self.bonus_count_vars: list[tk.StringVar] = []
        self.bonus_rate_vars: list[tk.StringVar] = []
        self.base_drop_vars: list[tk.StringVar] = []
        self.stack_vars: list[tk.StringVar] = []
        self.need_result_vars: list[tk.StringVar] = []
        self.per_run_vars: list[tk.StringVar] = []
        self.runs_vars: list[tk.StringVar] = []
        self.expected_vars: list[tk.StringVar] = []
        self.decision_labels: list[tk.Label] = []
        self._table_rows: list[list[tk.Widget | None]] = []
        self._table_cell_base: dict[tuple[int, int], str] = {}
        self._header_cells: list[tk.Widget] = []
        self._header_base: list[str] = []
        self._active_highlight: tuple[int, int] | None = None

        self._build_ui()
        self._collect_static_i18n()
        self._load_state()

        self._suspend_events = False
        self._apply_language(announce=False, persist=False)
        self._schedule_clock()

        if self._last_results is None:
            self.refresh(initial=True)
        else:
            self._set_status(
                self._t("已恢复上次关闭时的数据 · 点击刷新可按当前时间重算"),
                "neutral",
            )

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.bind("<Control-r>", lambda _e: self.refresh())
        self.root.bind("<Control-R>", lambda _e: self.refresh())
        self.root.bind_all("<Button-1>", self._on_global_click, add="+")

    # ------------------------------------------------------------------
    # 窗口与基础控件
    # ------------------------------------------------------------------

    def _set_window_geometry(self) -> None:
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        width = min(1000, max(920, screen_w - 160))
        height = min(1270, max(720, screen_h - 100))
        x = max(0, (screen_w - width) // 2)
        y = max(0, (screen_h - height) // 2 - 15)
        self.root.geometry(f"{width}x{height}+{x}+{y}")
        self.root.minsize(940, 700)

    def _set_icon(self) -> None:
        try:
            data = base64.b64decode(APP_ICON_B64)
            self._icon = tk.PhotoImage(data=data)
            self.root.iconphoto(True, self._icon)
        except Exception:
            self._icon = None

    def _font(self, size: int, weight: str = "normal") -> tuple[str, int, str]:
        return (self.family, size, weight)

    def _num_font(self, size: int, weight: str = "normal") -> tuple[str, int, str]:
        return (self.number_family, size, weight)

    def _t(self, text: str, **kwargs: Any) -> str:
        return translate_text(self.language, text, **kwargs)

    def _localize_error(self, message: str) -> str:
        if self.language == "zh" or not message:
            return message
        if message in I18N.get("en", {}):
            return self._t(message)
        patterns = (
            (r"^「(.+)」需要填写数字。$", "「{field}」需要填写数字。", ("field",)),
            (r"^「(.+)」需要填写有限数字。$", "「{field}」需要填写有限数字。", ("field",)),
            (r"^「(.+)」不能是负数。$", "「{field}」不能是负数。", ("field",)),
            (
                r"^「(.+)」的单局堆数必须大于 0，才能计算单局期望收益。$",
                "「{col}」的单局堆数必须大于 0，才能计算单局期望收益。",
                ("col",),
            ),
            (r"^网页请求失败：HTTP (\d+)。$", "网页请求失败：HTTP {code}。", ("code",)),
            (r"^无法连接网页：(.+)$", "无法连接网页：{reason}", ("reason",)),
        )
        for pattern, template, names in patterns:
            match = re.match(pattern, message)
            if match:
                values = dict(zip(names, match.groups()))
                if "col" in values:
                    values["col"] = self._t(values["col"])
                return self._t(template, **values)
        return message

    def _update_window_title(self) -> None:
        self.root.title(f"{self._t(APP_TITLE)} v{APP_VERSION}")

    def _collect_static_i18n(self) -> None:
        keys = set(I18N.get("en", {}).keys())
        self._i18n_widgets = []

        def walk(widget: tk.Misc) -> None:
            for child in widget.winfo_children():
                if isinstance(child, (tk.Label, tk.Button)):
                    if child in (self.language_button, self.scrape_button):
                        pass
                    else:
                        try:
                            text = child.cget("text")
                        except tk.TclError:
                            text = ""
                        if isinstance(text, str) and text in keys:
                            self._i18n_widgets.append((child, text))
                walk(child)

        walk(self.root)

    def _update_last_refresh_label(self) -> None:
        if self._last_results is None:
            time_text = "—"
        else:
            time_text = self._format_iso(self._last_results.get("last_refresh"))
        self.last_refresh_var.set(self._t("上次刷新：{time}", time=time_text))

    def _apply_language(self, announce: bool = True, persist: bool = True) -> None:
        self._update_window_title()
        for widget, source in self._i18n_widgets:
            try:
                widget.configure(text=self._t(source))
            except tk.TclError:
                pass
        self.language_button.configure(text=LANGUAGE_LABELS[self.language])
        self.scrape_button.configure(
            text=self._t("抓取中…") if self._scraping else self._t("抓取网页")
        )
        self._update_clock()
        if self._last_results is not None:
            self._render_results(self._last_results)
        else:
            self.countdown_note_var.set(self._t("按小时向下取整"))
            self.ap_note_var.set(self._t("每小时恢复 12 AP"))
            self._update_last_refresh_label()
        if announce:
            if self._scraping:
                self._set_status(self._t("正在抓取活动页面，请稍候…"), "neutral")
            else:
                self._set_status(self._t("语言已切换"), "neutral")
        if persist:
            self._save_state()

    def cycle_language(self) -> None:
        try:
            index = LANGUAGE_ORDER.index(self.language)
        except ValueError:
            index = 0
        self.language = LANGUAGE_ORDER[(index + 1) % len(LANGUAGE_ORDER)]
        self._apply_language(announce=True, persist=True)

    def _card(self, parent: tk.Misc, **kwargs: Any) -> tk.Frame:
        return tk.Frame(
            parent,
            bg=CARD,
            bd=0,
            highlightthickness=1,
            highlightbackground=BORDER,
            **kwargs,
        )

    def _entry(
        self,
        parent: tk.Misc,
        var: tk.StringVar,
        justify: str = "center",
        font: tuple[str, int, str] | None = None,
        width: int = 10,
        bordered: bool = True,
    ) -> tk.Entry:
        entry = tk.Entry(
            parent,
            textvariable=var,
            width=width,
            font=font or self._font(10),
            bg=INPUT_BG,
            fg=INK,
            disabledbackground=INPUT_BG,
            relief="flat",
            bd=0,
            highlightthickness=1 if bordered else 0,
            highlightbackground=INPUT_BORDER if bordered else INPUT_BG,
            highlightcolor=ACCENT,
            insertbackground=INK,
            selectbackground="#CBD5C6",
            selectforeground=INK,
            justify=justify,
        )
        entry.bind(
            "<FocusIn>",
            lambda e: e.widget.configure(highlightbackground=ACCENT, bg=INPUT_FOCUS_BG),
        )
        entry.bind(
            "<FocusOut>",
            lambda e: e.widget.configure(highlightbackground=INPUT_BORDER, bg=INPUT_BG),
        )
        return entry

    def _output(
        self,
        parent: tk.Misc,
        var: tk.StringVar,
        bold: bool = False,
        size: int = 10,
    ) -> tk.Label:
        return tk.Label(
            parent,
            textvariable=var,
            bg=OUTPUT_BG,
            fg=INK,
            font=self._font(size, "bold" if bold else "normal"),
            anchor="center",
            bd=0,
            highlightthickness=0,
            padx=4,
            pady=1,
        )

    def _new_string_var(self, value: str = "") -> tk.StringVar:
        var = tk.StringVar(value=value)
        var.trace_add("write", self._on_edit)
        return var

    def _configure_table_columns(self, frame: tk.Frame) -> None:
        # 商店物品列固定容纳 15 个汉字；其余四列以 8 位数字为最小宽度并填满剩余空间。
        frame.grid_columnconfigure(0, weight=0, minsize=self.item_col_width)
        for j in range(1, 5):
            frame.grid_columnconfigure(j, weight=1, minsize=self.num_col_width)

    def _legend_swatch(self, parent: tk.Misc, color: str, border: bool = False) -> tk.Frame:
        outer = tk.Frame(parent, bg=CARD)
        swatch = tk.Frame(
            outer,
            bg=color,
            width=12,
            height=12,
            highlightthickness=1 if border else 0,
            highlightbackground="#D9D4CA",
        )
        swatch.pack()
        swatch.pack_propagate(False)
        return outer

    # ------------------------------------------------------------------
    # 界面构建
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        self._scrollframe = ScrollableFrame(self.root)
        self._scrollframe.pack(fill="both", expand=True)
        body = tk.Frame(self._scrollframe.inner, bg=BG)
        body.pack(fill="both", expand=True, padx=30, pady=(18, 6))
        body.grid_columnconfigure(0, weight=1)

        self._build_header(body)
        self._build_controls(body)
        self._build_status_line(body)
        self._build_table(body)

    def _build_header(self, parent: tk.Frame) -> None:
        header = tk.Frame(parent, bg=BG)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        left = tk.Frame(header, bg=BG)
        left.grid(row=0, column=0, sticky="w")
        accent = tk.Frame(left, bg=ACCENT, width=4, height=40)
        accent.pack(side="left", fill="y", padx=(0, 14))
        accent.pack_propagate(False)
        title_stack = tk.Frame(left, bg=BG)
        title_stack.pack(side="left", anchor="w")
        tk.Label(
            title_stack,
            text=APP_TITLE,
            bg=BG,
            fg=INK,
            font=self._font(22, "bold"),
            anchor="w",
        ).pack(anchor="w", pady=(2, 0))
        tk.Label(
            title_stack,
            text=f"计算活动剩余 AP、商店材料缺口与完成可行性  ·  v{APP_VERSION}",
            bg=BG,
            fg=MUTED,
            font=self._font(8),
            anchor="w",
        ).pack(anchor="w", pady=(2, 0))

        right_header = tk.Frame(header, bg=BG)
        right_header.grid(row=0, column=1, sticky="e")
        self.language_button = tk.Button(
            right_header,
            text=LANGUAGE_LABELS["zh"],
            command=self.cycle_language,
            bg="#ECE9E1",
            fg=MUTED,
            activebackground="#E1DDD3",
            activeforeground=INK,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(9),
            cursor="hand2",
            padx=12,
            pady=7,
        )
        self.language_button.pack(side="left", padx=(0, 10))
        self.language_button.bind(
            "<Enter>", lambda _e: self.language_button.configure(bg="#E1DDD3")
        )
        self.language_button.bind(
            "<Leave>", lambda _e: self.language_button.configure(bg="#ECE9E1")
        )

        self.changelog_button = tk.Button(
            right_header,
            text="更新日志",
            command=self.show_changelog,
            bg="#ECE9E1",
            fg=MUTED,
            activebackground="#E1DDD3",
            activeforeground=INK,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(9),
            cursor="hand2",
            padx=12,
            pady=7,
        )
        self.changelog_button.pack(side="left", padx=(0, 10))
        self.changelog_button.bind(
            "<Enter>", lambda _e: self.changelog_button.configure(bg="#E1DDD3")
        )
        self.changelog_button.bind(
            "<Leave>", lambda _e: self.changelog_button.configure(bg="#ECE9E1")
        )

        clock = tk.Frame(right_header, bg="#ECE9E1", padx=16, pady=8)
        clock.pack(side="left")
        top = tk.Frame(clock, bg="#ECE9E1")
        top.pack(anchor="w")
        tk.Label(
            top,
            text="●",
            bg="#ECE9E1",
            fg=ACCENT,
            font=(self.family, 8),
        ).pack(side="left", padx=(0, 5))
        tk.Label(
            top,
            text="当前时间",
            bg="#ECE9E1",
            fg=MUTED,
            font=self._font(8),
        ).pack(side="left")
        self.clock_var = tk.StringVar(value="正在获取…")
        tk.Label(
            clock,
            textvariable=self.clock_var,
            bg="#ECE9E1",
            fg=INK,
            font=self._font(11, "bold"),
            anchor="w",
        ).pack(anchor="w", pady=(2, 0))

    def _build_controls(self, parent: tk.Frame) -> None:
        card = self._card(parent)
        card.grid(row=1, column=0, sticky="ew", pady=(14, 0))
        inner = tk.Frame(card, bg=CARD)
        inner.pack(fill="x", padx=20, pady=8)
        inner.grid_columnconfigure(0, weight=0, minsize=300)
        inner.grid_columnconfigure(1, weight=0)
        inner.grid_columnconfigure(2, weight=0, minsize=160)
        inner.grid_columnconfigure(3, weight=0, minsize=180)
        inner.grid_columnconfigure(4, weight=1)

        # 活动结束日期
        date_box = tk.Frame(inner, bg=CARD)
        date_box.grid(row=0, column=0, sticky="w")
        tk.Label(
            date_box,
            text="活动结束日期",
            bg=CARD,
            fg=MUTED,
            font=self._font(9, "bold"),
            anchor="w",
        ).pack(anchor="w")
        date_row = tk.Frame(date_box, bg=CARD)
        date_row.pack(anchor="w", pady=(5, 0))
        self.end_date_var = self._new_string_var("")
        self.end_date_entry = self._entry(
            date_row,
            self.end_date_var,
            justify="center",
            font=self._font(12, "bold"),
            width=14,
        )
        self.end_date_entry.pack(side="left", ipady=2)
        tk.Label(
            date_box,
            text="YYYY.MM.DD · 结束当天 14:00 截止",
            bg=CARD,
            fg=FAINT,
            font=self._font(8),
            anchor="w",
        ).pack(anchor="w", pady=(3, 0))

        divider = tk.Frame(inner, bg=LINE, width=1, height=58)
        divider.grid(row=0, column=1, sticky="ns", padx=(24, 24))
        divider.grid_propagate(False)

        # 倒计时
        countdown_box = tk.Frame(inner, bg=CARD)
        countdown_box.grid(row=0, column=2, sticky="w")
        tk.Label(
            countdown_box,
            text="倒计时",
            bg=CARD,
            fg=MUTED,
            font=self._font(9, "bold"),
            anchor="w",
        ).pack(anchor="w")
        cd_value = tk.Frame(countdown_box, bg=CARD)
        cd_value.pack(anchor="w", pady=(2, 0))
        self.hours_var = tk.StringVar(value="—")
        tk.Label(
            cd_value,
            textvariable=self.hours_var,
            bg=CARD,
            fg=INK,
            font=self._num_font(21, "bold"),
        ).pack(side="left", anchor="s")
        tk.Label(
            cd_value,
            text=" 小时",
            bg=CARD,
            fg=MUTED,
            font=self._font(8),
        ).pack(side="left", anchor="s", padx=(2, 0), pady=(0, 3))
        self.countdown_note_var = tk.StringVar(value="按小时向下取整")
        self.countdown_note_label = tk.Label(
            countdown_box,
            textvariable=self.countdown_note_var,
            bg=CARD,
            fg=FAINT,
            font=self._font(8),
            anchor="w",
        )
        self.countdown_note_label.pack(anchor="w", pady=(2, 0))

        # 剩余 AP
        ap_box = tk.Frame(inner, bg=CARD)
        ap_box.grid(row=0, column=3, sticky="w")
        tk.Label(
            ap_box,
            text="剩余 AP",
            bg=CARD,
            fg=MUTED,
            font=self._font(9, "bold"),
            anchor="w",
        ).pack(anchor="w")
        ap_value = tk.Frame(ap_box, bg=CARD)
        ap_value.pack(anchor="w", pady=(2, 0))
        self.ap_var = tk.StringVar(value="—")
        tk.Label(
            ap_value,
            textvariable=self.ap_var,
            bg=CARD,
            fg=INK,
            font=self._num_font(20, "bold"),
        ).pack(side="left", anchor="s")
        tk.Label(
            ap_value,
            text=" 点",
            bg=CARD,
            fg=MUTED,
            font=self._font(8),
        ).pack(side="left", anchor="s", padx=(2, 0), pady=(0, 3))
        self.ap_note_var = tk.StringVar(value="每小时恢复 12 AP")
        tk.Label(
            ap_box,
            textvariable=self.ap_note_var,
            bg=CARD,
            fg=FAINT,
            font=self._font(8),
            anchor="w",
        ).pack(anchor="w", pady=(2, 0))

        # 刷新按钮
        button_box = tk.Frame(inner, bg=CARD)
        button_box.grid(row=0, column=4, sticky="e")
        self.refresh_button = tk.Button(
            button_box,
            text="↻  刷新计算",
            command=self.refresh,
            bg=ACCENT,
            fg=BUTTON_TEXT,
            activebackground=ACCENT_DARK,
            activeforeground=BUTTON_TEXT,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(10, "bold"),
            cursor="hand2",
            padx=22,
            pady=8,
        )
        self.refresh_button.pack(anchor="e")
        self.refresh_button.bind(
            "<Enter>", lambda _e: self.refresh_button.configure(bg=ACCENT_DARK)
        )
        self.refresh_button.bind(
            "<Leave>", lambda _e: self.refresh_button.configure(bg=ACCENT)
        )
        tk.Label(
            button_box,
            text="按当前时间重新计算 · Ctrl+R",
            bg=CARD,
            fg=FAINT,
            font=self._font(8),
            anchor="e",
        ).pack(anchor="e", pady=(4, 0))

    def _build_status_line(self, parent: tk.Frame) -> None:
        status = tk.Frame(parent, bg=BG)
        status.grid(row=2, column=0, sticky="ew", pady=(6, 5))
        status.grid_columnconfigure(1, weight=1)
        self.status_dot = tk.Label(
            status,
            text="●",
            bg=BG,
            fg=MUTED,
            font=(self.family, 8),
        )
        self.status_dot.grid(row=0, column=0, sticky="w", padx=(2, 6))
        self.status_var = tk.StringVar(value="")
        self.status_label = tk.Label(
            status,
            textvariable=self.status_var,
            bg=BG,
            fg=MUTED,
            font=self._font(9),
            anchor="w",
        )
        self.status_label.grid(row=0, column=1, sticky="w")
        self.last_refresh_var = tk.StringVar(value="上次刷新：—")
        tk.Label(
            status,
            textvariable=self.last_refresh_var,
            bg=BG,
            fg=FAINT,
            font=self._font(8),
            anchor="e",
        ).grid(row=0, column=2, sticky="e", padx=(10, 2))

    def _build_table(self, parent: tk.Frame) -> None:
        card = self._card(parent)
        card.grid(row=3, column=0, sticky="nsew", pady=(0, 0))
        card.grid_columnconfigure(0, weight=1)
        inner = tk.Frame(card, bg=CARD)
        inner.pack(fill="both", expand=True, padx=16, pady=(10, 8))

        heading = tk.Frame(inner, bg=CARD)
        heading.pack(fill="x", pady=(0, 4))
        left = tk.Frame(heading, bg=CARD)
        left.pack(side="left")
        tk.Label(
            left,
            text="商店材料与兑换测算",
            bg=CARD,
            fg=INK,
            font=self._font(14, "bold"),
        ).pack(side="left")
        tk.Label(
            left,
            text=f"  {ITEM_ROWS} 行可填写",
            bg=CARD,
            fg=FAINT,
            font=self._font(9),
        ).pack(side="left", pady=(4, 0), padx=(0, 10))
        self.clear_button = tk.Button(
            left,
            text="一键清除",
            command=self.clear_inputs,
            bg="#F2E7E2",
            fg=RED_TEXT,
            activebackground="#EAD8D2",
            activeforeground=RED_TEXT,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(9),
            cursor="hand2",
            padx=9,
            pady=3,
        )
        self.clear_button.pack(side="left")
        self.clear_button.bind(
            "<Enter>", lambda _e: self.clear_button.configure(bg="#EAD8D2")
        )
        self.clear_button.bind(
            "<Leave>", lambda _e: self.clear_button.configure(bg="#F2E7E2")
        )

        right = tk.Frame(heading, bg=CARD)
        right.pack(side="right")
        tk.Label(
            right,
            text="Mooncell活动页面",
            bg=CARD,
            fg=MUTED,
            font=self._font(9),
        ).pack(side="left", padx=(0, 6))
        self.url_var = tk.StringVar(value="")
        self.url_var.trace_add("write", self._on_url_edit)
        self.url_entry = self._entry(
            right,
            self.url_var,
            justify="left",
            font=self._font(9),
            width=40,
        )
        self.url_entry.pack(side="left", ipady=2)
        self.scrape_button = tk.Button(
            right,
            text="抓取网页",
            command=self.start_scrape,
            bg="#E8E3D6",
            fg=ACCENT_DARK,
            activebackground="#DAD3C3",
            activeforeground=ACCENT_DARK,
            disabledforeground=FAINT,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(9, "bold"),
            cursor="hand2",
            padx=12,
            pady=3,
        )
        self.scrape_button.pack(side="left", padx=(8, 0))
        self.scrape_button.bind(
            "<Enter>",
            lambda _e: self.scrape_button.configure(bg="#DAD3C3")
            if self.scrape_button.cget("state") != "disabled"
            else None,
        )
        self.scrape_button.bind(
            "<Leave>",
            lambda _e: self.scrape_button.configure(bg="#E8E3D6")
            if self.scrape_button.cget("state") != "disabled"
            else None,
        )

        # 用一层浅色网格把整张表连成一个整体，避免单元格像一块块浮在白底上。
        table_shell = tk.Frame(inner, bg=GRID)
        table_shell.pack(fill="x")
        table_inner = tk.Frame(table_shell, bg=GRID)
        table_inner.pack(fill="x", padx=1, pady=1)

        header = tk.Frame(table_inner, bg=GRID)
        header.pack(fill="x")
        self._configure_table_columns(header)
        headers = ("商店物品", "金", "银", "铜", "点数")
        header_colors = (INK, "#8B754A", "#737E80", "#966C54", "#667B64")
        for j, label in enumerate(headers):
            cell = tk.Label(
                header,
                text=label,
                bg=HEADER_BG,
                fg=header_colors[j],
                font=self._font(11, "bold"),
                anchor="center",
                padx=2,
                pady=5,
            )
            cell.grid(row=0, column=j, sticky="nsew", padx=(0, 1), pady=(0, 1))
            self._header_cells.append(cell)
            self._header_base.append(HEADER_BG)

        rows_frame = tk.Frame(table_inner, bg=GRID)
        rows_frame.pack(fill="x")

        # 29 行商店物品
        for i in range(ITEM_ROWS):
            row = tk.Frame(rows_frame, bg=GRID)
            row.pack(fill="x")
            self._configure_table_columns(row)
            name_var = self._new_string_var("")
            item_entry = self._entry(
                row,
                name_var,
                justify="center",
                font=self._font(10),
                width=12,
                bordered=False,
            )
            item_entry.grid(row=0, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1), ipady=0)
            need_vars: list[tk.StringVar] = []
            need_entries: list[tk.Widget] = []
            for j in range(4):
                var = self._new_string_var("")
                entry = self._entry(
                    row,
                    var,
                    justify="center",
                    font=self._num_font(10),
                    width=8,
                    bordered=False,
                )
                entry.grid(
                    row=0,
                    column=j + 1,
                    sticky="nsew",
                    padx=(0, 1),
                    pady=(0, 1),
                    ipady=0,
                )
                need_vars.append(var)
                need_entries.append(entry)
            self.item_vars.append({"name_var": name_var, "needs": need_vars})
            self._register_table_row([item_entry, *need_entries])

        # 细窄的鼠尾草色分隔带，让“物品清单”和“库存/加成/测算”形成两个清晰的区块。
        summary_band = tk.Frame(rows_frame, bg="#B6C3B0", height=2)
        summary_band.pack(fill="x")

        # 汇总行：已持有
        self._build_summary_row(
            rows_frame,
            "已持有",
            input_vars=self.held_vars,
            label_bg=SUMMARY_HEAD_BG,
        )
        # 还需要
        self.need_result_vars = [tk.StringVar(value="—") for _ in range(4)]
        self._build_summary_row(
            rows_frame,
            "还需要",
            output_vars=self.need_result_vars,
            bold=True,
            label_bg=SUMMARY_HEAD_BG,
        )
        # 加成数量
        self._build_summary_row(rows_frame, "加成数量", input_vars=self.bonus_count_vars)
        # 加成倍率
        self._build_summary_row(rows_frame, "加成倍率", input_vars=self.bonus_rate_vars)
        # 基础掉落
        self._build_summary_row(rows_frame, "基础掉落", input_vars=self.base_drop_vars)
        # 单局堆数
        self._build_summary_row(
            rows_frame,
            "单局堆数",
            input_vars=self.stack_vars,
        )
        # 单局期望收益
        self.per_run_vars = [tk.StringVar(value="—") for _ in range(4)]
        self._build_summary_row(
            rows_frame,
            "单局期望收益",
            output_vars=self.per_run_vars,
        )
        # 期望完成局数
        self.runs_vars = [tk.StringVar(value="—") for _ in range(4)]
        self._build_summary_row(
            rows_frame,
            "期望完成局数",
            output_vars=self.runs_vars,
        )
        # 活动期间期望收益
        self.expected_vars = [tk.StringVar(value="—") for _ in range(4)]
        self._build_summary_row(
            rows_frame,
            "活动期间期望收益",
            output_vars=self.expected_vars,
            bold=True,
        )
        # 是否可完成
        self._build_decision_row(rows_frame)

        note = tk.Label(
            inner,
            text=(
                "单局期望收益 = 基础掉落 + 加成数量 × 加成倍率 × 单局堆数"
                "（点数：基础掉落 × (1 + 加成数量 × 加成倍率)）\n"
                "活动期间期望收益 = 剩余 AP ÷ 40 × 单局收益；期望局数向上取整，其余向下取整；"
                "绿 = 可完成，红 = 不可完成。"
            ),
            bg=CARD,
            fg=FAINT,
            font=self._font(9),
            justify="left",
            anchor="w",
            wraplength=1080,
        )
        note.pack(fill="x", pady=(3, 0))

        # 让脚注随窗口宽度换行
        def _resize_note(event: tk.Event) -> None:
            note.configure(wraplength=max(600, event.width - 8))

        inner.bind("<Configure>", _resize_note, add="+")

    def _build_summary_row(
        self,
        parent: tk.Frame,
        label: str,
        input_vars: list[tk.StringVar] | None = None,
        output_vars: list[tk.StringVar] | None = None,
        bold: bool = False,
        label_bg: str = SUMMARY_LABEL_BG,
    ) -> None:
        frame = tk.Frame(parent, bg=GRID)
        frame.pack(fill="x")
        self._configure_table_columns(frame)
        row_label = tk.Label(
            frame,
            text=label,
            bg=label_bg,
            fg=INK,
            font=self._font(10, "bold" if bold else "normal"),
            anchor="center",
            padx=11,
            pady=0,
        )
        row_label.grid(row=0, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        cells: list[tk.Widget] = [row_label]
        for j in range(4):
            if input_vars is not None:
                var = self._new_string_var("")
                input_vars.append(var)
                entry = self._entry(
                    frame,
                    var,
                    justify="center",
                    font=self._num_font(10, "bold" if bold else "normal"),
                    width=8,
                    bordered=False,
                )
                entry.grid(
                    row=0,
                    column=j + 1,
                    sticky="nsew",
                    padx=(0, 1),
                    pady=(0, 1),
                    ipady=0,
                )
                cells.append(entry)
            else:
                var = output_vars[j] if output_vars is not None else self._new_string_var("—")
                label_widget = self._output(
                    frame,
                    var,
                    bold=bold,
                    size=10,
                )
                label_widget.grid(
                    row=0,
                    column=j + 1,
                    sticky="nsew",
                    padx=(0, 1),
                    pady=(0, 1),
                )
                cells.append(label_widget)
        self._register_table_row(cells)

    def _build_decision_row(self, parent: tk.Frame) -> None:
        frame = tk.Frame(parent, bg=GRID)
        frame.pack(fill="x")
        self._configure_table_columns(frame)
        row_label = tk.Label(
            frame,
            text="是否可完成",
            bg=SUMMARY_LABEL_BG,
            fg=INK,
            font=self._font(10, "bold"),
            anchor="center",
            padx=11,
            pady=0,
        )
        row_label.grid(row=0, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
        for j in range(4):
            label = tk.Label(
                frame,
                text="—",
                bg="#F3F0E9",
                fg=FAINT,
                font=self._font(10, "bold"),
                anchor="center",
                padx=4,
                pady=0,
            )
            label.grid(row=0, column=j + 1, sticky="nsew", padx=(0, 1), pady=(0, 1))
            self.decision_labels.append(label)
        # 判定格保持绿色/红色状态，不参与行列底色覆盖。
        self._register_table_row([row_label, None, None, None, None])

    # ------------------------------------------------------------------
    # 行列高亮与编辑焦点
    # ------------------------------------------------------------------

    def _register_table_row(self, cells: list[tk.Widget | None]) -> None:
        row_index = len(self._table_rows)
        self._table_rows.append(cells)
        for col, widget in enumerate(cells):
            if widget is None:
                continue
            try:
                self._table_cell_base[(row_index, col)] = widget.cget("bg")
            except tk.TclError:
                continue
            if isinstance(widget, tk.Entry):
                widget._fgo_cell = (row_index, col)
                widget.bind(
                    "<FocusIn>",
                    lambda _e, r=row_index, c=col: self._apply_cell_highlight(r, c),
                    add="+",
                )
                widget.bind(
                    "<FocusOut>",
                    lambda _e: self.root.after_idle(self._refresh_highlight_from_focus),
                    add="+",
                )

    def _apply_cell_highlight(self, row: int, col: int) -> None:
        self._active_highlight = (row, col)
        for r, cells in enumerate(self._table_rows):
            for c, widget in enumerate(cells):
                if widget is None:
                    continue
                if r == row and c == col:
                    bg = CELL_HIGHLIGHT_BG
                elif r == row:
                    bg = ROW_HIGHLIGHT_BG
                elif c == col:
                    bg = COL_HIGHLIGHT_BG
                else:
                    bg = self._table_cell_base.get((r, c), widget.cget("bg"))
                try:
                    widget.configure(bg=bg)
                except tk.TclError:
                    pass
        for c, header_cell in enumerate(self._header_cells):
            try:
                header_cell.configure(
                    bg=HEADER_HIGHLIGHT_BG if c == col else self._header_base[c]
                )
            except tk.TclError:
                pass

    def _clear_table_highlight(self) -> None:
        self._active_highlight = None
        for (row, col), bg in self._table_cell_base.items():
            try:
                self._table_rows[row][col].configure(bg=bg)
            except (tk.TclError, AttributeError):
                pass
        for col, header_cell in enumerate(self._header_cells):
            try:
                header_cell.configure(bg=self._header_base[col])
            except tk.TclError:
                pass

    def _refresh_highlight_from_focus(self) -> None:
        if self._closing:
            return
        try:
            focused = self.root.focus_get()
        except (tk.TclError, KeyError):
            focused = None
        cell = getattr(focused, "_fgo_cell", None) if focused is not None else None
        if cell is None:
            self._clear_table_highlight()
        else:
            self._apply_cell_highlight(*cell)

    def _on_global_click(self, event: tk.Event) -> None:
        try:
            if event.widget.winfo_toplevel() is not self.root:
                return
        except (tk.TclError, AttributeError):
            return
        if isinstance(event.widget, (tk.Entry, tk.Button, tk.Scrollbar)):
            return
        self.root.after_idle(self._release_editing_focus)

    def _release_editing_focus(self) -> None:
        try:
            focused = self.root.focus_get()
            if isinstance(focused, tk.Entry):
                self.root.focus_set()
        except (tk.TclError, KeyError):
            pass
        self._refresh_highlight_from_focus()

    # ------------------------------------------------------------------
    # 更新日志
    # ------------------------------------------------------------------

    def show_changelog(self) -> None:
        win = tk.Toplevel(self.root)
        win.title(
            self._t(
                "更新日志 · {title} v{version}",
                title=self._t(APP_TITLE),
                version=APP_VERSION,
            )
        )
        win.configure(bg=BG)
        win.transient(self.root)
        win.resizable(True, True)

        width, height = 700, 560
        self.root.update_idletasks()
        x = self.root.winfo_x() + max(0, (self.root.winfo_width() - width) // 2)
        y = self.root.winfo_y() + max(0, (self.root.winfo_height() - height) // 2)
        win.geometry(f"{width}x{height}+{x}+{y}")
        win.minsize(560, 420)

        outer = tk.Frame(win, bg=BG)
        outer.pack(fill="both", expand=True, padx=22, pady=18)
        tk.Label(
            outer,
            text=self._t("更新日志"),
            bg=BG,
            fg=INK,
            font=self._font(18, "bold"),
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            outer,
            text=self._t(
                "{title}  ·  当前版本 v{version}",
                title=self._t(APP_TITLE),
                version=APP_VERSION,
            ),
            bg=BG,
            fg=MUTED,
            font=self._font(9),
            anchor="w",
        ).pack(fill="x", pady=(3, 12))

        text_frame = tk.Frame(outer, bg=GRID, highlightthickness=1, highlightbackground=BORDER)
        text_frame.pack(fill="both", expand=True)
        text = tk.Text(
            text_frame,
            wrap="word",
            bg=CARD,
            fg=INK,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(10),
            padx=16,
            pady=14,
            spacing1=2,
            spacing3=5,
            cursor="arrow",
        )
        scrollbar = tk.Scrollbar(
            text_frame,
            orient="vertical",
            command=text.yview,
            width=10,
            relief="flat",
            bd=0,
            troughcolor=CARD,
            bg="#D8D3C9",
            activebackground="#BEB8AC",
        )
        text.configure(yscrollcommand=scrollbar.set)
        text.pack(side="left", fill="both", expand=True, padx=1, pady=1)
        scrollbar.pack(side="right", fill="y", padx=(0, 1), pady=1)
        text.insert("1.0", CHANGELOG_TEXTS.get(self.language, CHANGELOG_TEXT))
        text.configure(state="disabled")

        footer = tk.Frame(outer, bg=BG)
        footer.pack(fill="x", pady=(12, 0))
        close = tk.Button(
            footer,
            text=self._t("关闭"),
            command=win.destroy,
            bg=ACCENT,
            fg=BUTTON_TEXT,
            activebackground=ACCENT_DARK,
            activeforeground=BUTTON_TEXT,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(9, "bold"),
            cursor="hand2",
            padx=20,
            pady=6,
        )
        close.pack(side="right")
        win.bind("<Escape>", lambda _e: win.destroy())
        win.protocol("WM_DELETE_WINDOW", win.destroy)
        win.grab_set()
        win.focus_set()

    # ------------------------------------------------------------------
    # 状态读取 / 保存
    # ------------------------------------------------------------------

    def _apply_defaults(self) -> None:
        self.end_date_var.set("2026.11.12")
        self._set_all_entries_from_values(
            items=DEFAULT_ITEMS,
            held=DEFAULT_HELD,
            bonus_count=DEFAULT_BONUS_COUNT,
            bonus_rate=DEFAULT_BONUS_RATE,
            base_drop=DEFAULT_BASE_DROP,
            stacks=DEFAULT_STACKS,
        )

    def _set_all_entries_from_values(
        self,
        items: list[tuple[str, str, str, str, str]],
        held: list[str],
        bonus_count: list[str],
        bonus_rate: list[str],
        base_drop: list[str],
        stacks: list[str],
    ) -> None:
        for i in range(ITEM_ROWS):
            name, c, d, e, f = items[i]
            self._set_var(self._item_name_var(i), name)
            for j, value in enumerate((c, d, e, f)):
                self._set_var(self.item_vars[i]["needs"][j], value)
        for j in range(4):
            self._set_var(self.held_vars[j], held[j])
            self._set_var(self.bonus_count_vars[j], bonus_count[j])
            self._set_var(self.bonus_rate_vars[j], bonus_rate[j])
            self._set_var(self.base_drop_vars[j], base_drop[j])
            self._set_var(self.stack_vars[j], stacks[j])

    def _item_name_var(self, i: int) -> tk.StringVar:
        return self.item_vars[i]["name_var"]

    def _set_var(self, var: tk.StringVar, value: Any) -> None:
        var.set("" if value is None else str(value))

    def _load_state(self) -> None:
        self._apply_defaults()
        loaded = None
        if self.state_path.exists():
            try:
                with self.state_path.open("r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if not isinstance(loaded, dict):
                    raise ValueError("状态文件格式错误")
            except Exception:
                loaded = None

        if loaded:
            input_part = loaded.get("input") if isinstance(loaded.get("input"), dict) else {}
            saved_language = loaded.get("language", "zh")
            if saved_language in LANGUAGE_ORDER:
                self.language = saved_language
            end_date = str(input_part.get("end_date", "2026.11.12"))
            self._set_var(self.end_date_var, end_date)
            self._set_var(self.url_var, input_part.get("url", ""))

            items = input_part.get("items")
            if isinstance(items, list):
                for i in range(min(ITEM_ROWS, len(items))):
                    item = items[i]
                    if not isinstance(item, dict):
                        continue
                    self._set_var(self._item_name_var(i), item.get("name", ""))
                    needs = item.get("needs")
                    if isinstance(needs, list):
                        for j in range(min(4, len(needs))):
                            self._set_var(self.item_vars[i]["needs"][j], needs[j])
            for key, vars_list in (
                ("held", self.held_vars),
                ("bonus_count", self.bonus_count_vars),
                ("bonus_rate", self.bonus_rate_vars),
                ("base_drop", self.base_drop_vars),
                ("stacks", self.stack_vars),
            ):
                values = input_part.get(key)
                if isinstance(values, list):
                    for j in range(min(4, len(values))):
                        self._set_var(vars_list[j], values[j])

            results = loaded.get("results")
            if results_are_valid(results):
                self._last_results = results

    def _collect_inputs(self) -> PlanningInput:
        end_text = self.end_date_var.get().strip()
        if not end_text:
            raise InputError("请填写活动结束日期。")
        end_date = parse_date_text(end_text)

        names: list[str] = []
        needs: list[list[float]] = []
        for i in range(ITEM_ROWS):
            name = self._item_name_var(i).get().strip()
            names.append(name)
            row_values: list[float] = []
            for j in range(4):
                col_label = self._t(COLUMNS[j])
                field = f"{i + 1} · {col_label}"
                if name:
                    field = f"{name} · {col_label}"
                row_values.append(parse_number(self.item_vars[i]["needs"][j].get(), field))
            needs.append(row_values)

        def numbers(vars_list: list[tk.StringVar], label: str) -> list[float]:
            return [
                parse_number(
                    vars_list[j].get(),
                    f"{self._t(label)} · {self._t(COLUMNS[j])}",
                )
                for j in range(4)
            ]

        return PlanningInput(
            end_date=end_date,
            end_text=f"{end_date.year}.{end_date.month:02d}.{end_date.day:02d}",
            names=names,
            needs=needs,
            held=numbers(self.held_vars, "已持有"),
            bonus_count=numbers(self.bonus_count_vars, "加成数量"),
            bonus_rate=numbers(self.bonus_rate_vars, "加成倍率"),
            base_drop=numbers(self.base_drop_vars, "基础掉落"),
            stacks=numbers(self.stack_vars, "单局堆数"),
        )

    def _state_payload(self) -> dict[str, Any]:
        return {
            "app": APP_TITLE,
            "version": APP_VERSION,
            "language": self.language,
            "saved_at": datetime.now().isoformat(timespec="seconds"),
            "input": {
                "end_date": self.end_date_var.get(),
                "url": self.url_var.get(),
                "items": [
                    {
                        "name": self._item_name_var(i).get(),
                        "needs": [self.item_vars[i]["needs"][j].get() for j in range(4)],
                    }
                    for i in range(ITEM_ROWS)
                ],
                "held": [v.get() for v in self.held_vars],
                "bonus_count": [v.get() for v in self.bonus_count_vars],
                "bonus_rate": [v.get() for v in self.bonus_rate_vars],
                "base_drop": [v.get() for v in self.base_drop_vars],
                "stacks": [v.get() for v in self.stack_vars],
            },
            "results": self._last_results,
        }

    def _save_state(self) -> bool:
        try:
            self.state_path.parent.mkdir(parents=True, exist_ok=True)
            payload = self._state_payload()
            tmp = self.state_path.with_suffix(".tmp")
            with tmp.open("w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            os.replace(tmp, self.state_path)
            self._save_failed = False
            return True
        except Exception as exc:
            self._save_failed = True
            self._set_status(self._t("自动保存失败：{error}", error=exc), "error")
            return False

    def _schedule_save(self) -> None:
        if self._save_job is not None:
            try:
                self.root.after_cancel(self._save_job)
            except Exception:
                pass
        self._save_job = self.root.after(700, self._autosave)

    def _autosave(self) -> None:
        self._save_job = None
        self._save_state()

    def _on_edit(self, *_args: Any) -> None:
        if self._suspend_events:
            return
        self._dirty = True
        self._set_status(self._t("输入已修改 · 点击「刷新计算」更新结果"), "warn")
        self._schedule_save()

    def _on_url_edit(self, *_args: Any) -> None:
        if self._suspend_events or self._closing:
            return
        self._schedule_save()

    # ------------------------------------------------------------------
    # 一键清除 / 网页抓取
    # ------------------------------------------------------------------

    def clear_inputs(self) -> None:
        """清空商店物品、需求数量、已持有与加成数量，保留其他参数。"""
        self._suspend_events = True
        try:
            for i in range(ITEM_ROWS):
                self._set_var(self._item_name_var(i), "")
                for j in range(4):
                    self._set_var(self.item_vars[i]["needs"][j], "")
            for vars_list in (self.held_vars, self.bonus_count_vars):
                for var in vars_list:
                    self._set_var(var, "")
        finally:
            self._suspend_events = False
        ok = self.refresh()
        if ok:
            self._set_status(
                self._t("已清除商店物品、材料需求、已持有和加成数量；日期与掉落参数保持不变。"),
                "ok",
            )

    def start_scrape(self) -> None:
        if self._scraping:
            return
        try:
            url = normalize_url(self.url_var.get())
        except ScrapeError as exc:
            self._set_status(self._localize_error(str(exc)), "error")
            self.root.bell()
            return

        self._suspend_events = True
        self.url_var.set(url)
        self._suspend_events = False
        self._scraping = True
        self.scrape_button.configure(
            state="disabled",
            text=self._t("抓取中…"),
            bg="#DAD3C3",
        )
        self._set_status(self._t("正在抓取活动页面，请稍候…"), "neutral")

        threading.Thread(
            target=self._scrape_worker,
            args=(url,),
            daemon=True,
        ).start()
        self.root.after(100, self._poll_scrape_result)

    def _scrape_worker(self, url: str) -> None:
        try:
            scraped = scrape_shop_from_url(url)
        except Exception as exc:
            message = str(exc).strip() or exc.__class__.__name__
            self._scrape_queue.put((None, message))
        else:
            self._scrape_queue.put((scraped, None))

    def _poll_scrape_result(self) -> None:
        if self._closing:
            return
        try:
            scraped, error = self._scrape_queue.get_nowait()
        except queue.Empty:
            if self._scraping:
                self.root.after(100, self._poll_scrape_result)
            return
        self._finish_scrape(scraped, error)

    def _finish_scrape(self, scraped: ScrapedShop | None, error: str | None) -> None:
        if self._closing:
            return
        self._scraping = False
        self.scrape_button.configure(
            state="normal",
            text=self._t("抓取网页"),
            bg="#E8E3D6",
        )

        if error is not None or scraped is None:
            self._set_status(
                self._t(
                    "抓取失败：{error}",
                    error=self._localize_error(error or self._t("未知错误")),
                ),
                "error",
            )
            self.root.bell()
            return

        if len(scraped.items) > ITEM_ROWS:
            self._set_status(
                self._t(
                    "网页共解析到 {count} 项，超过当前 {rows} 行，未写入数据。请减少网页条目或扩展表格。",
                    count=len(scraped.items),
                    rows=ITEM_ROWS,
                ),
                "error",
            )
            self.root.bell()
            return

        self._suspend_events = True
        try:
            for i in range(ITEM_ROWS):
                if i < len(scraped.items):
                    name, costs = scraped.items[i]
                    self._set_var(self._item_name_var(i), name)
                    for j in range(4):
                        value = costs[j] if j < len(costs) else 0
                        self._set_var(
                            self.item_vars[i]["needs"][j],
                            "" if not value else format_number(value),
                        )
                else:
                    self._set_var(self._item_name_var(i), "")
                    for j in range(4):
                        self._set_var(self.item_vars[i]["needs"][j], "")
        finally:
            self._suspend_events = False

        refreshed = self.refresh()
        if not refreshed:
            return

        if scraped.skipped_unlimited:
            message = self._t(
                "抓取完成：{count} 项已按金 / 银 / 铜填入，已忽略 {skipped} 个无限兑换项，并已刷新计算。",
                count=len(scraped.items),
                skipped=scraped.skipped_unlimited,
            )
        else:
            message = self._t(
                "抓取完成：{count} 项已按金 / 银 / 铜填入，并已刷新计算。",
                count=len(scraped.items),
            )
        self._set_status(message, "ok")

    # ------------------------------------------------------------------
    # 刷新与渲染
    # ------------------------------------------------------------------

    def refresh(self, initial: bool = False) -> bool:
        try:
            data = self._collect_inputs()
            results = calculate(data, datetime.now())
        except InputError as exc:
            self._set_status(self._localize_error(str(exc)), "error")
            self.root.bell()
            return False

        # 日期允许使用 - / 等分隔符，刷新后统一显示为点分隔
        if self.end_date_var.get() != data.end_text:
            self._suspend_events = True
            self.end_date_var.set(data.end_text)
            self._suspend_events = False

        self._last_results = results
        self._dirty = False
        self._render_results(results)
        self._update_clock()
        saved_ok = self._save_state()
        if not saved_ok:
            self._set_status(
                self._t("刷新完成，但自动保存失败；结果仅在本次运行中有效。"),
                "error",
            )
        elif results["ended"]:
            self._set_status(
                self._t("刷新完成 · 活动已结束，剩余 AP 按 0 计算"),
                "warn",
            )
        elif initial:
            self._set_status(
                self._t("已按当前时间完成首次计算 · 数据已自动保存"),
                "ok",
            )
        else:
            self._set_status(self._t("刷新完成 · 结果已自动保存"), "ok")
        return saved_ok

    def _render_results(self, results: dict[str, Any]) -> None:
        self.hours_var.set(str(int(results["countdown_hours"])))
        self.ap_var.set(f"{int(results['remaining_ap']):,}")
        if results.get("ended"):
            self.countdown_note_var.set(self._t("活动已结束"))
            self.countdown_note_label.configure(fg=RED_TEXT)
            self.ap_note_var.set(self._t("按 0 AP 计算"))
        else:
            self.countdown_note_var.set(self._t("按小时向下取整"))
            self.countdown_note_label.configure(fg=FAINT)
            self.ap_note_var.set(
                self._t(
                    "每 40 AP 一局 · 约 {runs} 局",
                    runs=int(results["remaining_ap"]) // 40,
                )
            )

        for j in range(4):
            self.need_result_vars[j].set(format_number(results["needs"][j]))
            self.per_run_vars[j].set(format_number(results["per_run"][j]))
            runs = results["expected_runs"][j]
            self.runs_vars[j].set("—" if runs is None else f"{int(runs):,}")
            self.expected_vars[j].set(format_number(results["expected"][j]))
            ok = bool(results["can_complete"][j])
            self.decision_labels[j].configure(
                text=self._t("是") if ok else self._t("否"),
                bg=GREEN_BG if ok else RED_BG,
                fg=GREEN_TEXT if ok else RED_TEXT,
            )
        self._update_last_refresh_label()

    def _format_iso(self, value: Any) -> str:
        try:
            return datetime.fromisoformat(str(value)).strftime("%Y.%m.%d %H:%M")
        except Exception:
            return "—"

    def _set_status(self, text: str, level: str = "neutral") -> None:
        colors = {
            "neutral": (MUTED, MUTED),
            "ok": (ACCENT_DARK, ACCENT),
            "warn": (WARN, WARN),
            "error": (RED_TEXT, RED_TEXT),
        }
        fg, dot = colors.get(level, (MUTED, MUTED))
        self.status_var.set(text)
        self.status_label.configure(fg=fg)
        self.status_dot.configure(fg=dot)

    # ------------------------------------------------------------------
    # 时钟与关闭
    # ------------------------------------------------------------------

    def _update_clock(self) -> None:
        now = datetime.now()
        weekday = WEEKDAY_LABELS[self.language][now.weekday()]
        if self.language == "zh":
            text = f"{now:%Y.%m.%d}  {now.hour}时 · 周{weekday}"
        elif self.language == "ja":
            text = f"{now:%Y.%m.%d}  {now.hour}時 · {weekday}"
        else:
            text = f"{now:%Y.%m.%d}  {now.hour:02d}:00 · {weekday}"
        self.clock_var.set(text)

    def _schedule_clock(self) -> None:
        self._clock_job = self.root.after(15000, self._clock_tick)

    def _clock_tick(self) -> None:
        self._update_clock()
        self._schedule_clock()

    def on_close(self) -> None:
        self._closing = True
        if self._save_job is not None:
            try:
                self.root.after_cancel(self._save_job)
            except Exception:
                pass
            self._save_job = None
        if self._clock_job is not None:
            try:
                self.root.after_cancel(self._clock_job)
            except Exception:
                pass
        self._save_state()
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    FgoCalculatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
