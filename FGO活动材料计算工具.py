#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""FGO 活动材料计算工具

按活动结束日期与当前时间计算剩余 AP，并根据商店兑换需求、已持有数量、
掉落加成与单局收益，测算活动期间是否能够完成兑换。
"""

from __future__ import annotations

import base64
import gzip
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
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import date, datetime, time
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

import tkinter as tk
from tkinter import font as tkfont
from tkinter import messagebox, ttk


# ---------------------------------------------------------------------------
# 基础配置
# ---------------------------------------------------------------------------

APP_TITLE = "FGO活动材料计算工具"
APP_VERSION = "1.2.3"
ITEM_ROWS = 29
COLUMNS = ("金", "银", "铜", "点数")
SERVANT_LIST_URL = "https://api.atlasacademy.io/export/CN/nice_servant.json"
ATLAS_HEADERS = {
    "User-Agent": "FGO-Activity-Material-Calculation-Tool/1.2.3",
    "Accept": "application/json",
    "Accept-Encoding": "gzip",
}
BOND_SLOT_COUNT = 5
BOND_CACHE_VERSION = 2
BASE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
BUNDLED_DATA_PATH = BASE_DIR / "FGO从者数据包_CN.json.gz"
BUNDLED_DATA_FALLBACK = BASE_DIR / "servant_data_cn.json.gz"
CHANGELOG_TEXT = """v1.2.3 · 2026-12-13
· 从者选择窗口的职阶选择加入职阶图标菜单
· 重新生成从者选择预览图，确保头像完整加载
· 提供 Windows 单文件 exe，内置数据包与职阶图标

v1.2.2 · 2026-12-12
· 从者数据源切换为 Atlas Academy CN，缓存中文名、职阶、星级、头像和羁绊数据
· 内置 CN 数据包，首次启动无需下载；新增「更新数据包」按钮并显示数据包版本
· 从者选择窗口按职阶筛选、按星级分组，显示头像与中文名
· 主界面显示已选从者头像；拖动头像或名称可在槽位间换位，数据同步交换
· 旧版 NA 缓存不再使用；清除缓存会恢复内置数据包并移除头像缓存

v1.2.1 · 2026-12-05
· 新增「羁绊计算」分页，按 Excel 布局支持 5 名从者同时计算
· 接入 Atlas Academy NA API：手动更新从者列表，按选择获取羁绊数据
· 从者选择支持职阶筛选
· 羁绊数据与从者列表本地缓存，支持缓存数量统计与清除缓存
· 新增羁绊缺口、待打局数计算与加载进度提示

v1.1.4 · 2026-11-30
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
        "计算活动剩余 AP、商店材料缺口与完成可行性  ·  v1.2.3":
            "Remaining AP, shop gaps & completion estimate  ·  v1.2.3",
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
        "选择从者": "Select Servant",
        "未选择": "Not selected",
        "职阶": "Class",
        "羁绊数据不完整": "Incomplete bond data",
        "羁绊数据不完整（最高 {level} 级）": "Incomplete bond data (max level {level})",
        "羁绊数据已缓存": "Bond data cached",
        "从者列表缓存已就绪，点击「选择从者」按钮选择。":
            "Servant cache ready. Click “Select Servant”.",
        "从者列表中没有可选择的从者。": "No selectable servants in the cache.",
        "该职阶暂无可用从者": "No servants available for this class.",
        "从者：{count} 名 · 职阶：{classes} · 缓存：{size} · 更新：{time}":
            "Servants: {count} · Classes: {classes} · Cache: {size} · Updated: {time}",
        "确定要删除从者数据与头像缓存吗？":
            "Delete the servant data and avatar caches?",
        "点击「选择从者」后可按职阶与星级挑选；头像与羁绊数据均来自「更新从者列表」缓存。拖动从者头像或名称可与其他槽位换位。「距离下一羁绊」填写当前等级升到下一级还差的点数，留空按刚开始当前等级计算。待打局数向上取整。":
            "Click “Select Servant” to choose by class and rarity. Avatars and bond data come from the "
            "Update servant list cache. Drag a selected servant's avatar or name to swap slots. "
            "“To next bond” is the remaining points needed for the next level; leave it blank to treat "
            "the current level as just started. Runs are rounded up.",
        "活动材料计算": "Materials",
        "羁绊计算": "Bond",
        "从者数据缓存": "Servant Data Cache",
        "从者数据包": "Servant Data Package",
        "更新数据包": "Update data package",
        "数据包版本：{version}（{source}） · 从者：{count} 名 · 职阶：{classes} · 缓存：{size} · 更新：{time}":
            "Data package: {version} ({source}) · Servants: {count} · Classes: {classes} · Cache: {size} · Updated: {time}",
        "内置": "built-in",
        "已更新": "updated",
        "已载入内置数据包 {version}，可直接选择从者。":
            "Built-in data package {version} loaded. Select a servant.",
        "已载入本地数据包 {version}，可直接选择从者。":
            "Local data package {version} loaded. Select a servant.",
        "数据包不可用，请点击「更新数据包」。":
            "Data package unavailable. Click “Update data package”.",
        "请先更新数据包": "Update the data package first",
        "数据包中没有可选择的从者。": "No selectable servants in the data package.",
        "正在下载数据包…": "Downloading data package…",
        "正在下载数据包：{percent}% · {done} / {total}":
            "Downloading data package: {percent}% · {done} / {total}",
        "正在下载数据包：{done}": "Downloading data package: {done}",
        "正在解析数据包…": "Parsing data package…",
        "数据包更新完成：{count} 名": "Data package updated: {count}",
        "数据包更新失败：{error}": "Data package update failed: {error}",
        "数据包保存失败：{error}": "Failed to save data package: {error}",
        "确定要删除已更新的数据包与头像缓存吗？内置数据包不会被删除。":
            "Delete the updated data package and avatar cache? The built-in package is kept.",
        "已恢复内置数据包 {version}。": "Restored built-in data package {version}.",
        "当前没有可清除的更新缓存。": "There is no updated cache to clear.",
        "点击「选择从者」后可按职阶与星级挑选；头像与羁绊数据均来自「更新数据包」缓存。拖动从者头像或名称可与其他槽位换位。「距离下一羁绊」填写当前等级升到下一级还差的点数，留空按刚开始当前等级计算。待打局数向上取整。":
            "Click “Select Servant” to choose by class and rarity. Avatars and bond data come from the "
            "Update data package cache. Drag a selected servant's avatar or name to swap slots. "
            "“To next bond” is the remaining points needed for the next level; leave it blank to treat "
            "the current level as just started. Runs are rounded up.",
        "清除缓存": "Clear cache",
        "更新从者列表": "Update servant list",
        "更新中…": "Updating…",
        "从者": "Servant",
        "从者 1": "Servant 1",
        "从者 2": "Servant 2",
        "从者 3": "Servant 3",
        "从者 4": "Servant 4",
        "从者 5": "Servant 5",
        "  5 名从者可同时计算": "  5 servants at once",
        "当前羁绊等级": "Current bond level",
        "距离下一羁绊": "To next bond",
        "每局牵绊收益": "Bond points / run",
        "目标羁绊等级": "Target bond level",
        "待打羁绊": "Bond points needed",
        "待打局数": "Runs needed",
        "选择职阶后再选择从者；首次选择会从 Atlas Academy 获取羁绊数据。「距离下一羁绊」填写当前等级升到下一级还差的点数，留空按刚开始当前等级计算。待打局数向上取整。":
            "Choose a class, then a servant. Bond data is fetched from Atlas Academy on first selection. "
            "“To next bond” is the remaining points needed to reach the next level; leave it blank to treat "
            "the current level as just started. Runs are rounded up.",
        "全部": "All",
        "从者缓存：{playable}/{total} 名 · 羁绊数据：{bonds} 名 · 缓存：{size} · 更新：{time}":
            "Servants: {playable}/{total} · Bond data: {bonds} · Cache: {size} · Updated: {time}",
        "请先更新从者列表": "Update the servant list first",
        "请选择从者": "Select a servant",
        "正在获取羁绊数据…": "Loading bond data…",
        "羁绊数据获取失败：{error}": "Failed to load bond data: {error}",
        "该从者无完整羁绊数据": "No complete bond data for this servant",
        "羁绊数据最高等级：{level}": "Bond data max level: {level}",
        "已缓存羁绊数据": "Bond data cached",
        "从者列表缓存已就绪，可选择职阶和从者。":
            "Servant list loaded. Choose a class and servant.",
        "从者列表未缓存，请点击「更新从者列表」。":
            "No servant cache. Click “Update servant list”.",
        "正在下载从者列表…": "Downloading servant list…",
        "正在下载从者列表：{percent}% · {done} / {total}":
            "Downloading servants: {percent}% · {done} / {total}",
        "正在下载从者列表：{done}": "Downloading servants: {done}",
        "正在解析从者列表…": "Parsing servant list…",
        "从者列表更新完成：{count} 名": "Servant list updated: {count}",
        "从者列表更新失败：{error}": "Servant list update failed: {error}",
        "从者列表保存失败：{error}": "Failed to save servant list: {error}",
        "确定要删除从者列表和羁绊数据缓存吗？":
            "Delete the servant-list and bond-data caches?",
        "正在处理数据，请稍后再清除缓存。":
            "Data is being processed. Try clearing the cache later.",
        "当前没有可清除的缓存。": "There is no cache to clear.",
        "缓存已清除。": "Cache cleared.",
        "接口返回 HTTP {code}。": "API returned HTTP {code}.",
        "网络请求失败：{reason}": "Network request failed: {reason}",
        "网络请求超时。": "Network request timed out.",
        "返回内容不是有效的 JSON。": "Response is not valid JSON.",
        "从者列表格式异常。": "Invalid servant list format.",
        "从者列表为空。": "The servant list is empty.",
        "从者数据格式异常。": "Invalid servant data format.",
        "羁绊数据格式异常。": "Invalid bond data format.",
        "当前羁绊等级超出可用范围": "Current bond level is out of range",
        "目标羁绊等级超出可用范围": "Target bond level is out of range",
        "目标羁绊等级不能低于当前羁绊等级":
            "Target level cannot be lower than the current level",
        "距离下一羁绊超出当前等级范围":
            "Remaining points exceed the current level range",
    },
    "ja": {
        "FGO活动材料计算工具": "FGO 素材計算ツール",
        "计算活动剩余 AP、商店材料缺口与完成可行性  ·  v1.2.3":
            "残りAP・ショップ素材不足・達成見込み  ·  v1.2.3",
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
        "选择从者": "サーヴァントを選択",
        "未选择": "未選択",
        "职阶": "クラス",
        "羁绊数据不完整": "絆データが不完全",
        "羁绊数据不完整（最高 {level} 级）": "絆データが不完全（最高レベル {level}）",
        "羁绊数据已缓存": "絆データはキャッシュ済み",
        "从者列表缓存已就绪，点击「选择从者」按钮选择。":
            "サーヴァントキャッシュを読み込みました。「サーヴァントを選択」を押してください。",
        "从者列表中没有可选择的从者。": "選択できるサーヴァントがキャッシュにありません。",
        "该职阶暂无可用从者": "このクラスに選択できるサーヴァントがいません。",
        "从者：{count} 名 · 职阶：{classes} · 缓存：{size} · 更新：{time}":
            "サーヴァント: {count} · クラス: {classes} · キャッシュ: {size} · 更新: {time}",
        "确定要删除从者数据与头像缓存吗？":
            "サーヴァントデータとアバターのキャッシュを削除しますか？",
        "点击「选择从者」后可按职阶与星级挑选；头像与羁绊数据均来自「更新从者列表」缓存。拖动从者头像或名称可与其他槽位换位。「距离下一羁绊」填写当前等级升到下一级还差的点数，留空按刚开始当前等级计算。待打局数向上取整。":
            "「サーヴァントを選択」からクラスとレアリティで選べます。アバターと絆データは"
            "「サーヴァント一覧を更新」のキャッシュから取得します。選択したサーヴァントの"
            "アバターまたは名前をドラッグすると、他の枠と入れ替えられます。「次の絆まで」は次のレベルまでに"
            "必要な残りポイントです。空欄の場合は現在レベルを開始直後として計算します。必要周回数は切り上げます。",
        "活动材料计算": "素材計算",
        "羁绊计算": "絆計算",
        "从者数据缓存": "サーヴァントデータキャッシュ",
        "从者数据包": "サーヴァントデータパッケージ",
        "更新数据包": "データパッケージを更新",
        "数据包版本：{version}（{source}） · 从者：{count} 名 · 职阶：{classes} · 缓存：{size} · 更新：{time}":
            "データパッケージ: {version}（{source}） · サーヴァント: {count} · クラス: {classes} · キャッシュ: {size} · 更新: {time}",
        "内置": "内蔵",
        "已更新": "更新済み",
        "已载入内置数据包 {version}，可直接选择从者。":
            "内蔵データパッケージ {version} を読み込みました。サーヴァントを選択できます。",
        "已载入本地数据包 {version}，可直接选择从者。":
            "ローカルデータパッケージ {version} を読み込みました。サーヴァントを選択できます。",
        "数据包不可用，请点击「更新数据包」。":
            "データパッケージが利用できません。「データパッケージを更新」を押してください。",
        "请先更新数据包": "先にデータパッケージを更新してください",
        "数据包中没有可选择的从者。": "データパッケージに選択できるサーヴァントがありません。",
        "正在下载数据包…": "データパッケージをダウンロード中…",
        "正在下载数据包：{percent}% · {done} / {total}":
            "データパッケージをダウンロード中：{percent}% · {done} / {total}",
        "正在下载数据包：{done}": "データパッケージをダウンロード中：{done}",
        "正在解析数据包…": "データパッケージを解析中…",
        "数据包更新完成：{count} 名": "データパッケージを更新しました：{count} 名",
        "数据包更新失败：{error}": "データパッケージの更新に失敗：{error}",
        "数据包保存失败：{error}": "データパッケージの保存に失敗：{error}",
        "确定要删除已更新的数据包与头像缓存吗？内置数据包不会被删除。":
            "更新済みデータパッケージとアバターキャッシュを削除しますか？内蔵パッケージは残ります。",
        "已恢复内置数据包 {version}。": "内蔵データパッケージ {version} に戻しました。",
        "当前没有可清除的更新缓存。": "削除できる更新キャッシュがありません。",
        "点击「选择从者」后可按职阶与星级挑选；头像与羁绊数据均来自「更新数据包」缓存。拖动从者头像或名称可与其他槽位换位。「距离下一羁绊」填写当前等级升到下一级还差的点数，留空按刚开始当前等级计算。待打局数向上取整。":
            "「サーヴァントを選択」からクラスとレアリティで選べます。アバターと絆データは"
            "「データパッケージを更新」のキャッシュから取得します。選択したサーヴァントの"
            "アバターまたは名前をドラッグすると、他の枠と入れ替えられます。「次の絆まで」は次のレベルまでに"
            "必要な残りポイントです。空欄の場合は現在レベルを開始直後として計算します。必要周回数は切り上げます。",
        "清除缓存": "キャッシュ削除",
        "更新从者列表": "サーヴァント一覧を更新",
        "更新中…": "更新中…",
        "从者": "サーヴァント",
        "从者 1": "サーヴァント1",
        "从者 2": "サーヴァント2",
        "从者 3": "サーヴァント3",
        "从者 4": "サーヴァント4",
        "从者 5": "サーヴァント5",
        "  5 名从者可同时计算": "  5体まで同時計算",
        "当前羁绊等级": "現在の絆レベル",
        "距离下一羁绊": "次の絆まで",
        "每局牵绊收益": "1周の絆ポイント",
        "目标羁绊等级": "目標の絆レベル",
        "待打羁绊": "必要絆ポイント",
        "待打局数": "必要周回数",
        "选择职阶后再选择从者；首次选择会从 Atlas Academy 获取羁绊数据。「距离下一羁绊」填写当前等级升到下一级还差的点数，留空按刚开始当前等级计算。待打局数向上取整。":
            "クラスを選んでからサーヴァントを選択してください。初回選択時にAtlas Academyから絆データを取得します。"
            "「次の絆まで」は次のレベルまでに必要な残りポイントです。空欄の場合は現在レベルを開始直後として計算します。"
            "必要周回数は切り上げます。",
        "全部": "すべて",
        "从者缓存：{playable}/{total} 名 · 羁绊数据：{bonds} 名 · 缓存：{size} · 更新：{time}":
            "サーヴァント: {playable}/{total} · 絆データ: {bonds} · キャッシュ: {size} · 更新: {time}",
        "请先更新从者列表": "先にサーヴァント一覧を更新してください",
        "请选择从者": "サーヴァントを選択してください",
        "正在获取羁绊数据…": "絆データを取得中…",
        "羁绊数据获取失败：{error}": "絆データの取得に失敗：{error}",
        "该从者无完整羁绊数据": "このサーヴァントには完全な絆データがありません",
        "羁绊数据最高等级：{level}": "絆データの最高レベル：{level}",
        "已缓存羁绊数据": "絆データはキャッシュ済みです",
        "从者列表缓存已就绪，可选择职阶和从者。":
            "サーヴァント一覧を読み込みました。クラスとサーヴァントを選択できます。",
        "从者列表未缓存，请点击「更新从者列表」。":
            "サーヴァント一覧が未キャッシュです。「サーヴァント一覧を更新」を押してください。",
        "正在下载从者列表…": "サーヴァント一覧をダウンロード中…",
        "正在下载从者列表：{percent}% · {done} / {total}":
            "サーヴァント一覧をダウンロード中：{percent}% · {done} / {total}",
        "正在下载从者列表：{done}": "サーヴァント一覧をダウンロード中：{done}",
        "正在解析从者列表…": "サーヴァント一覧を解析中…",
        "从者列表更新完成：{count} 名": "サーヴァント一覧を更新しました：{count} 名",
        "从者列表更新失败：{error}": "サーヴァント一覧の更新に失敗：{error}",
        "从者列表保存失败：{error}": "サーヴァント一覧の保存に失敗：{error}",
        "确定要删除从者列表和羁绊数据缓存吗？":
            "サーヴァント一覧と絆データのキャッシュを削除しますか？",
        "正在处理数据，请稍后再清除缓存。":
            "データ処理中です。後でもう一度キャッシュを削除してください。",
        "当前没有可清除的缓存。": "削除できるキャッシュがありません。",
        "缓存已清除。": "キャッシュを削除しました。",
        "接口返回 HTTP {code}。": "APIがHTTP {code}を返しました。",
        "网络请求失败：{reason}": "ネットワーク要求に失敗：{reason}",
        "网络请求超时。": "ネットワーク要求がタイムアウトしました。",
        "返回内容不是有效的 JSON。": "応答が有効なJSONではありません。",
        "从者列表格式异常。": "サーヴァント一覧の形式が不正です。",
        "从者列表为空。": "サーヴァント一覧が空です。",
        "从者数据格式异常。": "サーヴァントデータの形式が不正です。",
        "羁绊数据格式异常。": "絆データの形式が不正です。",
        "当前羁绊等级超出可用范围": "現在の絆レベルが範囲外です",
        "目标羁绊等级超出可用范围": "目標の絆レベルが範囲外です",
        "目标羁绊等级不能低于当前羁绊等级":
            "目標レベルは現在のレベル以上にしてください",
        "距离下一羁绊超出当前等级范围":
            "次の絆までの残りポイントが現在レベルの範囲を超えています",
    },
}

CHANGELOG_TEXTS = {
    "zh": CHANGELOG_TEXT,
    "en": """v1.2.3 · 2026-12-13
· Added class icons to the class selector in the servant picker
· Regenerated the picker preview with fully loaded avatars
· Added a Windows one-file exe with the data package and class icons bundled

v1.2.2 · 2026-12-12
· Switched the servant source to Atlas Academy CN, caching Chinese names, classes, rarities, avatars and bond data
· Bundled the CN data package for first launch; added Update data package and a visible package version
· Added a servant picker with class filtering, rarity groups, avatars and Chinese names
· Selected servants show avatars; drag an avatar or name to swap slots and their data
· Legacy NA caches are ignored; Clear cache restores the built-in package and clears avatar thumbnails

v1.2.1 · 2026-12-05
· Added the Bond Calculation tab with five servant slots based on the Excel layout
· Integrated the Atlas Academy NA API for manual servant-list updates and per-servant bond data
· Added class filtering for servant selection
· Cached servant lists and bond data locally, with cache statistics and Clear cache
· Added bond gap, runs needed, and loading progress

v1.1.4 · 2026-11-30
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
    "ja": """v1.2.3 · 2026-12-13
· サーヴァント選択のクラス選択にクラスアイコンを追加
· アバターを完全に読み込んだ状態で選択画面のプレビューを再生成
· データパッケージとクラスアイコンを内蔵したWindows単体exeを追加

v1.2.2 · 2026-12-12
· サーヴァントデータ源をAtlas Academy CNに変更し、中国語名・クラス・レアリティ・アバター・絆データを一括キャッシュ
· CNデータパッケージを内蔵し、初回起動時のダウンロードを不要に。更新ボタンとバージョン表示を追加
· クラス絞り込み、レアリティ別グループ、アバター、中国語名を表示する選択ウィンドウを追加
· 選択したサーヴァントのアバターを表示し、ドラッグで枠とデータを入れ替え可能
· 旧NAキャッシュは使用せず、キャッシュ削除時は内蔵パッケージに戻してアバターを削除

v1.2.1 · 2026-12-05
· Excelのレイアウトに基づく「絆計算」タブを追加（5体まで同時計算）
· Atlas Academy NA APIを導入し、サーヴァント一覧の手動更新と個別の絆データ取得に対応
· サーヴァント選択時にクラス絞り込みを追加
· サーヴァント一覧と絆データをローカルキャッシュし、統計表示とキャッシュ削除に対応
· 絆の不足分、必要周回数、読み込み進捗を追加

v1.1.4 · 2026-11-30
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


BOND_CLASS_ORDER = (
    "saber", "archer", "lancer", "rider", "caster", "assassin", "berserker",
    "shielder", "ruler", "avenger", "alterEgo", "moonCancer", "foreigner",
    "pretender", "beast", "beastEresh", "beastI", "beastII", "beastIIIR",
    "beastIIIL", "beastIV", "loreGrandCaster", "uOlgaMarieFlareCollection",
    "uOlgaMarieAquaCollection",
)
BOND_CLASS_LABELS = {
    "saber": {"zh": "剑士", "en": "Saber", "ja": "セイバー"},
    "archer": {"zh": "弓兵", "en": "Archer", "ja": "アーチャー"},
    "lancer": {"zh": "枪兵", "en": "Lancer", "ja": "ランサー"},
    "rider": {"zh": "骑兵", "en": "Rider", "ja": "ライダー"},
    "caster": {"zh": "魔术师", "en": "Caster", "ja": "キャスター"},
    "assassin": {"zh": "暗杀者", "en": "Assassin", "ja": "アサシン"},
    "berserker": {"zh": "狂战士", "en": "Berserker", "ja": "バーサーカー"},
    "shielder": {"zh": "盾兵", "en": "Shielder", "ja": "シールダー"},
    "ruler": {"zh": "裁定者", "en": "Ruler", "ja": "ルーラー"},
    "avenger": {"zh": "复仇者", "en": "Avenger", "ja": "アヴェンジャー"},
    "alterEgo": {"zh": "他人格", "en": "Alter Ego", "ja": "アルターエゴ"},
    "moonCancer": {"zh": "月之癌", "en": "Moon Cancer", "ja": "ムーンキャンサー"},
    "foreigner": {"zh": "降临者", "en": "Foreigner", "ja": "フォーリナー"},
    "pretender": {"zh": "伪装者", "en": "Pretender", "ja": "プリテンダー"},
    "beast": {"zh": "兽", "en": "Beast", "ja": "ビースト"},
    "beastEresh": {"zh": "兽（艾蕾）", "en": "Beast (Eresh)", "ja": "ビースト（エレシュ）"},
    "beastI": {"zh": "兽Ⅰ", "en": "Beast I", "ja": "ビーストⅠ"},
    "beastII": {"zh": "兽Ⅱ", "en": "Beast II", "ja": "ビーストⅡ"},
    "beastIIIR": {"zh": "兽ⅢR", "en": "Beast III/R", "ja": "ビーストⅢ/R"},
    "beastIIIL": {"zh": "兽ⅢL", "en": "Beast III/L", "ja": "ビーストⅢ/L"},
    "beastIV": {"zh": "兽Ⅳ", "en": "Beast IV", "ja": "ビーストⅣ"},
    "loreGrandCaster": {"zh": "冠位魔术师", "en": "Grand Caster", "ja": "グランドキャスター"},
    "uOlgaMarieFlareCollection": {"zh": "奥尔加玛丽（火）", "en": "Olga Marie (Flare)", "ja": "オルガマリー（炎）"},
    "uOlgaMarieAquaCollection": {"zh": "奥尔加玛丽（水）", "en": "Olga Marie (Aqua)", "ja": "オルガマリー（水）"},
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
# Atlas Academy：从者列表与羁绊数据
# ---------------------------------------------------------------------------


class AtlasError(ValueError):
    """Atlas Academy 请求或数据格式错误。"""


def _http_get_json(url: str, timeout: float, progress=None) -> Any:
    request = urllib.request.Request(url, headers=ATLAS_HEADERS)
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            total = int(response.headers.get("Content-Length") or 0)
            chunks = []
            received = 0
            while True:
                chunk = response.read(65536)
                if not chunk:
                    break
                chunks.append(chunk)
                received += len(chunk)
                if progress is not None:
                    try:
                        progress(received, total)
                    except Exception:
                        pass
            raw = b"".join(chunks)
            content_encoding = response.headers.get("Content-Encoding", "")
    except urllib.error.HTTPError as exc:
        raise AtlasError(f"接口返回 HTTP {exc.code}。") from None
    except urllib.error.URLError as exc:
        raise AtlasError(f"网络请求失败：{getattr(exc, 'reason', exc)}") from None
    except TimeoutError:
        raise AtlasError("网络请求超时。") from None
    if content_encoding.lower() == "gzip":
        try:
            raw = gzip.decompress(raw)
        except OSError:
            raise AtlasError("返回内容不是有效的 JSON。") from None
    try:
        return json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        raise AtlasError("返回内容不是有效的 JSON。") from None


def _pick_face_url(extra_assets: Any) -> str:
    if not isinstance(extra_assets, dict):
        return ""
    faces = extra_assets.get("faces")
    if not isinstance(faces, dict):
        return ""
    ascension = faces.get("ascension")
    if isinstance(ascension, dict) and ascension:
        usable = []
        for key, value in ascension.items():
            if not value:
                continue
            try:
                order = int(key)
            except (TypeError, ValueError):
                order = 0
            usable.append((order, str(value)))
        if usable:
            usable.sort(key=lambda pair: pair[0])
            return usable[-1][1]
    costume = faces.get("costume")
    if isinstance(costume, dict):
        for value in costume.values():
            if value:
                return str(value)
    return ""


def _clean_bond_growth(values: Any) -> list[int]:
    if not isinstance(values, list):
        return []
    growth: list[int] = []
    for value in values:
        if isinstance(value, (int, float)) and math.isfinite(value):
            growth.append(int(value))
    return growth


def fetch_servant_list(progress=None) -> list[dict[str, Any]]:
    data = _http_get_json(SERVANT_LIST_URL, timeout=900, progress=progress)
    if not isinstance(data, list):
        raise AtlasError("从者列表格式异常。")
    servants: list[dict[str, Any]] = []
    seen = set()
    for item in data:
        if not isinstance(item, dict):
            continue
        servant_id = item.get("id")
        if not isinstance(servant_id, int) or servant_id in seen:
            continue
        seen.add(servant_id)
        name = item.get("name") or item.get("originalName") or f"从者 {servant_id}"
        rarity = item.get("rarity")
        try:
            rarity = int(rarity) if rarity is not None else 0
        except (TypeError, ValueError):
            rarity = 0
        servants.append({
            "id": servant_id,
            "name": str(name),
            "originalName": str(item.get("originalName") or ""),
            "className": str(item.get("className") or "unknown"),
            "classId": item.get("classId"),
            "collectionNo": item.get("collectionNo"),
            "type": str(item.get("type") or "normal"),
            "rarity": rarity,
            "avatar": _pick_face_url(item.get("extraAssets")),
            "bondGrowth": _clean_bond_growth(item.get("bondGrowth")),
        })
    if not servants:
        raise AtlasError("从者列表为空。")
    return servants


def bond_gap(
    growth: list[int],
    current_level: int,
    remaining_to_next: float,
    target_level: int,
    per_run: float,
) -> tuple[int, int | None]:
    """计算待打羁绊与待打局数。

    bondGrowth 是每级累计羁绊点数：growth[0] 表示到达 1 级所需累计点数。
    remaining_to_next 表示当前等级升到下一级还差的点数。
    """
    if not growth:
        raise InputError("该从者无完整羁绊数据")
    max_level = len(growth)
    if current_level < 0 or current_level > max_level:
        raise InputError("当前羁绊等级超出可用范围")
    if target_level < 1 or target_level > max_level:
        raise InputError("目标羁绊等级超出可用范围")
    if target_level < current_level:
        raise InputError("目标羁绊等级不能低于当前羁绊等级")
    if current_level == max_level:
        pending = 0
    else:
        step_start = growth[current_level - 1] if current_level > 0 else 0
        step_total = growth[current_level] - step_start
        if remaining_to_next < 0 or remaining_to_next > step_total:
            raise InputError("距离下一羁绊超出当前等级范围")
        current_points = growth[current_level] - remaining_to_next
        target_points = growth[target_level - 1]
        pending = max(0, int(round(target_points - current_points)))
    if pending <= 0:
        runs: int | None = 0
    elif per_run <= 0:
        runs = None
    else:
        runs = math.ceil(pending / per_run)
    return pending, runs


def class_display_name(className: str, language: str) -> str:
    labels = BOND_CLASS_LABELS.get(className)
    if labels:
        return labels.get(language) or labels.get("en") or className
    return className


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
        self.active_page = "materials"

        self.cache_dir = self.state_path.parent / "cache"
        self.servant_cache_path = self.cache_dir / "servants_cn.json"
        self.legacy_cache_paths = (
            self.cache_dir / "servants_na.json",
            self.cache_dir / "bond_na.json",
        )
        self.avatar_cache_dir = self.cache_dir / "avatars_cn"
        self._servant_list: list[dict[str, Any]] = []
        self._servant_meta: dict[str, Any] = {}
        self._data_version = ""
        self._data_source = ""
        self._bond_slots: list[dict[str, Any]] = []
        self._bond_queue: queue.Queue[tuple[Any, ...]] = queue.Queue()
        self._bond_poll_job: str | None = None
        self._list_updating = False
        self._list_generation = 0
        self._bond_progress_visible = False
        self._avatar_memory: dict[int, tk.PhotoImage] = {}
        self._avatar_pending: set[int] = set()
        self._avatar_waiters: dict[int, list[tuple[tk.Toplevel, tk.Label]]] = {}
        self._avatar_queue: queue.Queue[tuple[Any, ...]] = queue.Queue()
        self._avatar_poll_job: str | None = None
        self._avatar_executor = ThreadPoolExecutor(max_workers=6, thread_name_prefix="fgo-avatar")
        self._class_icon_cache: dict[str, tk.PhotoImage] = {}
        self._servant_picker: tk.Toplevel | None = None
        self._picker_state: dict[str, Any] | None = None
        self._bond_drag_source: int | None = None
        self._bond_drag_target: int | None = None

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

        self._load_cache_files()
        self._build_ui()
        self._collect_static_i18n()
        self._load_state()

        self._suspend_events = False
        self._apply_language(announce=False, persist=False)
        self._restore_bond_slots_from_state()
        self.switch_page(self.active_page, scroll=False)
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
        height = min(1290, max(720, screen_h - 100))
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
            (r"^接口返回 HTTP (\d+)。$", "接口返回 HTTP {code}。", ("code",)),
            (r"^网络请求失败：(.+)$", "网络请求失败：{reason}", ("reason",)),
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
        if hasattr(self, "_bond_slots"):
            if not self._list_updating:
                self._refresh_bond_page_language()
            else:
                self._update_cache_stats()
                self.bond_cache_status_var.set(self._t("正在下载数据包…"))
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
        body.pack(fill="both", expand=True, padx=30, pady=(12, 4))
        body.grid_columnconfigure(0, weight=1)

        self._build_header(body)
        self._build_tabbar(body)

        self.page_container = tk.Frame(body, bg=BG)
        self.page_container.grid(row=2, column=0, sticky="nsew")
        self.page_container.grid_columnconfigure(0, weight=1)

        self.material_page = tk.Frame(self.page_container, bg=BG)
        self.material_page.grid(row=0, column=0, sticky="nsew")
        self.material_page.grid_columnconfigure(0, weight=1)
        self.bond_page = tk.Frame(self.page_container, bg=BG)
        self.bond_page.grid(row=0, column=0, sticky="nsew")
        self.bond_page.grid_columnconfigure(0, weight=1)

        self._build_controls(self.material_page)
        self._build_status_line(self.material_page)
        self._build_table(self.material_page)
        self._build_bond_page(self.bond_page)

    def _build_tabbar(self, parent: tk.Frame) -> None:
        bar = tk.Frame(parent, bg=BG)
        bar.grid(row=1, column=0, sticky="ew", pady=(6, 4))
        self._tab_buttons: dict[str, tk.Button] = {}
        for key, text in (("materials", "活动材料计算"), ("bond", "羁绊计算")):
            button = tk.Button(
                bar,
                text=text,
                command=lambda page=key: self.switch_page(page),
                bg="#ECE9E1",
                fg=MUTED,
                activebackground="#E1DDD3",
                activeforeground=INK,
                relief="flat",
                bd=0,
                highlightthickness=0,
                font=self._font(9, "bold"),
                cursor="hand2",
                padx=18,
                pady=4,
            )
            button.pack(side="left", padx=(0, 6))
            self._tab_buttons[key] = button

    def _style_tab_buttons(self) -> None:
        for key, button in getattr(self, "_tab_buttons", {}).items():
            if key == self.active_page:
                button.configure(bg=ACCENT, fg=BUTTON_TEXT, activebackground=ACCENT_DARK)
            else:
                button.configure(bg="#ECE9E1", fg=MUTED, activebackground="#E1DDD3")

    def switch_page(self, page: str, scroll: bool = True) -> None:
        if page not in ("materials", "bond"):
            page = "materials"
        self.active_page = page
        if page == "materials":
            self.bond_page.grid_remove()
            self.material_page.grid()
        else:
            self.material_page.grid_remove()
            self.bond_page.grid()
        self._style_tab_buttons()
        if scroll and self._scrollframe is not None:
            self._scrollframe.canvas.yview_moveto(0)
        if not self._suspend_events:
            self._schedule_save()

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
        card.grid(row=0, column=0, sticky="ew", pady=(0, 0))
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
        status.grid(row=1, column=0, sticky="ew", pady=(6, 5))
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
        card.grid(row=2, column=0, sticky="nsew", pady=(0, 0))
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

    def _build_bond_page(self, parent: tk.Frame) -> None:
        cache_card = self._card(parent)
        cache_card.grid(row=0, column=0, sticky="ew")
        cache_inner = tk.Frame(cache_card, bg=CARD)
        cache_inner.pack(fill="x", padx=20, pady=12)
        cache_top = tk.Frame(cache_inner, bg=CARD)
        cache_top.pack(fill="x")
        tk.Label(
            cache_top,
            text="从者数据包",
            bg=CARD,
            fg=INK,
            font=self._font(13, "bold"),
        ).pack(side="left")
        self.bond_clear_button = tk.Button(
            cache_top,
            text="清除缓存",
            command=self.clear_bond_cache,
            bg="#F2E7E2",
            fg=RED_TEXT,
            activebackground="#EAD8D2",
            activeforeground=RED_TEXT,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(9),
            cursor="hand2",
            padx=10,
            pady=4,
        )
        self.bond_clear_button.pack(side="right")
        self.bond_update_button = tk.Button(
            cache_top,
            text="更新数据包",
            command=self.start_servant_list_update,
            bg=ACCENT,
            fg=BUTTON_TEXT,
            activebackground=ACCENT_DARK,
            activeforeground=BUTTON_TEXT,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self._font(9, "bold"),
            cursor="hand2",
            padx=12,
            pady=4,
        )
        self.bond_update_button.pack(side="right", padx=(0, 8))

        self.bond_cache_stats_var = tk.StringVar(value="")
        tk.Label(
            cache_inner,
            textvariable=self.bond_cache_stats_var,
            bg=CARD,
            fg=MUTED,
            font=self._font(9),
            anchor="w",
        ).pack(fill="x", pady=(8, 0))

        progress_row = tk.Frame(cache_inner, bg=CARD)
        progress_row.pack(fill="x", pady=(6, 0))
        self.bond_progress_track = tk.Frame(progress_row, bg=LINE, height=4)
        self.bond_progress_track.pack(fill="x")
        self.bond_progress_track.pack_propagate(False)
        self.bond_progress_fill = tk.Frame(self.bond_progress_track, bg=ACCENT)
        self.bond_progress_fill.place(x=0, y=0, relheight=1, relwidth=0)

        self.bond_cache_status_var = tk.StringVar(value="")
        self.bond_cache_status_label = tk.Label(
            cache_inner,
            textvariable=self.bond_cache_status_var,
            bg=CARD,
            fg=FAINT,
            font=self._font(8),
            anchor="w",
        )
        self.bond_cache_status_label.pack(fill="x", pady=(4, 0))

        table_card = self._card(parent)
        table_card.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        table_inner = tk.Frame(table_card, bg=CARD)
        table_inner.pack(fill="x", padx=16, pady=(12, 10))
        heading = tk.Frame(table_inner, bg=CARD)
        heading.pack(fill="x", pady=(0, 8))
        tk.Label(
            heading,
            text="羁绊计算",
            bg=CARD,
            fg=INK,
            font=self._font(14, "bold"),
        ).pack(side="left")
        tk.Label(
            heading,
            text="  5 名从者可同时计算",
            bg=CARD,
            fg=FAINT,
            font=self._font(8),
        ).pack(side="left", pady=(4, 0))

        try:
            style = ttk.Style(self.root)
            style.theme_use("clam")
            style.configure(
                "Bond.TCombobox",
                fieldbackground=INPUT_BG,
                background=INPUT_BG,
                foreground=INK,
                arrowcolor=ACCENT,
                bordercolor=BORDER,
                lightcolor=BORDER,
                darkcolor=BORDER,
                padding=2,
            )
            style.map(
                "Bond.TCombobox",
                fieldbackground=[("readonly", INPUT_BG)],
                selectbackground=[("readonly", INPUT_BG)],
                selectforeground=[("readonly", INK)],
            )
        except tk.TclError:
            pass

        table_shell = tk.Frame(table_inner, bg=GRID)
        table_shell.pack(fill="x")
        table = tk.Frame(table_shell, bg=GRID)
        table.pack(fill="x", padx=1, pady=1)
        table.grid_columnconfigure(0, weight=0, minsize=154)
        for j in range(1, 6):
            table.grid_columnconfigure(j, weight=1, minsize=132, uniform="bond_slot")

        header_label = tk.Label(
            table,
            text="从者",
            bg=HEADER_BG,
            fg=INK,
            font=self._font(10, "bold"),
            padx=8,
            pady=8,
        )
        header_label.grid(row=0, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))

        self._bond_slots = []
        for i in range(BOND_SLOT_COUNT):
            slot = self._build_bond_slot(table, i, i + 1)
            self._bond_slots.append(slot)

        row_defs = (
            ("当前羁绊等级", "current"),
            ("距离下一羁绊", "remaining"),
            ("每局牵绊收益", "per_run"),
            ("目标羁绊等级", "target"),
        )
        for row_index, (label, key) in enumerate(row_defs, start=1):
            tk.Label(
                table,
                text=label,
                bg=SUMMARY_LABEL_BG,
                fg=INK,
                font=self._font(10),
                padx=8,
                pady=3,
            ).grid(row=row_index, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
            for i, slot in enumerate(self._bond_slots):
                entry = self._entry(
                    table,
                    slot[f"{key}_var"],
                    justify="center",
                    font=self._num_font(10),
                    width=10,
                    bordered=False,
                )
                entry.grid(
                    row=row_index,
                    column=i + 1,
                    sticky="nsew",
                    padx=(0, 1),
                    pady=(0, 1),
                    ipady=2,
                )
                slot[f"{key}_entry"] = entry

        for row_index, (label, var_key) in enumerate(
            (("待打羁绊", "pending_var"), ("待打局数", "runs_var")), start=5
        ):
            tk.Label(
                table,
                text=label,
                bg=SUMMARY_LABEL_BG,
                fg=INK,
                font=self._font(10, "bold"),
                padx=8,
                pady=3,
            ).grid(row=row_index, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
            for i, slot in enumerate(self._bond_slots):
                label_widget = self._output(
                    table,
                    slot[var_key],
                    bold=True,
                    size=10,
                )
                label_widget.grid(
                    row=row_index,
                    column=i + 1,
                    sticky="nsew",
                    padx=(0, 1),
                    pady=(0, 1),
                )

        note = tk.Label(
            table_inner,
            text=(
                "点击「选择从者」后可按职阶与星级挑选；头像与羁绊数据均来自「更新数据包」缓存。"
                "拖动从者头像或名称可与其他槽位换位。"
                "「距离下一羁绊」填写当前等级升到下一级还差的点数，留空按刚开始当前等级计算。"
                "待打局数向上取整。"
            ),
            bg=CARD,
            fg=FAINT,
            font=self._font(8),
            justify="left",
            anchor="w",
            wraplength=1080,
        )
        note.pack(fill="x", pady=(8, 0))
        table_inner.bind(
            "<Configure>",
            lambda e: note.configure(wraplength=max(600, e.width - 8)),
            add="+",
        )
        self._setup_bond_slots_from_cache()

    def _build_bond_slot(self, table: tk.Frame, index: int, number: int) -> dict[str, Any]:
        cell = tk.Frame(
            table,
            bg=HEADER_BG,
            highlightthickness=1,
            highlightbackground=HEADER_BG,
        )
        cell.grid(row=0, column=index + 1, sticky="nsew", padx=(0, 1), pady=(0, 1))
        cell._fgo_bond_slot_index = index
        title_row = tk.Frame(cell, bg=HEADER_BG)
        title_row.pack(fill="x", padx=7, pady=(5, 2))
        tk.Label(
            title_row,
            text=f"从者 {number}",
            bg=HEADER_BG,
            fg=INK,
            font=self._font(9, "bold"),
            anchor="w",
        ).pack(side="left")
        grip = tk.Label(
            title_row,
            text="≡",
            bg=HEADER_BG,
            fg=FAINT,
            font=self._font(12),
            cursor="fleur",
        )
        grip.pack(side="right")
        select_button = tk.Button(
            cell,
            text="选择从者",
            command=lambda i=index: self._open_servant_picker(i),
            bg="#F3F0E8",
            fg=INK,
            activebackground="#E7E2D7",
            activeforeground=INK,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=BORDER,
            font=self._font(9),
            cursor="hand2",
            padx=6,
            pady=4,
        )
        select_button.pack(fill="x", padx=6, pady=(2, 3))
        selected_row = tk.Frame(cell, bg=HEADER_BG, cursor="fleur")
        selected_row.pack(fill="x", padx=6, pady=(1, 0))
        avatar_label = tk.Label(
            selected_row,
            text="?",
            bg="#E9E4D9",
            fg=FAINT,
            font=self._font(12, "bold"),
            width=4,
            height=2,
            cursor="fleur",
        )
        avatar_label.pack(side="left", padx=(1, 5))
        info = tk.Frame(selected_row, bg=HEADER_BG, cursor="fleur")
        info.pack(side="left", fill="both", expand=True)
        selected_var = tk.StringVar(value="未选择")
        selected_label = tk.Label(
            info,
            textvariable=selected_var,
            bg=HEADER_BG,
            fg=INK,
            font=self._font(9, "bold"),
            justify="left",
            anchor="w",
            wraplength=86,
            cursor="fleur",
        )
        selected_label.pack(fill="x", anchor="w")
        meta_var = tk.StringVar(value="")
        meta_label = tk.Label(
            info,
            textvariable=meta_var,
            bg=HEADER_BG,
            fg=MUTED,
            font=self._font(8),
            justify="left",
            anchor="w",
            wraplength=86,
            cursor="fleur",
        )
        meta_label.pack(fill="x", anchor="w", pady=(1, 0))
        status_var = tk.StringVar(value="")
        status_label = tk.Label(
            cell,
            textvariable=status_var,
            bg=HEADER_BG,
            fg=FAINT,
            font=self._font(8),
            justify="left",
            anchor="w",
            wraplength=125,
        )
        status_label.pack(fill="x", padx=7, pady=(2, 6))
        current_var = tk.StringVar(value="")
        remaining_var = tk.StringVar(value="")
        per_run_var = tk.StringVar(value="")
        target_var = tk.StringVar(value="")
        pending_var = tk.StringVar(value="—")
        runs_var = tk.StringVar(value="—")
        slot: dict[str, Any] = {
            "index": index,
            "cell": cell,
            "select_button": select_button,
            "avatar_label": avatar_label,
            "selected_var": selected_var,
            "selected_label": selected_label,
            "meta_var": meta_var,
            "meta_label": meta_label,
            "current_var": current_var,
            "remaining_var": remaining_var,
            "per_run_var": per_run_var,
            "target_var": target_var,
            "pending_var": pending_var,
            "runs_var": runs_var,
            "status_var": status_var,
            "status_label": status_label,
            "selected_servant": None,
        }
        for key in ("current", "remaining", "per_run", "target"):
            slot[f"{key}_var"].trace_add(
                "write",
                lambda *_a, i=index: self._on_bond_field_change(i),
            )
        for handle in (grip, avatar_label, selected_row, info, selected_label, meta_label):
            self._bind_bond_drag(handle, index)
        return slot

    def _bind_bond_drag(self, widget: tk.Widget, index: int) -> None:
        widget.bind(
            "<ButtonPress-1>",
            lambda event, i=index: self._start_bond_drag(event, i),
            add="+",
        )
        widget.bind("<B1-Motion>", self._move_bond_drag, add="+")
        widget.bind("<ButtonRelease-1>", self._end_bond_drag, add="+")

    def _start_bond_drag(self, _event: tk.Event, index: int) -> None:
        if index >= len(self._bond_slots):
            return
        if not self._bond_slots[index].get("selected_servant"):
            return
        self._bond_drag_source = index
        self._bond_drag_target = index
        self._highlight_bond_slot(index, True)

    def _move_bond_drag(self, event: tk.Event) -> None:
        if self._bond_drag_source is None:
            return
        target = self._bond_drop_target(event.x_root, event.y_root)
        if target == self._bond_drag_target:
            return
        if self._bond_drag_target is not None:
            self._highlight_bond_slot(self._bond_drag_target, False)
        self._bond_drag_target = target
        if target is not None:
            self._highlight_bond_slot(target, True)

    def _end_bond_drag(self, _event: tk.Event) -> None:
        source = self._bond_drag_source
        target = self._bond_drag_target
        if source is not None:
            self._highlight_bond_slot(source, False)
        if target is not None:
            self._highlight_bond_slot(target, False)
        self._bond_drag_source = None
        self._bond_drag_target = None
        if source is not None and target is not None and source != target:
            self._swap_bond_slots(source, target)

    def _bond_drop_target(self, x_root: int, y_root: int) -> int | None:
        widget = self.root.winfo_containing(x_root, y_root)
        while widget is not None:
            index = getattr(widget, "_fgo_bond_slot_index", None)
            if isinstance(index, int):
                return index
            widget = widget.master
        return None

    def _highlight_bond_slot(self, index: int, active: bool) -> None:
        if index >= len(self._bond_slots):
            return
        try:
            self._bond_slots[index]["cell"].configure(
                highlightbackground=ACCENT if active else HEADER_BG
            )
        except tk.TclError:
            pass

    def _swap_bond_slots(self, left: int, right: int) -> None:
        if left == right:
            return
        left_slot = self._bond_slots[left]
        right_slot = self._bond_slots[right]
        keys = ("current", "remaining", "per_run", "target")

        def snapshot(slot: dict[str, Any]) -> dict[str, Any]:
            data = {"servant": slot.get("selected_servant")}
            for key in keys:
                data[key] = slot[f"{key}_var"].get()
            return data

        left_data = snapshot(left_slot)
        right_data = snapshot(right_slot)
        for slot, data in ((left_slot, right_data), (right_slot, left_data)):
            slot["selected_servant"] = data["servant"]
            for key in keys:
                slot[f"{key}_var"].set(data[key])
            self._update_bond_slot_identity(slot)
            self._set_bond_slot_status(slot)
            self._recalculate_bond_slot(slot["index"])
        self._schedule_save()

    # ------------------------------------------------------------------
    # 从者缓存
    # ------------------------------------------------------------------

    def _load_cache_files(self) -> None:
        self._servant_list = []
        self._servant_meta = {}
        self._data_version = ""
        self._data_source = ""
        try:
            if self.servant_cache_path.exists():
                payload = json.loads(self.servant_cache_path.read_text(encoding="utf-8"))
                if self._apply_data_payload(payload, "cache"):
                    return
        except Exception:
            pass
        try:
            bundle_path = BUNDLED_DATA_PATH if BUNDLED_DATA_PATH.exists() else BUNDLED_DATA_FALLBACK
            if bundle_path.exists():
                with gzip.open(bundle_path, "rt", encoding="utf-8") as f:
                    payload = json.load(f)
                self._apply_data_payload(payload, "bundled")
        except Exception:
            self._servant_list = []
            self._servant_meta = {}
            self._data_version = ""
            self._data_source = ""

    def _apply_data_payload(self, payload: Any, source: str) -> bool:
        if not isinstance(payload, dict):
            return False
        servants = payload.get("servants")
        if not isinstance(servants, list):
            return False
        cleaned = [
            item for item in servants
            if isinstance(item, dict) and isinstance(item.get("id"), int)
        ]
        if not cleaned:
            return False
        version = str(payload.get("package_version") or "").strip()
        if not version:
            fetched = str(payload.get("fetched_at") or "")
            version = f"CN-{fetched[:10].replace('-', '.')}" if fetched else "CN-未知"
        self._servant_list = cleaned
        self._data_version = version
        self._data_source = source
        self._servant_meta = {
            "fetched_at": payload.get("fetched_at", ""),
            "count": len(cleaned),
            "region": payload.get("region", "CN"),
            "version": version,
            "source": source,
        }
        return True

    def _save_servant_cache(
        self,
        servants: list[dict[str, Any]],
        fetched_at: str,
        version: str,
    ) -> None:
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        for legacy in self.legacy_cache_paths:
            try:
                if legacy.exists():
                    legacy.unlink()
            except OSError:
                pass
        payload = {
            "version": BOND_CACHE_VERSION,
            "package_version": version,
            "region": "CN",
            "source": SERVANT_LIST_URL,
            "fetched_at": fetched_at,
            "servants": servants,
        }
        self._atomic_json_write(self.servant_cache_path, payload)
        self._data_version = version
        self._data_source = "cache"
        self._servant_meta = {
            "fetched_at": fetched_at,
            "count": len(servants),
            "region": "CN",
            "version": version,
            "source": "cache",
        }

    @staticmethod
    def _atomic_json_write(path: Path, payload: Any) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(path.suffix + ".tmp")
        with tmp.open("w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
        os.replace(tmp, path)

    def _playable_servants(self) -> list[dict[str, Any]]:
        return [
            item for item in self._servant_list
            if item.get("type") in ("normal", "heroine")
        ]

    def _cache_size(self) -> int:
        total = 0
        for path in (self.servant_cache_path,):
            try:
                if path.exists():
                    total += path.stat().st_size
            except OSError:
                pass
        if self.avatar_cache_dir.exists():
            try:
                for path in self.avatar_cache_dir.glob("*.png"):
                    total += path.stat().st_size
            except OSError:
                pass
        return total

    @staticmethod
    def _format_size(size: int) -> str:
        if size < 1024:
            return f"{size} B"
        if size < 1024 * 1024:
            return f"{size / 1024:.1f} KB"
        return f"{size / (1024 * 1024):.1f} MB"

    def _cache_stats_text(self) -> str:
        count = len(self._servant_list)
        classes = len({item.get("className") for item in self._servant_list if item.get("className")})
        size = self._format_size(self._cache_size())
        version = self._data_version or "—"
        source = self._t("内置") if self._data_source == "bundled" else self._t("已更新")
        fetched = self._servant_meta.get("fetched_at", "")
        fetched_display = self._format_iso(fetched) if fetched else "—"
        return self._t(
            "数据包版本：{version}（{source}） · 从者：{count} 名 · 职阶：{classes} · 缓存：{size} · 更新：{time}",
            version=version,
            source=source,
            count=count,
            classes=classes,
            size=size,
            time=fetched_display,
        )

    def _data_ready_text(self) -> str:
        version = self._data_version or "—"
        if self._data_source == "bundled":
            return self._t("已载入内置数据包 {version}，可直接选择从者。", version=version)
        return self._t("已载入本地数据包 {version}，可直接选择从者。", version=version)

    def _update_cache_stats(self) -> None:
        if hasattr(self, "bond_cache_stats_var"):
            self.bond_cache_stats_var.set(self._cache_stats_text())
        if hasattr(self, "bond_update_button"):
            self.bond_update_button.configure(
                state="disabled" if self._list_updating else "normal",
                text=self._t("更新中…") if self._list_updating else self._t("更新数据包"),
            )
        if hasattr(self, "bond_clear_button"):
            has_cache = self.servant_cache_path.exists() or self.avatar_cache_dir.exists()
            self.bond_clear_button.configure(
                state="normal" if has_cache and not self._list_updating else "disabled"
            )

    def _class_options(self) -> tuple[list[str], dict[str, str]]:
        classes = {
            item.get("className")
            for item in self._playable_servants()
            if item.get("className")
        }
        ordered = [name for name in BOND_CLASS_ORDER if name in classes]
        ordered.extend(sorted(name for name in classes if name not in BOND_CLASS_ORDER))
        labels: list[str] = []
        mapping: dict[str, str] = {}
        for className in ordered:
            label = class_display_name(className, self.language)
            if label in mapping:
                label = f"{label} ({className})"
            labels.append(label)
            mapping[label] = className
        return labels, mapping

    def _class_icon(self, className: str) -> tk.PhotoImage | None:
        if className in self._class_icon_cache:
            return self._class_icon_cache[className]
        path = BASE_DIR / "class_icons" / f"{className}.png"
        if not path.exists():
            path = BASE_DIR / "class_icons" / "unknown.png"
        if not path.exists():
            return None
        try:
            image = tk.PhotoImage(file=str(path))
        except tk.TclError:
            return None
        self._class_icon_cache[className] = image
        return image

    def _servant_display(self, servant: dict[str, Any]) -> str:
        return str(
            servant.get("name")
            or servant.get("originalName")
            or servant.get("id")
        )

    def _servant_meta_text(self, servant: dict[str, Any]) -> str:
        className = class_display_name(str(servant.get("className") or "unknown"), self.language)
        rarity = servant.get("rarity")
        try:
            stars = int(rarity)
        except (TypeError, ValueError):
            stars = 0
        return f"{className} · {'★' * max(0, stars)}"

    def _update_bond_slot_identity(self, slot: dict[str, Any]) -> None:
        servant = slot.get("selected_servant")
        if servant:
            slot["selected_var"].set(self._servant_display(servant))
            slot["meta_var"].set(self._servant_meta_text(servant))
        else:
            slot["selected_var"].set(self._t("未选择"))
            slot["meta_var"].set("")
        self._refresh_bond_slot_avatar(slot)

    def _refresh_bond_slot_avatar(self, slot: dict[str, Any]) -> None:
        label = slot.get("avatar_label")
        if label is None:
            return
        servant = slot.get("selected_servant")
        if not servant:
            try:
                label.configure(image="", text="?", width=4, height=2)
            except tk.TclError:
                pass
            return
        try:
            label.configure(image="", text="?", width=4, height=2)
        except tk.TclError:
            pass
        self._load_card_avatar(label, servant, owner=self.root)

    def _setup_bond_slots_from_cache(self) -> None:
        if not hasattr(self, "_bond_slots") or not self._bond_slots:
            return
        available = bool(self._servant_list)
        for slot in self._bond_slots:
            slot["selected_servant"] = None
            for key in ("current", "remaining", "per_run", "target"):
                slot[f"{key}_var"].set("")
            slot["pending_var"].set("—")
            slot["runs_var"].set("—")
            slot["select_button"].configure(state="normal" if available else "disabled")
            self._update_bond_slot_identity(slot)
            self._set_bond_slot_status(slot)
        if hasattr(self, "bond_cache_status_var"):
            if available:
                self.bond_cache_status_var.set(self._data_ready_text())
                self.bond_cache_status_label.configure(fg=FAINT)
            else:
                self.bond_cache_status_var.set(
                    self._t("数据包不可用，请点击「更新数据包」。")
                )
                self.bond_cache_status_label.configure(fg=WARN)
        if hasattr(self, "bond_progress_fill"):
            self.bond_progress_fill.place_configure(relwidth=0)
        self._update_cache_stats()

    def _refresh_bond_page_language(self) -> None:
        if not hasattr(self, "_bond_slots"):
            return
        for slot in self._bond_slots:
            self._update_bond_slot_identity(slot)
            self._set_bond_slot_status(slot)
        if hasattr(self, "bond_cache_status_var") and not self._list_updating:
            if self._servant_list:
                self.bond_cache_status_var.set(self._data_ready_text())
                self.bond_cache_status_label.configure(fg=FAINT)
            else:
                self.bond_cache_status_var.set(
                    self._t("数据包不可用，请点击「更新数据包」。")
                )
                self.bond_cache_status_label.configure(fg=WARN)
        self._update_cache_stats()


    def _set_bond_slot_status(self, slot: dict[str, Any], text: str | None = None) -> None:
        color = FAINT
        if text is None:
            if not self._servant_list:
                text = self._t("请先更新数据包")
            elif not slot.get("selected_servant"):
                text = self._t("请选择从者")
            else:
                data = slot.get("selected_servant")
                growth = data.get("bondGrowth") if isinstance(data, dict) else None
                if not growth:
                    text = self._t("羁绊数据不完整")
                    color = WARN
                elif len(growth) < 15:
                    text = self._t("羁绊数据不完整（最高 {level} 级）", level=len(growth))
                    color = WARN
                else:
                    text = self._t("羁绊数据已缓存")
                    color = ACCENT_DARK
        slot["status_var"].set(text)
        slot["status_label"].configure(fg=color)

    # ------------------------------------------------------------------
    # 从者选择窗口
    # ------------------------------------------------------------------

    def _open_servant_picker(self, index: int) -> None:
        if index >= len(self._bond_slots):
            return
        if not self._servant_list:
            self.bond_cache_status_var.set(self._t("数据包不可用，请点击「更新数据包」。"))
            self.bond_cache_status_label.configure(fg=WARN)
            return
        labels, mapping = self._class_options()
        if not labels:
            self.bond_cache_status_var.set(self._t("数据包中没有可选择的从者。"))
            self.bond_cache_status_label.configure(fg=WARN)
            return
        if self._servant_picker is not None:
            self._close_servant_picker()

        slot = self._bond_slots[index]
        current = slot.get("selected_servant")
        current_class = str(current.get("className") or "") if current else ""
        initial_label = labels[0]
        for label, className in mapping.items():
            if className == current_class:
                initial_label = label
                break

        top = tk.Toplevel(self.root)
        top.title(self._t("选择从者"))
        top.configure(bg=BG)
        top.transient(self.root)
        top.resizable(True, True)
        top.protocol("WM_DELETE_WINDOW", self._close_servant_picker)
        top.bind("<Escape>", lambda _e: self._close_servant_picker())
        self._servant_picker = top

        header = tk.Frame(top, bg=BG)
        header.pack(fill="x", padx=18, pady=(14, 8))
        tk.Label(
            header,
            text=self._t("选择从者"),
            bg=BG,
            fg=INK,
            font=self._font(16, "bold"),
        ).pack(side="left")
        close_button = tk.Button(
            header,
            text=self._t("关闭"),
            command=self._close_servant_picker,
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
            pady=4,
        )
        close_button.pack(side="right")

        controls = tk.Frame(top, bg=BG)
        controls.pack(fill="x", padx=18, pady=(0, 8))
        tk.Label(
            controls,
            text=self._t("职阶"),
            bg=BG,
            fg=MUTED,
            font=self._font(9),
        ).pack(side="left", padx=(0, 8))
        initial_class = current_class if current_class in mapping.values() else mapping[initial_label]
        class_menu = tk.Menu(
            controls,
            tearoff=0,
            bg=CARD,
            fg=INK,
            activebackground="#E7E2D7",
            activeforeground=INK,
            font=self._font(9),
            bd=1,
            relief="solid",
        )
        for label, className in mapping.items():
            icon = self._class_icon(className)
            class_menu.add_command(
                label=label,
                image=icon,
                compound="left",
                command=lambda c=className: self._set_picker_class(c),
            )
        class_button = tk.Menubutton(
            controls,
            text=initial_label,
            image=self._class_icon(initial_class),
            compound="left",
            menu=class_menu,
            bg="#F3F0E8",
            fg=INK,
            activebackground="#E7E2D7",
            activeforeground=INK,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=BORDER,
            font=self._font(9),
            cursor="hand2",
            padx=8,
            pady=4,
        )
        class_button.pack(side="left")

        body = tk.Frame(top, bg=BG)
        body.pack(fill="both", expand=True, padx=18, pady=(0, 14))
        canvas = tk.Canvas(body, bg=BG, highlightthickness=0, bd=0)
        scrollbar = tk.Scrollbar(
            body,
            orient="vertical",
            command=canvas.yview,
            width=10,
            relief="flat",
            bd=0,
            troughcolor=BG,
            bg="#D8D3C9",
            activebackground="#BEB8AC",
        )
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        inner = tk.Frame(canvas, bg=BG)
        window_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind(
            "<Configure>",
            lambda _e: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas.bind(
            "<Configure>",
            lambda e: canvas.itemconfigure(window_id, width=e.width),
        )
        top.bind(
            "<MouseWheel>",
            lambda e: canvas.yview_scroll(int(-e.delta / 120), "units")
            if canvas.winfo_exists() else None,
        )

        state: dict[str, Any] = {
            "slot_index": index,
            "top": top,
            "className": initial_class,
            "class_button": class_button,
            "class_menu": class_menu,
            "class_map": mapping,
            "canvas": canvas,
            "inner": inner,
            "window_id": window_id,
        }
        self._picker_state = state
        top.update_idletasks()
        width = 840
        height = 700
        x = self.root.winfo_rootx() + max(0, (self.root.winfo_width() - width) // 2)
        y = self.root.winfo_rooty() + max(0, (self.root.winfo_height() - height) // 2)
        top.geometry(f"{width}x{height}+{x}+{y}")
        top.grab_set()
        top.lift()
        top.focus_force()
        self._refresh_picker_list()

    def _close_servant_picker(self) -> None:
        state = getattr(self, "_picker_state", None)
        top = getattr(self, "_servant_picker", None)
        if top is not None:
            try:
                top.grab_release()
            except tk.TclError:
                pass
            try:
                top.destroy()
            except tk.TclError:
                pass
        if state:
            state.clear()
        self._picker_state = None
        self._servant_picker = None

    def _set_picker_class(self, className: str) -> None:
        state = getattr(self, "_picker_state", None)
        if not state:
            return
        label = None
        for candidate, value in state["class_map"].items():
            if value == className:
                label = candidate
                break
        if label is None:
            return
        state["className"] = className
        try:
            state["class_button"].configure(
                text=label,
                image=self._class_icon(className),
            )
        except tk.TclError:
            pass
        self._refresh_picker_list()

    def _refresh_picker_list(self) -> None:
        state = getattr(self, "_picker_state", None)
        if not state:
            return
        top = state["top"]
        if not top.winfo_exists():
            return
        className = state.get("className", "")
        servants = [
            item for item in self._playable_servants()
            if item.get("className") == className
        ]
        servants.sort(
            key=lambda item: (
                -(int(item.get("rarity")) if isinstance(item.get("rarity"), int) else 0),
                str(item.get("name", "")),
            )
        )
        inner = state["inner"]
        for child in inner.winfo_children():
            child.destroy()
        if not servants:
            tk.Label(
                inner,
                text=self._t("该职阶暂无可用从者"),
                bg=BG,
                fg=FAINT,
                font=self._font(10),
            ).pack(pady=40)
            state["canvas"].yview_moveto(0)
            return

        groups: dict[int, list[dict[str, Any]]] = {}
        for servant in servants:
            rarity = servant.get("rarity")
            try:
                rarity_int = int(rarity)
            except (TypeError, ValueError):
                rarity_int = 0
            groups.setdefault(rarity_int, []).append(servant)

        for rarity in sorted(groups, reverse=True):
            section = tk.Frame(inner, bg=BG)
            section.pack(fill="x", pady=(8, 0))
            stars = "★" * max(0, rarity)
            tk.Label(
                section,
                text=f"{stars}  {rarity}★",
                bg=BG,
                fg=ACCENT_DARK,
                font=self._font(10, "bold"),
                anchor="w",
            ).pack(fill="x", pady=(0, 4))
            grid = tk.Frame(section, bg=BG)
            grid.pack(fill="x")
            for col in range(3):
                grid.grid_columnconfigure(col, weight=1, uniform="servant_col")
            for idx, servant in enumerate(groups[rarity]):
                card = self._make_picker_card(grid, servant)
                card.grid(
                    row=idx // 3,
                    column=idx % 3,
                    sticky="nsew",
                    padx=(0, 8),
                    pady=(0, 8),
                )
        state["canvas"].yview_moveto(0)

    def _make_picker_card(self, parent: tk.Frame, servant: dict[str, Any]) -> tk.Frame:
        card = tk.Frame(
            parent,
            bg=CARD,
            bd=0,
            highlightthickness=1,
            highlightbackground=BORDER,
            cursor="hand2",
        )
        avatar = tk.Label(
            card,
            text="?",
            bg="#E9E4D9",
            fg=MUTED,
            font=self._font(14, "bold"),
            width=6,
            height=3,
            cursor="hand2",
        )
        avatar.pack(side="left", padx=6, pady=6)
        info = tk.Frame(card, bg=CARD, cursor="hand2")
        info.pack(side="left", fill="both", expand=True, padx=(0, 6), pady=6)
        name = tk.Label(
            info,
            text=self._servant_display(servant),
            bg=CARD,
            fg=INK,
            font=self._font(9, "bold"),
            justify="left",
            anchor="w",
            wraplength=145,
            cursor="hand2",
        )
        name.pack(fill="x", anchor="w")
        rarity = servant.get("rarity")
        try:
            rarity_int = int(rarity)
        except (TypeError, ValueError):
            rarity_int = 0
        stars = tk.Label(
            info,
            text="★" * max(0, rarity_int),
            bg=CARD,
            fg="#C9A55A",
            font=self._font(8),
            anchor="w",
            cursor="hand2",
        )
        stars.pack(fill="x", anchor="w", pady=(2, 0))

        def choose(_event=None) -> None:
            self._select_servant_from_picker(servant)

        def highlight(_event=None) -> None:
            card.configure(highlightbackground=ACCENT)

        def unhighlight(_event=None) -> None:
            card.configure(highlightbackground=BORDER)

        for widget in (card, avatar, info, name, stars):
            widget.bind("<Button-1>", choose, add="+")
            widget.bind("<Enter>", highlight, add="+")
            widget.bind("<Leave>", unhighlight, add="+")
        self._load_card_avatar(avatar, servant)
        return card

    def _select_servant_from_picker(self, servant: dict[str, Any]) -> None:
        state = getattr(self, "_picker_state", None)
        if not state:
            return
        index = state["slot_index"]
        if index >= len(self._bond_slots):
            self._close_servant_picker()
            return
        slot = self._bond_slots[index]
        slot["selected_servant"] = servant
        self._close_servant_picker()
        self._update_bond_slot_identity(slot)
        self._set_bond_slot_status(slot)
        self._recalculate_bond_slot(index)
        self._schedule_save()

    # ------------------------------------------------------------------
    # 头像缩略图
    # ------------------------------------------------------------------

    def _avatar_path(self, servant_id: int) -> Path:
        return self.avatar_cache_dir / f"{servant_id}.png"

    @staticmethod
    def _decode_avatar(data: bytes) -> tk.PhotoImage | None:
        try:
            image = tk.PhotoImage(data=data)
        except tk.TclError:
            return None
        largest = max(image.width(), image.height())
        if largest > 56:
            factor = max(1, math.ceil(largest / 56))
            image = image.subsample(factor, factor)
        return image

    def _load_card_avatar(
        self,
        label: tk.Label,
        servant: dict[str, Any],
        owner: tk.Misc | None = None,
    ) -> None:
        servant_id = servant.get("id")
        if not isinstance(servant_id, int):
            return
        if servant_id in self._avatar_memory:
            self._apply_avatar(label, self._avatar_memory[servant_id])
            return
        path = self._avatar_path(servant_id)
        if path.exists():
            try:
                image = self._decode_avatar(path.read_bytes())
            except OSError:
                image = None
            if image is not None:
                self._avatar_memory[servant_id] = image
                self._apply_avatar(label, image)
                return
        url = str(servant.get("avatar") or "")
        if not url:
            return
        owner = owner if owner is not None else self._servant_picker
        if owner is None:
            return
        self._avatar_waiters.setdefault(servant_id, []).append((owner, label))
        if servant_id in self._avatar_pending:
            return
        self._avatar_pending.add(servant_id)
        future = self._avatar_executor.submit(self._download_avatar, servant_id, url)

        def collect(fut, sid=servant_id):
            try:
                data = fut.result()
            except Exception:
                data = None
            self._avatar_queue.put(("avatar_done", sid, data))

        future.add_done_callback(collect)
        self._ensure_avatar_poller()


    @staticmethod
    def _apply_avatar(label: tk.Label, image: tk.PhotoImage) -> None:
        try:
            label.configure(image=image, text="", width=0, height=0)
        except tk.TclError:
            pass

    def _download_avatar(self, servant_id: int, url: str) -> bytes | None:
        try:
            request = urllib.request.Request(
                url,
                headers={"User-Agent": "FGO-Activity-Material-Calculation-Tool/1.2.3"},
            )
            with urllib.request.urlopen(request, timeout=20) as response:
                data = response.read()
            if not data:
                return None
            self.avatar_cache_dir.mkdir(parents=True, exist_ok=True)
            self._avatar_path(servant_id).write_bytes(data)
            return data
        except Exception:
            return None

    def _ensure_avatar_poller(self) -> None:
        if self._avatar_poll_job is None and not self._closing:
            self._avatar_poll_job = self.root.after(100, self._poll_avatar_queue)

    def _poll_avatar_queue(self) -> None:
        self._avatar_poll_job = None
        if self._closing:
            return
        while True:
            try:
                event = self._avatar_queue.get_nowait()
            except queue.Empty:
                break
            if not event or event[0] != "avatar_done":
                continue
            _, servant_id, data = event
            self._avatar_pending.discard(servant_id)
            image = self._decode_avatar(data) if data else None
            if image is not None:
                self._avatar_memory[servant_id] = image
            waiters = self._avatar_waiters.pop(servant_id, [])
            if image is None:
                continue
            for top, label in waiters:
                try:
                    if top is not None and top.winfo_exists() and label.winfo_exists():
                        self._apply_avatar(label, image)
                except tk.TclError:
                    pass
        if self._avatar_pending or not self._avatar_queue.empty():
            self._avatar_poll_job = self.root.after(100, self._poll_avatar_queue)

    def _ensure_bond_poller(self) -> None:
        if self._bond_poll_job is None and not self._closing:
            self._bond_poll_job = self.root.after(100, self._poll_bond_queue)

    def _poll_bond_queue(self) -> None:
        self._bond_poll_job = None
        if self._closing:
            return
        while True:
            try:
                event = self._bond_queue.get_nowait()
            except queue.Empty:
                break
            if not event:
                continue
            kind = event[0]
            if kind == "list_progress":
                _, received, total = event
                pct = (received / total * 100) if total else 0
                self.bond_progress_fill.place_configure(relwidth=max(0.0, min(1.0, pct / 100)))
                if total:
                    text = self._t(
                        "正在下载数据包：{percent}% · {done} / {total}",
                        percent=f"{pct:.1f}",
                        done=self._format_size(received),
                        total=self._format_size(total),
                    )
                else:
                    text = self._t("正在下载数据包：{done}", done=self._format_size(received))
                self.bond_cache_status_var.set(text)
                self.bond_cache_status_label.configure(fg=MUTED)
            elif kind == "list_parsing":
                self.bond_cache_status_var.set(self._t("正在解析数据包…"))
                self.bond_cache_status_label.configure(fg=MUTED)
            elif kind == "list_done":
                _, records, fetched_at, version = event
                self._finish_servant_list(records, fetched_at, version)
            elif kind == "list_error":
                _, error = event
                self._list_updating = False
                self.bond_progress_fill.place_configure(relwidth=0)
                self.bond_cache_status_var.set(
                    self._t(
                        "数据包更新失败：{error}",
                        error=self._localize_error(error),
                    )
                )
                self.bond_cache_status_label.configure(fg=RED_TEXT)
                self._update_cache_stats()
        if self._list_updating or not self._bond_queue.empty():
            self._bond_poll_job = self.root.after(100, self._poll_bond_queue)

    def _finish_servant_list(
        self,
        records: list[dict[str, Any]],
        fetched_at: str,
        version: str,
    ) -> None:
        self._servant_list = records
        self._servant_meta = {
            "fetched_at": fetched_at,
            "count": len(records),
            "region": "CN",
            "version": version,
            "source": "cache",
        }
        self._data_version = version
        self._data_source = "cache"
        try:
            self._save_servant_cache(records, fetched_at, version)
        except Exception as exc:
            self.bond_cache_status_var.set(self._t("数据包保存失败：{error}", error=exc))
            self.bond_cache_status_label.configure(fg=RED_TEXT)
        self._list_updating = False
        self.bond_progress_fill.place_configure(relwidth=1.0)
        self._avatar_memory.clear()
        self._avatar_waiters.clear()
        self._avatar_pending.clear()
        if self.avatar_cache_dir.exists():
            try:
                for path in self.avatar_cache_dir.glob("*.png"):
                    path.unlink()
            except OSError:
                pass
        self._setup_bond_slots_from_cache()
        self.bond_cache_status_var.set(
            self._t("数据包更新完成：{count} 名", count=len(records))
        )
        self.bond_cache_status_label.configure(fg=ACCENT_DARK)
        self._update_cache_stats()
        self._schedule_save()

    def _recalculate_bond_slot(self, index: int) -> None:
        if index >= len(self._bond_slots):
            return
        slot = self._bond_slots[index]
        data = slot.get("selected_servant")
        growth = data.get("bondGrowth") if isinstance(data, dict) else None
        if not growth:
            slot["pending_var"].set("—")
            slot["runs_var"].set("—")
            return
        try:
            current = int(float(slot["current_var"].get().strip().replace(",", "")))
            target = int(float(slot["target_var"].get().strip().replace(",", "")))
            per_run = float(slot["per_run_var"].get().strip().replace(",", ""))
            max_level = len(growth)
            if current < 0 or current > max_level:
                raise ValueError("current level")
            if current == max_level:
                remaining = 0.0
            else:
                step_start = growth[current - 1] if current > 0 else 0
                step_total = growth[current] - step_start
                raw_remaining = slot["remaining_var"].get().strip().replace(",", "")
                remaining = float(raw_remaining) if raw_remaining else float(step_total)
            pending, runs = bond_gap(growth, current, remaining, target, per_run)
            slot["pending_var"].set(format_number(pending))
            slot["runs_var"].set("—" if runs is None else f"{int(runs):,}")
        except (ValueError, TypeError, InputError):
            slot["pending_var"].set("—")
            slot["runs_var"].set("—")

    def _on_bond_field_change(self, index: int) -> None:
        if self._suspend_events or index >= len(self._bond_slots):
            return
        self._recalculate_bond_slot(index)
        self._schedule_save()

    def start_servant_list_update(self) -> None:
        if self._list_updating:
            return
        self._list_updating = True
        self._update_cache_stats()
        self.bond_update_button.configure(state="disabled", text=self._t("更新中…"))
        self.bond_clear_button.configure(state="disabled")
        self.bond_progress_fill.place_configure(relwidth=0)
        self.bond_cache_status_var.set(self._t("正在下载数据包…"))
        self.bond_cache_status_label.configure(fg=MUTED)
        threading.Thread(target=self._servant_list_worker, daemon=True).start()
        self._ensure_bond_poller()

    def _servant_list_worker(self) -> None:
        try:
            records = fetch_servant_list(
                progress=lambda received, total: self._bond_queue.put(
                    ("list_progress", received, total)
                )
            )
            self._bond_queue.put(("list_parsing",))
            self._bond_queue.put(
                (
                    "list_done",
                    records,
                    datetime.now().isoformat(timespec="seconds"),
                    datetime.now().strftime("CN-%Y.%m.%d"),
                )
            )
        except Exception as exc:
            self._bond_queue.put(("list_error", str(exc)))

    def clear_bond_cache(self) -> None:
        if self._list_updating:
            self.bond_cache_status_var.set(self._t("正在处理数据，请稍后再清除缓存。"))
            self.bond_cache_status_label.configure(fg=WARN)
            return
        if not (self.servant_cache_path.exists() or self.avatar_cache_dir.exists()):
            self.bond_cache_status_var.set(self._t("当前没有可清除的更新缓存。"))
            self.bond_cache_status_label.configure(fg=FAINT)
            return
        if not messagebox.askyesno(
            self._t("清除缓存"),
            self._t("确定要删除已更新的数据包与头像缓存吗？内置数据包不会被删除。"),
            parent=self.root,
        ):
            return
        if self._servant_picker is not None:
            try:
                self._servant_picker.destroy()
            except tk.TclError:
                pass
            self._servant_picker = None
        paths = [self.servant_cache_path, *self.legacy_cache_paths]
        for path in paths:
            try:
                if path.exists():
                    path.unlink()
            except OSError:
                pass
        if self.avatar_cache_dir.exists():
            try:
                for path in self.avatar_cache_dir.glob("*.png"):
                    path.unlink()
                self.avatar_cache_dir.rmdir()
            except OSError:
                pass
        self._avatar_memory.clear()
        self._avatar_pending.clear()
        self._avatar_waiters.clear()
        self._load_cache_files()
        self._setup_bond_slots_from_cache()
        if self._servant_list:
            self.bond_cache_status_var.set(
                self._t("已恢复内置数据包 {version}。", version=self._data_version)
            )
            self.bond_cache_status_label.configure(fg=ACCENT_DARK)
        else:
            self.bond_cache_status_var.set(self._t("缓存已清除。"))
            self.bond_cache_status_label.configure(fg=FAINT)
        self.bond_progress_fill.place_configure(relwidth=0)
        self._update_cache_stats()
        self._schedule_save()

    def _restore_bond_slots_from_state(self) -> None:
        saved = getattr(self, "_bond_state_from_file", None)
        if not isinstance(saved, list):
            return
        self._suspend_events = True
        try:
            by_id = {item.get("id"): item for item in self._servant_list}
            for index, item in enumerate(saved[:BOND_SLOT_COUNT]):
                if not isinstance(item, dict) or index >= len(self._bond_slots):
                    continue
                slot = self._bond_slots[index]
                servant_id = item.get("servant_id")
                for key in ("current", "remaining", "per_run", "target"):
                    slot[f"{key}_var"].set(str(item.get(key, "")))
                slot["selected_servant"] = by_id.get(servant_id)
                self._update_bond_slot_identity(slot)
                self._recalculate_bond_slot(index)
                self._set_bond_slot_status(slot)
        finally:
            self._suspend_events = False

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

            active_page = loaded.get("active_page", "materials")
            if active_page in ("materials", "bond"):
                self.active_page = active_page
            bond_part = loaded.get("bond") if isinstance(loaded.get("bond"), dict) else {}
            slots = bond_part.get("slots")
            if isinstance(slots, list):
                self._bond_state_from_file = slots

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
            "active_page": self.active_page,
            "bond": {
                "slots": [
                    {
                        "servant_id": slot.get("selected_servant", {}).get("id")
                        if slot.get("selected_servant") else None,
                        "current": slot["current_var"].get(),
                        "remaining": slot["remaining_var"].get(),
                        "per_run": slot["per_run_var"].get(),
                        "target": slot["target_var"].get(),
                    }
                    for slot in getattr(self, "_bond_slots", [])
                ]
            },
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
        if self._bond_poll_job is not None:
            try:
                self.root.after_cancel(self._bond_poll_job)
            except Exception:
                pass
        if self._avatar_poll_job is not None:
            try:
                self.root.after_cancel(self._avatar_poll_job)
            except Exception:
                pass
        if self._servant_picker is not None:
            self._close_servant_picker()
        if self._avatar_executor is not None:
            try:
                self._avatar_executor.shutdown(wait=False, cancel_futures=True)
            except Exception:
                pass
        self._save_state()
        self.root.destroy()


def _hide_frozen_console() -> None:
    if not getattr(sys, "frozen", False):
        return
    try:
        import ctypes

        handle = ctypes.windll.kernel32.GetConsoleWindow()
        if handle:
            ctypes.windll.user32.ShowWindow(handle, 0)
    except Exception:
        pass


def main() -> None:
    _hide_frozen_console()
    root = tk.Tk()
    FgoCalculatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
