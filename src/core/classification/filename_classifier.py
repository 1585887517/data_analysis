#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按文件名关键字提取/分类（分类流水线的第 1 步）。

内容:
1. 各产品分支（TV / PD / MNT）的类别与文件名关键字定义（BRANCHES）；
2. 「需拆分」归类：文件名同时命中多个类别关键字时归入 NEED_SPLIT；
   「未分类」归类：文件名未命中任何类别关键字时归入 UNCLASSIFIED；
3. FilenameClassifier：目录名仅命中一个类别且该目录下只有一个文件时，该文件直接归入该类；
   否则按文件名关键字判断：仅命中一个类别的归入该类，多个类别的归入「需拆分」，
   未命中的归入「未分类」；
4. 二次过滤：分组完成后，只对「未分类」文件的文件名匹配固定过滤列表，命中的归入 NEED_FILTER「需过滤」；
5. 固定拆分列表：二次匹配时，未分类文件的文件名命中 SPLIT_KEYWORDS 归入 NEED_SPLIT「需拆分」；
   两个固定列表都不用目录名匹配，目录名只参与 BRANCHES 中的类别规则。

本模块不依赖 classify_files.py，日志使用名为 classify 的 logger。
"""

from __future__ import annotations

import logging
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path

# 与 classify_files.py 共用同名 logger
LOG = logging.getLogger("classify")


# ---------------------------------------------------------------------------
# 关键字匹配工具
# ---------------------------------------------------------------------------


def normalize(text: str) -> str:
    """统一全半角、大小写与空白，便于关键字匹配。"""

    text = unicodedata.normalize("NFKC", text).lower()
    return re.sub(r"\s+", " ", text).strip()


def match_keyword(name: str, keyword: str) -> bool:
    """文件名是否包含关键字（忽略大小写、空白与常见分隔符）。"""

    compact_name = re.sub(r"[\s_\-－—–·.]+", "", normalize(name))
    compact_keyword = re.sub(r"[\s_\-－—–·.]+", "", normalize(keyword))
    return bool(compact_keyword) and compact_keyword in compact_name


def product_of(path: Path, branch_root: Path) -> str:
    """文件所属产品：分支目录下的一级目录（机型），如 55PUH7251。"""

    try:
        relative = path.relative_to(branch_root)
    except ValueError:
        return ""
    return relative.parts[0] if relative.parts else ""


# ---------------------------------------------------------------------------
# 分支与分类规则
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class CategoryRule:
    """一个分类类别及其文件名关键字。"""

    name: str
    keywords: tuple[str, ...]
    note: str = ""


@dataclass(frozen=True)
class Branch:
    """一个产品类别分支。"""

    name: str
    rules: tuple[CategoryRule, ...]

    @property
    def categories(self) -> list[str]:
        return [rule.name for rule in self.rules]

    def hints(self) -> dict[str, str]:
        return {rule.name: rule.note for rule in self.rules}


# 不含这些字样才按关键字分类（维修手册是维修资料，不当作说明书）
SKIP_PATTERNS = ("service manual", "维修手册", "维修手冊", "維修手冊")

# 需拆分类别：文件名同时命中本分支多个类别关键字时归入此类
NEED_SPLIT = "需拆分"

# 未分类类别：文件名未命中本分支任何类别关键字时归入此类
UNCLASSIFIED = "未分类"

# 需过滤类别：未分类文件命中固定过滤列表时归入此类（不参与后续分类）
NEED_FILTER = "需过滤"

# 固定过滤列表：只匹配文件名；新增条目直接在此添加，忽略大小写、空白与常见分隔符
FILTER_KEYWORDS = ("sbom",)

# 固定拆分列表：只匹配文件名；未分类文件命中后归入「需拆分」，新增条目直接在此添加
SPLIT_KEYWORDS = ("service manual",)

MANUAL_KEYWORDS = (
    "说明书", "說明書", "用户手册", "用戶手冊", "使用者手冊", "使用手册", "使用手冊",
    "使用說明", "操作手册", "操作手冊", "user manual", "users manual", "manual", "edfu",
)

BRANCHES: dict[str, Branch] = {
    "TV": Branch(
        name="TV",
        rules=(
            CategoryRule("拆机SOP", ("拆机", "拆機", "拆解", "disassembly", "disassemble", "teardown"), "拆机/拆解流程"),
            CategoryRule(
                "软体烧录SOP",
                (
                    "烧录", "燒錄", "升级sop", "升級sop", "upgrade sop", "upgradesop",
                    "固件", "韌體", "firmware", "nvm", "工厂模式", "工廠模式",
                    "工厂菜单", "工廠菜單", "软体版本", "軟体版本", "软件版本", "軟件版本",
                ),
                "软体烧录/工厂模式/版本读取/NVM烧录",
            ),
            CategoryRule("爆炸图", ("爆炸图", "爆炸圖", "爆炸示意", "爆炸", "爆照图", "爆照圖", "explosive view", "exploded view", "explode", "分解图", "分解圖"), "爆炸图（含「爆照图」错别字）"),
            CategoryRule("六面图", ("六面图", "六面圖", "六视图", "六視圖", "六视", "六視", "sixview", "six view", "six views", "尺寸图", "尺寸圖"), "六面图/尺寸图"),
            CategoryRule("PCB线路图", ("原理图", "原理圖", "线路图", "線路圖", "pcb", "sch", "power board", "schematic", "circuit diagram"), "原理图/PCB"),
            CategoryRule("QSG", ("qsg", "quick start", "quickstart", "快速入门", "快速入門", "快速安装", "快速安裝"), "快速安装指南"),
            CategoryRule("Trouble Shooting故障排除", ("troubleshooting", "trouble shooting", "trouble-shooting", "troubleshoot", "故障排除", "故障排查", "异常排除", "異常排除"), "故障排除"),
            CategoryRule("规格表", ("规格表", "規格表", "规格书", "规格書", "規格書", "specification", "brief spec", "beirf spec", "产品规格", "產品規格"), "规格表"),
            CategoryRule("说明书", MANUAL_KEYWORDS, "整机说明书/用户手册"),
        ),
    ),
    "MNT": Branch(
        name="MNT",
        rules=(
            CategoryRule("拆机SOP", ("拆机", "拆機", "拆解", "disassembly", "disassemble", "teardown"), "拆机/拆解流程"),
            CategoryRule(
                "软体烧录SOP",
                (
                    "升级sop", "升級sop", "upgrade sop", "upgradesop", "固件", "韌體",
                    "firmware", "edid", "工厂模式", "工廠模式", "工厂菜单", "工廠菜單",
                    "软体版本", "軟体版本", "软件版本", "軟件版本", "烧录", "燒錄",
                ),
                "软体烧录/工厂模式/EDID烧录",
            ),
            CategoryRule("爆炸图", ("爆炸图", "爆炸圖", "爆炸示意", "爆炸", "爆照图", "爆照圖", "explosive view", "exploded view", "explode", "分解图", "分解圖"), "爆炸图"),
            CategoryRule("六面图", ("六面图", "六面圖", "六视图", "六視圖", "六视", "六視", "sixview", "six view", "six views", "尺寸图", "尺寸圖"), "六面图/尺寸图"),
            CategoryRule("PCB线路图", ("原理图", "原理圖", "线路图", "線路圖", "pcb", "sch", "power board", "schematic", "circuit diagram"), "原理图/PCB"),
            CategoryRule(
                "产品宣传单页",
                ("宣传单页", "宣傳單頁", "宣传", "宣傳", "单页", "單頁", "折页", "折頁", "彩页", "彩頁", "海报", "海報", "推广", "推廣", "flyer", "leaflet", "brochure", "poster"),
                "宣传单页/海报",
            ),
            CategoryRule("Trouble Shooting故障排除", ("troubleshooting", "trouble shooting", "trouble-shooting", "troubleshoot", "故障排除", "故障排查", "异常排除", "異常排除"), "故障排除"),
            CategoryRule("QSG", ("qsg", "quick start", "quickstart", "快速入门", "快速入門", "快速安装", "快速安裝"), "快速安装指南"),
            CategoryRule("说明书", MANUAL_KEYWORDS, "整机说明书/用户手册"),
        ),
    ),
    "PD": Branch(
        name="PD",
        rules=(
            CategoryRule("拆机SOP", ("拆机", "拆機", "拆解", "disassembly", "disassemble", "teardown"), "拆机/拆解流程"),
            CategoryRule(
                "烧录SOP",
                (
                    "烧录", "燒錄", "升级sop", "升級sop", "upgrade sop", "upgradesop",
                    "固件", "韌體", "firmware", "nvm", "工厂模式", "工廠模式",
                    "工厂菜单", "工廠菜單",
                ),
                "烧录/固件升级",
            ),
            CategoryRule("爆炸图", ("爆炸图", "爆炸圖", "爆炸示意", "爆炸", "爆照图", "爆照圖", "explosive view", "exploded view", "explode", "分解图", "分解圖"), "爆炸图"),
            CategoryRule("六面图", ("六面图", "六面圖", "六视图", "六視圖", "六视", "六視", "sixview", "six view", "six views", "尺寸图", "尺寸圖"), "六面图/尺寸图"),
            CategoryRule(
                "板子点位图、原理图",
                ("点位图", "點位圖", "原理图", "原理圖", "线路图", "線路圖", "pcb", "sch", "board", "schematic"),
                "板子点位图/原理图",
            ),
            CategoryRule(
                "快速安装指南",
                ("快速安装", "快速安裝", "快速入门", "快速入門", "quick start", "quickstart", "qsg", "安装指南", "安裝指南"),
                "快速安装指南",
            ),
            CategoryRule(
                "产品安装与使用场景介绍",
                (
                    "安装与使用", "安裝與使用", "安装介绍", "安裝介紹", "安装指导", "安裝指導",
                    "安装说明", "安裝說明", "使用场景", "使用場景", "场景介绍", "場景介紹",
                    "使用介绍", "使用介紹", "产品介绍", "產品介紹", "installation", "setup guide",
                ),
                "安装与使用场景介绍",
            ),
            CategoryRule("Trouble Shooting故障排除", ("troubleshooting", "trouble shooting", "trouble-shooting", "troubleshoot", "故障排除", "故障排查", "异常排除", "異常排除"), "故障排除"),
            CategoryRule("说明书", MANUAL_KEYWORDS, "整机说明书/用户手册"),
        ),
    ),
}


# ---------------------------------------------------------------------------
# 命中结果
# ---------------------------------------------------------------------------


def matched_rules(name: str, branch: Branch) -> list[tuple[CategoryRule, str]]:
    """名称命中本分支类别的结果（每个类别只保留第一个命中的关键字）。"""

    if any(pattern in normalize(name) for pattern in SKIP_PATTERNS):
        return []
    return [
        (rule, next((key for key in rule.keywords if match_keyword(name, key)), ""))
        for rule in branch.rules
        if any(match_keyword(name, key) for key in rule.keywords)
    ]


def matched_filter(name: str) -> str:
    """名称是否命中固定过滤列表，返回第一个命中的关键字。"""

    return next((key for key in FILTER_KEYWORDS if match_keyword(name, key)), "")


def matched_split(name: str) -> str:
    """名称是否命中固定拆分列表，返回第一个命中的关键字。"""

    return next((key for key in SPLIT_KEYWORDS if match_keyword(name, key)), "")


def is_single_file(directory: Path, path: Path) -> bool:
    """目录下是否只有该文件（隐藏文件不计入）。"""

    try:
        return not any(
            child.is_file() and not child.name.startswith(".") and child != path
            for child in directory.iterdir()
        )
    except OSError:
        return False


@dataclass
class Hit:
    """一次分类命中的结果。"""

    category: str
    keyword: str = ""
    method: str = "文件名关键字"


# ---------------------------------------------------------------------------
# 按命名提取（第 1 步）
# ---------------------------------------------------------------------------


class FilenameClassifier:
    """第 1 步「文件名关键字」分类器。

    目录名只参与 BRANCHES 类别匹配（仅命中一个类别且目录下只有一个文件时直接归类），
    再按文件名匹配：未命中归入「未分类」，同时命中多个类别的归入「需拆分」；
    最后只对「未分类」文件做二次匹配，且只匹配文件名：命中固定过滤列表的归入「需过滤」，
    命中固定拆分列表的归入「需拆分」。
    """

    def __init__(self, branch: Branch, root: Path) -> None:
        self.branch: Branch = branch
        self.root: Path = root

    def classify(self, files: list[Path]) -> dict[Path, Hit]:
        """对一组文件按文件名关键字分类，返回（文件 → 命中结果）。"""

        branch, root = self.branch, self.root
        LOG.info("[分支 %s] 第 1 步「文件名关键字」：待分类 %d 个文件", branch.name, len(files))
        hits: dict[Path, Hit] = {}
        unclassified = 0
        need_split = 0
        single_file_dirs: dict[Path, bool] = {}
        for path in files:
            # 目录名优先：目录名仅命中一个类别，且该目录下只有该文件时直接归类
            directory = path.parent
            directory_matches = matched_rules(directory.name, branch)
            if len(directory_matches) == 1:
                if directory not in single_file_dirs:
                    single_file_dirs[directory] = is_single_file(directory, path)
                if single_file_dirs[directory]:
                    rule, keyword = directory_matches[0]
                    hits[path] = Hit(category=rule.name, keyword=keyword, method="目录名关键字")
                    LOG.info("  [目录] %s[%s] → %s（目录名「%s」关键字「%s」，目录下仅此一个文件）",
                             product_of(path, root), path.name, rule.name, directory.name, keyword)
                    continue

            # 文件名匹配：同时命中多个类别归入「需拆分」，未命中归入「未分类」
            matched = matched_rules(path.name, branch)
            if len(matched) > 1:
                hits[path] = Hit(category=NEED_SPLIT)
                need_split += 1
                LOG.info("  [需拆分] %s[%s] → 同时命中 %s，归入需拆分",
                         product_of(path, root), path.name,
                         "、".join(item.name for item, _ in matched))
                continue
            if matched:
                rule, keyword = matched[0]
                hits[path] = Hit(category=rule.name, keyword=keyword)
                LOG.info("  [文件名] %s[%s] → %s（关键字「%s」）",
                         product_of(path, root), path.name, rule.name, keyword)
                continue

            name = normalize(path.name)
            if any(pattern in name for pattern in SKIP_PATTERNS):
                LOG.debug("  [跳过规则] %s → 命中排除规则（%s），不按本分支关键字分类",
                          path.name, "、".join(p for p in SKIP_PATTERNS if p in name))
            else:
                LOG.debug("  [未命中] %s[%s] → 文件名不含任何本分支类别关键字",
                          product_of(path, root), path.name)

            hits[path] = Hit(category=UNCLASSIFIED)
            unclassified += 1
            LOG.info("  [未分类] %s[%s] → 文件名未命中本分支任何类别关键字",
                     product_of(path, root), path.name)

        # 二次匹配：分组完成后，只对「未分类」文件的文件名匹配两个固定列表（不用目录名）
        filtered = 0
        for path, hit in list(hits.items()):
            if hit.category != UNCLASSIFIED:
                continue

            keyword = matched_filter(path.name)
            if keyword:
                hits[path] = Hit(category=NEED_FILTER, keyword=keyword, method="固定过滤列表")
                unclassified -= 1
                filtered += 1
                LOG.info("  [需过滤] %s[%s] → 文件名命中固定过滤列表关键字「%s」",
                         product_of(path, root), path.name, keyword)
                continue

            split_keyword = matched_split(path.name)
            if split_keyword:
                hits[path] = Hit(category=NEED_SPLIT, keyword=split_keyword, method="固定拆分列表")
                unclassified -= 1
                need_split += 1
                LOG.info("  [需拆分] %s[%s] → 文件名命中固定拆分列表关键字「%s」",
                         product_of(path, root), path.name, split_keyword)
        LOG.info("[分支 %s] 分类完成：%d 个文件，其中需拆分 %d 个、需过滤 %d 个、未分类 %d 个",
                 branch.name, len(hits), need_split, filtered, unclassified)
        return hits
