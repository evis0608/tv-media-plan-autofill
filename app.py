from __future__ import annotations

import argparse
import hashlib
import html
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import traceback
import urllib.error
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from lxml import etree as LET
from PySide6.QtCore import QSettings, QTimer, Qt, QUrl, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QDialog, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QLabel,
    QLineEdit, QListWidget, QMainWindow, QMessageBox, QProgressBar, QPushButton,
    QVBoxLayout, QWidget,
)


APP_TITLE = "全頻道總表自動回填工具"
APP_VERSION = "1.4.0"
GITHUB_REPOSITORY = "evis0608/tv-media-plan-autofill"
GITHUB_RELEASES_URL = f"https://github.com/{GITHUB_REPOSITORY}/releases"
GITHUB_LATEST_API = f"https://api.github.com/repos/{GITHUB_REPOSITORY}/releases/latest"
DATA_START_COLUMN = 2  # B
BLOCK_WIDTH = 6
DATA_FIRST_ROW = 3
DATA_LAST_ROW = 41
META_ROW = 45

TYPE_INDEX = {"新聞": 0, "綜合": 1, "戲劇": 2, "電影/體育": 3, "電影": 3, "體育": 3}
WIRELESS = ["台視", "中視", "華視", "民視"]
CHANNEL_ORDER = [
    "台視", "中視", "華視", "民視",
    "TVBS-N", "TVBSN", "TVBS", "TVBS-G", "TVBSG",
    "八大第一", "八大綜合", "八大戲劇",
    "三立台灣", "三立都會", "三立新聞",
    "中天綜合", "中天娛樂",
    "東森新聞", "東森財經新聞", "東森財經", "東森綜合", "東森戲劇", "東森電影", "東森超視",
    "寰宇新聞台灣台", "華視新聞資訊台",
    "緯來日本", "緯來綜合", "緯來戲劇", "緯來體育",
    "年代新聞", "壹新聞", "非凡新聞", "MUCH",
    "MOD-壹電視新聞台", "MOD-TVBS 精采台", "MOD-TVBS精彩台",
    "MOD-EYE TV旅遊台", "MOD-EYE TV戲劇台", "MOD-EYE TV戲劇台 ", "MOD-鏡新聞",
]


def infer_period(*paths: Path) -> tuple[int, int]:
    for path in paths:
        for match in re.finditer(r"(?<!\d)(\d{2})(0[1-9]|1[0-2])(?!\d)", path.stem):
            return 2000 + int(match.group(1)), int(match.group(2))
    now = datetime.now()
    return now.year, now.month


def bundled_strategy_path() -> Path:
    if getattr(sys, "frozen", False):
        path = Path(sys.executable).resolve().parent / "strategy_template.xlsx"
    else:
        path = Path(__file__).resolve().parent / "assets" / "strategy_template.xlsx"
    if not path.is_file():
        raise FillError(
            "找不到本機購買策略範本。\n"
            "請將 strategy_template.xlsx 放在程式 EXE 的同一個資料夾後再試一次。"
        )
    return path


def suggested_output_path(budget_path: Path) -> Path:
    year, month = infer_period(budget_path)
    period_code = f"{year % 100:02d}{month:02d}"
    return budget_path.with_name(f"(附件P4){period_code}電視媒體購買策略.xlsx")

SS_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"
ET.register_namespace("", SS_NS)
ET.register_namespace("r", REL_NS)


class FillError(Exception):
    pass


@dataclass
class ScheduleData:
    path: Path
    sheet_name: str
    product_full: str
    product_text: str
    ta_full: str
    ta_text: str
    material: str
    sequence: float
    totals: dict[tuple[str, int], float]
    channel_order: list[str]

    @property
    def total_spots(self) -> float:
        return sum(self.totals.values())


def clean_text(value) -> str:
    return str(value or "").replace("\u3000", " ").strip()


def normalized(value) -> str:
    return re.sub(r"[\s　:：,，\-_/＋+()（）\"']", "", clean_text(value)).lower()


def without_label(value: str, label: str) -> str:
    return re.sub(rf"^\s*{re.escape(label)}\s*[:：]\s*", "", clean_text(value), flags=re.I)


def split_product(product_text: str, material: str) -> tuple[str, str]:
    text = clean_text(product_text)
    pos = text.find("-")
    if pos < 0:
        pos = text.find("－")
    if pos >= 0:
        return clean_text(text[:pos]), clean_text(text[pos + 1 :])
    nmaterial = normalized(material)
    if normalized(text).startswith(nmaterial):
        remainder = text[len(material):].lstrip(" -－")
        return material, clean_text(remainder)
    return material, text


def find_sheet(workbook, required: Iterable[str], name_hint: str | None = None):
    required = tuple(required)
    candidates = []
    for ws in workbook.worksheets:
        score = 0
        if name_hint and name_hint in ws.title:
            score += 10
        values = []
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 12), min_col=1, max_col=min(ws.max_column, 45), values_only=True):
            values.extend(clean_text(v) for v in row if v is not None)
        joined = "\n".join(values)
        if all(token in joined for token in required):
            score += 100
            candidates.append((score, ws))
    if not candidates:
        raise FillError(f"找不到包含 {', '.join(required)} 的工作表")
    return max(candidates, key=lambda item: item[0])[1]


def read_material_map(budget_path: Path) -> list[tuple[float, str]]:
    # Loading this workbook through openpyxl takes several seconds because the
    # template contains many unrelated objects.  We only need two columns from
    # one sheet, so read that worksheet directly from the XLSX package.
    with zipfile.ZipFile(budget_path, "r") as archive:
        workbook = LET.fromstring(archive.read("xl/workbook.xml"))
        rels = LET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        sheet = next(
            (node for node in workbook.findall(f".//{{{SS_NS}}}sheet")
             if "天數" in clean_text(node.get("name"))),
            None,
        )
        if sheet is None:
            raise FillError(f"{budget_path.name} 找不到名稱含『天數』的工作表")
        rel_id = sheet.get(f"{{{REL_NS}}}id")
        relationship = next((node for node in rels if node.get("Id") == rel_id), None)
        if relationship is None:
            raise FillError(f"{budget_path.name} 的天數工作表關聯遺失")
        target = relationship.get("Target", "").replace("\\", "/")
        sheet_entry = target.lstrip("/") if target.startswith("/xl/") else f"xl/{target.lstrip('/')}"

        shared_strings = []
        if "xl/sharedStrings.xml" in archive.namelist():
            shared_root = LET.fromstring(archive.read("xl/sharedStrings.xml"))
            for item in shared_root.findall(f"{{{SS_NS}}}si"):
                shared_strings.append("".join(item.itertext()))

        cells: dict[tuple[int, int], object] = {}
        sheet_root = LET.fromstring(archive.read(sheet_entry))
        for cell in sheet_root.findall(f".//{{{SS_NS}}}c"):
            ref = cell.get("r", "")
            match = re.fullmatch(r"([A-Z]+)(\d+)", ref)
            if not match:
                continue
            col = 0
            for char in match.group(1):
                col = col * 26 + ord(char) - 64
            row = int(match.group(2))
            cell_type = cell.get("t")
            value_node = cell.find(f"{{{SS_NS}}}v")
            if cell_type == "inlineStr":
                inline = cell.find(f"{{{SS_NS}}}is")
                value = "".join(inline.itertext()) if inline is not None else ""
            elif value_node is None:
                value = None
            elif cell_type == "s":
                try:
                    value = shared_strings[int(value_node.text)]
                except (ValueError, IndexError, TypeError):
                    value = ""
            else:
                value = value_node.text
            cells[(row, col)] = value

    header_row = None
    material_col = None
    for row in range(1, 21):
        values = [clean_text(cells.get((row, col))) for col in range(1, 31)]
        if "素材" in values:
            header_row = row
            material_col = values.index("素材") + 1
            break
    if header_row is None or material_col is None:
        raise FillError(f"{budget_path.name} 的天數工作表找不到『素材』欄")

    sequence_col = material_col - 1
    result = []
    max_row = max((row for row, _ in cells), default=header_row)
    for row in range(header_row + 1, max_row + 1):
        material = clean_text(cells.get((row, material_col)))
        raw_seq = cells.get((row, sequence_col))
        if not material or raw_seq in (None, ""):
            continue
        try:
            seq = float(raw_seq)
        except (TypeError, ValueError):
            continue
        result.append((seq, material))
    if not result:
        raise FillError(f"{budget_path.name} 的天數工作表沒有可用素材序號")
    return result


def match_material(product_text: str, material_map: list[tuple[float, str]]) -> tuple[float, str]:
    np = normalized(product_text)
    matches = [(seq, material) for seq, material in material_map if normalized(material) and normalized(material) in np]
    if not matches:
        raise FillError(f"產品『{product_text}』無法在天數試算的素材欄找到對應項目")
    matches.sort(key=lambda item: len(normalized(item[1])), reverse=True)
    return matches[0]


def read_schedule(path: Path, material_map: list[tuple[float, str]]) -> ScheduleData:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = find_sheet(wb, ("類型", "頻道", "SPOTS"), "總表")
        product_full = clean_text(ws["A3"].value)
        ta_full = clean_text(ws["A4"].value)
        if not product_full:
            raise FillError(f"{path.name} 的 {ws.title}!A3 沒有產品")
        product_text = without_label(product_full, "產品")
        ta_text = without_label(ta_full, "TA")
        sequence, material = match_material(product_text, material_map)

        header_row = None
        columns = {}
        for r in range(1, min(ws.max_row, 20) + 1):
            for c in range(1, min(ws.max_column, 80) + 1):
                value = clean_text(ws.cell(r, c).value).upper()
                if value in ("類型", "頻道", "SPOTS"):
                    columns[value] = c
            if all(k in columns for k in ("類型", "頻道", "SPOTS")):
                header_row = r
                break
        if not header_row:
            raise FillError(f"{path.name} 找不到『類型／頻道／SPOTS』標題列")

        # The approved source for the data tab is the top channel-by-type matrix
        # on 廣告檔次分析. Raw schedule rows can contain later manual channel
        # adjustments, so summing their SPOTS directly produces wrong splits.
        analysis = None
        for candidate in wb.worksheets:
            if candidate is ws:
                continue
            first_col = [clean_text(candidate.cell(r, 1).value) for r in range(1, min(candidate.max_row, 8) + 1)]
            if "類型" in first_col and "新聞" in first_col and "綜合" in first_col and "戲劇" in first_col:
                analysis = candidate
                break

        totals: dict[tuple[str, int], float] = {}
        channel_order: list[str] = []
        if analysis is not None:
            matrix_rows = {}
            for r in range(1, min(analysis.max_row, 10) + 1):
                label = clean_text(analysis.cell(r, 1).value)
                if label in TYPE_INDEX and TYPE_INDEX[label] not in matrix_rows:
                    matrix_rows[TYPE_INDEX[label]] = r
            if all(i in matrix_rows for i in range(4)):
                excluded_headers = {"類型", "頻道", "檔次", "%", "費用(NET)", "計劃%", "實際%", "總計"}
                started_channels = False
                for c in range(5, analysis.max_column + 1):
                    channel = clean_text(analysis.cell(1, c).value)
                    if not channel:
                        if started_channels:
                            break
                        continue
                    if channel in excluded_headers:
                        continue
                    numeric_values = []
                    for type_index in range(4):
                        raw = analysis.cell(matrix_rows[type_index], c).value
                        try:
                            value = float(raw) if raw not in (None, "", " ") else 0.0
                        except (TypeError, ValueError):
                            value = 0.0
                        numeric_values.append(value)
                    if not any(numeric_values):
                        continue
                    started_channels = True
                    channel_order.append(channel)
                    for type_index, value in enumerate(numeric_values):
                        if value:
                            totals[(channel, type_index)] = value

        # Compatibility fallback for older total sheets without an analysis tab.
        if not totals:
            for r in range(header_row + 1, ws.max_row + 1):
                media_type = clean_text(ws.cell(r, columns["類型"]).value)
                if media_type == "總計":
                    break
                channel = clean_text(ws.cell(r, columns["頻道"]).value)
                raw_spots = ws.cell(r, columns["SPOTS"]).value
                if not channel or media_type not in TYPE_INDEX:
                    continue
                try:
                    spots = float(raw_spots or 0)
                except (TypeError, ValueError):
                    continue
                if spots == 0:
                    continue
                key = (channel, TYPE_INDEX[media_type])
                totals[key] = totals.get(key, 0) + spots
                if channel not in channel_order:
                    channel_order.append(channel)
        if not totals:
            raise FillError(f"{path.name} 沒有可彙總的 SPOTS")
        return ScheduleData(path, ws.title, product_full, product_text, ta_full, ta_text, material, sequence, totals, channel_order)
    finally:
        wb.close()


def channel_sort_key(channel: str):
    try:
        return (0, CHANNEL_ORDER.index(channel))
    except ValueError:
        return (1, channel.casefold())


def ordered_channels(schedule: ScheduleData) -> list[str | None]:
    channels = [c for c in schedule.channel_order if any(key[0] == c for key in schedule.totals)]
    channels.extend(sorted({channel for channel, _ in schedule.totals if channel not in channels}, key=channel_sort_key))
    wireless = [c for c in channels if c in WIRELESS]
    cable = [c for c in channels if c not in WIRELESS]
    # data template reserves rows 3:6 for terrestrial channels and always
    # starts cable/MOD channels at row 7, even when no terrestrial channel exists.
    result: list[str | None] = wireless[:]
    result.extend([None] * max(0, 4 - len(wireless)))
    result.extend(cable)
    return result


def build_block_updates(block_index: int, schedule: ScheduleData) -> dict[tuple[int, int], object]:
    start_col = DATA_START_COLUMN + block_index * BLOCK_WIDTH
    channels = ordered_channels(schedule)
    capacity = DATA_LAST_ROW - DATA_FIRST_ROW + 1
    if len(channels) > capacity:
        raise FillError(f"{schedule.path.name} 有 {len(channels)} 個頻道列，超過 data 區塊容量 {capacity}")

    updates: dict[tuple[int, int], object] = {}
    # Clear only contents in the data-entry matrix. Formula rows are outside
    # this range and are never parsed or rewritten.
    for r in range(DATA_FIRST_ROW, DATA_LAST_ROW + 1):
        for c in range(start_col, start_col + 5):
            updates[(r, c)] = None

    updates[(1, start_col)] = block_index + 1
    headers = ["類型", "新聞", "綜合", "戲劇", "電影/體育"]
    for offset, value in enumerate(headers):
        updates[(2, start_col + offset)] = value

    written = 0.0
    for offset, channel in enumerate(channels):
        row = DATA_FIRST_ROW + offset
        if channel is None:
            continue
        updates[(row, start_col)] = channel
        for type_index in range(4):
            value = schedule.totals.get((channel, type_index))
            if value is not None:
                if float(value).is_integer():
                    value = int(value)
                updates[(row, start_col + 1 + type_index)] = value
                written += float(value)

    # Rows 48:67 are formula-driven in the strategy template (including
    # dynamic-array spill formulas). Only the two source input cells may be
    # written; touching any downstream row would replace its formula.
    metadata = {
        45: schedule.product_full,
        46: schedule.ta_full,
    }
    for row, value in metadata.items():
        updates[(row, start_col)] = value

    if abs(written - schedule.total_spots) > 1e-9:
        raise FillError(f"{schedule.path.name} 回填合計不平衡：來源 {schedule.total_spots:g}，寫入 {written:g}")
    return updates


def _cell_ref(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def _find_or_create_cell(sheet_root, row_num: int, col_num: int):
    sheet_data = sheet_root.find(f"{{{SS_NS}}}sheetData")
    if sheet_data is None:
        raise FillError("data 工作表缺少 sheetData")
    row = next((x for x in sheet_data.findall(f"{{{SS_NS}}}row") if int(x.get("r", "0")) == row_num), None)
    if row is None:
        row = LET.Element(f"{{{SS_NS}}}row", {"r": str(row_num)})
        inserted = False
        for index, existing in enumerate(list(sheet_data)):
            if int(existing.get("r", "0")) > row_num:
                sheet_data.insert(index, row); inserted = True; break
        if not inserted:
            sheet_data.append(row)
    ref = _cell_ref(row_num, col_num)
    cell = next((x for x in row.findall(f"{{{SS_NS}}}c") if x.get("r") == ref), None)
    if cell is None:
        cell = LET.Element(f"{{{SS_NS}}}c", {"r": ref})
        inserted = False
        for index, existing in enumerate(list(row)):
            existing_ref = existing.get("r", "")
            match = re.match(r"([A-Z]+)", existing_ref)
            if match:
                existing_col = 0
                for ch in match.group(1): existing_col = existing_col * 26 + ord(ch) - 64
                if existing_col > col_num:
                    row.insert(index, cell); inserted = True; break
        if not inserted:
            row.append(cell)
    return cell


def _set_ooxml_cell(cell, value):
    # Keep style/index attributes, but replace only the cell payload.
    for child in list(cell):
        if child.tag in (f"{{{SS_NS}}}v", f"{{{SS_NS}}}is", f"{{{SS_NS}}}f"):
            cell.remove(child)
    if value is None:
        cell.attrib.pop("t", None)
        return
    if isinstance(value, bool):
        cell.set("t", "b")
        LET.SubElement(cell, f"{{{SS_NS}}}v").text = "1" if value else "0"
    elif isinstance(value, (int, float)):
        cell.attrib.pop("t", None)
        LET.SubElement(cell, f"{{{SS_NS}}}v").text = str(value)
    else:
        cell.set("t", "inlineStr")
        inline = LET.SubElement(cell, f"{{{SS_NS}}}is")
        text_node = LET.SubElement(inline, f"{{{SS_NS}}}t")
        text = str(value)
        if text != text.strip():
            text_node.set(f"{{{XML_NS}}}space", "preserve")
        text_node.text = text


def _set_raw_inline_cell(xml_text: str, cell_ref: str, value: str) -> str:
    pattern = re.compile(rf'<c\b(?=[^>]*\br="{re.escape(cell_ref)}")[^>]*>.*?</c>', re.S)
    match = pattern.search(xml_text)
    if match is None:
        raise FillError(f"找不到 {cell_ref} 儲存格")
    opening = re.match(r'<c\b[^>]*>', match.group(0)).group(0)
    opening = re.sub(r'\s+t="[^"]*"', '', opening)
    opening = opening[:-1] + ' t="inlineStr">'
    escaped = html.escape(value, quote=False)
    replacement = f'{opening}<is><t>{escaped}</t></is></c>'
    return xml_text[:match.start()] + replacement + xml_text[match.end():]


def _set_raw_tag_attribute(xml_text: str, tag_name: str, attr: str, value: str) -> str:
    pattern = re.compile(rf'<{tag_name}\b[^>]*>')
    match = pattern.search(xml_text)
    if match is None:
        return xml_text
    tag = match.group(0)
    attr_pattern = re.compile(rf'\s+{attr}="[^"]*"')
    replacement = f' {attr}="{html.escape(value, quote=True)}"'
    if attr_pattern.search(tag):
        tag = attr_pattern.sub(replacement, tag, count=1)
    else:
        insert_at = tag.rfind('/>')
        if insert_at < 0:
            insert_at = tag.rfind('>')
        tag = tag[:insert_at] + replacement + tag[insert_at:]
    return xml_text[:match.start()] + tag + xml_text[match.end():]


def _normalize_total_percentage_circles(drawing_bytes: bytes) -> bytes:
    root = LET.fromstring(drawing_bytes)
    ns = {
        "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }
    # A = 最下方「總計」；D/F/H/J/L = 新聞、綜合、戲劇、電影/體育及全體百分比。
    targets = {0, 3, 5, 7, 9, 11}
    kept = set()
    for anchor in list(root):
        start = anchor.find("xdr:from", ns)
        shape = anchor.find("xdr:sp", ns)
        if start is None or shape is None:
            continue
        row_node = start.find("xdr:row", ns)
        col_node = start.find("xdr:col", ns)
        if row_node is None or col_node is None:
            continue
        row, col = int(row_node.text), int(col_node.text)
        if row != 907:
            continue
        if col not in targets or col in kept:
            root.remove(anchor)
            continue
        kept.add(col)
        line = shape.find("xdr:spPr/a:ln", ns)
        if line is not None:
            line.set("w", "19050")  # 1.5 pt in DrawingML EMUs.
    if kept != targets:
        raise FillError("範本最下方總計列缺少百分比圓圈圖形")
    declaration = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    return declaration + LET.tostring(root, encoding="utf-8", xml_declaration=False)


def patch_strategy_ooxml(
    strategy_path: Path,
    output_path: Path,
    updates: dict[tuple[int, int], object],
    year: int,
    month: int,
):
    with zipfile.ZipFile(strategy_path, "r") as source_zip:
        original_workbook_text = source_zip.read("xl/workbook.xml").decode("utf-8")
        original_rels_text = source_zip.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        original_content_types_text = source_zip.read("[Content_Types].xml").decode("utf-8")
        workbook_xml = ET.fromstring(original_workbook_text)
        rels_xml = ET.fromstring(original_rels_text)
        sheets = workbook_xml.find(f"{{{SS_NS}}}sheets")
        if sheets is None:
            raise FillError(f"{strategy_path.name} 找不到工作表清單")
        data_sheet = None
        data_index = None
        strategy_sheet = None
        strategy_index = None
        for index, sheet in enumerate(sheets.findall(f"{{{SS_NS}}}sheet")):
            if clean_text(sheet.get("name")).lower() == "data":
                data_sheet, data_index = sheet, index
            elif "購買策略" in clean_text(sheet.get("name")):
                strategy_sheet, strategy_index = sheet, index
        if data_sheet is None:
            raise FillError(f"{strategy_path.name} 找不到 data 工作表")
        if strategy_sheet is None:
            raise FillError(f"{strategy_path.name} 找不到 4.購買策略工作表")
        rel_id = data_sheet.get(f"{{{REL_NS}}}id")
        relationship = next((x for x in rels_xml if x.get("Id") == rel_id), None)
        if relationship is None:
            raise FillError("data 工作表關聯遺失")
        target = relationship.get("Target", "").replace("\\", "/")
        sheet_entry = target.lstrip("/") if target.startswith("/xl/") else f"xl/{target.lstrip('/')}"
        strategy_rel_id = strategy_sheet.get(f"{{{REL_NS}}}id")
        strategy_relationship = next((x for x in rels_xml if x.get("Id") == strategy_rel_id), None)
        if strategy_relationship is None:
            raise FillError("4.購買策略工作表關聯遺失")
        strategy_target = strategy_relationship.get("Target", "").replace("\\", "/")
        strategy_entry = (strategy_target.lstrip("/") if strategy_target.startswith("/xl/")
                          else f"xl/{strategy_target.lstrip('/')}")
        original_sheet_text = source_zip.read(sheet_entry).decode("utf-8")
        # lxml retains namespace declarations that Excel stores for extension
        # compatibility.  ElementTree drops declarations referenced only from
        # mc:Ignorable, which makes Excel offer to repair an otherwise valid file.
        sheet_root = LET.fromstring(original_sheet_text.encode("utf-8"))
        for (row, col), value in updates.items():
            _set_ooxml_cell(_find_or_create_cell(sheet_root, row, col), value)

        # Show data and make it the landing sheet without touching any formulas.
        sheet_view = sheet_root.find(f"{{{SS_NS}}}sheetViews/{{{SS_NS}}}sheetView")
        if sheet_view is not None:
            sheet_view.set("tabSelected", "0")
            selection = sheet_view.find(f"{{{SS_NS}}}selection")
            if selection is not None:
                selection.set("activeCell", "B1"); selection.set("sqref", "B1")

        # Patch workbook display attributes in the original XML text so every
        # Excel-specific namespace and extension remains byte-for-byte intact.
        sheet_tag_pattern = re.compile(r'<sheet\b(?=[^>]*\bname="data")[^>]*/?>')
        sheet_tag_match = sheet_tag_pattern.search(original_workbook_text)
        if sheet_tag_match is None:
            raise FillError("data 工作表標籤遺失")
        sheet_tag = re.sub(r'\s+state="(?:hidden|veryHidden)"', '', sheet_tag_match.group(0))
        workbook_text = (original_workbook_text[:sheet_tag_match.start()] + sheet_tag +
                         original_workbook_text[sheet_tag_match.end():])

        view_pattern = re.compile(r'<workbookView\b[^>]*/?>')
        view_match = view_pattern.search(workbook_text)
        if view_match is not None:
            view_tag = view_match.group(0)
            for attr in ("activeTab", "firstSheet"):
                attr_pattern = re.compile(rf'\s+{attr}="[^"]*"')
                replacement = f' {attr}="{strategy_index}"'
                if attr_pattern.search(view_tag):
                    view_tag = attr_pattern.sub(replacement, view_tag, count=1)
                else:
                    insert_at = view_tag.rfind('/>')
                    if insert_at < 0:
                        insert_at = view_tag.rfind('>')
                    view_tag = view_tag[:insert_at] + replacement + view_tag[insert_at:]
            workbook_text = workbook_text[:view_match.start()] + view_tag + workbook_text[view_match.end():]

        # The template's calculation chain refers to the original cell graph.
        # Once values are changed it is stale, and Excel reports that it repaired
        # xl/calcChain.xml.  Removing the optional chain is the correct OOXML
        # operation; Excel rebuilds it automatically on the next calculation.
        calc_pattern = re.compile(r'<calcPr\b[^>]*/?>')
        calc_match = calc_pattern.search(workbook_text)
        if calc_match is not None:
            calc_tag = calc_match.group(0)
            for attr, value in (("calcMode", "auto"), ("fullCalcOnLoad", "1"), ("forceFullCalc", "1")):
                attr_pattern = re.compile(rf'\s+{attr}="[^"]*"')
                replacement = f' {attr}="{value}"'
                if attr_pattern.search(calc_tag):
                    calc_tag = attr_pattern.sub(replacement, calc_tag, count=1)
                else:
                    insert_at = calc_tag.rfind('/>')
                    if insert_at < 0:
                        insert_at = calc_tag.rfind('>')
                    calc_tag = calc_tag[:insert_at] + replacement + calc_tag[insert_at:]
            workbook_text = workbook_text[:calc_match.start()] + calc_tag + workbook_text[calc_match.end():]
        workbook_bytes = workbook_text.encode("utf-8")

        rels_text = re.sub(
            r'<Relationship\b(?=[^>]*\bType="[^"]*/calcChain")[^>]*/>',
            '', original_rels_text,
        )
        content_types_text = re.sub(
            r'<Override\b(?=[^>]*\bPartName="/xl/calcChain\.xml")[^>]*/>',
            '', original_content_types_text,
        )
        rels_bytes = rels_text.encode("utf-8")
        content_types_bytes = content_types_text.encode("utf-8")

        sheet_text = LET.tostring(sheet_root, encoding="unicode", xml_declaration=False)
        # Restore rows 48:67 from the source XML verbatim. These rows contain
        # the template's regular and dynamic formulas and are never inputs.
        for protected_row in range(48, 68):
            pattern = re.compile(rf'<row\b(?=[^>]*\br="{protected_row}")[^>]*>.*?</row>', re.S)
            original_row = pattern.search(original_sheet_text)
            generated_row = pattern.search(sheet_text)
            if original_row and generated_row:
                sheet_text = sheet_text[:generated_row.start()] + original_row.group(0) + sheet_text[generated_row.end():]
        declaration = re.match(r'\s*<\?xml[^?]*\?>', original_sheet_text)
        sheet_bytes = ((declaration.group(0) if declaration else '') + sheet_text).encode("utf-8")

        # Change only the non-formula title and view state on 4.購買策略.  All
        # formula rows remain byte-for-byte identical to the source template.
        strategy_text = source_zip.read(strategy_entry).decode("utf-8")
        strategy_text = _set_raw_inline_cell(
            strategy_text,
            "A1",
            f"PSTW {year}年{month}月份電視媒體購買策略",
        )
        strategy_text = _set_raw_tag_attribute(strategy_text, "sheetView", "tabSelected", "1")
        strategy_text = _set_raw_tag_attribute(strategy_text, "selection", "activeCell", "A1")
        strategy_text = _set_raw_tag_attribute(strategy_text, "selection", "sqref", "A1")
        strategy_bytes = strategy_text.encode("utf-8")

        drawing_entry = "xl/drawings/drawing1.xml"
        drawing_bytes = None
        if drawing_entry in source_zip.namelist():
            drawing_bytes = _normalize_total_percentage_circles(source_zip.read(drawing_entry))
        output_path.parent.mkdir(parents=True, exist_ok=True)
        fd, temp_name = tempfile.mkstemp(prefix="autofill_", suffix=".xlsx", dir=output_path.parent)
        os.close(fd)
        try:
            with zipfile.ZipFile(temp_name, "w") as output_zip:
                for info in source_zip.infolist():
                    if info.filename == "xl/calcChain.xml":
                        continue
                    if info.filename == "xl/workbook.xml": data = workbook_bytes
                    elif info.filename == "xl/_rels/workbook.xml.rels": data = rels_bytes
                    elif info.filename == "[Content_Types].xml": data = content_types_bytes
                    elif info.filename == sheet_entry: data = sheet_bytes
                    elif info.filename == strategy_entry: data = strategy_bytes
                    elif info.filename == drawing_entry and drawing_bytes is not None: data = drawing_bytes
                    else: data = source_zip.read(info.filename)
                    output_zip.writestr(info, data)
            os.replace(temp_name, output_path)
        finally:
            if os.path.exists(temp_name): os.unlink(temp_name)


def process_files(
    budget_path: Path,
    strategy_path: Path,
    schedule_paths: list[Path],
    output_path: Path,
    progress: Callable[[int, str], None] | None = None,
):
    report = progress or (lambda _value, _text: None)
    report(2, "檢查來源檔案…")
    if not schedule_paths:
        raise FillError("請至少選擇一個全頻道總表")
    if len({p.resolve() for p in schedule_paths}) != len(schedule_paths):
        raise FillError("全頻道總表清單中有重複檔案")

    material_map = read_material_map(budget_path)
    report(12, "讀取媒體預算與素材順序…")
    schedules = []
    for index, path in enumerate(schedule_paths):
        schedules.append(read_schedule(path, material_map))
        report(15 + round(50 * (index + 1) / len(schedule_paths)), f"讀取全頻道總表 {index + 1}/{len(schedule_paths)}…")
    schedules.sort(key=lambda item: (item.sequence, item.material))
    duplicate_seq = [seq for seq in {s.sequence for s in schedules} if sum(x.sequence == seq for x in schedules) > 1]
    if duplicate_seq:
        raise FillError(f"素材序號重複：{', '.join(f'{x:g}' for x in duplicate_seq)}")

    # The template has 20 six-column data blocks (B:DP). Keep this structural
    # limit explicit; the workbook itself remains otherwise byte-preserved.
    max_blocks = 20
    if len(schedules) > max_blocks:
        raise FillError(f"選了 {len(schedules)} 個素材，但 data 工作表只有 {max_blocks} 個區塊")
    updates: dict[tuple[int, int], object] = {}
    for index, schedule in enumerate(schedules):
        updates.update(build_block_updates(index, schedule))
    report(78, "整理無線／有線頻道資料…")
    year, month = infer_period(budget_path, strategy_path)
    report(86, "寫入購買策略活頁簿…")
    patch_strategy_ooxml(strategy_path, output_path, updates, year, month)
    report(100, "回填完成")

    return {
        "output": str(output_path),
        "count": len(schedules),
        "items": [
            {"sequence": s.sequence, "material": s.material, "product": s.product_text, "spots": s.total_spots, "file": s.path.name}
            for s in schedules
        ],
    }


class App(QMainWindow):
    update_checked = Signal(object, object, bool)
    update_download_progress = Signal(int)
    update_install_progress = Signal(int)
    update_status_changed = Signal(str)
    update_ready = Signal(str, str)
    update_failed = Signal(object)

    def __init__(self):
        super().__init__()
        settings_root = Path(os.getenv("LOCALAPPDATA") or Path.home()) / "TVMediaPlanAutofill"
        settings_root.mkdir(parents=True, exist_ok=True)
        self.settings = QSettings(str(settings_root / "settings.ini"), QSettings.Format.IniFormat)
        self.zoom_percent = int(self.settings.value("zoom_percent", 100))
        if self.zoom_percent not in (80, 90, 100, 110, 125, 150):
            self.zoom_percent = 100
        self.setWindowTitle(f"{APP_TITLE} v{APP_VERSION}")
        self.resize(900, 650)
        self.setMinimumSize(760, 560)
        self.schedule_paths: list[Path] = []
        self._build()
        self._apply_zoom(self.zoom_percent, resize_window=False)
        geometry = self.settings.value("window_geometry")
        if geometry:
            self.restoreGeometry(geometry)
        self.update_checked.connect(self._show_update_result)
        self.update_download_progress.connect(lambda value: self.update_download_bar.setValue(value))
        self.update_install_progress.connect(lambda value: self.update_install_bar.setValue(value))
        self.update_status_changed.connect(lambda value: self.update_dialog_status.setText(value))
        self.update_ready.connect(self._update_is_ready)
        self.update_failed.connect(self._update_has_failed)
        QTimer.singleShot(1600, lambda: self.check_for_updates(silent=True))

    def _build(self):
        central = QWidget()
        self.setCentralWidget(central)
        outer = QVBoxLayout(central)
        outer.setContentsMargins(24, 22, 24, 22)
        outer.setSpacing(14)
        title_row = QHBoxLayout()
        title = QLabel(APP_TITLE); title.setObjectName("title")
        title_row.addWidget(title)
        title_row.addStretch(1)
        title_row.addWidget(QLabel("介面大小"))
        zoom_controls = QHBoxLayout(); zoom_controls.setSpacing(1); zoom_controls.setContentsMargins(0, 0, 0, 0)
        self.zoom_value = QLabel(f"{self.zoom_percent}%"); self.zoom_value.setObjectName("zoomValue")
        self.zoom_value.setAlignment(Qt.AlignmentFlag.AlignCenter)
        zoom_out = QPushButton("−"); zoom_out.setObjectName("zoomButton")
        zoom_out.setToolTip("縮小介面"); zoom_out.clicked.connect(lambda: self._change_zoom(-1))
        zoom_in = QPushButton("+"); zoom_in.setObjectName("zoomButton")
        zoom_in.setToolTip("放大介面"); zoom_in.clicked.connect(lambda: self._change_zoom(1))
        zoom_controls.addWidget(self.zoom_value); zoom_controls.addWidget(zoom_out); zoom_controls.addWidget(zoom_in)
        title_row.addLayout(zoom_controls)
        update_button = QPushButton("檢查更新")
        update_button.clicked.connect(lambda: self.check_for_updates(silent=False))
        title_row.addWidget(update_button)
        self.subtitle = QLabel("自動回填「(附件P4){年月}電視媒體購買策略.xlsx」")
        self.subtitle.setObjectName("subtitle")
        outer.addLayout(title_row); outer.addWidget(self.subtitle)

        files = QFrame(); files.setObjectName("card")
        file_layout = QGridLayout(files); file_layout.setContentsMargins(16, 14, 16, 14); file_layout.setSpacing(9)
        section = QLabel("1. 選擇來源檔案"); section.setObjectName("section"); file_layout.addWidget(section, 0, 0, 1, 3)
        self.budget_edit = self._file_row(file_layout, 1, "媒體預算／天數試算", self.pick_budget)
        file_layout.addWidget(QLabel("完成檔儲存位置（自動產生）"), 2, 0)
        self.output_edit = QLineEdit(); self.output_edit.setReadOnly(True)
        self.output_edit.setPlaceholderText("選擇媒體預算後自動帶入")
        file_layout.addWidget(self.output_edit, 2, 1, 1, 2)
        file_layout.setColumnStretch(1, 1)
        outer.addWidget(files)

        schedules = QFrame(); schedules.setObjectName("card")
        schedule_layout = QVBoxLayout(schedules); schedule_layout.setContentsMargins(16, 14, 16, 14); schedule_layout.setSpacing(8)
        section2 = QLabel("2. 全頻道總表（可複選）"); section2.setObjectName("section")
        schedule_layout.addWidget(section2)
        toolbar = QHBoxLayout()
        for text, slot in (("加入總表…", self.add_schedules), ("移除選取", self.remove_selected), ("清空", self.clear_schedules)):
            button = QPushButton(text); button.clicked.connect(slot); toolbar.addWidget(button)
        toolbar.addStretch(1); schedule_layout.addLayout(toolbar)
        self.listbox = QListWidget(); self.listbox.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        schedule_layout.addWidget(self.listbox, 1)
        outer.addWidget(schedules, 1)

        bottom = QHBoxLayout()
        self.status = QLabel("等待選擇檔案"); self.status.setObjectName("status")
        self.fill_progress = QProgressBar(); self.fill_progress.setRange(0, 100)
        self.fill_progress.setTextVisible(True); self.fill_progress.setFixedWidth(220); self.fill_progress.hide()
        self.run_button = QPushButton("開始自動回填"); self.run_button.setObjectName("primary"); self.run_button.clicked.connect(self.run_fill)
        bottom.addWidget(self.status); bottom.addStretch(1); bottom.addWidget(self.fill_progress); bottom.addWidget(self.run_button)
        outer.addLayout(bottom)

    def _apply_zoom(self, percent: int, resize_window: bool = True):
        old_percent = self.zoom_percent or 100
        self.zoom_percent = percent
        self.settings.setValue("zoom_percent", percent)
        scale = percent / 100
        px = lambda value: max(1, round(value * scale))
        self.setStyleSheet(f"""
            QMainWindow, QWidget {{ background: #F4F7FB; font-family: 'Microsoft JhengHei UI'; font-size: {px(14)}px; }}
            QFrame#card {{ background: white; border: 1px solid #D8E1EC; border-radius: {px(8)}px; }}
            QLabel#title {{ color: #17365D; font-size: {px(26)}px; font-weight: 700; }}
            QLabel#subtitle, QLabel#status {{ color: #506176; }}
            QLabel#section {{ color: #17365D; font-size: {px(16)}px; font-weight: 700; }}
            QLineEdit, QListWidget {{ background: white; border: 1px solid #BFCBDC; border-radius: {px(4)}px; padding: {px(7)}px; }}
            QLineEdit[readOnly="true"] {{ background: #F3F6FA; color: #506176; }}
            QLabel#zoomValue {{ color: #506176; font-weight: 600; min-width: {px(38)}px; max-width: {px(42)}px; }}
            QPushButton {{ background: #E9EFF7; color: #17365D; border: 1px solid #B7C7DB; border-radius: {px(5)}px; padding: {px(7)}px {px(14)}px; }}
            QPushButton:hover {{ background: #DCE8F5; }}
            QPushButton#zoomButton {{ background: transparent; border: none; color: #1F4E78; font-size: {px(19)}px; font-weight: 700; min-width: {px(24)}px; max-width: {px(24)}px; padding: {px(1)}px; }}
            QPushButton#zoomButton:hover {{ background: #E3EBF5; border-radius: {px(12)}px; }}
            QPushButton#primary {{ background: #1F4E78; color: white; font-weight: 700; padding: {px(10)}px {px(24)}px; }}
            QPushButton#primary:hover {{ background: #173B5C; }}
            QProgressBar {{ background: #E9EFF7; border: 1px solid #B7C7DB; border-radius: {px(5)}px; text-align: center; color: #17365D; }}
            QProgressBar::chunk {{ background: #4F81BD; border-radius: {px(4)}px; }}
        """)
        if resize_window and self.isVisible():
            ratio = percent / old_percent
            screen = self.screen().availableGeometry()
            width = min(round(self.width() * ratio), screen.width())
            height = min(round(self.height() * ratio), screen.height())
            self.resize(max(self.minimumWidth(), width), max(self.minimumHeight(), height))
        if hasattr(self, "zoom_value"):
            self.zoom_value.setText(f"{percent}%")

    def _change_zoom(self, direction: int):
        levels = (80, 90, 100, 110, 125, 150)
        index = levels.index(self.zoom_percent) if self.zoom_percent in levels else 2
        self._apply_zoom(levels[max(0, min(len(levels) - 1, index + direction))])

    @staticmethod
    def _version_tuple(value: str) -> tuple[int, ...]:
        numbers = re.findall(r"\d+", value)
        return tuple(int(number) for number in numbers[:4]) or (0,)

    def check_for_updates(self, silent: bool = False):
        if not silent:
            self.status.setText("正在檢查 GitHub 更新…")

        def worker():
            try:
                request = urllib.request.Request(
                    GITHUB_LATEST_API,
                    headers={"Accept": "application/vnd.github+json", "User-Agent": "tv-media-plan-autofill"},
                )
                with urllib.request.urlopen(request, timeout=8) as response:
                    release = json.loads(response.read().decode("utf-8"))
                self.update_checked.emit(release, None, silent)
            except Exception as exc:
                self.update_checked.emit(None, exc, silent)

        threading.Thread(target=worker, daemon=True).start()

    def _show_update_result(self, release, error, silent: bool):
        if error is not None:
            if not silent:
                self.status.setText("更新檢查失敗")
                if isinstance(error, urllib.error.HTTPError) and error.code == 404:
                    message = "GitHub 尚未建立 Release。請先發布 v1.1.0 或更高版本。"
                else:
                    message = f"無法連線至 GitHub：\n{error}"
                QMessageBox.warning(self, "檢查更新", message)
            return
        latest = clean_text(release.get("tag_name") or release.get("name"))
        if self._version_tuple(latest) > self._version_tuple(APP_VERSION):
            answer = QMessageBox.question(
                self,
                "發現新版本",
                f"目前版本：v{APP_VERSION}\n最新版本：{latest}\n\n要立即下載並安裝嗎？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if answer == QMessageBox.StandardButton.Yes:
                self._start_update_install(release, latest)
            self.status.setText(f"GitHub 最新版本：{latest}")
        elif not silent:
            self.status.setText(f"目前已是最新版 v{APP_VERSION}")
            QMessageBox.information(self, "檢查更新", f"目前已是最新版 v{APP_VERSION}。")

    def _create_update_dialog(self, latest: str):
        self.update_dialog = QDialog(self)
        self.update_dialog.setWindowTitle(f"安裝更新 {latest}")
        self.update_dialog.setMinimumWidth(460)
        self.update_dialog.setWindowFlag(Qt.WindowType.WindowContextHelpButtonHint, False)
        layout = QVBoxLayout(self.update_dialog); layout.setContentsMargins(22, 20, 22, 20); layout.setSpacing(10)
        heading = QLabel(f"全頻道總表自動回填工具 {latest}"); heading.setObjectName("section")
        self.update_dialog_status = QLabel("準備下載更新…"); self.update_dialog_status.setObjectName("status")
        layout.addWidget(heading); layout.addWidget(self.update_dialog_status)
        layout.addWidget(QLabel("下載進度"))
        self.update_download_bar = QProgressBar(); self.update_download_bar.setRange(0, 100); layout.addWidget(self.update_download_bar)
        layout.addWidget(QLabel("安裝進度"))
        self.update_install_bar = QProgressBar(); self.update_install_bar.setRange(0, 100); layout.addWidget(self.update_install_bar)
        self.update_dialog.setModal(False)
        self.update_dialog.show(); self.update_dialog.raise_(); self.update_dialog.activateWindow()

    def _start_update_install(self, release: dict, latest: str):
        assets = release.get("assets") or []
        zip_assets = [asset for asset in assets if clean_text(asset.get("name")).lower().endswith(".zip")]
        if not zip_assets:
            QMessageBox.warning(
                self,
                "無法自動更新",
                "此 GitHub Release 沒有快速啟動版 ZIP。\n請上傳包含 EXE 與 _internal 的 ZIP 後再試一次。",
            )
            return
        asset = next((item for item in zip_assets if "快速" in clean_text(item.get("name"))), zip_assets[0])
        self._create_update_dialog(latest)

        def worker():
            temp_root = Path(tempfile.mkdtemp(prefix="tv_media_update_"))
            try:
                archive_path = temp_root / "update.zip"
                request = urllib.request.Request(
                    asset["browser_download_url"],
                    headers={"Accept": "application/octet-stream", "User-Agent": "tv-media-plan-autofill"},
                )
                self.update_status_changed.emit("正在下載 GitHub Release…")
                digest = hashlib.sha256()
                with urllib.request.urlopen(request, timeout=30) as response, archive_path.open("wb") as output:
                    total = int(response.headers.get("Content-Length") or 0)
                    received = 0
                    while True:
                        chunk = response.read(1024 * 1024)
                        if not chunk:
                            break
                        output.write(chunk); digest.update(chunk); received += len(chunk)
                        self.update_download_progress.emit(min(99, round(received * 100 / total)) if total else 0)
                expected_digest = clean_text(asset.get("digest"))
                if expected_digest.startswith("sha256:") and digest.hexdigest().lower() != expected_digest.split(":", 1)[1].lower():
                    raise FillError("更新檔 SHA-256 驗證失敗")
                self.update_download_progress.emit(100)

                extract_dir = temp_root / "payload"
                extract_dir.mkdir()
                self.update_status_changed.emit("正在解壓並準備安裝…")
                with zipfile.ZipFile(archive_path) as update_zip:
                    members = [item for item in update_zip.infolist() if not item.is_dir()]
                    base = extract_dir.resolve()
                    for index, item in enumerate(members):
                        target = (extract_dir / item.filename).resolve()
                        if target != base and not str(target).startswith(str(base) + os.sep):
                            raise FillError("更新 ZIP 包含不安全的檔案路徑")
                        update_zip.extract(item, extract_dir)
                        self.update_install_progress.emit(round(85 * (index + 1) / max(1, len(members))))

                exe_name = Path(sys.executable).name
                candidates = list(extract_dir.rglob(exe_name))
                payload = next((candidate.parent for candidate in candidates if (candidate.parent / "_internal").is_dir()), None)
                if payload is None:
                    raise FillError("更新 ZIP 缺少快速啟動版 EXE 或 _internal")
                install_dir = Path(sys.executable).resolve().parent
                ps_script = temp_root / "install_update.ps1"
                quote = lambda path: str(path).replace("'", "''")
                script = f"""$ErrorActionPreference = 'Stop'
$processId = {os.getpid()}
$payload = '{quote(payload)}'
$install = '{quote(install_dir)}'
$tempRoot = '{quote(temp_root)}'
Wait-Process -Id $processId -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 500
$oldInternal = Join-Path $install '_internal'
if (Test-Path -LiteralPath $oldInternal) {{ Remove-Item -LiteralPath $oldInternal -Recurse -Force }}
Get-ChildItem -LiteralPath $payload -Force | ForEach-Object {{ Copy-Item -LiteralPath $_.FullName -Destination $install -Recurse -Force }}
Start-Process -FilePath (Join-Path $install '{exe_name}')
Start-Sleep -Milliseconds 500
Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
"""
                ps_script.write_text(script, encoding="utf-8-sig")
                self.update_install_progress.emit(100)
                self.update_ready.emit(str(ps_script), latest)
            except Exception as exc:
                self.update_failed.emit(exc)

        threading.Thread(target=worker, daemon=True).start()

    def _update_is_ready(self, script_path: str, latest: str):
        self.update_dialog_status.setText(f"{latest} 已準備完成，正在重新啟動安裝…")
        self._pending_update_script = script_path
        QTimer.singleShot(900, self._launch_update_installer)

    def _launch_update_installer(self):
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.Popen(
            ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", self._pending_update_script],
            creationflags=creation_flags,
            close_fds=True,
        )
        QApplication.quit()

    def _update_has_failed(self, error):
        if hasattr(self, "update_dialog_status"):
            self.update_dialog_status.setText("更新失敗")
        QMessageBox.critical(self, "更新失敗", str(error))

    def closeEvent(self, event):
        self.settings.setValue("window_geometry", self.saveGeometry())
        self.settings.setValue("zoom_percent", self.zoom_percent)
        self.settings.sync()
        super().closeEvent(event)

    def _file_row(self, layout, row, label, command):
        layout.addWidget(QLabel(label), row, 0)
        edit = QLineEdit(); layout.addWidget(edit, row, 1)
        button = QPushButton("瀏覽…"); button.clicked.connect(command); layout.addWidget(button, row, 2)
        return edit

    def pick_budget(self):
        path, _ = QFileDialog.getOpenFileName(self, "選擇含天數試算的媒體預算", "", "Excel 活頁簿 (*.xlsx *.xlsm)")
        if path:
            self.budget_edit.setText(os.path.normpath(path))
            self._update_output_suggestion()

    def _update_output_suggestion(self):
        if not self.budget_edit.text():
            return
        output = suggested_output_path(Path(self.budget_edit.text()))
        self.output_edit.setText(str(output))
        self.subtitle.setText(f"自動回填「{output.name}」")

    def add_schedules(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "選擇全頻道總表（可複選）", "", "Excel 活頁簿 (*.xlsx *.xlsm)")
        existing = {p.resolve() for p in self.schedule_paths}
        for raw in paths:
            p = Path(raw)
            if p.resolve() not in existing and not p.name.startswith("~$"):
                self.schedule_paths.append(p)
                existing.add(p.resolve())
        self._refresh_list()

    def remove_selected(self):
        selected = {self.listbox.row(item) for item in self.listbox.selectedItems()}
        self.schedule_paths = [p for i, p in enumerate(self.schedule_paths) if i not in selected]
        self._refresh_list()

    def clear_schedules(self):
        self.schedule_paths.clear()
        self._refresh_list()

    def _refresh_list(self):
        self.listbox.clear()
        for p in self.schedule_paths:
            self.listbox.addItem(str(p))
        self.status.setText(f"已選擇 {len(self.schedule_paths)} 個全頻道總表")

    def run_fill(self):
        try:
            budget = Path(self.budget_edit.text())
            strategy = bundled_strategy_path()
            output = Path(self.output_edit.text())
            if not str(budget) or not budget.is_file():
                raise FillError("請選擇有效的媒體預算檔案")
            if not str(output):
                raise FillError("無法判斷完成檔儲存位置")
            if not self.schedule_paths:
                raise FillError("請至少加入一個全頻道總表")
            self.run_button.setEnabled(False)
            self.fill_progress.setValue(0); self.fill_progress.show()
            self.status.setText("準備回填…")
            QApplication.processEvents()
            def show_progress(value: int, message: str):
                self.fill_progress.setValue(value)
                self.status.setText(message)
                QApplication.processEvents()
            result = process_files(budget, strategy, self.schedule_paths, output, show_progress)
            lines = [f"{item['sequence']:g}｜{item['material']}｜{item['spots']:g} 檔" for item in result["items"]]
            self.status.setText(f"完成：{result['count']} 個素材")
            QMessageBox.information(self, "回填完成", f"已輸出：\n{output}\n\n" + "\n".join(lines))
        except Exception as exc:
            self.status.setText("處理失敗")
            QMessageBox.critical(self, "無法回填", str(exc))
        finally:
            self.run_button.setEnabled(True)


def cli_main(args):
    strategy = Path(args.strategy) if args.strategy else bundled_strategy_path()
    result = process_files(Path(args.budget), strategy, [Path(x) for x in args.schedules], Path(args.output))
    print(json.dumps(result, ensure_ascii=False, indent=2))


def main():
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument("--budget")
    parser.add_argument("--strategy")
    parser.add_argument("--output")
    parser.add_argument("--schedules", nargs="*")
    args, _ = parser.parse_known_args()
    if args.budget and args.output and args.schedules:
        cli_main(args)
    else:
        qt_app = QApplication(sys.argv)
        window = App()
        window.show()
        sys.exit(qt_app.exec())


if __name__ == "__main__":
    try:
        main()
    except Exception:
        if "--" in " ".join(sys.argv):
            traceback.print_exc()
        else:
            raise
