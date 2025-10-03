# -*- coding: utf-8 -*-

import os
import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import mammoth
import webbrowser
from pathlib import Path
from bs4 import BeautifulSoup
import threading

# Try to import python-docx, handle if it's not installed.
try:
    from docx import Document
except ImportError:
    Document = None

# --- Original Core Logic (Functions are modified to accept a logger) ---

def extract_column_widths(docx_path, log_func):
    """
    Extracts column widths from each table in a Word document and converts them to percentages.
    This version uses a logging function instead of print().
    """
    if not Document:
        log_func("[寬度分析] `python-docx` 套件未安裝，無法讀取原始欄位寬度。")
        return []
        
    log_func("\n[寬度分析] 正在讀取原始 Word 文件的表格欄位寬度...")
    try:
        document = Document(docx_path)
        all_tables_widths = []
        
        if not document.tables:
            log_func("  - 文件中未找到表格。")
            return []

        for i, table in enumerate(document.tables, 1):
            if not table._tbl.tblGrid or not table._tbl.tblGrid.gridCol_lst:
                log_func(f"表格 #{i} 沒有網格定義(tblGrid)，將嘗試從第一行推斷寬度。")
                if not table.rows:
                    all_tables_widths.append(None)
                    continue
                first_row_cells = table.rows[0].cells
                col_widths_twips = [cell.width for cell in first_row_cells if cell.width is not None]
            else:
                grid_cols = table._tbl.tblGrid.gridCol_lst
                col_widths_twips = [col.w for col in grid_cols if col.w is not None]

            if not col_widths_twips:
                log_func(f"無法確定表格 #{i} 的欄位寬度，將跳過。")
                all_tables_widths.append(None)
                continue

            total_width = sum(col_widths_twips)
            if total_width == 0:
                log_func(f"表格 #{i} 總寬度為 0，無法計算比例，將跳過。")
                all_tables_widths.append(None)
                continue

            col_percents = [round((w / total_width) * 100, 2) for w in col_widths_twips]
            all_tables_widths.append(col_percents)
            log_func(f"  - 表格 #{i} 寬度百分比: {col_percents}")

        log_func("欄位寬度分析完成。")
        return all_tables_widths
    except Exception as e:
        log_func(f"讀取 Word 欄位寬度時發生嚴重錯誤: {e}")
        log_func("   將無法應用原始欄位寬度。")
        return []

def apply_column_widths_to_html(soup, all_tables_widths, log_func):
    """
    Applies the extracted column widths to the HTML tables using <colgroup>.
    This version uses a logging function.
    """
    log_func("\n[寬度應用] 正在將原始欄位寬度應用到 HTML 表格...")
    if not all_tables_widths:
        log_func("沒有可用的寬度資訊，跳過此步驟。")
        return soup

    tables = soup.find_all('table')
    for i, table in enumerate(tables):
        if i == 1: 
            log_func(f"  - 跳過為表格 #{i+1} 應用特定寬度，使其欄位自動等寬。")
            continue

        if i >= len(all_tables_widths) or not all_tables_widths[i]:
            log_func(f"  - 跳過表格 #{i+1} (無對應的寬度資訊)。")
            continue

        col_percents = all_tables_widths[i]
        log_func(f"  - 正在為表格 #{i+1} 應用 {len(col_percents)} 個欄位的寬度。")
        
        colgroup = soup.new_tag('colgroup')
        for percent in col_percents:
            col = soup.new_tag('col', style=f"width: {percent}%;")
            colgroup.append(col)
        
        table.insert(0, colgroup)

    log_func("欄位寬度應用完成。")
    return soup

def analyze_all_tables(soup, log_func):
    """
    Analyzes all tables in the HTML, logging details about them.
    This version uses a logging function.
    """
    log_func("\n[完整表格分析] 正在分析文檔中的所有表格...")
    log_func("=" * 80)
    tables = soup.find_all('table')
    if not tables:
        log_func("文檔中未找到任何表格")
        return

    log_func(f"總共找到 {len(tables)} 個表格，以下是完整內容:")
    for i, table in enumerate(tables, 1):
        log_func(f"\n【表格 #{i}】")
        log_func("=" * 50)
        rows = table.find_all('tr')
        if not rows:
            log_func("這是一個空表格")
            continue
        max_cols = 0
        if table.colgroup: max_cols = len(table.colgroup.find_all('col'))
        else:
            for row in rows:
                cells = row.find_all(['td', 'th'])
                if len(cells) > max_cols: max_cols = len(cells)
        log_func(f"尺寸: {len(rows)} 行 × {max_cols} 列")
        table_text = table.get_text()
        will_be_processed = False
        processing_type = ""
        verification_with_rowspan = table.find(lambda tag: tag.name in ['td', 'th'] and '查證組' in tag.get_text() and tag.has_attr('rowspan'))
        if verification_with_rowspan:
            will_be_processed = True
            processing_type = "主勤務表 - 將刪除查證組相關行"
        elif '勤務人員代碼對照表' in table_text:
            will_be_processed = True
            processing_type = "勤務人員代碼對照表 - 將清空/獨立欄位遞補/重新編號"
        if will_be_processed: log_func(f"處理狀態: 會被處理 ({processing_type})")
        else: log_func(f"處理狀態: 保持原狀 (不會被修改)")
    log_func("\n" + "=" * 80)
    log_func("完整表格分析完成，開始進行清理作業...")


def create_uniform_empty_cell():
    """Creates a standardized empty cell content."""
    return BeautifulSoup('<span style="display:inline-block;width:100%;height:1em;min-width:2em;">&nbsp;</span>', 'html.parser')

def clean_html_tables(html_content, log_func):
    """
    Parses HTML with BeautifulSoup to perform multiple table cleaning tasks.
    This version uses a logging function.
    """
    soup = BeautifulSoup(html_content, 'html.parser')
    log_func("\n[通用清理] 正在移除文件中的全形括號 '︵' 和 '︶'...")
    cleaned_count = 0
    for text_node in soup.find_all(string=True):
        original_text = str(text_node)
        if '︵' in original_text or '︶' in original_text:
            modified_text = original_text.replace('︵', '').replace('︶', '')
            text_node.replace_with(modified_text)
            cleaned_count += 1
    if cleaned_count > 0: log_func(f"通用清理完成，共處理了 {cleaned_count} 處。")
    else: log_func("未在文檔中找到需要清理的全形括號。")

    
    all_rows_in_doc = soup.find_all('tr')

    # --- START: VERTICAL TEXT BLOCK ---
    log_func("\n[新增任務] 正在設定特定儲存格為直式文字...")
    target_cells_coords = [
        (5, 1),
        (37, 1),
        (47, 1),
        (47, 2),
        (47, 16),
        (73, 1),
        (75, 1)
    ]
    
    applied_count = 0
    for row_num, col_num in target_cells_coords:
        row_idx = row_num - 1 
        col_idx = col_num - 1 

        if row_idx < len(all_rows_in_doc):
            row = all_rows_in_doc[row_idx]
            cells = row.find_all(['td', 'th'])
            if col_idx < len(cells):
                cell = cells[col_idx]
                current_classes = cell.get('class', [])
                if 'vertical-text' not in current_classes:
                    current_classes.append('vertical-text')
                cell['class'] = current_classes
                applied_count += 1
            else:
                log_func(f"  - 警告: 第 {row_num} 行沒有第 {col_num} 個儲存格。")
        else:
            log_func(f"  - 警告: 找不到第 {row_num} 行。")
    
    if applied_count > 0:
        log_func(f"成功為 {applied_count} 個儲存格套用直式文字樣式。")
    else:
        log_func("未找到任何指定的儲存格來套用直式樣式。")
    # --- END: VERTICAL TEXT BLOCK ---

    # --- START: CUSTOM ALIGNMENT BLOCK ---
    log_func("\n[新增任務] 正在設定特定儲存格的對齊方式...")
    alignment_overrides = [
        (75, 2, 'align-left')
    ]
    
    alignment_applied_count = 0
    for row_num, col_num, align_class in alignment_overrides:
        row_idx = row_num - 1
        col_idx = col_num - 1

        if row_idx < len(all_rows_in_doc):
            row = all_rows_in_doc[row_idx]
            cells = row.find_all(['td', 'th'])
            if col_idx < len(cells):
                cell = cells[col_idx]
                current_classes = cell.get('class', [])
                if align_class not in current_classes:
                    current_classes.append(align_class)
                cell['class'] = current_classes
                alignment_applied_count += 1
            else:
                log_func(f"  - 警告: 對齊設定失敗，第 {row_num} 行沒有第 {col_num} 個儲存格。")
        else:
            log_func(f"  - 警告: 對齊設定失敗，找不到第 {row_num} 行。")

    if alignment_applied_count > 0:
        log_func(f"成功為 {alignment_applied_count} 個儲存格套用特殊對齊樣式。")
    # --- END: CUSTOM ALIGNMENT BLOCK ---


    # --- START: FORCING LINE BREAK BLOCK ---
    log_func("\n[新增任務] 修正 '執勤班注意事項' 的斷行...")
    search_text = "執勤班注意事項"
    target_cell = soup.find(lambda tag: tag.name in ['td', 'th'] and tag.get_text(strip=True) == search_text)

    if target_cell:
        target_cell.clear()
        target_cell.append(BeautifulSoup("執勤班<br>注意事項", 'html.parser'))
        log_func("  - 成功修正 '執勤班注意事項' 的換行方式。")
    else:
        log_func("  - 未找到 '執勤班注意事項' 的儲存格，跳過此修正。")
    # --- END: FORCING LINE BREAK BLOCK ---

    analyze_all_tables(soup, log_func)
    log_func("\n[任務 1/6] 正在分析主勤務表中的 '查證組' 區塊...")
    verification_cell_rows = soup.find(lambda tag: tag.name in ['td', 'th'] and '查證組' in tag.get_text() and tag.has_attr('rowspan'))
    if not verification_cell_rows:
        log_func("在主勤務表中未找到帶有 rowspan 的 '查證組' 區塊。跳過任務 1。")
    else:
        try:
            num_rows_to_delete = int(verification_cell_rows['rowspan'])
            log_func(f"發現 '查證組' 區塊，跨越 {num_rows_to_delete} 行。準備移除...")
            start_row = verification_cell_rows.find_parent('tr')
            if not start_row: raise ValueError("找不到 '查證組' 的父層表格列。")
            rows_to_delete = [start_row]
            current_row = start_row
            for _ in range(num_rows_to_delete - 1):
                current_row = current_row.find_next_sibling('tr')
                if current_row: rows_to_delete.append(current_row)
                else: break
            all_rows = soup.find_all('tr')
            start_row_index = all_rows.index(start_row)
            cells_with_rowspan = soup.find_all(lambda tag: tag.has_attr('rowspan'))
            for cell in cells_with_rowspan:
                if cell is verification_cell_rows: continue
                parent_row_of_cell = cell.find_parent('tr')
                try:
                    parent_row_index = all_rows.index(parent_row_of_cell)
                    current_span = int(cell['rowspan'])
                    if parent_row_index < start_row_index and (parent_row_index + current_span) > start_row_index:
                        new_span = current_span - len(rows_to_delete)
                        log_func(f"正在修正單元格 '{cell.get_text(strip=True)[:20]}...' 的 rowspan: 從 {current_span} -> {new_span}")
                        if new_span > 1: cell['rowspan'] = str(new_span)
                        else: del cell['rowspan']
                except (ValueError, TypeError): continue
            for row in rows_to_delete: row.decompose()
            log_func(f"成功移除主勤務表中 {len(rows_to_delete)} 行 '查證組' 相關內容。")
        except Exception as e:
            log_func(f"處理主勤務表時發生錯誤: {e}。中止任務 1。")
    log_func("\n[任務 2-6] 正在分析 '勤務人員代碼對照表'...")
    roster_title_cell = soup.find(lambda tag: tag.name in ['td', 'th'] and '勤務人員代碼對照表' in tag.get_text())
    if not roster_title_cell:
        log_func("未找到 '勤務人員代碼對照表'。跳過所有相關任務。")
    else:
        table = roster_title_cell.find_parent('table')
        if not table:
            log_func("找到代碼對照表標題，但無法定位其父表格。")
        else:
            log_func("\n[任務 2/6] 在 '勤務人員代碼對照表' 中尋找 '查證組' 標頭儲存格...")
            verification_cell_in_roster = table.find(lambda tag: tag.name in ['td', 'th'] and tag.get_text(strip=True) == '查證組')
            if not verification_cell_in_roster:
                log_func("在代碼對照表中未找到 '查證組' 儲存格。跳過任務 2。")
            else:
                log_func("找到 '查證組' 儲存格。準備清空其本身及右側四個相鄰欄位的文字...")
                cells_to_clear = [verification_cell_in_roster]
                current_cell = verification_cell_in_roster
                for _ in range(4):
                    next_cell = current_cell.find_next_sibling(['td', 'th'])
                    if next_cell:
                        cells_to_clear.append(next_cell)
                        current_cell = next_cell
                    else: break
                for k, cell in enumerate(cells_to_clear):
                    original_content = cell.get_text(strip=True)
                    cell.clear(); cell.append(create_uniform_empty_cell())
                    log_func(f"已清空第{k+1}個標頭儲存格: '{original_content}' -> '[統一空白]'")
                log_func(f"成功清空了 {len(cells_to_clear)} 個目標標頭儲存格的文字內容。")
            log_func("\n[任務 3/6] 正在清空指定行(ID 39-63)的特定列(9, 10, 11)內容...")
            all_rows_in_table = table.find_all('tr')
            for i in range(38, 63):
                if i < len(all_rows_in_table):
                    cells = all_rows_in_table[i].find_all(['td', 'th'])
                    for col_idx in [8, 9, 10]:
                        if col_idx < len(cells):
                            cells[col_idx].clear(); cells[col_idx].append(create_uniform_empty_cell())
            log_func("已清空 '查證組' 相關人員資料欄位，並設置統一寬度格式。")
            log_func("\n[任務 4/6] 正在獨立壓縮欄位資料，讓有效資料向上遞補...")
            target_rows = all_rows_in_table[38:63]
            for group_name, check_idx, group_indices in [
                ("第一組", 15, [12, 13, 14, 15]), 
                ("第二組", 19, [16, 17, 18, 19])
            ]:
                log_func(f"  - 正在處理{group_name}欄位 ({group_indices[1]+1}-{group_indices[-1]+1})，基於第{check_idx+1}欄...")
                data_to_keep = []
                log_func(f"    - 步驟 1: 掃描並收集{group_name}有效資料...")
                for row in target_rows:
                    cells = row.find_all(['td', 'th'])
                    if check_idx < len(cells) and cells[check_idx].get_text(strip=True):
                        data_to_keep.append([cells[i].decode_contents() for i in group_indices])
                log_func(f"    - 步驟 2: 清空{group_name}欄位...")
                for row in target_rows:
                    cells = row.find_all(['td', 'th'])
                    for col_idx in group_indices:
                        if col_idx < len(cells): cells[col_idx].clear(); cells[col_idx].append(create_uniform_empty_cell())
                log_func(f"    - 步驟 3: 將 {len(data_to_keep)} 筆有效資料向上遞補填入{group_name}欄位...")
                for i, data_row in enumerate(data_to_keep):
                    if i < len(target_rows):
                        target_cells = target_rows[i].find_all(['td', 'th'])
                        for j, cell_idx in enumerate(group_indices):
                            if cell_idx < len(target_cells):
                                target_cells[cell_idx].clear(); target_cells[cell_idx].append(BeautifulSoup(data_row[j], 'html.parser'))
            log_func("資料壓縮與遞補完成。")
            log_func("\n[任務 5/6] 正在重新編號 '情資分析組'...")
            seventh_col_cells = [r.find_all(['td', 'th'])[4] for r in all_rows_in_table[38:63] if len(r.find_all(['td', 'th'])) > 4]
            max_val = max([int(c.get_text(strip=True)) for c in seventh_col_cells if c.get_text(strip=True).isdigit()] or [0])
            if max_val == 0:
                log_func("未能在第7列第39-62行找到任何有效數字，無法繼續重新編號。")
            else:
                log_func(f"在第7列第39-63行找到的最大編號是: {max_val}")
                next_id = max_val + 1
                for col_idx, content_indices in [(12, [13, 14]), (16, [17, 18])]:
                    filled_count = 0
                    for row in target_rows:
                        cells = row.find_all(['td', 'th'])
                        if any(idx < len(cells) and cells[idx].get_text(strip=True) for idx in content_indices):
                             if col_idx < len(cells):
                                 cells[col_idx].clear(); cells[col_idx].string = str(next_id)
                                 next_id += 1; filled_count += 1
                    log_func(f"   - 第{col_idx+1}列填寫了 {filled_count} 個編號。")
                log_func("'情資分析組' 重新編號完成。")

    return soup

def create_complete_html(body_html, title):
    """Creates a complete HTML file with embedded CSS."""
    css_styles = """
<style>
    body { font-family: 'Microsoft JhengHei', 'Segoe UI', Arial, sans-serif; line-height: 1.2; margin: 2px auto; background-color: #fdfdfd; color: #333; max-width: 700px; padding: 2px; font-size: 9px; }
    table { border-collapse: collapse; width: 100%; margin: 2px 0; font-size: 6px; background-color: #fff; box-shadow: none; line-height: 1; table-layout: fixed; border-spacing: 0; }
    table, th, td { border: 0.5px solid #ddd; }
    th, td { padding: 0.5px 2px; text-align: center; vertical-align: middle; word-wrap: break-word; min-height: 0.4em; line-height: 0.85; height: auto; margin: 0; overflow: hidden; white-space: normal; box-sizing: border-box; position: relative; min-width: 2em; }
    td span[style*="display:inline-block"], th span[style*="display:inline-block"] { display: inline-block !important; width: 100% !important; height: 1em !important; min-width: 2em !important; text-align: center !important; }
    td:empty::after, th:empty::after { content: "\\00a0"; display: inline-block; width: 100%; min-width: 2em; height: 1em; }
    th { background-color: #f9f9f9; font-weight: bold; font-size: 6px; line-height: 0.85; padding: 0.5px 2px; overflow: hidden; white-space: normal; box-sizing: border-box; position: relative; min-width: 2em; }
    table:nth-of-type(2) { font-size: 8px; }
    table:nth-of-type(2) th { font-size: 8px; }
    /* --- START: CUSTOM STYLES --- */
    .vertical-text {
        writing-mode: vertical-rl;
        text-orientation: mixed;
        letter-spacing: 0.5px; /* 調整字元間距 */
        word-break: keep-all; /* 防止 CJK 文字在中間斷行 */
        line-height: 2;      /* 增加行距 (在直書中為左右間距) */
    }
    .align-left {
        text-align: left !important;
    }
    /* --- END: CUSTOM STYLES --- */
    @media print {
        body { margin: 0; padding: 1px; box-shadow: none; font-size: 7px; line-height: 0.8; }
        table { font-size: 8px; page-break-inside: avoid; margin: 1px 0; line-height: 0.7; table-layout: fixed; border-spacing: 0; }
        th, td { padding: 0.3px 1px; line-height: 0.75; border: 0.3px solid #ddd; overflow: hidden; box-sizing: border-box; min-width: 1.5em; }
        table:nth-of-type(2) { font-size: 10pt; }
        table:nth-of-type(2) th, table:nth-of-type(2) td { padding: 1px 2px; }
    }
    @media (max-width: 768px) {
        body { margin: 1px; padding: 0px; font-size: 7px; line-height: 0.7; }
        table { font-size: 5px; margin: 1px 0; line-height: 0.5; table-layout: fixed; border-spacing: 0; }
        table:nth-of-type(2) { font-size: 12px; }
        th, td { padding: 0px 1px; line-height: 0.7; overflow: hidden; box-sizing: border-box; min-width: 1.8em; }
    }
</style>"""
    return f"""<!DOCTYPE html>
<html lang="zh-TW">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{title} (已修改)</title>
    {css_styles}
</head>
<body>
{body_html}
</body>
</html>"""


# --- New GUI Application Class ---

class ConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Word 轉 HTML 轉換器 v24") # 版本號更新
        self.root.geometry("800x600")
        self.root.minsize(600, 450)
        
        self.input_file_path = tk.StringVar()
        self.open_on_complete = tk.BooleanVar(value=True)

        # Main frame
        main_frame = ttk.Frame(root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # --- Top frame for file selection ---
        top_frame = ttk.Frame(main_frame)
        top_frame.pack(fill=tk.X, pady=(0, 10))
        top_frame.columnconfigure(1, weight=1)

        ttk.Label(top_frame, text="Word 檔案:").grid(row=0, column=0, padx=(0, 5), sticky="w")
        
        self.file_entry = ttk.Entry(top_frame, textvariable=self.input_file_path, state="readonly")
        self.file_entry.grid(row=0, column=1, sticky="ew")

        self.select_button = ttk.Button(top_frame, text="選擇檔案...", command=self.select_file)
        self.select_button.grid(row=0, column=2, padx=(5, 0))

        # --- Middle frame for controls ---
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.convert_button = ttk.Button(control_frame, text="開始轉換", command=self.start_conversion_thread)
        self.convert_button.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=(0, 5))
        
        self.online_button = ttk.Button(control_frame, text="線上PDF轉換Word", command=self.open_online_converter)
        self.online_button.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=(5, 5))
        
        self.open_checkbox = ttk.Checkbutton(control_frame, text="完成後在瀏覽器中開啟", variable=self.open_on_complete)
        self.open_checkbox.pack(side=tk.LEFT, padx=(10, 0))

        # --- Bottom frame for log display ---
        log_frame = ttk.LabelFrame(main_frame, text="處理狀態")
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        self.log_text = scrolledtext.ScrolledText(log_frame, wrap=tk.WORD, state="disabled")
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

    def select_file(self):
        """Opens a file dialog to select a .docx file."""
        filepath = filedialog.askopenfilename(
            title="選擇要轉換的Word文件",
            filetypes=[("Word 文件", "*.docx"), ("所有文件", "*.*")]
        )
        if filepath:
            self.input_file_path.set(filepath)
            self.log_text.config(state="normal")
            self.log_text.delete(1.0, tk.END)
            self.log_text.insert(tk.END, f"已選擇文件: {os.path.basename(filepath)}\n")
            self.log_text.config(state="disabled")

    def open_online_converter(self):
        """Opens the specified URL for online PDF to Word conversion."""
        url = "https://www.ilovepdf.com/zh-tw/pdf_to_word"
        try:
            webbrowser.open(url, new=2)
        except Exception as e:
            error_message = f"無法自動開啟瀏覽器: {e}"
            self.log_message(error_message)
            messagebox.showerror("開啟失敗", error_message)

    def log_message(self, message):
        """Appends a message to the log display, making it thread-safe."""
        def append():
            self.log_text.config(state="normal")
            self.log_text.insert(tk.END, message + "\n")
            self.log_text.config(state="disabled")
            self.log_text.see(tk.END)
        self.root.after(0, append)

    def start_conversion_thread(self):
        """Starts the conversion process in a separate thread to keep the UI responsive."""
        input_file = self.input_file_path.get()
        if not input_file:
            messagebox.showwarning("未選擇檔案", "請先選擇一個 Word (.docx) 檔案。")
            return
        
        self.convert_button.config(state="disabled")
        self.select_button.config(state="disabled")
        self.online_button.config(state="disabled")
        
        self.log_text.config(state="normal")
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state="disabled")
        
        thread = threading.Thread(target=self.run_conversion, args=(input_file,), daemon=True)
        thread.start()

    def run_conversion(self, input_file):
        """The main conversion logic with simplified logging."""
        try:
            self.log_message(f"處理檔案: {os.path.basename(input_file)}")
            self.log_message(f"文件路徑: {input_file}")
            self.log_message("\n狀態: 轉換中...")
            
            # 使用 self.log_message 作為日誌記錄器
            logger = self.log_message

            output_dir = os.path.dirname(input_file)
            file_name = Path(input_file).stem
            html_filename = f"{file_name}_modified.html"
            html_file_path = os.path.join(output_dir, html_filename)

            table_widths = extract_column_widths(input_file, logger)

            with open(input_file, "rb") as docx_file:
                result = mammoth.convert_to_html(docx_file)
                raw_html = result.value
            
            cleaned_soup = clean_html_tables(raw_html, logger)
            final_soup_with_widths = apply_column_widths_to_html(cleaned_soup, table_widths, logger)
            html_content = create_complete_html(str(final_soup_with_widths), file_name)

            with open(html_file_path, 'w', encoding='utf-8') as html_file:
                html_file.write(html_content)

            self.log_message("\n狀態: 轉換完成！")
            self.log_message(f"輸出文件: {html_filename}")
            self.log_message(f"保存位置: {output_dir}")
            
            if self.open_on_complete.get():
                self.log_message("\n正在瀏覽器中開啟文件...")
                try:
                    webbrowser.open(f'file://{os.path.abspath(html_file_path)}')
                    self.log_message("已在瀏覽器中開啟")
                except Exception as e:
                    self.log_message(f"無法自動開啟瀏覽器: {e}")

        except Exception as e:
            error_msg = f"轉換失敗: {e}"
            self.log_message(f"\n{error_msg}")
            messagebox.showerror("轉換錯誤", error_msg)
        finally:
            def re_enable_buttons():
                self.convert_button.config(state="normal")
                self.select_button.config(state="normal")
                self.online_button.config(state="normal")
            
            self.root.after(0, re_enable_buttons)


def main():
    """Main program entry point."""
    if Document is None:
        root = tk.Tk()
        root.withdraw() # Hide the main window
        messagebox.showerror("缺少套件", 
                             "錯誤: 缺少 `python-docx` 套件。\n\n"
                             "請在終端機中執行以下指令來安裝:\n"
                             "pip install python-docx")
        root.destroy()
        return

    root = tk.Tk()
    app = ConverterApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()

