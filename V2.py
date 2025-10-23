# -*- coding: utf-8 -*-
"""
Created on Thu Oct 9 2025

@author: USER
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill


# 核心資料狀態
material_db = pd.DataFrame()
categories = []              # 儲存所有實際的 Sheet Name
quote_list = []              # 報價單項目列表
item_details_cache = {}      # 用於儲存品項細節的快取

# 大項目定義 (長標題，用於第一個下拉選單)
MAJOR_CATEGORIES = [
    "一, 火警自動警報及避難設備系統工程",
    "二, 室內消防栓設備系統工程",
    "三, 排煙設備系統工程",
    "四, 撒水設備系統工程",
    "五, 其他/雜項",
    "六, 施工及管理費用"
]

# 大項目與實際工作表名稱 (Sheet Name) 的對應關系
MAJOR_CATEGORIES_MAPPING = {
    "一, 火警自動警報及避難設備系統工程": ["松暉火警", "宏力火警", "永揚設備", "西門子火警"],
    "二, 室內消防栓設備系統工程": ["室內消防栓箱", "各項管材及閥件", "協富燈具"],
    "三, 排煙設備系統工程": ["其他設備"],
    "四, 撒水設備系統工程": ["撒水設備"],
    "五, 其他/雜項": ["泡沫設備", "採水設備"],
    "六, 施工及管理費用": ["施工費"],
}
# 從 Sheet Name 找回大項目名稱
REVERSE_MAJOR_MAP = {}
for major, sheets in MAJOR_CATEGORIES_MAPPING.items():
    for sheet in sheets:
        REVERSE_MAJOR_MAP[sheet] = major


# Tkinter UI 變數 (先宣告為 None，在 setup_ui 中初始化)
root = None
excel_file_path = None
selected_major_category = None  # 新增：第一層選擇
selected_sheet_name = None     # 新增：第二層選擇
total_label_var = None
total_cost_label_var = None

# Tkinter UI 元件
category_combobox = None      # 第一層：MAJOR_CATEGORIES
sheet_name_combobox = None    # 第二層：Sheet Name
multi_select_tree = None      # 第三層：多選列表
tree = None
multi_select_states = {}
quantity_entry = None
remark_entry = None


def load_material_database(excel_path):
    """讀取 Excel 中的所有工作表，合併為單一 DataFrame，並將價格轉換為數字。"""
    global material_db, categories, item_details_cache

    if not excel_path or not os.path.exists(excel_path):
        return False

    all_data = []
    item_details_cache = {}

    # excel欄位對應報價單名稱
    EXCEL_COLUMNS_MAP = {
        '品名': '品名',
        '成本價': '成本單價',
        '預算價': '單 價',
    }
    required_cols_from_excel = list(EXCEL_COLUMNS_MAP.keys())

    def is_valid_sheet(df_input):
        """檢查並清理 Excel 工作表欄位名稱，確認是否符合預期格式"""

        # excel欄位清理  (u'\u3000'  unicode的全型空白)
        df_input.columns = (
            df_input.columns.astype(str)
            .str.replace(' ', '', regex=False)
            .str.replace(u'\u3000', '', regex=False)
            .str.strip()
        )

        # 檢查欄位是否符合 EXCEL_COLUMNS_MAP 的 keys（例如：品名、成本價、預算價）
        if all(col in df_input.columns for col in required_cols_from_excel):

            #  重新命名欄位名稱為統一名稱
            df_renamed = df_input.rename(columns=EXCEL_COLUMNS_MAP)

            # 若沒有「Unit」欄位則補上預設值
            if 'Unit' not in df_renamed.columns:
                df_renamed['Unit'] = '式'

            return df_renamed

        return None

    try:
        xls = pd.ExcelFile(excel_path)
        sheet_names = xls.sheet_names

        for sheet_name in sheet_names:
            df_cleaned = None

            # header從工作表哪行讀取(如果有表頭就不讀表頭第二筆資料開始讀取)
            for header_index in [0, 1]:
                try:
                    df = pd.read_excel(
                        excel_path, sheet_name=sheet_name, header=header_index)
                    df_cleaned = is_valid_sheet(df)
                    if df_cleaned is not None:
                        break
                except Exception:
                    continue

            if df_cleaned is None:  # 第一行沒有我要的就是none在繼續第二行開始
                continue

            df_final = df_cleaned.copy()

            #  關鍵：使用 Excel 的工作表名稱作為 MajorCategory
            df_final['MajorCategory'] = sheet_name

            df_final = df_final[['MajorCategory', '品名', 'Unit', '單 價', '成本單價']]

            all_data.append(df_final)

        if not all_data:
            messagebox.showerror("資料庫錯誤", "找不到任何包含 '品名', '成本價', '預算價' 欄位的工作表。")
            return False

        # 合併並給新的index
        material_db = pd.concat(all_data, ignore_index=True)

        # 先統一變字串，用正則把不是數字或小數點的變成""，error的話變none
        material_db['單 價'] = pd.to_numeric(material_db['單 價'].astype(
            str).str.replace(r'[^\d.]', '', regex=True), errors='coerce')

        material_db['成本單價'] = pd.to_numeric(material_db['成本單價'].astype(
            str).str.replace(r'[^\d.]', '', regex=True), errors='coerce')
        # 把none清掉
        material_db.dropna(subset=['單 價', '成本單價'], inplace=True)

        # sheet name排序
        categories = sorted(material_db['MajorCategory'].unique())

        # 建立快取字典，重新打散讓我的兩個下拉選單快速尋找
        for index, row in material_db.iterrows():
            key = (row['MajorCategory'], row['品名'])
            item_details_cache[key] = {
                'Unit': row['Unit'],
                '單 價': row['單 價'],
                '成本單價': row['成本單價']
            }

        return True

    except Exception as e:
        messagebox.showerror("載入錯誤", f"讀取 Excel 檔案時發生系統錯誤:\n{e}")
        return False


def calculate_total():
    """計算並更新總報價金額和總成本金額。"""
    global total_label_var, total_cost_label_var

    total_price = sum(item['複 價'] for item in quote_list)
    total_cost = sum(item['總成本'] for item in quote_list)

    total_label_var.set(f"總報價金額: NT$ {total_price:,.2f}")
    total_cost_label_var.set(f"(總成本: NT$ {total_cost:,.2f})")


def select_excel_file():
    """選擇 Excel 檔案並載入資料庫。"""
    global excel_file_path

# 使用者選擇來源資料，並限制是xlsx檔
    path = filedialog.askopenfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )

    if path:
        if load_material_database(path):
            excel_file_path = path
            messagebox.showinfo("載入成功", f"報價資料庫已從:\n{os.path.basename(path)}\n成功載入 {
                                len(material_db)} 筆品項。")

            #  大項目丟入第一層下拉選單
            category_combobox['values'] = MAJOR_CATEGORIES
            if MAJOR_CATEGORIES:
                category_combobox.set(MAJOR_CATEGORIES[0])  # 預設第一個選項
                update_sheet_list()  # 自動更新第二層下拉選單
        else:
            messagebox.showerror("載入失敗", "無法從所選檔案載入有效的報價資料庫。")


def update_sheet_list(event=None):
    # event=None可同時被事件觸發和手動呼叫
    """根據選定的 MAJOR_CATEGORIES，更新第二層 Sheet Name 下拉選單。"""
    global selected_major_category, sheet_name_combobox

    selected_major_category = category_combobox.get()  # 取得大項目的選項

    # 根據大項目與實際工作表名稱 (Sheet Name) 的對應關系找到類別(sheet name)
    sheet_names = MAJOR_CATEGORIES_MAPPING.get(selected_major_category, [])

    # 類別如果有在data裡的話就抓出來
    available_sheets = [sheet for sheet in sheet_names if sheet in categories]

    # 更新第二個下拉選單
    sheet_name_combobox['values'] = available_sheets
    if available_sheets:
        sheet_name_combobox.set(available_sheets[0])  # 預設選項
        update_item_list()  # 自動觸發更新多選列表
    else:
        sheet_name_combobox.set("--- 無可用類別 ---")
        sheet_name_combobox['values'] = []
        # 清空多選列表
        for item in multi_select_tree.get_children():
            multi_select_tree.delete(item)


def update_item_list(event=None):
    """根據選定的 Sheet Name，更新品項的多選列表。"""
    global multi_select_tree, multi_select_states, selected_sheet_name

    # 取得第二層(類別)的選擇
    selected_sheet_name = sheet_name_combobox.get()

    if not selected_sheet_name or selected_sheet_name == "--- 無可用類別 ---":
        # 如果沒有選中 Sheet Name，清空列表
        for item in multi_select_tree.get_children():
            multi_select_tree.delete(item)
        return

    # 清空現有列表
    for item in multi_select_tree.get_children():
        multi_select_tree.delete(item)

    # 重置多選狀態追蹤
    multi_select_states = {}

    # 過濾出選中的sheet
    filtered_items = material_db[material_db['MajorCategory']
                                 == selected_sheet_name]

    for index, row in filtered_items.iterrows():
        item_name = row['品名']
        unit = row['Unit']
        price = row['單 價']
        cost = row['成本單價']

        # Treeview 顯示的資料 insert在最外面(沒有子項目)，end是加在最後一行
        multi_select_tree.insert('', 'end',
                                 text="☐",  # 給使用者感覺可以勾選的樣子
                                 iid=f"{item_name}_{index}",  # iid作為唯一識別碼，方便後面上下移(類似index)
                                 values=(item_name, unit, f"{price:,.2f}", f"{cost:,.2f}"))

        # 初始化勾選狀態為 False
        multi_select_states[f"{item_name}_{index}"] = False


def toggle_selection(event):
    """處理多選列表的點擊事件，切換勾選狀態。"""
    global multi_select_tree, multi_select_states

    #這邊雖然有index但是無法回應使用者用點擊的方式選取
    # event用y座標判斷點擊的row  
    item_id = multi_select_tree.identify_row(event.y)
    if not item_id:
        return

    # 用x座標判斷點擊的col
    column = multi_select_tree.identify_column(event.x)
    if column == '#0' or column == '#1':  # 勾選欄位跟品名欄位都在點選範圍
        # 選項狀態預設為false 點選後變true存進multi_select_states
        current_state = multi_select_states.get(item_id, False)
        #讓下面顯示是否更換圖示
        new_state = not current_state
        multi_select_states[item_id] = new_state

        # 更新 Treeview 顯示
        if new_state:
            multi_select_tree.item(item_id, text="☑")
        else:
            multi_select_tree.item(item_id, text="☐")


def add_multiple_to_quote():
    """將所有勾選的品項一次性加入到報價單。"""
    global quote_list, tree, selected_sheet_name, multi_select_states, quantity_entry, remark_entry

    if not selected_sheet_name or selected_sheet_name == "--- 無可用類別 ---":
        messagebox.showwarning("警告", "請先選擇一個有效的類別 (Sheet Name)！")
        return

    try:
        qty_str = quantity_entry.get().strip()
        quantity = float(qty_str) if qty_str and qty_str.replace(
            '.', '', 1).isdigit() else 1.0
        remark = remark_entry.get().strip()

    except ValueError:
        messagebox.showwarning("警告", "數量必須為有效的數字！")
        return

    items_added_count = 0
    for item_id, is_selected in multi_select_states.items():
        if is_selected:
            # (Sheet Name, 品名)  
            item_name = multi_select_tree.item(item_id, "values")[0]  # 第一欄是品名
            key = (selected_sheet_name, item_name)
            details = item_details_cache.get(key)

            if details:
                unit_price = details['單 價']
                unit_cost = details['成本單價']

                total_price = unit_price * quantity
                total_cost = unit_cost * quantity

                # 建立新的報價項目
                new_item = {
                    # 用於匯出
                    'MajorCategory': REVERSE_MAJOR_MAP.get(selected_sheet_name, selected_sheet_name),
                    'Category': selected_sheet_name,  # 顯示用的類別名稱
                    '品名': item_name,  
                    '單位': details['Unit'],
                    '數量': quantity,
                    '成本單價': unit_cost,
                    '單 價': unit_price,
                    '複 價': total_price,
                    '總成本': total_cost,
                    '備 註': remark
                }

                quote_list.append(new_item)

                # 插入到 Treeview (報價單)  /是分隔符號
                tree.insert('', 'end', values=(
                    f"{REVERSE_MAJOR_MAP.get(         
                        selected_sheet_name, selected_sheet_name)} / {selected_sheet_name}",  
                    item_name,
                    details['Unit'],
                    quantity,
                    f"{unit_cost:,.2f}",
                    f"{unit_price:,.2f}",
                    f"{total_price:,.2f}",
                    remark
                ))

                items_added_count += 1

    if items_added_count > 0:
        calculate_total() #有新增就要計算
        messagebox.showinfo("成功", f"成功將 {items_added_count} 個品項加入報價單。")
        # 因為加入到報價區所以清除多選狀態
        reset_multi_selection()
    else:
        messagebox.showwarning("警告", "請先勾選您要加入報價單的品項！")


def reset_multi_selection():
    """清除多選列表中的所有勾選狀態。"""
    global multi_select_tree, multi_select_states

    for item_id in multi_select_tree.get_children():
        multi_select_tree.item(item_id, text="☐")

    # 重置內部狀態追蹤
    for key in multi_select_states:
        multi_select_states[key] = False


def delete_selected_item():
    """從報價單列表中刪除選定的項目。(要分後台與前端)"""
    global quote_list, tree

    selected_items = tree.selection() 
    if not selected_items:
        messagebox.showwarning("警告", "請選擇您要刪除的項目！")
        return

    indices_to_delete = []

    # 要刪除的項目加進list
    for item_id in selected_items:
        iindex = tree.index(item_id)
        indices_to_delete.append(iindex)

    # 從後面開始刪，確保索引不亂掉
    for iindex in sorted(indices_to_delete, reverse=True):
        del quote_list[iindex]
        
    # 顯示介面的刪除
    for item_id in selected_items:
        tree.delete(item_id)
    
    # 刪除完成後，重新計算總價
    calculate_total()
    messagebox.showinfo("成功", f"成功刪除了 {len(selected_items)} 個報價項目。")

    




def export_quote():
    """ 匯出報價單到 Excel 檔案。"""
    global quote_list

    if not quote_list:
        messagebox.showwarning("警告", "報價單列表為空，無法匯出。")
        return

    file_path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")],
        title="儲存報價單 Excel 檔案"
    )

    if not file_path:
        return

    # 模板可能不同所以開放讓使用者自行選擇
    template_path = filedialog.askopenfilename(
        title="選擇報價單模板",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )

    if not template_path:
        return

    if not os.path.exists(template_path):
        messagebox.showerror("模板錯誤", f"找不到報價單模板檔案：{
                             template_path}\n請確認檔案是否存在。")
        return

    # TEMPLATE_PATH = '報價單模板.xlsx' # 假設模板名稱
    # SHEET_NAME = '消防'
    START_ROW = 43  # 匯出報價項目起始列

    try:

        #開啟檔案，選第一個工作表
        workbook = load_workbook(template_path) 
        sheet_name = workbook.sheetnames[0]  
        worksheet = workbook[sheet_name]

        # 寫入樣式
        font_content = Font(name='標楷體', size=12)
        font_header = Font(name='標楷體', size=14, bold=True)
        font_total = Font(name='標楷體', size=12, bold=True)
        border_thin = Border(left=Side(style='thin'),
                             right=Side(style='thin'),
                             top=Side(style='thin'),
                             bottom=Side(style='thin'))
        fill_header = PatternFill(
            start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")  # 淺藍色
        fill_cell = PatternFill(start_color="FFFFFF",
                                 end_color="FFFFFF", fill_type="solid")  # 黃色
        fill_total = PatternFill(start_color="FFE699",
                                 end_color="FFE699", fill_type="solid")  # 黃色
        align_right = Alignment(horizontal='right', vertical='center')
        align_left_wrap = Alignment(
            horizontal='left', vertical='center', wrap_text=True)
        align_center = Alignment(horizontal='center', vertical='center')

        #  預設清空模板的500行舊資料 
        for row_num in range(START_ROW, START_ROW + 500):
            for col_letter in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
                cell = worksheet[f'{col_letter}{row_num}']  #鎖定要清除的欄跟行
                cell.value = None
                # cell.border = None # 清除邊框，但影響我讀取模板
                # cell.fill = None


        # 分組並寫入報價項目
        df = pd.DataFrame(quote_list)
        df['ExportGroup'] = df['MajorCategory']  # 報價單上需列出大項目
        df_sorted = df
        # 根據 MAJOR_CATEGORIES 的順序進行分組
        # df['SortKey'] = df['MajorCategory'].apply(lambda x: MAJOR_CATEGORIES.index(x) if x in MAJOR_CATEGORIES else len(MAJOR_CATEGORIES))
        # df_sorted = df.sort_values(by='SortKey')

        current_row = START_ROW

        for export_group, group_df in df_sorted.groupby('ExportGroup', sort=False):
            # 寫入章節標題
            worksheet.merge_cells(f'A{current_row}:G{current_row}') #合併儲存格
            header_cell = worksheet[f'A{current_row}']
            header_cell.value = export_group
            header_cell.font = font_header
            header_cell.alignment = align_left_wrap
            header_cell.fill = fill_header

            # 章節標題行套用邊框
            for col_letter in ['A', 'G']:  # A和G列需要邊框
                worksheet[f'{col_letter}{current_row}'].border = border_thin

            # 總計欄位也需要底色
            worksheet[f'F{current_row}'].fill = fill_header
            worksheet[f'G{current_row}'].fill = fill_header

            current_row += 1

            # 把字典改成用records(紀錄)的方式 一筆一筆的方便填入
            for i, item in enumerate(group_df.to_dict('records')):
                # 報價單欄位：A:項次, B:品名, C:單位, D:數量, E:單價, F:複價, G:備註

                # 寫入資料
                worksheet[f'A{current_row}'].value = i + 1  # 項次
                worksheet[f'B{current_row}'].value = item['品名']
                worksheet[f'C{current_row}'].value = item['單位']
                worksheet[f'D{current_row}'].value = item['數量']
                worksheet[f'E{current_row}'].value = item['單 價']
                worksheet[f'F{current_row}'].value = item['複 價']
                worksheet[f'G{current_row}'].value = item['備 註']

                # 應用樣式
                for col_letter in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
                    cell = worksheet[f'{col_letter}{current_row}']
                    cell.font = font_content
                    cell.border = border_thin
                    cell.fill=fill_cell

                # 格式化數字/對齊
                worksheet[f'D{current_row}'].alignment = align_center  # 數量置中
                worksheet[f'D{current_row}'].number_format = '#,##0'
                worksheet[f'E{current_row}'].number_format = '#,##0'
                worksheet[f'E{current_row}'].alignment = align_right
                worksheet[f'F{current_row}'].number_format = '#,##0'
                worksheet[f'F{current_row}'].alignment = align_right
                worksheet[f'B{current_row}'].alignment = align_left_wrap
                worksheet[f'G{current_row}'].alignment = align_left_wrap
                worksheet[f'C{current_row}'].alignment = align_center  
                worksheet[f'A{current_row}'].alignment = align_center  
                worksheet[f'A{current_row}'].number_format = '#,##0'
                
                current_row += 1

        # 寫入總計行
        total_row = current_row  # 報價項目結束後的下一行

        # 總計標籤 (A到E欄位)
        worksheet.merge_cells(f'A{total_row}:E{total_row}')
        total_label_cell = worksheet[f'A{total_row}']
        total_label_cell.value = "總 計 (未稅)"
        total_label_cell.font = font_total
        total_label_cell.alignment = align_center
        total_label_cell.fill = fill_total
        for col_letter in ['A', 'E', 'F', 'G']:
            worksheet[f'{col_letter}{total_row}'].border = border_thin

        # 總計金額 (F欄位 - 複價總和)
        total_formula = f'=SUM(F{START_ROW}:F{total_row - 1})'
        total_cell_value = worksheet[f'F{total_row}']
        total_cell_value.value = total_formula
        total_cell_value.number_format = '#,##0'
        total_cell_value.font = font_total
        total_cell_value.alignment = align_right
        total_cell_value.fill = fill_total

        # 總計行 F 和 G 欄的底色
        worksheet[f'F{total_row}'].fill = fill_total
        worksheet[f'G{total_row}'].fill = fill_total
        worksheet[f'G{total_row}'].border = border_thin

        # 儲存檔案
        workbook.save(file_path)

        messagebox.showinfo("匯出成功", f"報價單已成功根據模板匯出至:\n{file_path}")

    except Exception as e:

        # print(traceback.format_exc())  # ✅ 印出完整錯誤追蹤
        messagebox.showerror("匯出錯誤", f"匯出 Excel 失敗，請檢查模板檔案或格式:\n{e}")


def refresh_treeview():
    global tree, quote_list
    tree.delete(*tree.get_children())
    for i, item in enumerate(quote_list):
        tree.insert('', 'end', values=(
            f"{item['MajorCategory']} / {item['Category']}",  #  顯示「大項目 / 類別」
            item['品名'],
            item['單位'],
            item['數量'],
            f"{item['成本單價']:,.2f}",
            f"{item['單 價']:,.2f}",
            f"{item['複 價']:,.2f}",
            item['備 註']
        ))


def move_item_up():
    global quote_list, tree
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("提示", "請先選取要上移的項目。")
        return

    index = tree.index(selected[0])
    if index > 0:
        quote_list[index -
                   1], quote_list[index] = quote_list[index], quote_list[index - 1]
        refresh_treeview()
        # 自動重新選取移動後的位置
        tree.selection_set(tree.get_children()[index - 1])


def move_item_down():
    global quote_list, tree
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("提示", "請先選取要下移的項目。")
        return

    index = tree.index(selected[0])
    if index < len(quote_list) - 1:
        quote_list[index +
                   1], quote_list[index] = quote_list[index], quote_list[index + 1]
        refresh_treeview()
        # 自動重新選取移動後的位置
        tree.selection_set(tree.get_children()[index + 1])


def edit_selected_quantity():
    global quote_list, tree

    selected = tree.selection()
    if not selected:
        messagebox.showwarning("提示", "請先選取要修改的項目。")
        return

    index = tree.index(selected[0])
    item = quote_list[index]

    # 建立彈出視窗
    popup = tk.Toplevel()
    popup.title("修改數量")
    popup.geometry("300x150")
    popup.grab_set()

    tk.Label(popup, text=f"品名：{item['品名']}").pack(pady=10)
    tk.Label(popup, text="新數量：").pack()
    qty_var = tk.StringVar(value=str(item['數量']))
    qty_entry = ttk.Entry(popup, textvariable=qty_var)
    qty_entry.pack()

    def confirm():
        try:
            new_qty = float(qty_var.get())
            if new_qty <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("錯誤", "請輸入有效的數字 (> 0)")
            return

        # 更新資料
        item['數量'] = new_qty
        item['複 價'] = item['單 價'] * new_qty
        item['總成本'] = item['成本單價'] * new_qty

        refresh_treeview()
        calculate_total()
        popup.destroy()

    ttk.Button(popup, text="確認修改", command=confirm).pack(pady=10)




def setup_ui(master):
    """設置所有的 Tkinter 介面元素。"""
    global category_combobox, sheet_name_combobox, multi_select_tree, tree, total_label_var, total_cost_label_var
    global quantity_entry, remark_entry

    master.title("工程報價單快速產生器 ")
    master.geometry("1400x800")

    total_label_var = tk.StringVar(value="總報價金額: NT$ 0.00")
    total_cost_label_var = tk.StringVar(value="(總成本: NT$ 0.00)")

    # --- 頂部控制區 ---
    control_frame = ttk.Frame(master, padding="10")
    control_frame.pack(fill='x')

    # 載入按鈕
    ttk.Button(control_frame, text="載入報價資料庫 (Excel)",
               command=select_excel_file).pack(side='left', padx=5)

    # 1. 選擇大項目分類 (MAJOR_CATEGORIES)
    ttk.Label(control_frame, text="選擇大項目:").pack(side='left', padx=(20, 5))
    category_combobox = ttk.Combobox(control_frame, state='readonly', width=30)
    category_combobox.pack(side='left', padx=5)
    category_combobox.bind("<<ComboboxSelected>>",
                           update_sheet_list)  # 綁定更新第二層

    # 2. 選擇類別 (Sheet Name)
    ttk.Label(control_frame, text="選擇類別:").pack(side='left', padx=(20, 5))
    sheet_name_combobox = ttk.Combobox(
        control_frame, state='readonly', width=20)
    sheet_name_combobox.pack(side='left', padx=5)
    sheet_name_combobox.bind("<<ComboboxSelected>>",
                             update_item_list)  # 綁定更新多選列表

    # --- 輸入區 ---
    input_frame = ttk.Frame(master, padding="10")
    input_frame.pack(fill='x')

    # 數量輸入
    ttk.Label(input_frame, text="數量:").pack(side='left', padx=5)
    quantity_entry = ttk.Entry(input_frame, width=10)
    quantity_entry.insert(0, "1.0")
    quantity_entry.pack(side='left', padx=5)

    # 備註輸入
    ttk.Label(input_frame, text="備註:").pack(side='left', padx=(20, 5))
    remark_entry = ttk.Entry(input_frame, width=30)
    remark_entry.pack(side='left', padx=5)

    # 加入多選按鈕
    ttk.Button(input_frame, text="➕ 將勾選項目加入報價單", command=add_multiple_to_quote,
               style='Accent.TButton').pack(side='left', padx=(20, 5))

    # --- 多選列表區 (Treeview) ---
    select_list_frame = ttk.Frame(master, padding="10")
    select_list_frame.pack(fill='x', expand=False)

    style = ttk.Style(master)
    style.configure("Treeview", rowheight=25)

    # 設置多選 Treeview
    multi_select_tree = ttk.Treeview(select_list_frame,
                                     columns=('品名', '單位', '單價', '成本單價'),
                                     show='tree headings',
                                     height=7)

    multi_select_tree.heading('#0', text="選取", anchor=tk.CENTER)
    multi_select_tree.heading('品名', text="品名")
    multi_select_tree.heading('單位', text="單位")
    multi_select_tree.heading('單價', text="單價")
    multi_select_tree.heading('成本單價', text="成本單價")

    # 設定欄位寬度
    multi_select_tree.column('#0', width=60, anchor=tk.CENTER, stretch=tk.NO)
    multi_select_tree.column('品名', width=300, anchor=tk.W, stretch=tk.YES)
    multi_select_tree.column('單位', width=60, anchor=tk.CENTER, stretch=tk.NO)
    multi_select_tree.column('單價', width=120, anchor=tk.E, stretch=tk.NO)
    multi_select_tree.column('成本單價', width=120, anchor=tk.E, stretch=tk.NO)

    multi_select_tree.pack(side='left', fill='both', expand=True)

    # 加上捲軸
    select_scrollbar = ttk.Scrollbar(
        select_list_frame, orient=tk.VERTICAL, command=multi_select_tree.yview)
    multi_select_tree.configure(yscrollcommand=select_scrollbar.set)
    select_scrollbar.pack(side='right', fill='y')

    # 綁定點擊事件，切換勾選狀態
    multi_select_tree.bind("<Button-1>", toggle_selection)

    # --- 報價單列表區 (Treeview) ---
    ttk.Label(master, text="--- 報價單明細 ---", font=('Arial',
              10, 'bold')).pack(fill='x', pady=(10, 0))
    list_frame = ttk.Frame(master, padding="10")
    list_frame.pack(fill='x', expand=True)

    tree = ttk.Treeview(list_frame,
                        columns=('大項目', '品名', '單位', '數量',
                                 '成本單價', '單 價', '複 價', '備 註'),
                        show='headings', height=10)

    # 設定欄位標題與寬度
    tree.heading('大項目', text="大項目")
    tree.heading('大項目', text="分類")
    tree.heading('品名', text="品名")
    tree.heading('單位', text="單位")
    tree.heading('數量', text="數量")
    tree.heading('成本單價', text="成本單價")
    tree.heading('單 價', text="單 價")
    tree.heading('複 價', text="複 價")
    tree.heading('備 註', text="備 註")

    tree.column('大項目', width=100, anchor=tk.W, stretch=tk.NO)
    tree.column('品名', width=200, anchor=tk.W, stretch=tk.YES)
    tree.column('單位', width=50, anchor=tk.CENTER, stretch=tk.NO)
    tree.column('數量', width=70, anchor=tk.CENTER, stretch=tk.NO)
    tree.column('成本單價', width=100, anchor=tk.E, stretch=tk.NO)
    tree.column('單 價', width=100, anchor=tk.E, stretch=tk.NO)
    tree.column('複 價', width=120, anchor=tk.E, stretch=tk.NO)
    tree.column('備 註', width=100, anchor=tk.W, stretch=tk.YES)

    # Scrollbar
    scrollbar = ttk.Scrollbar(
        list_frame, orient=tk.VERTICAL, command=tree.yview)
    tree.configure(yscrollcommand=scrollbar.set)

    # 使用 grid 排版
    tree.grid(row=0, column=0, sticky='nsew')
    scrollbar.grid(row=0, column=1, sticky='ns')

    # 讓 Treeview 可隨視窗伸縮
    list_frame.rowconfigure(0, weight=1)
    list_frame.columnconfigure(0, weight=1)

    # 總結/操作區 (底部)
    summary_frame = ttk.Frame(master, padding="10")
    summary_frame.pack(side='bottom', fill='x')

    # 總報價金額 (左側)
    ttk.Label(summary_frame, textvariable=total_label_var, font=(
        'Arial', 14, 'bold'), foreground='blue').pack(side='left')

    # 總成本金額 (中間)
    ttk.Label(summary_frame, textvariable=total_cost_label_var, font=(
        'Arial', 12), foreground='red').pack(side='left', padx=(30, 0))

    ttk.Button(summary_frame, text="🗑️ 刪除選定項目",
               command=delete_selected_item).pack(side='left', padx=20)

    ttk.Button(summary_frame, text="⬆️ 上移",
               command=move_item_up).pack(side='left', padx=5)
    ttk.Button(summary_frame, text="⬇️ 下移",
               command=move_item_down).pack(side='left', padx=5)
    ttk.Button(summary_frame, text="✏️ 修改選定項目的數量",
               command=edit_selected_quantity).pack(side='left', padx=5)

    ttk.Button(summary_frame, text="💾 匯出報價單 (Excel)",
               command=export_quote).pack(side='right')

# ===============================================
# 步驟 6: 程式進入點 (Main Execution)
# ===============================================


if __name__ == '__main__':
    root = tk.Tk()
    style = ttk.Style()
    style.theme_use("clam")

    setup_ui(root)
    root.mainloop()
