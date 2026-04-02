# -*- coding: utf-8 -*-

import re
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd
from lxml import html as lxml_html
from lxml.etree import _Element


EXCLUDED_CLASSES = {"authRefData", "report"}
GENERIC_TITLES = {
    "item 7.01", "item 8.01", "other events", "regulation fd disclosure",
    "signatures", "cover"
}


def normalize_text(text: str) -> str:
    if text is None:
        return ""
    text = text.replace("\xa0"," ")
    text = re.sub(r'\s+', ' ', text.strip()) 
    return text


def clean_xml_text(value):
    if pd.isna(value):
        return ""
    
    text = str(value)
    text = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", text)
    text = text.replace("\r"," ").replace("\n"," ").replace("\t"," ")
    text = text.replace("\xa0"," ")
    text = re.sub(r'\s+', ' ', text.strip())
    return text[:32767]  # Excel cell limit


def clean_dataframe_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    cleaned = df.copy()
    cleaned.columns = [clean_xml_text(c)[:255] for c in cleaned.columns]
    cleaned = cleaned.apply(lambda col: col.apply(clean_xml_text))
    return cleaned


def normalize_title_for_display(title: str, index_num: int) -> str:
    title = normalize_text(title)
    title = "".join(ch for ch in title if ord(ch) >= 32)
    title = re.sub(r'\s+', ' ', title).strip()
    title = title.strip("'")
        
    if not title:
        title = f"table_{index_num}"

    return title[:255]


def read_html_file(html_path: Path) -> tuple[str, str]:
    encodings = ['utf-8', 'cp932', 'shift_jis', 'utf-8-sig']
    last_error = None

    for enc in encodings:
        try:
            with open(html_path, 'r', encoding=enc, errors='ignore') as f:
                return f.read(), enc
        except UnicodeDecodeError as e:
            last_error = e

    raise RuntimeError(f"HTMLの読み込みに失敗しました。\n{html_path}\n{last_error}")


def remove_hidden_and_noise_blocks(html_text: str) -> str:
    patterns = [
        r'<div[^>]*style="[^"]*display\s*:\s*none[^"]*"[^>]*>.*?</div>',
        r'<table[^>]*class="[^"]*bauthRefData\b[^"]*"[^>]*">.*?</table>',
        r'<table[^>]*class="[^"]*breport\b[^"]*"[^>]*">.*?</table>',
        r'<script\b[^>]*>.*?</script>',
        r'style\b[^>]*>.*?</style>'
    ]

    cleaned = html_text
    for pattern in patterns:
        cleaned = re.sub(pattern, '', cleaned, flags=re.DOTALL | re.IGNORECASE)

    return cleaned


def remove_xml_declaration(text: str) -> str:
    return re.sub(r'^\s*<\?xml[^>]*\?>', '', text, flags=re.IGNORECASE)


def elements_has_excluded_class(element: _Element) -> bool:
    class_attr = element.get("class", "")
    classes = set(class_attr.split()) if class_attr else set()
    return bool(classes & EXCLUDED_CLASSES)


def is_hidden_element(elem: _Element) -> bool:
    current = elem
    while current is not None:
        style = current.get("style", "")
        if style and "display:none" in style.replace(
            " ", "").lower():
            return True
        current = current.getparent()
    return False


def extract_cell_text(cell: _Element) -> str:
    text = "".join(cell.itertext())
    return normalize_text(text)


def parse_table_element(table_elem: _Element) -> pd.DataFrame:
    rows = []
    tr_list = table_elem.xpath(".//tr")

    for tr in tr_list:
        cell_elems = tr.xpath(".//th|.//td")
        if not cell_elems:
            cell_elems = tr.xpath(".//th|.//td")

        row = []
        for cell in cell_elems:
            text = extract_cell_text(cell)

            colspan = cell.get("colspan", "1")
            try:
                colspan = int(colspan)
            except Exception:
                colspan = 1

            row.append(text)
            for _ in range(colspan - 1):
                row.append("")

        if any(c.strip() for c in row):
            rows.append(row)
        
        if not rows:
            return pd.DataFrame()
        
        max_len = max(len(r) for r in rows)
        rows = [r + [""] * (max_len - len(r)) for r in rows]
        df = pd.DataFrame(rows)

        if len(df) >= 2:
            header = [normalize_text(str(x)) for x in df.iloc[0].tolist()]
            if any(header):
                body = df.iloc[1:].reset_index(drop=True)
                used = {}
                cols = []
                for i, h in enumerate(header):
                    name = h if h else f"column_{i+1}"
                    if name in used:
                        used[name] += 1
                        name = f"{name}_{used[name]}"
                    else:
                        used[name] = 1
                    cols.append(name)  
                body.columns = cols
                return body
            
        return df
    

def is_valid_dataframe(df: pd.DataFrame) -> bool:
    if df.empty:
        return False
    if df.shape[0] < 1 or df.shape[1] < 2:
        return False
    
    values = df.astype(str).fillna("").values.flatten()
    non_empty = [v.strip() for v in values if v.strip()]
    if len(non_empty) <  3:
        return False
    
    total_text = " ".join(non_empty)
    if len(total_text) < 10:
        return False
    
    return True


def is_good_heading_text(text: str) -> bool:
    if not text:
        return False
    
    low = text.lower().strip()
    if low in GENERIC_TITLES:
        return False    
    if len(text) < 3 or len(text) > 100:
        return False
    if text.count(" ") > 14:
        return False
    return True


def get_element_text(elem: _Element) -> str:
    return normalize_text("".join(elem.itertext()))


def infer_table_title(table_elem: _Element, df: pd.DataFrame, index_num: int) -> str:
    candidates = []
    current = table_elem
    steps = 0

    while steps < 12:
        prev = current.getprevious()
        if prev is None:
            parent = current.getparent()
            if parent is None or parent.tag == "body":
                break
            current = parent
            continue
        
        current = prev
        steps += 1

        if current.tag in ("script", "style", "table"):
            continue

        text = get_element_text(current)
        if not text:
            continue

        style = (current.get("style", "") or "").lower()
        score = 0

        if "font-weight:700" in style or "font-weight:bold" in style:
            score += 3
        if "font-style:italic" in style:
            score += 2
        if "text-align:center" in style:
            score += 1

        if is_good_heading_text(text):
            candidates.append((score, text))
        
    candidates.sort(key=lambda x: (-x[0],len(x[1])))

    if candidates:
        best = candidates[0][1]
        if best.lower().startswith("item ") and len(candidates) > 1:
            return normalize_title_for_display(candidates[1][1], index_num)
        return normalize_title_for_display(best, index_num)
    
    cols = [str(c).strip() for c in df.columns if str(c).strip()]
    if cols:
        return normalize_title_for_display(" /".join(cols[:3]), index_num)
    
    return normalize_title_for_display(f"Table_{index_num}", index_num)


def extract_target_tables_fast(html_path: Path, progress_callback=None):
    html_text, used_encoding = read_html_file(html_path)

    if progress_callback:
        progress_callback(5, 100, "不要ブロック除去中...")
    
    html_text = remove_hidden_and_noise_blocks(html_text)
    html_text = remove_xml_declaration(html_text)

    if progress_callback:
        progress_callback(10, 100, "HTML解析中...")

    root = lxml_html.fromstring(html_text)

    table_elements = root.xpath("//table")
    total = len(table_elements)

    if total == 0:
        raise RuntimeError("tableタグが見つかりませんでした。")
    
    selected = []

    for i, table_elem in enumerate(table_elements, start=1):
        if progress_callback:
            progress_callback(
                10 + int(i / total * 50),
                100,
                f"table解析中... ({i}/{total})"
            )

        if elements_has_excluded_class(table_elem):
            continue

        if is_hidden_element(table_elem):
            continue
        
        text_preview = get_element_text(table_elem).lower()
        if "definition" in text_preview and "details" in text_preview:
            continue
        if "namespace prefix" in text_preview:
            continue
        if "javascript" in text_preview:
            continue

        df = parse_table_element(table_elem)

        if not is_valid_dataframe(df):
            continue

        title = infer_table_title(table_elem, df, len(selected) + 1)

        selected.append({
            title, 
            df
        })

    if not selected:
        raise RuntimeError("有効な表を抽出できませんでした。")
    
    return selected, used_encoding


def html_to_excel_fast(html_path: str, output_excel_path: str, progress_callback=None):
    html_path = Path(html_path)
    output_excel_path = Path(output_excel_path)

    tables, used_encoding = extract_target_tables_fast(
        html_path, 
        progress_callback=progress_callback
    )

    processed_tables = []
    total = len(tables)

    for i, item in enumerate(tables, start=1):
        if progress_callback:
            progress_callback(
                65 + int(i / total * 15),
                100,
                f"表整形中... ({i}/{total})"
            )

        df = item["df"].dropna(how="all").copy()
        df = df.loc[:, ~df.isna().all()]

        if not df.empty:
            df = clean_dataframe_for_excel(df)
            processed_tables.append({
                "title": clean_xml_text(item["title"]),
                "df": df
            })

        with pd.ExcelWriter(output_excel_path, engine='openpyxl') as writer:
            if not processed_tables:
                pd.DataFrame(["No calid tables found"]).to_excel(
                    writer,
                    sheet_name="Result",
                    index=False,
                    header=False
                )
            else:
                index_rows = []

                for i, item in enumerate(processed_tables, start=1):
                    if progress_callback:
                        progress_callback(
                            80 + int(i / total * 20),
                            100,
                            f"Excel書込中... ({i}/{len(processed_tables)})"
                        )

                    sheet_name = f"T{i:03d}"
                    print(f"[DEBUG] sheet_name={repr(sheet_name)}")

                    index_rows.append({
                        "Sheet": sheet_name,
                        "Title": item["title"]
                    })

                    title_df = pd.DataFrame([["Title", item["title"]]])
                    title_df = clean_dataframe_for_excel(title_df)

                    title_df.to_excel(
                        writer,
                        sheet_name=sheet_name,
                        index=False,
                        header=False
                    )

                    item["df"].to_excel(
                        writer,
                        sheet_name=sheet_name,
                        index=False,
                        startrow=2
                    )

                index_df = pd.DataFrame(index_rows)
                index_df = clean_dataframe_for_excel(index_df)
                index_df.to_excel(writer, sheet_name="Index", index=False)

        if progress_callback:
            progress_callback(100, 100, "完了！")

        return len(processed_tables), used_encoding
    

def update_progress(value, maximum, message):
    def _update():
        progress_bar['maximum'] = maximum
        progress_bar['value'] = value
        progress_label.cofig(TabError)
    root.after(100, _update)


def select_input():
    file_path = filedialog.askopenfilename(
        title="HTMLファイルを選択",
        filetypes=[("HTML files", "*.html;*.htm"), ("All files", "*.*")]
    )
    if file_path:
        input_entry.delete(0, tk.END)
        input_entry.insert(0, file_path)

        default_output = str(Path(file_path).with_suffix(".xlsx"))
        output_entry.delete(0, tk.END)
        output_entry.insert(0, default_output) 


def select_output():
    file_path = filedialog.asksaveasfilename(
        title="保存先Excelファイルを選択",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
    )
    if file_path:
        output_entry.delete(0, tk.END)
        output_entry.insert(0, file_path)


def reset_form():
    input_entry.delete(0, tk.END)
    output_entry.delete(0, tk.END)
    progress_bar['value'] = 0
    progress_label.config(text="待機中")


def enable_run_button():
    run_button.config(state="normal")


def on_success(message):
    messagebox.showinfo("完了", message)
    reset_form()
    enable_run_button()


def on_error(message):
    messagebox.showerror("エラー", message)
    enable_run_button()


def conversion_worker(html_path, output_path):
    try:
        count, enc = html_to_excel_fast(
            html_path,
            output_path,
            progress_callback=update_progress
        )
        msg = (
            f"変換が完了しました！\n"
            f"表数: {count}\n"
            f"文字コード: {enc}\n"
            f"出力: {output_path}"
        )
        root.after(0, on_success(msg))
    except Exception as e:
        root.after(0, on_error(str(e)))


def run_conversion():
    html_path = input_entry.get().strip()
    output_path = output_entry.get().strip()

    if not html_path:
        messagebox.showwarning("警告", "入力HTMLファイルを選択してください。")
        return
    
    if not output_path:
        messagebox.showwarning("警告", "出力先Excelファイルを選択してください。")
        return

    run_button.config(state="disabled")
    progress_bar['value'] = 0
    progress_label.config(text="変換開始...")

    thread = threading.Thread(
        target=conversion_worker,
        args=(html_path, output_path),
        daemon=True
    )
    thread.start()


root = tk.Tk()
root.title("HTML to Excel Converter")
root.geometry("760x240")

tk.Label(root, text="入力HTML:").grid(row=0, column=0, padx=10, pady=10, sticky="e")
input_entry = tk.Entry(root, width=75)
input_entry.grid(row=0, column=1, padx=5, pady=10)
tk.Button(root, text="参照...", command=select_input).grid(row=0, column=2, padx=10, pady=10)

tk.Label(root, text="出力Excel:").grid(row=1, column=0, padx=10, pady=10, sticky="e")
output_entry = tk.Entry(root, width=75)
output_entry.grid(row=1, column=1, padx=5, pady=10)
tk.Button(root, text="参照...", command=select_output).grid(row=1, column=2, padx=10, pady=10)

run_button = tk.Button(root, text="変換開始", command=run_conversion, width=20)
run_button.grid(row=2, column=1, pady=10)

progress_bar = ttk.Progressbar(root, orient="horizontal", length=540, mode="determinate")
progress_bar.grid(row=3, column=0, columnspan=3, padx=20, pady=10)

progress_label = tk.Label(root, text="待機中")
progress_label.grid(row=4, column=0, columnspan=3, pady=5)

root.mainloop()