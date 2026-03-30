import os
import pandas as pd
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

# --- 【ロジック層】データの抽出 ---
def fetch_file_info(input_folder):
    """
    指定されたフォルダからファイル情報を取得し、辞書のリストで返す
    """
    file_data = []
    items = os.listdir(input_folder)
    
    for filename in items:
        # 一時ファイル・隠しファイルを除外
        if filename.startswith('~$') or filename.startswith('.'):
            continue
            
        filepath = os.path.join(input_folder, filename)
        
        if os.path.isfile(filepath):
            # 最終更新日時を取得してフォーマット
            mtime = os.path.getmtime(filepath)
            date_str = datetime.fromtimestamp(mtime).strftime('%Y-%m-%d %H:%M:%S')
            
            file_data.append({
                "ファイル名": filename,
                "最終更新日時": date_str,
                "フルパス": filepath
            })
    return file_data

# --- 【出力層】エクセルへの書き出し ---
def export_to_excel(data_list, output_folder):
    """
    取得したリストデータをExcelファイルとして保存し、保存先のパスを返す
    """
    if not data_list:
        return None

    df = pd.DataFrame(data_list)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_filename = f"ファイル更新計画一覧_{timestamp}.xlsx"
    output_path = os.path.join(output_folder, output_filename)
    
    # 書き出し実行
    df.to_excel(output_path, index=False)
    return output_path

# --- 【UI層】ユーザー操作と橋渡し ---
def handle_execution():
    """
    ボタン押下時のイベントハンドラ。各関数を呼び出す司令塔。
    """
    # 1. フォルダ選択
    src = filedialog.askdirectory(title="調査対象フォルダを選択")
    if not src: return
    
    dst = filedialog.askdirectory(title="Excel保存先を選択")
    if not dst: return

    try:
        # 2. データ抽出 (fetch)
        results = fetch_file_info(src)
        
        if not results:
            messagebox.showwarning("通知", "対象ファイルが見つかりませんでした。")
            return

        # 3. データ出力 (export)
        final_path = export_to_excel(results, dst)
        
        # 4. 完了通知
        messagebox.showinfo("完了", f"Excelを作成しました：\n{final_path}")

    except Exception as e:
        messagebox.showerror("エラー", f"予期せぬエラーが発生しました:\n{str(e)}")

# --- GUI初期設定 ---
if __name__ == "__main__":
    root = tk.Tk()
    root.title("ファイル管理ツール v1.2")
    root.geometry("350x150")
    
    tk.Label(root, text="フォルダ内の更新日時をExcelに出力します").pack(pady=20)
    tk.Button(root, text="実行する", command=handle_execution, width=20).pack()
    
    root.mainloop()