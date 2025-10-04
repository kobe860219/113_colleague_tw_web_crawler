import pandas as pd
import numpy as np
from datetime import datetime

def load_email_data(email_file):
    """
    載入電子郵件資料檔案
    """
    try:
        df = pd.read_excel(email_file)
        print(f"載入電子郵件資料: {len(df)} 筆記錄")
        print(f"欄位: {list(df.columns)}")
        
        # 自動尋找學校和系所欄位名稱
        school_col = find_column_names(df, ['校名', '學校名稱', '學校', '大學', '學院'])
        dept_col = find_column_names(df, ['系名', '學系名稱', '學系', '系所', '科系'])
        email_col = find_column_names(df, ['電子郵件', '電子郵件地址', 'email', 'Email'])
        
        if not school_col or not dept_col or not email_col:
            print(f"無法找到對應的欄位名稱")
            print(f"學校欄位候選: {[col for col in df.columns if any(name in str(col) for name in ['學校', '校', '大學', '學院'])]}")
            print(f"系所欄位候選: {[col for col in df.columns if any(name in str(col) for name in ['學系', '系', '科系', '所'])]}")
            print(f"電子郵件欄位候選: {[col for col in df.columns if any(name in str(col) for name in ['電子郵件', 'email', 'Email'])]}")
            return None
        
        print(f"使用欄位: 學校={school_col}, 系所={dept_col}, 電子郵件={email_col}")
        
        # 重新命名欄位以便後續處理
        df = df.rename(columns={
            school_col: '校名',
            dept_col: '系名', 
            email_col: '電子郵件'
        })
        
        return df
    except Exception as e:
        print(f"載入 {email_file} 時發生錯誤: {e}")
        return None

def find_column_names(df, possible_names):
    """
    自動尋找對應的欄位名稱
    """
    for possible_name in possible_names:
        for col in df.columns:
            if possible_name in str(col):
                return col
    return None

def process_competition_file(file_path, email_df, competition_name):
    """
    處理競賽檔案，新增電子郵件欄位
    """
    try:
        # 載入競賽檔案
        df = pd.read_excel(file_path)
        print(f"\n處理 {competition_name}: {len(df)} 筆記錄")
        print(f"原始欄位: {list(df.columns)}")
        
        # 自動尋找學校和系所欄位名稱
        school_col = find_column_names(df, ['學校名稱', '校名', '學校', '大學', '學院'])
        dept_col = find_column_names(df, ['學系名稱', '系名', '學系', '系所', '科系'])
        
        if not school_col or not dept_col:
            print(f"無法找到對應的欄位名稱")
            print(f"學校欄位候選: {[col for col in df.columns if any(name in str(col) for name in ['學校', '校', '大學', '學院'])]}")
            print(f"系所欄位候選: {[col for col in df.columns if any(name in str(col) for name in ['學系', '系', '科系', '所'])]}")
            return None, None
        
        print(f"使用欄位: 學校={school_col}, 系所={dept_col}")
        
        # 建立電子郵件對照字典
        email_dict = {}
        for _, row in email_df.iterrows():
            school = str(row['校名']).strip()
            dept = str(row['系名']).strip()
            email = str(row['電子郵件']).strip()
            
            # 建立複合鍵 (校名 + 系名)
            key = f"{school}_{dept}"
            if key not in email_dict:
                email_dict[key] = []
            if email and email != 'nan':
                email_dict[key].append(email)
        
        # 新增電子郵件欄位
        df['電子郵件'] = ''
        
        # 根據校名和系名匹配電子郵件
        matched_count = 0
        for idx, row in df.iterrows():
            school = str(row.get(school_col, '')).strip()
            dept = str(row.get(dept_col, '')).strip()
            
            # 嘗試不同的匹配方式
            key_variations = [
                f"{school}_{dept}",
                f"{school}_{dept.replace('系', '')}",
                f"{school}_{dept.replace('所', '')}",
                f"{school}_{dept.replace('學系', '')}",
                f"{school}_{dept.replace('學科', '')}",
            ]
            
            matched_emails = []
            for key in key_variations:
                if key in email_dict:
                    matched_emails.extend(email_dict[key])
                    break
            
            if matched_emails:
                # 去除重複並用分號分隔
                unique_emails = list(set(matched_emails))
                df.at[idx, '電子郵件'] = '; '.join(unique_emails)
                matched_count += 1
        
        print(f"成功匹配 {matched_count} 筆記錄")
        
        # 儲存結果
        output_file = f"{competition_name}_含電子郵件_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        df.to_excel(output_file, index=False, engine='openpyxl')
        print(f"結果已儲存至: {output_file}")
        
        return df, output_file
        
    except Exception as e:
        print(f"處理 {file_path} 時發生錯誤: {e}")
        return None, None

def analyze_matching_results(email_df, competition_df, competition_name):
    """
    分析匹配結果
    """
    print(f"\n=== {competition_name} 匹配分析 ===")
    
    # 統計有電子郵件的記錄
    has_email = competition_df[competition_df['電子郵件'] != '']
    print(f"有電子郵件的記錄: {len(has_email)} / {len(competition_df)} ({len(has_email)/len(competition_df)*100:.1f}%)")
    
    # 統計沒有匹配到的記錄
    no_email = competition_df[competition_df['電子郵件'] == '']
    if len(no_email) > 0:
        print(f"未匹配到的記錄: {len(no_email)}")
        print("未匹配的校系組合:")
        for _, row in no_email.head(10).iterrows():
            print(f"  - {row.get('學校名稱', 'N/A')} - {row.get('學系名稱', 'N/A')}")
        if len(no_email) > 10:
            print(f"  ... 還有 {len(no_email) - 10} 筆記錄")

def create_unified_email_database(email_df):
    """
    建立統一的電子郵件資料庫
    """
    email_db = {}
    
    for _, row in email_df.iterrows():
        school = str(row['校名']).strip()
        dept = str(row['系名']).strip()
        email = str(row['電子郵件']).strip()
        
        # 建立複合鍵
        key = f"{school}_{dept}"
        
        if key not in email_db:
            email_db[key] = []
        
        if email and email != 'nan' and email != '':
            email_db[key].append(email)
    
    return email_db

def process_competition_file_unified(file_path, email_db, competition_name):
    """
    使用統一電子郵件資料庫處理競賽檔案
    """
    try:
        # 載入競賽檔案
        df = pd.read_excel(file_path)
        print(f"\n處理 {competition_name}: {len(df)} 筆記錄")
        print(f"原始欄位: {list(df.columns)}")
        
        # 自動尋找學校和系所欄位名稱
        school_col = find_column_names(df, ['學校名稱', '校名', '學校', '大學', '學院'])
        dept_col = find_column_names(df, ['學系名稱', '系名', '學系', '系所', '科系'])
        
        if not school_col or not dept_col:
            print(f"無法找到對應的欄位名稱")
            print(f"學校欄位候選: {[col for col in df.columns if any(name in str(col) for name in ['學校', '校', '大學', '學院'])]}")
            print(f"系所欄位候選: {[col for col in df.columns if any(name in str(col) for name in ['學系', '系', '科系', '所'])]}")
            return None, None
        
        print(f"使用欄位: 學校={school_col}, 系所={dept_col}")
        
        # 新增電子郵件欄位
        df['電子郵件'] = ''
        
        # 根據校名和系名匹配電子郵件
        matched_count = 0
        for idx, row in df.iterrows():
            school = str(row.get(school_col, '')).strip()
            dept = str(row.get(dept_col, '')).strip()
            
            # 嘗試不同的匹配方式
            key_variations = [
                f"{school}_{dept}",
                f"{school}_{dept.replace('系', '')}",
                f"{school}_{dept.replace('所', '')}",
                f"{school}_{dept.replace('學系', '')}",
                f"{school}_{dept.replace('學科', '')}",
            ]
            
            matched_emails = []
            for key in key_variations:
                if key in email_db:
                    matched_emails.extend(email_db[key])
                    break
            
            if matched_emails:
                # 去除重複並用分號分隔
                unique_emails = list(set(matched_emails))
                df.at[idx, '電子郵件'] = '; '.join(unique_emails)
                matched_count += 1
        
        print(f"成功匹配 {matched_count} 筆記錄")
        
        # 儲存結果
        output_file = f"{competition_name}_含電子郵件_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        df.to_excel(output_file, index=False, engine='openpyxl')
        print(f"結果已儲存至: {output_file}")
        
        return df, output_file
        
    except Exception as e:
        print(f"處理 {file_path} 時發生錯誤: {e}")
        return None, None

def main():
    """
    主程式
    """
    print("=== 電子郵件匹配處理程式 ===")
    
    # 檔案路徑
    email_file = "系所電子郵件_20250923_002726.xlsx"
    competition_files = [
        ("2025電資盃認列學系.xlsx", "2025電資盃"),
        ("2026中化盃認列校系.xlsx", "2026中化盃")
    ]
    
    # 載入電子郵件資料
    email_df = load_email_data(email_file)
    if email_df is None:
        return
    
    # 顯示電子郵件資料統計
    print(f"\n電子郵件資料統計:")
    print(f"總記錄數: {len(email_df)}")
    print(f"不重複校名: {email_df['校名'].nunique()}")
    print(f"不重複系名: {email_df['系名'].nunique()}")
    print(f"有效電子郵件: {len(email_df[email_df['電子郵件'] != ''])}")
    
    # 建立統一電子郵件資料庫
    email_db = create_unified_email_database(email_df)
    print(f"建立電子郵件資料庫: {len(email_db)} 個校系組合")
    
    # 處理每個競賽檔案
    results = {}
    for file_path, competition_name in competition_files:
        print(f"\n{'='*50}")
        print(f"處理 {competition_name}")
        print(f"{'='*50}")
        
        competition_df, output_file = process_competition_file_unified(file_path, email_db, competition_name)
        
        if competition_df is not None:
            results[competition_name] = competition_df
            analyze_matching_results(email_df, competition_df, competition_name)
    
    # 總結
    print(f"\n{'='*50}")
    print("處理完成總結")
    print(f"{'='*50}")
    for name, df in results.items():
        matched = len(df[df['電子郵件'] != ''])
        total = len(df)
        print(f"{name}: {matched}/{total} ({matched/total*100:.1f}%) 匹配成功")

if __name__ == "__main__":
    main()
