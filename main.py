import requests
import json
from bs4 import BeautifulSoup
import urllib3
import re
import time
from urllib.parse import urljoin
import pandas as pd
from datetime import datetime

URL_TO_CRAWL = "https://udb.moe.edu.tw/ulist/search"
PAYLOAD = {"Mode":"","Area":[],"BuildType":[],"InstitutionType":[],"UniversityName":"","CollegeName":"","ISCEDId":["0321","0322","0329","0611","0612","0613","0619","0713","0714","0715","0716","0719"],"DepartmentName":"","AcademicDegree":[]}
HEADERS = {
  'Content-Type': 'application/json',
  'Cookie': 'Path=/'
}

# 電子郵件正則表達式
EMAIL_PATTERN = re.compile(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b')

def extract_emails_from_page(url):
    """
    從指定URL的頁面中提取電子郵件地址和校名
    返回 (emails, school_name) 的元組
    """
    try:
        # 如果是相對URL，轉換為絕對URL
        if url.startswith('/'):
            full_url = urljoin("https://udb.moe.edu.tw", url)
        else:
            full_url = url
            
        print(f"正在爬取: {full_url}")
        
        response = requests.get(full_url, verify=False, timeout=10)
        response.raise_for_status()
        
        # 從HTML中提取所有文字
        soup = BeautifulSoup(response.text, "html.parser")
        text_content = soup.get_text()
        
        # 使用正則表達式找到所有電子郵件
        emails = EMAIL_PATTERN.findall(text_content)
        
        # 過濾和清理電子郵件
        valid_emails = []
        excluded_emails = ['heipuser@yuntech.edu.tw']  # 排除的電子郵件列表
        
        for email in emails:
            email = email.lower().strip()
            # 過濾掉一些明顯無效的郵件和指定的排除郵件
            if (email and 
                not email.startswith('example') and 
                not email.startswith('test') and
                email not in excluded_emails and
                '@' in email and
                '.' in email.split('@')[1]):
                valid_emails.append(email)
        
        # 嘗試提取校名
        school_name = extract_school_name(soup)
        
        return list(set(valid_emails)), school_name  # 去除重複
        
    except Exception as e:
        print(f"爬取 {url} 時發生錯誤: {e}")
        return [], ""

def extract_school_name(soup):
    """
    從頁面中提取校名
    """
    try:
        # 嘗試從頁面標題或特定元素中提取校名
        title = soup.find('title')
        if title:
            title_text = title.get_text().strip()
            # 通常校名會在標題的前半部分
            if '大學' in title_text or '學院' in title_text or '科技大學' in title_text:
                # 提取到第一個包含大學/學院/科技大學的詞組
                parts = title_text.split()
                for part in parts:
                    if '大學' in part or '學院' in part or '科技大學' in part:
                        return part
        
        # 嘗試從頁面內容中尋找校名
        # 尋找包含"大學"、"學院"、"科技大學"的文字
        school_pattern = re.compile(r'[\u4e00-\u9fff]+(?:大學|學院|科技大學)')
        text_content = soup.get_text()
        matches = school_pattern.findall(text_content)
        
        if matches:
            # 返回第一個找到的校名
            return matches[0]
            
        return ""
        
    except Exception as e:
        print(f"提取校名時發生錯誤: {e}")
        return ""

def main():
    # Disable SSL warnings for this specific case
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    
    try:
        # Disable SSL verification for this problematic domain
        response = requests.request("POST", URL_TO_CRAWL, headers=HEADERS, data=json.dumps(PAYLOAD), verify=False)
        response.raise_for_status()  # Raise an exception for bad status codes
        html = response.text
        soup = BeautifulSoup(html, "html.parser")
    except requests.exceptions.RequestException as e:
        print(f"Error making request: {e}")
        return

    # 找出所有 <a>，其 href 包含 "/ulist/Department?"
    mappings = {}
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if "/ulist/Department?" in href:
            title = a.get_text(strip=True)
            mappings[href] = title

    print(f"找到 {len(mappings)} 個系所")
    
    # 收集所有資料
    all_emails = set()
    excel_data = []
    
    for i, (url, title) in enumerate(mappings.items(), 1):
        print(f"\n處理第 {i}/{len(mappings)} 個系所: {title}")
        
        # 爬取該系所的電子郵件和校名
        emails, school_name = extract_emails_from_page(url)
        
        if emails:
            all_emails.update(emails)
            print(f"  校名: {school_name}")
            print(f"  找到 {len(emails)} 個電子郵件: {', '.join(emails)}")
            
            # 為每個電子郵件建立一筆記錄
            for email in emails:
                excel_data.append({
                    '校名': school_name,
                    '系名': title,
                    '電子郵件': email
                })
        else:
            print(f"  未找到電子郵件")
            # 即使沒有電子郵件，也記錄系所資訊
            excel_data.append({
                '校名': school_name,
                '系名': title,
                '電子郵件': ''
            })
        
        # 在請求之間加入延遲，避免對伺服器造成負擔
        if i < len(mappings):
            time.sleep(1)
    
    # 建立 DataFrame 並匯出到 Excel
    df = pd.DataFrame(excel_data)
    
    # 產生檔案名稱（包含時間戳記）
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"系所電子郵件_{timestamp}.xlsx"
    
    # 匯出到 Excel
    df.to_excel(filename, index=False, engine='openpyxl')
    
    # 輸出結果
    print(f"\n=== 爬蟲結果 ===")
    print(f"總共找到 {len(all_emails)} 個不重複的電子郵件")
    print(f"總共處理 {len(excel_data)} 筆記錄")
    print(f"結果已匯出至: {filename}")
    
    print(f"\n=== 各系所電子郵件統計 ===")
    dept_stats = df.groupby('系名')['電子郵件'].apply(lambda x: len([email for email in x if email])).to_dict()
    for dept, count in sorted(dept_stats.items(), key=lambda x: x[1], reverse=True):
        if count > 0:
            print(f"{dept}: {count} 個電子郵件")
    
    print(f"\n=== 前10筆記錄預覽 ===")
    print(df.head(10).to_string(index=False))

if __name__ == "__main__":
    main()
