from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
from datetime import datetime, timedelta
import time
import os
import requests
import zipfile
import re
from datetime import datetime, timedelta
from config import MINEU_TOKEN, JCB_OUTPUT_DIR

# 动态计算日期范围：当前日期到一年前
def get_default_date_range():
    """获取默认日期范围：当前日期到一年前"""
    end_date = datetime.now()
    start_date = end_date - timedelta(days=365)
    return start_date.strftime("%m/%d/%Y"), end_date.strftime("%m/%d/%Y")

# 获取默认日期范围
default_start, default_end = get_default_date_range()

# 可配置变量
START_DATE_HOEAP = default_start
END_DATE_HOEAP = default_end

START_DATE_CGMMO = default_start
END_DATE_CGMMO = default_end

# 定义获取无头浏览器的函数
def get_headless_browser():
    try:
        chrome_options = Options()
        chrome_options.add_argument("--headless")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--window-size=1920,1080")
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--disable-dev-shm-usage")
        chrome_options.add_argument("--disable-web-security")
        chrome_options.add_argument("--disable-features=VizDisplayCompositor")
        chrome_options.add_argument("--disable-extensions")
        chrome_options.add_argument("--disable-plugins")
        chrome_options.add_argument("--disable-images")
        chrome_options.add_argument("--disable-background-timer-throttling")
        chrome_options.add_argument("--disable-backgrounding-occluded-windows")
        chrome_options.add_argument("--disable-renderer-backgrounding")
        chrome_options.add_argument("--disable-features=TranslateUI")
        chrome_options.add_argument("--disable-ipc-flooding-protection")
        chrome_options.add_argument("--remote-debugging-port=9222")
        
        # 使用Selenium Manager自动管理ChromeDriver
        print("正在启动浏览器...")
        
        driver = webdriver.Chrome(options=chrome_options)
        print("Chrome浏览器启动成功")
        return driver
        
    except Exception as e:
        print(f"启动Chrome浏览器失败: {str(e)}")
        raise e

# 新增获取参考日期的函数
def get_reference_dates(end_date_hoeap):
    """
    从 https://www.boj.or.jp/en/mopo/outlook/index.htm 获取参考日期列表
    筛选条件：
    1. 日期范围在 01/01/2023 到 END_DATE_HOEAP 之间
    2. 对应的链接包含 '.pdf' 和 'Bank's View'
    """
    reference_dates = []
    
    # 设置参考日期的筛选范围
    ref_start_date = datetime.strptime("01/01/2023", "%m/%d/%Y")
    ref_end_date = datetime.strptime(end_date_hoeap, "%m/%d/%Y") if end_date_hoeap else datetime(2100, 12, 31)
    
    driver = get_headless_browser()
    
    try:
        print("正在获取参考日期列表...")
        driver.get("https://www.boj.or.jp/en/mopo/outlook/index.htm")
        
        # 等待页面加载
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        
        # 查找所有的表格行
        rows = driver.find_elements(By.XPATH, "//tbody/tr")
        
        for row in rows:
            try:
                # 获取日期单元格
                date_cell = row.find_element(By.XPATH, "./td[1]")
                date_text = date_cell.text.strip()
                
                # 尝试解析日期
                try:
                    # 处理日期格式
                    date_text = date_text.replace("&nbsp;", " ").replace("  ", " ")
                    date_text = date_text.replace("Sept", "Sep")
                    
                    if ". " in date_text:
                        parts = date_text.split('. ')
                        month_abbr = parts[0]
                        rest = '. '.join(parts[1:])
                        date_text = f"{month_abbr} {rest}"
                        row_date = datetime.strptime(date_text, "%b %d, %Y")
                    else:
                        row_date = datetime.strptime(date_text, "%B %d, %Y")
                except Exception as e:
                    print(f"无法解析参考日期 '{date_text}': {str(e)}")
                    continue
                
                # 检查日期是否在参考范围内
                if ref_start_date <= row_date <= ref_end_date:
                    # 检查是否有符合条件的链接
                    try:
                        # 查找包含PDF和Bank's View的链接
                        links = row.find_elements(By.XPATH, ".//a[contains(@href, '.pdf') and contains(text(), \"Bank's View\")]")
                        
                        if links:
                            # 提取PDF链接信息
                            pdf_links = []
                            for link in links:
                                href = link.get_attribute('href')
                                link_text = link.text.strip()
                                pdf_links.append({
                                    'href': href,
                                    'text': link_text
                                })
                            
                            reference_dates.append({
                                'date': row_date,
                                'date_text': date_text,
                                'original_date_text': date_cell.text.strip(),
                                'pdf_links': pdf_links  # 新增PDF链接信息
                            })
                            print(f"找到参考日期: {date_text}，包含 {len(pdf_links)} 个PDF链接")
                    except Exception as e:
                        print(f"检查链接时出错: {str(e)}")
                        continue
            
            except Exception as e:
                print(f"处理参考日期行时出错: {str(e)}")
                continue
        
        print(f"总共找到 {len(reference_dates)} 个参考日期")
        return reference_dates
        
    except Exception as e:
        print(f"获取参考日期时发生错误: {str(e)}")
        return []
    finally:
        driver.quit()

# 修改后的查找匹配的参考日期函数
def find_matching_reference_date(target_date, reference_dates):
    """
    在参考日期列表中查找比目标日期早40天以内的最近日期
    """
    target_datetime = target_date
    best_match = None
    
    for ref_date_info in reference_dates:
        ref_date = ref_date_info['date']
        
        # 检查参考日期是否比目标日期早，且在40天范围内
        if ref_date <= target_datetime:
            days_diff = (target_datetime - ref_date).days
            if days_diff <= 40:  # 40天内
                if best_match is None or ref_date > best_match['date']:
                    best_match = ref_date_info
    
    return best_match

# 定义PDF处理函数
def process_pdf_urls(pdf_urls):

    results = []
    url = 'https://mineru.net/api/v4/extract/task'
    header = {
        'Content-Type': 'application/json',
        "Authorization": "Bearer " + MINEU_TOKEN
    }
    
    for pdf_url in pdf_urls:
        data = {
            'url': pdf_url,
            'is_ocr': True,
            'enable_formula': True,
            'enable_table': True,
            'language': 'auto'
        }
        try:
            res = requests.post(url, headers=header, json=data)
            if res.status_code == 200:
                results.append(res.json()["data"])
            else:
                print(f"处理 {pdf_url} 时发生错误: {res.status_code}")
        except Exception as e:
            print(f"处理 {pdf_url} 时发生错误: {str(e)}")
    
    return results

# 定义下载mineru结果函数
def download_task_files(results, save_dir):

    # 创建保存目录
    os.makedirs(save_dir, exist_ok=True)
    
    for result in results:
        try:
            task_id = result.get('task_id')
            if not task_id:
                print("未找到task_id, 跳过")
                continue
                
            # 构建状态检查URL
            status_url = f'https://mineru.net/api/v4/extract/task/{task_id}'
            header = {
                'Content-Type': 'application/json',
                "Authorization": "Bearer " + MINEU_TOKEN
            }
            
            while True:
                # 检查任务状态
                res = requests.get(status_url, headers=header)
                if res.status_code == 200:
                    response_data = res.json()
                    data = response_data.get("data", {})
                    state = data.get("state")
                    print(f"任务 {task_id} 状态: {state}")
                    
                    if state == "done":
                        # 下载文件
                        download_url = data.get("full_zip_url")
                        if download_url:
                            response = requests.get(download_url)
                            if response.status_code == 200:
                                # 保存zip文件
                                zip_path = os.path.join(save_dir, f'{task_id}.zip')
                                with open(zip_path, 'wb') as f:
                                    f.write(response.content)
                                
                                try:
                                    with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                                        # 直接解压所有文件到目标目录
                                        zip_ref.extractall(save_dir)
                                        
                                        # 删除zip文件
                                        os.remove(zip_path)
                                except Exception as e:
                                    print(f"解压或处理文件时出错: {str(e)}")
                                
                                break
                            else:
                                print(f"下载失败: {download_url}, 状态码: {response.status_code}")
                                break
                        else:
                            print(f"未找到下载链接: {task_id}")
                            break
                    else:
                        # 任务未完成，等待5秒后重试
                        print(f"任务未完成, 等待5秒后重试: {task_id}")
                        time.sleep(5)
                else:
                    print(f"获取任务状态失败: {status_url}, 状态码: {res.status_code}")
                    break
                
        except Exception as e:
            print(f"处理任务 {task_id} 时发生错误: {str(e)}")

# 新增处理特殊日期PDF的函数
def process_special_day_pdfs(reference_dates, max_original_date, hoeap_dir):
    """
    处理参考日期中大于原始日期最大值的特殊日期PDF
    """
    special_pdfs = []
    
    for ref_date_info in reference_dates:
        ref_date = ref_date_info['date']
        
        # 检查参考日期是否大于原始日期的最大值
        if ref_date > max_original_date:
            pdf_links = ref_date_info.get('pdf_links', [])
            if pdf_links:
                print(f"找到特殊日期: {ref_date_info['date_text']}，大于原始日期最大值")
                
                # 提取PDF URL
                pdf_urls = [link['href'] for link in pdf_links]
                
                # 处理PDF
                if pdf_urls:
                    print(f"开始处理特殊日期PDF: {pdf_urls}")
                    results = process_pdf_urls(pdf_urls)
                    
                    if results:
                        # 年月目录：YYYY-MM/Special Day
                        ym = ref_date.strftime('%Y-%m')
                        special_dir = os.path.join(hoeap_dir, ym, 'Special Day')
                        os.makedirs(special_dir, exist_ok=True)
                        download_task_files(results, special_dir)
                        # 日期前缀命名
                        date_prefix = ref_date.strftime('%Y-%m-%d')
                        txt_file_path = os.path.join(special_dir, f"{date_prefix}_Special Day.txt")
                        with open(txt_file_path, 'w', encoding='utf-8') as f:
                            f.write(f"Date: {ref_date_info['date_text']}\n\n")
                            f.write("Special Day - PDF content processed from OEAP reference date\n")
                            f.write(f"PDF Links: {', '.join(pdf_urls)}\n")
                        
                        print(f"特殊日期PDF已保存到: {special_dir}")
                        
                        special_pdfs.append({
                            'date': ref_date_info['date_text'],
                            'pdf_urls': pdf_urls,
                            'save_dir': special_dir
                        })
    
    return special_pdfs

# 修改crawl_highlights函数
def crawl_highlights(START_DATE_HOEAP, END_DATE_HOEAP):
    # 获取参考日期列表，传递END_DATE_HOEAP参数
    reference_dates = get_reference_dates(END_DATE_HOEAP)
    
    # 将日期字符串转换为datetime对象，用于比较
    start_date = datetime.strptime(START_DATE_HOEAP, "%m/%d/%Y") if START_DATE_HOEAP else datetime(1900, 1, 1)
    end_date = datetime.strptime(END_DATE_HOEAP, "%m/%d/%Y") if END_DATE_HOEAP else datetime(2100, 12, 31)
    
    # 创建HOEAP文件夹
    hoeap_dir = os.path.join(JCB_OUTPUT_DIR, 'HOEAP')
    os.makedirs(hoeap_dir, exist_ok=True)
    print(f"已创建HOEAP文件夹: {hoeap_dir}")
    
    # 初始化浏览器
    driver = get_headless_browser()
    
    try:
        # 打开亮点页面
        driver.get("https://www.boj.or.jp/en/mopo/outlook/highlight/index.htm")
        
        # 等待页面加载
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        
        # 查找所有的表格行
        rows = driver.find_elements(By.XPATH, "//tbody/tr")
        
        # 用于存储找到的亮点信息和符合条件的原始日期
        highlights_info = []
        original_dates = []  # 只存储符合日期范围的亮点的原始日期
        
        for row in rows:
            try:
                # 获取日期单元格
                date_cell = row.find_element(By.XPATH, "./td[1]")
                date_text = date_cell.text.strip()
                
                # 尝试解析日期
                try:
                    # 处理日期格式，例如 "May&nbsp;&nbsp;19,&nbsp;2025" 或 "Nov. 15, 2024"
                    date_text = date_text.replace("&nbsp;", " ").replace("  ", " ")
                    
                    # 处理特殊的月份缩写
                    date_text = date_text.replace("Sept", "Sep")
                    
                    # 处理缩写月份带点号的情况
                    if ". " in date_text:  # 如 "Nov. 15, 2024"
                        # 移除月份缩写中的点号
                        parts = date_text.split('. ')
                        month_abbr = parts[0]
                        rest = '. '.join(parts[1:])
                        date_text = f"{month_abbr} {rest}"
                        row_date = datetime.strptime(date_text, "%b %d, %Y")
                    else:  # 处理完整月份名称的情况
                        row_date = datetime.strptime(date_text, "%B %d, %Y")
                        
                except Exception as e:
                    print(f"无法解析日期 '{date_text}': {str(e)}")
                    continue
                
                # 检查日期是否在指定范围内
                if start_date <= row_date <= end_date:
                    # 只有符合日期范围的亮点才添加到原始日期列表
                    original_dates.append(row_date)
                    
                    # 获取链接单元格
                    link_cell = row.find_element(By.XPATH, "./td[2]")
                    link = link_cell.find_element(By.TAG_NAME, "a")
                    
                    # 获取链接文本和URL
                    link_text = link.text.strip()
                    link_href = link.get_attribute("href")
                    
                    print(f"找到符合日期范围的亮点: {link_text}, 日期: {date_text}")
                    
                    # 查找匹配的参考日期
                    matching_ref_date = find_matching_reference_date(row_date, reference_dates)
                    
                    # 保存当前窗口句柄
                    current_window = driver.current_window_handle
                    
                    try:
                        # 在新标签页中打开链接
                        driver.execute_script(f"window.open('{link_href}', '_blank');")
                        driver.switch_to.window(driver.window_handles[-1])
                        
                        # 等待页面加载
                        WebDriverWait(driver, 10).until(
                            EC.presence_of_element_located((By.TAG_NAME, "body"))
                        )
                        
                        # 获取标题
                        title_element = driver.find_element(By.XPATH, "//main[@id='contents']/h1")
                        title_text = title_element.text.strip()
                        
                        # 获取页面内容
                        content_element = driver.find_element(By.XPATH, "//main[@id='contents']")
                        content_text = content_element.text.strip()
                        
                        # 统一子文件夹命名为 YYYY-MM-DD_HOEAP
                        date_prefix = row_date.strftime('%Y-%m-%d')
                        folder_name = f"{date_prefix}_HOEAP"
                        folder_name = ''.join(c for c in folder_name if c.isalnum() or c in ' -_()[]{}.,;')
                        # 年月目录：YYYY-MM
                        ym = row_date.strftime('%Y-%m')
                        subfolder_path = os.path.join(hoeap_dir, ym, folder_name)
                        os.makedirs(subfolder_path, exist_ok=True)
                        # 日期前缀命名（文件保持原逻辑）
                        file_name = f"{date_prefix}_{folder_name}.txt"
                        file_path = os.path.join(subfolder_path, file_name)
                        
                        # 写入内容到文本文件
                        with open(file_path, 'w', encoding='utf-8') as f:
                            # 在第一行添加日期信息
                            if matching_ref_date:
                                f.write(f"Date: {matching_ref_date['date_text']}\n\n")
                                print(f"使用匹配的参考日期: {matching_ref_date['date_text']} (原始日期: {date_text})")
                            else:
                                f.write(f"Date: {date_text}\n\n")
                                print(f"未找到匹配的参考日期，使用原始日期: {date_text}")
                            
                            f.write(content_text)
                        
                        print(f"已保存亮点内容到: {file_path}")
                        
                        # 添加到亮点信息列表
                        highlights_info.append({
                            'title': title_text,
                            'date': date_text,
                            'reference_date': matching_ref_date['date_text'] if matching_ref_date else None,
                            'url': link_href,
                            'file_path': file_path
                        })
                        
                    except Exception as e:
                        print(f"处理亮点页面时出错: {str(e)}")
                    finally:
                        # 关闭新标签页并返回原窗口
                        if len(driver.window_handles) > 1:
                            driver.close()
                        driver.switch_to.window(current_window)
                        
                        # 添加延时避免请求过快
                        time.sleep(2)
            
            except Exception as e:
                print(f"处理表格行时出错: {str(e)}")
                continue
        
        # 处理特殊日期PDF（参考日期大于原始日期最大值的情况）
        if original_dates:
            max_original_date = max(original_dates)
            print(f"符合条件的亮点中原始日期最大值: {max_original_date.strftime('%B %d, %Y')}")
            
            special_pdfs = process_special_day_pdfs(reference_dates, max_original_date, hoeap_dir)
            if special_pdfs:
                print(f"处理了 {len(special_pdfs)} 个特殊日期PDF")
        
        print(f"\n总共找到并处理了 {len(highlights_info)} 个经济活动和价格展望亮点")
        return highlights_info
        
    except Exception as e:
        print(f"爬取经济活动和价格展望亮点时发生错误: {str(e)}")
    finally:
        driver.quit()

# 定义爬取货币市场操作指南变更的函数
def crawl_CGMMO(START_DATE_CGMMO, END_DATE_CGMMO):
    # 将日期字符串转换为datetime对象，用于比较
    start_date = datetime.strptime(START_DATE_CGMMO, "%m/%d/%Y") if START_DATE_CGMMO else datetime(1900, 1, 1)
    end_date = datetime.strptime(END_DATE_CGMMO, "%m/%d/%Y") if END_DATE_CGMMO else datetime(2100, 12, 31)
    
    # 确定年份范围
    start_year = start_date.year
    end_year = end_date.year
    years_to_check = range(start_year, end_year + 1)
    
    # 创建CGMMO文件夹
    cgmmo_dir = os.path.join(JCB_OUTPUT_DIR, 'CGMMO')
    os.makedirs(cgmmo_dir, exist_ok=True)
    print(f"已创建CGMMO文件夹: {cgmmo_dir}")
    
    # 初始化浏览器
    driver = get_headless_browser()
    
    try:
        # 用于存储找到的CGMMO信息
        cgmmo_info = []
        
        # 遍历年份
        for year in years_to_check:
            # 构建年份页面URL
            year_url = f"https://www.boj.or.jp/en/mopo/mpmdeci/state_{year}/index.htm"
            print(f"正在访问年份页面: {year_url}")
            
            try:
                # 打开年份页面
                driver.get(year_url)
                
                # 等待页面加载
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                
                # 查找所有的表格行
                rows = driver.find_elements(By.XPATH, "//tbody/tr")
                
                for row in rows:
                    try:
                        # 获取日期单元格
                        date_cell = row.find_element(By.XPATH, "./td[1]")
                        date_text = date_cell.text.strip()
                        
                        # 尝试解析日期
                        try:
                            # 处理日期格式，例如 "Dec.&nbsp;19,&nbsp;2024"
                            date_text = date_text.replace("&nbsp;", " ").replace("  ", " ")
                            
                            # 处理特殊的月份缩写
                            date_text = date_text.replace("Sept", "Sep")
                            
                            # 处理缩写月份带点号的情况
                            if ". " in date_text:  # 如 "Dec. 19, 2024"
                                # 移除月份缩写中的点号
                                parts = date_text.split('. ')
                                month_abbr = parts[0]
                                rest = '. '.join(parts[1:])
                                date_text = f"{month_abbr} {rest}"
                                row_date = datetime.strptime(date_text, "%b %d, %Y")
                            else:  # 处理完整月份名称的情况
                                row_date = datetime.strptime(date_text, "%B %d, %Y")
                        except Exception as e:
                            print(f"无法解析日期 '{date_text}': {str(e)}")
                            continue
                        
                        # 检查日期是否在指定范围内
                        if start_date <= row_date <= end_date:
                            # 获取链接单元格
                            link_cell = row.find_element(By.XPATH, "./td[2]")
                            links = link_cell.find_elements(By.TAG_NAME, "a")
                            
                            # 查找包含"Change in the Guideline for Money Market Operations"的链接
                            cgmmo_link = None
                            for link in links:
                                link_text = link.text.strip()
                                if "Change in the Guideline for Money Market Operations" in link_text:
                                    cgmmo_link = link
                                    break
                            
                            if cgmmo_link:
                                link_href = cgmmo_link.get_attribute("href")
                                print(f"找到符合条件的CGMMO链接: {link_href}, 日期: {date_text}")
                                
                                # 统一子文件夹命名为 YYYY-MM-DD_CGMMO
                                folder_name = f"{row_date.strftime('%Y-%m-%d')}_CGMMO"
                                folder_name = ''.join(c for c in folder_name if c.isalnum() or c in ' -_()[]{}.,;')
                                # 年月目录：YYYY-MM
                                ym = row_date.strftime('%Y-%m')
                                subfolder_path = os.path.join(cgmmo_dir, ym, folder_name)
                                os.makedirs(subfolder_path, exist_ok=True)
                                if link_href.lower().endswith('.pdf'):
                                    print(f"检测到PDF链接: {link_href}")
                                    
                                    # 使用process_pdf_urls处理PDF链接
                                    pdf_results = process_pdf_urls([link_href])
                                    
                                    if pdf_results:
                                        # 使用download_task_files下载处理结果
                                        download_task_files(pdf_results, subfolder_path)
                                        
                                        # 将子文件夹中的.md文件内容写入同名txt文件
                                        for file_name in os.listdir(subfolder_path):
                                            if file_name.endswith('.md'):
                                                md_file_path = os.path.join(subfolder_path, file_name)
                                                date_prefix = row_date.strftime('%Y-%m-%d')
                                                txt_file_name = f"{date_prefix}_{folder_name}.txt"
                                                txt_file_path = os.path.join(subfolder_path, txt_file_name)
                                                
                                                # 读取.md文件内容并写入txt文件
                                                try:
                                                    with open(md_file_path, 'r', encoding='utf-8') as md_file:
                                                        md_content = md_file.read()
                                                    
                                                    with open(txt_file_path, 'w', encoding='utf-8') as txt_file:
                                                        txt_file.write(f"Date: {date_text}\n\n")
                                                        txt_file.write(md_content)
                                                    
                                                    print(f"已将.md文件内容写入: {txt_file_path}")
                                                except Exception as e:
                                                    print(f"处理.md文件时出错: {str(e)}")
                                        
                                        # 添加到CGMMO信息列表
                                        cgmmo_info.append({
                                            'date': date_text,
                                            'url': link_href,
                                            'file_path': subfolder_path,
                                            'type': 'pdf'
                                        })
                                        
                                        print(f"已处理PDF文件并保存到: {subfolder_path}")
                                else:
                                    # HTML处理分支保持不变（仍使用同一子文件夹）
                                    current_window = driver.current_window_handle
                                    
                                    try:
                                        # 在新标签页中打开链接
                                        driver.execute_script(f"window.open('{link_href}', '_blank');")
                                        driver.switch_to.window(driver.window_handles[-1])
                                        
                                        # 等待页面加载
                                        WebDriverWait(driver, 10).until(
                                            EC.presence_of_element_located((By.TAG_NAME, "body"))
                                        )
                                        
                                        # 获取页面内容
                                        content_element = driver.find_element(By.XPATH, "//main[@id='contents']")
                                        content_text = content_element.text.strip()
                                        
                                        # 创建文本文件
                                        file_name = f"{folder_name}.txt"
                                        file_path = os.path.join(subfolder_path, file_name)
                                        
                                        # 写入内容到文本文件
                                        with open(file_path, 'w', encoding='utf-8') as f:
                                            # 在第一行添加日期信息
                                            f.write(f"Date: {date_text}\n\n")
                                            f.write(content_text)
                                        
                                        print(f"已保存CGMMO内容到: {file_path}")
                                        
                                        # 添加到CGMMO信息列表
                                        cgmmo_info.append({
                                            'date': date_text,
                                            'url': link_href,
                                            'file_path': file_path,
                                            'type': 'html'
                                        })
                                        
                                    except Exception as e:
                                        print(f"处理CGMMO页面时出错: {str(e)}")
                                    finally:
                                        # 关闭新标签页并返回原窗口
                                        if len(driver.window_handles) > 1:
                                            driver.close()
                                        driver.switch_to.window(current_window)
                                
                                # 添加延时避免请求过快
                                time.sleep(2)
                    
                    except Exception as e:
                        print(f"处理表格行时出错: {str(e)}")
                        continue
            
            except Exception as e:
                print(f"访问年份页面 {year_url} 时出错: {str(e)}")
                continue
        
        print(f"\n总共找到并处理了 {len(cgmmo_info)} 个货币市场操作指南变更文档")
        return cgmmo_info
        
    except Exception as e:
        print(f"爬取货币市场操作指南变更时发生错误: {str(e)}")
    finally:
        driver.quit()

# 在主程序执行部分添加对新函数的调用
if __name__ == "__main__":
    crawl_highlights(START_DATE_HOEAP, END_DATE_HOEAP)
    crawl_CGMMO(START_DATE_CGMMO, END_DATE_CGMMO)