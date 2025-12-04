from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
from datetime import datetime
import time
import os
import requests
import zipfile
import re
from urllib.parse import urljoin, urlparse
from datetime import datetime, timedelta
import sys
import os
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
START_DATE_OEAP = default_start
END_DATE_OEAP = default_end

DATE_SOMPM = default_end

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

# 定义爬取经济展望和价格稳定分析(OEAP)的函数
def crawl_OEAP(START_DATE_OEAP, END_DATE_OEAP):
    
    print(f"开始爬取OEAP PDF文档，日期范围: {START_DATE_OEAP} 到 {END_DATE_OEAP}")
    
    # 将日期字符串转换为datetime对象，用于比较
    start_date = datetime.strptime(START_DATE_OEAP, "%m/%d/%Y") if START_DATE_OEAP else datetime(1900, 1, 1)
    end_date = datetime.strptime(END_DATE_OEAP, "%m/%d/%Y") if END_DATE_OEAP else datetime(2100, 12, 31)
    
    # 创建OEAP文件夹
    oeap_dir = os.path.join(JCB_OUTPUT_DIR, 'OEAP')
    os.makedirs(oeap_dir, exist_ok=True)
    print(f"已创建OEAP文件夹: {oeap_dir}")
    
    # 初始化浏览器
    driver = get_headless_browser()
    
    try:
        # 打开经济展望页面
        driver.get("https://www.boj.or.jp/en/mopo/outlook/index.htm")
        print("已打开经济展望页面")
        
        # 等待页面加载
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        
        # 查找所有的表格行
        rows = driver.find_elements(By.XPATH, "//tbody/tr")
        
        # 用于存储找到的PDF信息
        pdf_info = []
        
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
                    cutoff_date = datetime(2008, 4, 30)
                    if row_date < cutoff_date:
                        # 补充1：对于早于2008年4月30日的日期，直接提取PDF链接
                        try:
                            pdf_links = row.find_elements(By.XPATH, ".//a[contains(@href, '.pdf')]")
                            for link in pdf_links:
                                pdf_href = link.get_attribute("href")
                                link_text = link.text.strip()
                                print(f"找到早期PDF文档: {link_text}, 日期: {date_text}")
                                
                                # 提取标题信息（去掉PDF相关信息）
                                title = link_text.split('[PDF')[0].strip()
                                if title.endswith('&nbsp;'):
                                    title = title[:-6].strip()
                                if not title:  # 如果没有标题，使用日期作为标题
                                    title = f"Document {date_text}"
                                
                                pdf_info.append({
                                    'title': title,
                                    'date': date_text,
                                    'date_iso': row_date.strftime('%Y-%m-%d'),
                                    'url': pdf_href,
                                    'type': 'pdf'
                                })
                        except Exception as e:
                            print(f"查找早期PDF链接时出错: {str(e)}")
                            continue
                    else:
                        # 原有逻辑：查找包含"Bank's View"的PDF链接
                        try:
                            links = row.find_elements(By.XPATH, ".//a[contains(@href, '.pdf') or contains(@href, '.htm')]")
                            for link in links:
                                link_text = link.text.strip()
                                if "Bank's View" in link_text:
                                    link_href = link.get_attribute("href")
                                    
                                    # 检查是否为HTM链接
                                    if link_href.endswith('.htm'):
                                        print(f"找到HTM链接: {link_text}, 日期: {date_text}")
                                        print(f"正在访问HTM页面: {link_href}")
                                        
                                        # 在新标签页中打开HTM链接
                                        driver.execute_script("window.open(arguments[0]);", link_href)
                                        driver.switch_to.window(driver.window_handles[-1])
                                        
                                        try:
                                            # 等待页面加载
                                            WebDriverWait(driver, 10).until(
                                                EC.presence_of_element_located((By.TAG_NAME, "main"))
                                            )
                                            
                                            # 在main contents中查找PDF链接
                                            main_content = driver.find_element(By.TAG_NAME, "main")
                                            pdf_links = main_content.find_elements(By.XPATH, ".//a[contains(@href, '.pdf')]")
                                            
                                            for pdf_link in pdf_links:
                                                pdf_link_text = pdf_link.text.strip()
                                                if "PDF Version" in pdf_link_text or "PDF" in pdf_link_text:
                                                    pdf_href = pdf_link.get_attribute("href")
                                                    print(f"在HTM页面中找到PDF链接: {pdf_link_text}")
                                                    
                                                    # 提取标题信息
                                                    title = link_text.split('[PDF')[0].strip()
                                                    if title.endswith('&nbsp;'):
                                                        title = title[:-6].strip()
                                                    
                                                    pdf_info.append({
                                                        'title': title,
                                                        'date': date_text,
                                                        'date_iso': row_date.strftime('%Y-%m-%d'),
                                                        'url': pdf_href,
                                                        'type': 'pdf'
                                                    })
                                                    break
                                            
                                        except Exception as e:
                                            print(f"处理HTM页面时出错: {str(e)}")
                                        finally:
                                            # 关闭当前标签页并切换回原页面
                                            driver.close()
                                            driver.switch_to.window(driver.window_handles[0])
                                    
                                    elif link_href.endswith('.pdf'):
                                        # 原有的PDF处理逻辑
                                        pdf_href = link_href
                                        print(f"找到符合条件的Bank's View PDF: {link_text}, 日期: {date_text}")
                                        
                                        # 提取标题信息（去掉PDF相关信息）
                                        title = link_text.split('[PDF')[0].strip()
                                        if title.endswith('&nbsp;'):
                                            title = title[:-6].strip()
                                        
                                        pdf_info.append({
                                            'title': title,
                                            'date': date_text,
                                            'date_iso': row_date.strftime('%Y-%m-%d'),
                                            'url': pdf_href,
                                            'type': 'pdf'
                                        })
                                    
                                    break
                        except Exception as e:
                            print(f"查找PDF链接时出错: {str(e)}")
                            continue
            
            except Exception as e:
                print(f"处理表格行时出错: {str(e)}")
                continue
        
        print(f"\n总共找到 {len(pdf_info)} 个PDF文档")
        
        # 直接下载PDF文件到子文件夹
        if pdf_info:
            print("开始下载PDF文档...")
            for pdf_data in pdf_info:
                try:
                    # 统一子文件夹命名为 YYYY-MM-DD_OEAP
                    date_iso = pdf_data.get('date_iso') or ''
                    folder_name = f"{date_iso}_OEAP" if date_iso else "unknown-date_OEAP"
                    folder_name = ''.join(c for c in folder_name if c.isalnum() or c in ' -_()[]{}.,;')
                    ym = date_iso[:7] if len(date_iso) >= 7 else 'unknown'
                    subfolder_path = os.path.join(oeap_dir, ym, folder_name)
                    os.makedirs(subfolder_path, exist_ok=True)
                    # 下载PDF并按 日期_文件名 命名
                    pdf_url = pdf_data['url']
                    if not pdf_url.startswith('http'):
                        pdf_url = urljoin('https://www.boj.or.jp', pdf_url)
                    parsed_url = urlparse(pdf_url)
                    original_name = os.path.basename(parsed_url.path)
                    date_prefix = pdf_data.get('date_iso') or 'unknown-date'
                    pdf_filename = f"{date_prefix}_{original_name}"
                    pdf_filepath = os.path.join(subfolder_path, pdf_filename)
                    
                    # 下载PDF文件
                    print(f"正在下载: {pdf_url}")
                    response = requests.get(pdf_url, timeout=30)
                    response.raise_for_status()
                    
                    with open(pdf_filepath, 'wb') as f:
                        f.write(response.content)
                    
                    print(f"已下载PDF到: {pdf_filepath}")
                    
                except Exception as e:
                    print(f"下载PDF {pdf_data['title']} 时出错: {str(e)}")
                    continue
        
        print(f"\n总共处理了 {len(pdf_info)} 个PDF文档")
        return pdf_info
        
    except Exception as e:
        print(f"爬取OEAP PDF时发生错误: {str(e)}")
    finally:
        driver.quit()

# 定义爬取SOMPM的函数
def crawl_SOMPM(target_date):
    
    print(f"开始爬取SOMPM文档，目标日期: {DATE_SOMPM}")
    
    # 将日期字符串转换为datetime对象
    target_date = datetime.strptime(DATE_SOMPM, "%m/%d/%Y")
    year = target_date.year
    
    # 创建SOMPM文件夹
    sompm_dir = os.path.join(JCB_OUTPUT_DIR, 'SOMPM')
    os.makedirs(sompm_dir, exist_ok=True)
    print(f"已创建SOMPM文件夹: {sompm_dir}")
    
    # 初始化浏览器
    driver = get_headless_browser()
    
    try:
        # 构建年份对应的URL
        opinion_url = f"https://www.boj.or.jp/en/mopo/mpmsche_minu/opinion_{year}/index.htm"
        print(f"正在访问: {opinion_url}")
        
        driver.get(opinion_url)
        
        # 等待页面加载
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        
        # 在crawl_SOMPM函数中，替换日期处理部分
        # 查找所有的td元素，包含日期信息 - 更精确的选择器
        date_cells = driver.find_elements(By.XPATH, "//td[contains(text(), ',') and contains(text(), '20')]")
        
        # 用于存储符合条件的日期信息
        valid_dates = []
        
        for cell in date_cells:
            try:
                date_text = cell.text.strip()
                
                # 跳过空字符串
                if not date_text:
                    continue
                    
                # 更全面的HTML实体和空格处理
                date_text_clean = date_text.replace("\u00a0", " ")
                date_text_clean = date_text_clean.replace("&nbsp;", " ")
                date_text_clean = re.sub(r'\s+', ' ', date_text_clean)
                date_text_clean = date_text_clean.strip()
                
                # 跳过处理后仍为空的字符串
                if not date_text_clean:
                    continue
                
                # 处理月份缩写
                if ". " in date_text_clean:
                    parts = date_text_clean.split(". ")
                    month_abbr = parts[0]
                    if month_abbr == "Sept":
                        month_abbr = "Sep"
                    rest = ". ".join(parts[1:])
                    date_text_clean = f"{month_abbr} {rest}"
                    cell_date = datetime.strptime(date_text_clean, "%b %d, %Y")
                else:
                    cell_date = datetime.strptime(date_text_clean, "%B %d, %Y")
                
                # 检查是否早于目标日期
                if cell_date < target_date:
                    valid_dates.append({
                        'date': cell_date,
                        'date_text': date_text,
                        'cell': cell
                    })
                    print(f"找到有效日期: {date_text_clean} -> {cell_date.strftime('%Y-%m-%d')}")
                    
            except Exception as e:
                print(f"解析日期 '{cell.text}' 时出错: {str(e)}")
                continue
        
        # 按日期排序，取最近的两个
        valid_dates.sort(key=lambda x: x['date'], reverse=True)
        target_dates = valid_dates[:2]
        
        print(f"找到 {len(target_dates)} 个符合条件的日期")
        
        pdf_urls_with_dates = []  # 用于存储PDF链接和对应的日期
        
        for date_info in target_dates:
            try:
                cell = date_info['cell']
                date_text = date_info['date_text']
                cell_date = date_info['date']
                date_for_filename = cell_date.strftime('%Y-%m-%d')
                
                # 查找同一行的a元素
                row = cell.find_element(By.XPATH, "./parent::tr")
                links = row.find_elements(By.XPATH, ".//a[@href]")
                
                for link in links:
                    href = link.get_attribute("href")
                    link_text = link.text.strip()
                    if href:
                        if href.endswith('.pdf'):
                            # PDF链接处理
                            print(f"找到PDF链接: {link_text}")
                            if not href.startswith('http'):
                                href = urljoin('https://www.boj.or.jp', href)
                            pdf_urls_with_dates.append({
                                'url': href,
                                'date': date_for_filename
                            })
                            
                        elif href.endswith('.htm'):
                            # 年月目录：YYYY-MM
                            folder_name = f"{date_for_filename}_SOMPM"
                            ym = date_for_filename[:7]
                            subfolder_path = os.path.join(sompm_dir, ym, folder_name)
                            os.makedirs(subfolder_path, exist_ok=True)
                            
                            # 访问网页并爬取内容
                            if not href.startswith('http'):
                                href = urljoin('https://www.boj.or.jp', href)
                            
                            # 在新标签页中打开链接
                            driver.execute_script("window.open(arguments[0]);", href)
                            driver.switch_to.window(driver.window_handles[-1])
                            
                            try:
                                # 等待页面加载
                                WebDriverWait(driver, 10).until(
                                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                                )
                                
                                # 获取页面内容
                                page_content = driver.find_element(By.TAG_NAME, "body").text
                                
                                # 保存为txt文件 - 使用SOMPM + 日期
                                txt_filename = f"{date_for_filename}_SOMPM.txt"
                                txt_filepath = os.path.join(subfolder_path, txt_filename)
                                with open(txt_filepath, 'w', encoding='utf-8') as f:
                                    f.write(page_content)
                                print(f"已保存网页内容到: {txt_filepath}")
                            except Exception as e:
                                print(f"处理网页内容时出错: {str(e)}")
                            finally:
                                # 关闭当前标签页并切换回原页面
                                driver.close()
                                driver.switch_to.window(driver.window_handles[0])
                        
            except Exception as e:
                print(f"处理日期 {date_text} 时出错: {str(e)}")
                continue
        
        # 处理PDF链接
        if pdf_urls_with_dates:
            print(f"开始处理 {len(pdf_urls_with_dates)} 个PDF文件...")
            
            # 提取URL列表用于处理
            pdf_urls = [item['url'] for item in pdf_urls_with_dates]
            
            # 使用现有的PDF处理函数
            results = process_pdf_urls(pdf_urls)
            
            if results:
                # 为每个PDF创建临时目录进行处理
                for i, result in enumerate(results):
                    try:
                        # 获取对应的日期
                        date_for_filename = pdf_urls_with_dates[i]['date']
                        
                        # 创建临时目录
                        temp_dir = os.path.join(sompm_dir, f"temp_pdf_{i}")
                        os.makedirs(temp_dir, exist_ok=True)
                        
                        # 下载和处理PDF
                        download_task_files([result], temp_dir)
                        
                        # 查找.md文件并转换为txt
                        for root, dirs, files in os.walk(temp_dir):
                            for file in files:
                                if file.endswith('.md'):
                                    md_path = os.path.join(root, file)
                                    with open(md_path, 'r', encoding='utf-8') as f:
                                        content = f.read()
                                    # 统一子文件夹命名为 YYYY-MM-DD_SOMPM
                                    ym = date_for_filename[:7]
                                    pdf_folder_name = f"{date_for_filename}_SOMPM"
                                    final_subfolder = os.path.join(sompm_dir, ym, pdf_folder_name)
                                    os.makedirs(final_subfolder, exist_ok=True)
                                    # 保存为txt文件 - 使用SOMPM + 日期
                                    txt_filename = f"{date_for_filename}_SOMPM.txt"
                                    txt_filepath = os.path.join(final_subfolder, txt_filename)
                                    with open(txt_filepath, 'w', encoding='utf-8') as f:
                                        f.write(content)
                                    print(f"已保存PDF内容到: {txt_filepath}")
                        
                        # 清理临时目录
                        import shutil
                        shutil.rmtree(temp_dir, ignore_errors=True)
                        
                    except Exception as e:
                        print(f"处理PDF结果时出错: {str(e)}")
                        continue
        
        print(f"\nSOMPM爬取完成，结果保存在: {sompm_dir}")
        
    except Exception as e:
        print(f"爬取SOMPM时发生错误: {str(e)}")
    finally:
        driver.quit()

# 在主程序执行部分添加对新函数的调用
if __name__ == "__main__":
    #crawl_OEAP(START_DATE_OEAP, END_DATE_OEAP)
    crawl_SOMPM(DATE_SOMPM)
