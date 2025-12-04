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
import isodate
import random
from datetime import datetime, timedelta
import sys
from config import MINEU_TOKEN, SPEAKER_ROLES, ECB_OUTPUT_DIR

# 动态计算日期范围：当前日期到一年前
def get_default_date_range():
    """获取默认日期范围：当前日期到一年前"""
    end_date = datetime.now()
    start_date = end_date - timedelta(days=365)
    return start_date.strftime("%m/%d/%Y"), end_date.strftime("%m/%d/%Y")

# 获取默认日期范围
default_start, default_end = get_default_date_range()

# 添加Speech相关配置
# 从config.py中的SPEAKER_ROLES获取演讲者名称列表作为默认值
SPEAKER_NAME = list(SPEAKER_ROLES.keys())  # 默认使用所有演讲者
START_DATE_SP = default_start
END_DATE_SP = default_end

# 定义获取无头浏览器的函数
def get_headless_browser():
    try:
        import platform
        chrome_options = Options()
        chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--disable-notifications")
        chrome_options.add_argument("--window-size=1920,1080")
        chrome_options.page_load_strategy = "eager"

        # 降低资源占用（禁图）
        chrome_options.add_experimental_option("prefs", {
            "profile.managed_default_content_settings.images": 2
        })

        # 基于平台切换参数与二进制位置
        system = platform.system().lower()
        if "linux" in system:
            chrome_options.binary_location = "/usr/bin/google-chrome"
            chrome_options.add_argument("--no-sandbox")
            chrome_options.add_argument("--disable-dev-shm-usage")
        elif "darwin" in system:
            chrome_options.binary_location = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

        print("正在启动 Chrome ...")
        driver = webdriver.Chrome(options=chrome_options)
        driver.set_page_load_timeout(60)
        driver.implicitly_wait(20)
        print("Chrome 启动成功！")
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
                    elif state == "failed":
                        # 任务失败，跳过当前任务
                        print(f"任务 {task_id} 状态为failed，跳过处理")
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

# 统一的处理cookie
def handle_cookie_consent(driver):
    """处理Cookie同意弹窗"""
    try:
        # 等待并查找Cookie同意按钮
        cookie_selectors = [
            "#cookieConsent button",
            ".ecb-cookieConsent button", 
            "[data-cookie-accept]",
            ".cookie-accept",
            "button[class*='cookie']",
            "button[id*='cookie']",
            "#onetrust-accept-btn-handler",
            ".ot-sdk-show-settings"
        ]
        
        for selector in cookie_selectors:
            try:
                cookie_button = WebDriverWait(driver, 3).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, selector))
                )
                if cookie_button.is_displayed():
                    cookie_button.click()
                    print("已接受Cookie")
                    time.sleep(1)
                    return True
            except:
                continue
        
        # 如果上面的选择器都没找到，尝试通过文本查找
        try:
            cookie_button = WebDriverWait(driver, 2).until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Accept') or contains(text(), 'accept') or contains(text(), 'OK') or contains(text(), 'Agree')]"))
            )
            cookie_button.click()
            print("通过文本找到并接受Cookie")
            time.sleep(1)
            return True
        except:
            pass
            
        print("未找到Cookie弹窗或已处理")
        return False
        
    except Exception as e:
        print(f"处理Cookie时出错: {e}")
        return False

# speech爬取
def scrape_speech(start_date_sp=None, end_date_sp=None, speaker_names=None):
    """测试爬取欧洲央行演讲页面并选择board member"""
    url = "https://www.ecb.europa.eu/press/pubbydate/html/index.en.html?name_of_publication=Speech"
    
    # 使用传入的参数，如果没有则使用默认值
    start_date_str = start_date_sp or START_DATE_SP
    end_date_str = end_date_sp or END_DATE_SP
    speakers = speaker_names or SPEAKER_NAME
    
    print(f"开始访问演讲页面: {url}")
    print(f"演讲者设置: {speakers if speakers else '未指定演讲者'}")
    print(f"日期范围: {start_date_str} 到 {end_date_str}")
    
    # 解析日期范围
    start_date = datetime.strptime(start_date_str, "%m/%d/%Y")
    end_date = datetime.strptime(end_date_str, "%m/%d/%Y")
    
    # 获取需要勾选的年份
    years_to_select = list(range(start_date.year, end_date.year + 1))
    print(f"需要勾选的年份: {years_to_select}")
    
    # 创建输出目录和SPEECHES子文件夹
    speeches_dir = os.path.join(ECB_OUTPUT_DIR, 'SPEECHES')
    os.makedirs(speeches_dir, exist_ok=True)
    
    # 启动浏览器
    driver = get_headless_browser()
    
    try:
        # 访问页面
        driver.get(url)
        print("页面加载完成")
        
        # 处理Cookie同意弹窗
        handle_cookie_consent(driver)
        
        # 等待页面加载
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.XPATH, "//*[@id='boardmember']"))
        )
        
        # 先处理年份选择
        try:
            # 滚动到年份元素位置
            year_element = driver.find_element(By.ID, "year")
            driver.execute_script("arguments[0].scrollIntoView(true);", year_element)
            time.sleep(2)  # 增加等待时间
            
            # 点击展开年份箭头 - 使用JavaScript点击
            try:
                year_arrow = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.XPATH, "//*[@id='year']/div[1]/span[3]"))
                )
                # 使用JavaScript点击而不是直接点击
                driver.execute_script("arguments[0].click();", year_arrow)
                print("已使用JavaScript点击展开年份箭头")
                # 等待选项展开
                time.sleep(3)
                
                # 勾选指定年份
                for year in years_to_select:
                    try:
                        # 使用CSS选择器查找包含年份文本的label
                        labels = driver.find_elements(By.CSS_SELECTOR, "#year label")
                        for label in labels:
                            if str(year) in label.text:
                                driver.execute_script("arguments[0].click();", label)
                                print(f"通过label文本勾选年份 {year}")
                                break
                    except Exception as backup_error:
                        print(f"勾选年份 {year} 也失败: {backup_error}")
                                
            except Exception as e:
                print(f"点击展开年份箭头时出错: {e}")
                
        except Exception as e:
            print(f"处理年份选择时出错: {e}")
        
        # 等待3秒，然后开始处理演讲者勾选
        time.sleep(3)
        
        # 点击展开演讲者箭头 - 使用JavaScript点击
        try:
            speaker_arrow = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.XPATH, "//*[@id=\"boardmember\"]/div[1]/span[3]"))
            )
            # 使用JavaScript点击而不是直接点击
            driver.execute_script("arguments[0].click();", speaker_arrow)
            print("已使用JavaScript点击展开演讲者箭头")
            # 等待选项展开
            time.sleep(3)
            
            # 勾选指定演讲者
            for speaker in speakers:
                try:
                    # 使用CSS选择器查找包含演讲者姓名的label
                    labels = driver.find_elements(By.CSS_SELECTOR, "#boardmember label")
                    for label in labels:
                        if speaker in label.text:
                            driver.execute_script("arguments[0].click();", label)
                            print(f"通过label文本勾选演讲者 {speaker}")
                            time.sleep(0.5)  # 短暂等待确保点击生效
                            break
                except Exception as e:
                    print(f"勾选演讲者 {speaker} 时出错: {e}")
            
            #等待页面加载
            time.sleep(3)

            # 使用缓慢、随机的小幅度滚动触发懒加载
            print("开始使用缓慢随机滚动触发懒加载")
            try:
                # 记录滚动开始时间
                scroll_start_time = datetime.now()
                print(f"滚动开始时间: {scroll_start_time.strftime('%Y-%m-%d %H:%M:%S')}")
                
                # 获取初始页面高度
                last_height = driver.execute_script("return document.body.scrollHeight")
                print(f"初始页面高度: {last_height}像素")
                
                # 当前滚动位置
                current_position = 0
                
                # 用于检测页面是否到底的变量
                unchanged_count = 0
                max_unchanged = 20  # 连续20次高度不变则认为到底了
                
                # 滚动直到页面底部
                while unchanged_count < max_unchanged:
                    # 生成随机的小幅度滚动距离
                    scroll_amount = random.randint(100, 150)
                    
                    # 更新当前位置
                    current_position += scroll_amount
                    
                    # 执行滚动
                    driver.execute_script(f"window.scrollTo(0, {current_position});")
                    
                    # 随机等待时间
                    wait_time = random.uniform(0.3, 0.5)
                    time.sleep(wait_time)
                    
                    # 获取新的页面高度
                    new_height = driver.execute_script("return document.body.scrollHeight")
                    
                    # 检查页面高度是否变化
                    if new_height == last_height:
                        unchanged_count += 1
                    else:
                        unchanged_count = 0  # 重置计数器
                    
                    # 更新上一次高度
                    last_height = new_height
                
                if unchanged_count >= max_unchanged:
                    print(f"连续{max_unchanged}次滚动后页面高度未变化，认为已到达页面底部")
                
                # 记录滚动结束时间
                scroll_end_time = datetime.now()
                scroll_duration = scroll_end_time - scroll_start_time
                print(f"滚动结束时间: {scroll_end_time.strftime('%Y-%m-%d %H:%M:%d')}")
                print(f"滚动总耗时: {scroll_duration.total_seconds():.2f}秒")
                
                print("\n" + "-"*50)
                print("滚动已完成，现在开始提取符合日期范围的链接...")
                print("-"*50 + "\n")
                
                # 等待页面完全加载
                time.sleep(5)
                
                # 使用更通用的选择器查找日期元素
                dt_elements = driver.find_elements(By.CSS_SELECTOR, "dt")
                print(f"找到 {len(dt_elements)} 个日期元素")
    
                
                # 存储符合日期范围的链接（含日期）
                valid_items = []
                
                # 遍历所有dt元素
                for dt_element in dt_elements:
                    try:
                        # 获取日期文本
                        date_text = dt_element.text.strip()
                        
                        # 如果日期文本为空，跳过
                        if not date_text:
                            continue
                        
                        # 尝试解析日期
                        parsed_date = None
                        used_format = None
                        date_formats = ["%d %B %Y", "%d %b %Y", "%d/%m/%Y", "%Y-%m-%d"]
                        
                        for date_format in date_formats:
                            try:
                                parsed_date = datetime.strptime(date_text, date_format)
                                used_format = date_format
                                break
                            except ValueError:
                                continue
                        
                        # 如果无法解析日期，跳过
                        if parsed_date is None:
                            print(f"无法解析日期: {date_text}")
                            continue
                        
                        if start_date <= parsed_date <= end_date:
                            try:
                                dd_element = dt_element.find_element(By.XPATH, 'following-sibling::dd[1]')
                                links = dd_element.find_elements(By.TAG_NAME, "a")
                                for link in links:
                                    href = link.get_attribute("href")
                                    link_text = link.text.strip()
                                    if href:
                                        valid_items.append({
                                            'href': href,
                                            'date': parsed_date.strftime('%Y-%m-%d')
                                        })
                            except Exception as e:
                                print(f"查找日期 {date_text} 对应的dd元素或链接时出错: {e}")
                    except Exception as e:
                        print(f"处理日期元素时出错: {e}")
                
                # 输出找到的链接数量
                print("\n" + "-"*50)
                print(f"共找到 {len(valid_items)} 个符合日期范围的链接")
                print("-"*50)
                process_speech_links(valid_items, driver)
                
                # 返回链接列表
                return valid_items
            except Exception as e:
                print(f"使用缓慢随机滚动触发懒加载失败: {e}")
            
        except Exception as e:
            print(f"点击展开演讲者箭头时出错: {e}")

    finally:
        time.sleep(5)
        driver.quit()

# 添加处理链接的函数
def process_speech_links(links, driver):
    """处理演讲链接，提取内容并保存"""
    if not links:
        print("没有找到符合条件的链接，无需处理")
        return
    
    speeches_dir = os.path.join(ECB_OUTPUT_DIR, 'SPEECHES')
    os.makedirs(speeches_dir, exist_ok=True)
    
    # 分类（保留日期信息）
    pdf_items = []
    web_items = []
    for item in links:
        href = item['href']
        if href.lower().endswith('.pdf'):
            pdf_items.append(item)
        else:
            web_items.append(item)
    
    print(f"找到 {len(pdf_items)} 个PDF链接和 {len(web_items)} 个网页链接")
    
    # 处理网页链接
    for i, item in enumerate(web_items, 1):
        url = item['href']
        print(f"\n处理网页链接 {i}/{len(web_items)}: {url}")
        try:
            driver.get(url)
            WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            
            try:
                speaker_index = i % len(SPEAKER_NAME) if len(SPEAKER_NAME) > 0 else 0
                speaker = SPEAKER_NAME[speaker_index] if len(SPEAKER_NAME) > 0 else "Unknown_Speaker"
                title = f"{speaker}_{i}"
            except Exception as e:
                print(f"获取标题时出错: {e}")
                title = f"Unknown_Speaker_{i}"
            
            title = re.sub(r'[\\/*?:"<>|]', "_", title)[:100]
            
            # 新增：在 SPEECHES 模块下按月份分目录，并用日期前缀命名子文件夹
            year_month = item['date'][:7]
            month_dir = os.path.join(speeches_dir, year_month)
            os.makedirs(month_dir, exist_ok=True)
            folder_name = f"{item['date']}_{title}"
            speech_folder = os.path.join(month_dir, folder_name)
            os.makedirs(speech_folder, exist_ok=True)
            
            # 提取并保存内容（文件名保持不变）
            content_parts = []
            seen_texts = set()  # 用于去重
            
            # 添加元数据
            content_parts.append(f"Speaker name: {speaker}")
            content_parts.append(f"Original URL: {url}")
            content_parts.append("=" * 80)
            
            # 提取主要内容
            content_selectors = [
                ".ecb-contentParagraphs",
                ".content", 
                ".main-content", 
                "main",
                "article"
            ]
            
            main_content = None
            for selector in content_selectors:
                try:
                    main_content = driver.find_element(By.CSS_SELECTOR, selector)
                    break
                except:
                    continue
            
            if main_content:
                # 提取段落元素
                paragraphs = main_content.find_elements(By.TAG_NAME, "p")
                for p in paragraphs:
                    text = p.text.strip()
                    # 去重：检查文本是否已经存在，并且长度大于10
                    if text and len(text) > 10 and text not in seen_texts:
                        content_parts.append(text)
                        seen_texts.add(text)
            else:
                # 如果没找到主要内容区域，提取所有段落
                paragraphs = driver.find_elements(By.TAG_NAME, "p")
                for p in paragraphs:
                    text = p.text.strip()
                    if text and len(text) > 10 and text not in seen_texts:
                        content_parts.append(text)
                        seen_texts.add(text)
            
            # 合并内容
            content = "\n\n".join(content_parts)
            
            # 保存文件
            filename = f"{title}.txt"
            file_path = os.path.join(speech_folder, filename)
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write(content)
            print(f"网页内容已保存到: {file_path}")
        except Exception as e:
            print(f"处理网页链接时出错: {e}")
        if i < len(web_items):
            time.sleep(2)
    
    # 处理PDF链接
    if pdf_items:
        print(f"\n开始处理 {len(pdf_items)} 个PDF链接...")
        try:
            pdf_urls = [item['href'] for item in pdf_items]
            results = process_pdf_urls(pdf_urls)
            for i, (item, result) in enumerate(zip(pdf_items, results), 1):
                try:
                    speaker_index = i % len(SPEAKER_NAME) if len(SPEAKER_NAME) > 0 else 0
                    speaker = SPEAKER_NAME[speaker_index] if len(SPEAKER_NAME) > 0 else "Unknown_Speaker"
                    pdf_name = re.sub(r'[\\/*?:"<>|]', "_", f"{speaker}_{i}")[:100]
                    
                    # 新增：月份目录 + 日期前缀子文件夹
                    year_month = item['date'][:7]
                    month_dir = os.path.join(speeches_dir, year_month)
                    os.makedirs(month_dir, exist_ok=True)
                    folder_name = f"{item['date']}_{pdf_name}"
                    pdf_folder = os.path.join(month_dir, folder_name)
                    os.makedirs(pdf_folder, exist_ok=True)
                    
                    download_task_files([result], pdf_folder)
                    print(f"PDF处理结果已保存到: {pdf_folder}")
                except Exception as e:
                    print(f"处理PDF {item['href']} 时出错: {e}")
        except Exception as e:
            print(f"处理PDF链接时出错: {e}")
    
    print("\n所有链接处理完成！")


if __name__ == "__main__":
    links = scrape_speech()