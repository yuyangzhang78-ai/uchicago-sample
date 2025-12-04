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
import random
import platform
from urllib.parse import urljoin, urlparse
import isodate
from config import ECB_OUTPUT_DIR


# 动态计算日期范围：当前日期到一年前
def get_default_date_range():
    """获取默认日期范围：当前日期到一年前"""
    end_date = datetime.now()
    start_date = end_date - timedelta(days=365)
    return start_date.strftime("%m/%d/%Y"), end_date.strftime("%m/%d/%Y")

# 获取默认日期范围
default_start, default_end = get_default_date_range()

# 可配置变量 - 使用动态计算的日期
START_DATE_MPD = default_start
END_DATE_MPD = default_end

START_DATE_CES = default_start
END_DATE_CES = default_end

START_DATE_SPF = default_start
END_DATE_SPF = default_end

START_DATE_SAFE = default_start
END_DATE_SAFE = default_end

# 定义获取无头浏览器的函数
def get_headless_browser():
    try:
        chrome_options = Options()
        # 使用新版无头模式
        chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--disable-notifications")
        chrome_options.add_argument("--window-size=1920,1080")
        
        # 加快页面加载策略
        chrome_options.page_load_strategy = "eager"
        
        # 降低资源占用（禁用图片）
        chrome_options.add_experimental_option("prefs", {
            "profile.managed_default_content_settings.images": 2
        })
        
        # 基于平台设置 Chrome 二进制及参数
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

def scrape_mpd_files(start_date_mpd=None, end_date_mpd=None):
    """使用selenium爬取欧洲央行货币政策决定文件"""
    url = "https://www.ecb.europa.eu/press/govcdec/mopo/html/index.en.html"
    print(f"开始爬取欧洲央行货币政策决定文件...")
    
    # 使用传入的参数，如果没有则使用默认值
    start_date_str = start_date_mpd or START_DATE_MPD
    end_date_str = end_date_mpd or END_DATE_MPD
    
    start_date = datetime.strptime(start_date_str, "%m/%d/%Y")
    end_date = datetime.strptime(end_date_str, "%m/%d/%Y")
    mpd_dir = os.path.join(ECB_OUTPUT_DIR, 'MPD')
    os.makedirs(mpd_dir, exist_ok=True)
    driver = get_headless_browser()
    try:
        print(f"正在访问: {url}")
        driver.get(url)
        handle_cookie_consent(driver)
        WebDriverWait(driver, 40).until(
            EC.presence_of_element_located((By.TAG_NAME, "dt"))
        )
        dt_elements = driver.find_elements(By.CSS_SELECTOR, "dt[isodate]")
        print(f"找到 {len(dt_elements)} 个日期元素")
        mpd_items = []
        for dt in dt_elements:
            isodate_str = dt.get_attribute('isodate')
            try:
                dt_date = isodate.parse_date(isodate_str)
                dt_datetime = datetime.combine(dt_date, datetime.min.time())
                if not (start_date <= dt_datetime <= end_date):
                    continue
                mpd_link = None
                try:
                    dd = dt.find_element(By.XPATH, 'following-sibling::dd[1]')
                    mpd_links = dd.find_elements(By.XPATH, ".//a[contains(text(), 'Monetary policy decisions')]")
                    if mpd_links:
                        mpd_link = mpd_links[0].get_attribute('href')
                except Exception as e:
                    pass
                if mpd_link:
                    mpd_items.append({
                        'date': dt_datetime,
                        'isodate': isodate_str,
                        'link': mpd_link,
                        'date_text': dt.text.strip()
                    })
                    print(f"找到日期: {isodate_str}")
            except Exception as e:
                print(f"处理日期 {isodate_str} 时出错: {e}")
                continue
        print(f"共找到 {len(mpd_items)} 个在范围内的决定")
        for i, mpd_info in enumerate(mpd_items, 1):
            print(f"\n处理第 {i} 个决定...")
            print(f"日期: {mpd_info['isodate']}")
            print(f"正在爬取: {mpd_info['link']}")
            try:
                driver.get(mpd_info['link'])
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                content_parts = []
                seen_texts = set()
                try:
                    title = driver.find_element(By.TAG_NAME, "h1")
                    title_text = title.text.strip()
                    if title_text:
                        content_parts.append(f"标题: {title_text}")
                        seen_texts.add(title_text)
                except:
                    pass
                content_selectors = [
                    ".ecb-contentParagraphs",
                    ".content",
                    ".main-content",
                    "main"
                ]
                main_content = None
                for selector in content_selectors:
                    try:
                        main_content = driver.find_element(By.CSS_SELECTOR, selector)
                        break
                    except:
                        continue
                if main_content:
                    paragraphs = main_content.find_elements(By.TAG_NAME, "p")
                    for p in paragraphs:
                        text = p.text.strip()
                        if text and len(text) > 10 and text not in seen_texts:
                            content_parts.append(text)
                            seen_texts.add(text)
                else:
                    paragraphs = driver.find_elements(By.TAG_NAME, "p")
                    for p in paragraphs:
                        text = p.text.strip()
                        if text and len(text) > 10 and text not in seen_texts:
                            content_parts.append(text)
                            seen_texts.add(text)
                metadata = [
                    f"原始URL: {mpd_info['link']}",
                    f"日期文本: {mpd_info['date_text']}",
                    "=" * 80
                ]
                content = "\n\n".join(metadata + content_parts)
                # 新结构：在模块目录下按月份分目录，并用日期前缀命名子文件夹
                year_month = mpd_info['date'].strftime('%Y-%m')
                month_dir = os.path.join(mpd_dir, year_month)
                os.makedirs(month_dir, exist_ok=True)
                folder_name = f"{mpd_info['isodate']}_Monetary_policy_decision"
                folder_path = os.path.join(month_dir, folder_name)
                os.makedirs(folder_path, exist_ok=True)
                date_str = mpd_info['isodate'].replace('-', '')
                filename = f"Monetary_policy_decision_{date_str}.txt"
                file_path = os.path.join(folder_path, filename)
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(content)
                print(f"内容已保存到: {file_path}")
            except Exception as e:
                print(f"爬取内容时出错: {e}")
            if i < len(mpd_items):
                time.sleep(2)
        print("\n爬取完成！")
    finally:
        driver.quit()

def scrape_ces_files(start_date_ces=None, end_date_ces=None):
    """使用selenium爬取欧洲央行消费者期望调查文件"""
    url = "https://www.ecb.europa.eu/press/pr/activities/stats/html/index.en.html"
    
    # 使用传入的参数，如果没有则使用默认值
    start_date_str = start_date_ces or START_DATE_CES
    end_date_str = end_date_ces or END_DATE_CES
    
    # 解析日期范围
    start_date = datetime.strptime(start_date_str, "%m/%d/%Y")
    end_date = datetime.strptime(end_date_str, "%m/%d/%Y")
    
    # 获取需要勾选的年份
    years_to_select = list(range(start_date.year, end_date.year + 1))
    print(f"CES爬取日期范围: {start_date_str} 到 {end_date_str}")
    print(f"需要勾选的年份: {years_to_select}")
    
    # 创建输出目录和CES子文件夹
    ces_dir = os.path.join(ECB_OUTPUT_DIR, 'CES')
    os.makedirs(ces_dir, exist_ok=True)
    
    # 启动浏览器
    driver = get_headless_browser()
    
    try:
        driver.get(url)
        print("页面加载完成")
        
        # 处理Cookie同意弹窗
        handle_cookie_consent(driver)
        
        # 等待页面加载
        WebDriverWait(driver, 60).until(
            EC.presence_of_element_located((By.TAG_NAME, "dt"))
        )
        
        # 处理年份选择
        try:
            # 查找年份选择元素
            year_elements = driver.find_elements(By.CSS_SELECTOR, "[id*='year'], .year-selector, .filter-year")
            
            if year_elements:
                year_element = year_elements[0]
                driver.execute_script("arguments[0].scrollIntoView(true);", year_element)
                time.sleep(2)
                
                # 尝试点击展开年份选项
                try:
                    year_arrow = year_element.find_element(By.CSS_SELECTOR, "span, .arrow, .dropdown-arrow")
                    driver.execute_script("arguments[0].click();", year_arrow)
                    print("已点击展开年份选项")
                    time.sleep(3)
                    
                    # 勾选指定年份
                    for year in years_to_select:
                        try:
                            labels = driver.find_elements(By.CSS_SELECTOR, "label")
                            for label in labels:
                                if str(year) in label.text:
                                    driver.execute_script("arguments[0].click();", label)
                                    print(f"勾选年份 {year}")
                                    time.sleep(0.5)
                                    break
                        except Exception as e:
                            print(f"勾选年份 {year} 时出错: {e}")
                            
                except Exception as e:
                    print(f"展开年份选项时出错: {e}")
            else:
                print("未找到年份选择元素，继续执行...")
                
        except Exception as e:
            print(f"处理年份选择时出错: {e}")
        
        # 等待页面加载
        time.sleep(3)

        try:
            print("正在搜索框中输入'Consumer Expectations Survey'...")
            search_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.ID, "$foedb:freetext:text_search_en"))
            )
            
            # 清空搜索框并输入搜索内容
            search_input.clear()
            search_input.send_keys("Consumer Expectations Survey")
            
            # 等待搜索结果加载
            print("等待搜索结果加载...")
            time.sleep(5)
            
        except Exception as e:
            print(f"搜索框输入时出错: {e}")
            # 如果搜索框不存在，继续执行后续逻辑

        # 等待页面加载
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
            print(f"滚动结束时间: {scroll_end_time.strftime('%Y-%m-%d %H:%M:%S')}")
            print(f"滚动总耗时: {scroll_duration.total_seconds():.2f}秒")
            
            print("\n" + "-"*50)
            print("滚动已完成，现在开始查找CES相关内容...")
            print("-"*50 + "\n")
            
            # 等待页面完全加载
            time.sleep(5)
            
        except Exception as e:
            print(f"滚动过程中出错: {e}")
        
        # 查找所有dt元素（使用我们已有的代码逻辑）
        dt_elements = driver.find_elements(By.TAG_NAME, "dt")
        
        # 查找在日期范围内的CES相关内容
        ces_items = []
        
        for dt in dt_elements:
            try:
                # 从dt元素的文本中解析日期
                dt_text = dt.text.strip()
                
                # 尝试解析日期（假设格式为 "29 April 2025"）
                dt_datetime = None
                try:
                    # 尝试解析 "29 April 2025" 格式
                    dt_datetime = datetime.strptime(dt_text, "%d %B %Y")
                except ValueError:
                    try:
                        # 尝试其他可能的日期格式
                        dt_datetime = datetime.strptime(dt_text, "%B %d, %Y")
                    except ValueError:
                        print(f"无法解析日期: {dt_text}")
                        continue
                
                # 检查是否在日期范围内
                if dt_datetime and start_date <= dt_datetime <= end_date:
                    
                    # 查找紧邻的dd元素中的Consumer Expectations Survey链接
                    ces_link = None
                    
                    try:
                        # 查找dt后面紧邻的dd元素
                        next_dd = dt.find_element(By.XPATH, "following-sibling::dd[1]")
                        
                        # 在这个dd元素中查找包含"Consumer Expectations Survey"的链接
                        # 由于搜索后文本被mark标签分割，需要更灵活的匹配方式
                        ces_links = []
                        
                        # 方法1：查找包含Consumer、Expectations、Survey关键词的链接
                        all_links = next_dd.find_elements(By.TAG_NAME, "a")
                        for link in all_links:
                            link_html = link.get_attribute('innerHTML')
                            link_text = link.text.strip()
                            
                            # 检查是否包含所有三个关键词（不区分大小写）
                            if (('consumer' in link_text.lower() or 'consumer' in link_html.lower()) and 
                                ('expectations' in link_text.lower() or 'expectations' in link_html.lower()) and 
                                ('survey' in link_text.lower() or 'survey' in link_html.lower())):
                                ces_links.append(link)
                        
                        # 方法2：如果方法1没找到，尝试XPath查找包含mark标签的链接
                        if not ces_links:
                            ces_links = next_dd.find_elements(By.XPATH, ".//a[contains(.//mark, 'Consumer') and contains(.//mark, 'Expectations') and contains(.//mark, 'Survey')]")
                                                
                        # 确保找到的链接确实是CES相关的
                        for link in ces_links:
                            link_text = link.text.strip()
                            link_href = link.get_attribute('href')
                            
                            # 验证链接内容包含关键词
                            if ('consumer' in link_text.lower() and 
                                'expectations' in link_text.lower() and 
                                'survey' in link_text.lower()):
                                ces_link = link_href
                                break
                                
                    except Exception as e:
                        print(f"查找日期 {dt_text} 对应链接时出错: {e}")
                        continue
                    
                    if ces_link:
                        ces_items.append({
                            'date': dt_datetime,
                            'isodate': dt_datetime.strftime('%Y-%m-%d'),  # 生成isodate格式
                            'link': ces_link,
                            'date_text': dt_text
                        })
                else:
                    pass
                        
            except Exception as e:
                print(f"处理dt元素时出错: {e}")
                continue
        
        print(f"找到 {len(ces_items)} 个符合条件的CES文件")
        
        # 爬取每个CES文件的内容
        for i, ces_info in enumerate(ces_items, 1):

            try:
                # 访问CES页面
                driver.get(ces_info['link'])
                
                # 等待页面加载
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                
                # 提取页面内容
                content_parts = []
                seen_texts = set()  # 用于去重
                
                # 提取标题
                try:
                    title = driver.find_element(By.TAG_NAME, "h1")
                    title_text = title.text.strip()
                    if title_text:
                        content_parts.append(f"标题: {title_text}")
                        seen_texts.add(title_text)
                except:
                    pass
                
                # 提取主要内容
                content_selectors = [
                    ".ecb-contentParagraphs",
                    ".content", 
                    ".main-content", 
                    "main"
                ]
                
                main_content = None
                for selector in content_selectors:
                    try:
                        main_content = driver.find_element(By.CSS_SELECTOR, selector)
                        break
                    except:
                        continue
                
                if main_content:
                    # 只提取段落元素，避免重复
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
                
                # 添加元数据
                metadata = [
                    f"原始URL: {ces_info['link']}",
                    "=" * 80
                ]
                
                content = "\n\n".join(metadata + content_parts)
                
                # 新增：在 CES 模块下按月份分目录，并用日期前缀命名子文件夹
                year_month = ces_info['isodate'][:7]
                month_dir = os.path.join(ces_dir, year_month)
                os.makedirs(month_dir, exist_ok=True)
                folder_name = f"{ces_info['isodate']}_ECB_Consumer_Expectations_Survey_results"
                folder_path = os.path.join(month_dir, folder_name)
                os.makedirs(folder_path, exist_ok=True)
                
                date_str = ces_info['isodate'].replace('-', '')
                filename = f"ECB_Consumer_Expectations_Survey_results_{date_str}.txt"
                file_path = os.path.join(folder_path, filename)
                
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(content)
                                
            except Exception as e:
                print(f"爬取内容时出错: {e}")
            
            # 添加延迟
            if i < len(ces_items):
                time.sleep(2)
        
        print(f"\n=== CES爬取完成！总共处理了 {len(ces_items)} 个文件 ===")
        
    except Exception as e:
        print(f"CES爬取过程中出错: {e}")
    finally:
        # 关闭浏览器
        driver.quit()

def scrape_spf_files(start_date_spf=None, end_date_spf=None):
    """使用selenium爬取欧洲央行专业预测者调查文件"""
    url = "https://www.ecb.europa.eu/press/pr/activities/stats/html/index.en.html"
    
    # 使用传入的参数，如果没有则使用默认值
    start_date_str = start_date_spf or START_DATE_SPF
    end_date_str = end_date_spf or END_DATE_SPF
    
    print(f"SPF爬取日期范围: {start_date_str} 到 {end_date_str}")
    
    # 解析日期范围
    start_date = datetime.strptime(start_date_str, "%m/%d/%Y")
    end_date = datetime.strptime(end_date_str, "%m/%d/%Y")
    
    # 计算需要勾选的年份
    years_to_select = list(range(start_date.year, end_date.year + 1))
    print(f"需要勾选的年份: {years_to_select}")
    
    # 创建输出目录和SPF子文件夹
    spf_dir = os.path.join(ECB_OUTPUT_DIR, 'SPF')
    os.makedirs(spf_dir, exist_ok=True)
    
    # 启动浏览器
    driver = get_headless_browser()
    
    try:
        driver.get(url)
        print("页面加载完成")
        
        # 处理Cookie同意弹窗
        handle_cookie_consent(driver)
        
        # 等待页面加载
        WebDriverWait(driver, 60).until(
            EC.presence_of_element_located((By.TAG_NAME, "dt"))
        )

        # 处理年份选择
        try:
            # 查找年份选择元素
            year_elements = driver.find_elements(By.CSS_SELECTOR, "[id*='year'], .year-selector, .filter-year")
            
            if year_elements:
                year_element = year_elements[0]
                driver.execute_script("arguments[0].scrollIntoView(true);", year_element)
                time.sleep(2)
                
                # 尝试点击展开年份选项
                try:
                    year_arrow = year_element.find_element(By.CSS_SELECTOR, "span, .arrow, .dropdown-arrow")
                    driver.execute_script("arguments[0].click();", year_arrow)
                    print("已点击展开年份选项")
                    time.sleep(3)
                    
                    # 勾选指定年份
                    for year in years_to_select:
                        try:
                            labels = driver.find_elements(By.CSS_SELECTOR, "label")
                            for label in labels:
                                if str(year) in label.text:
                                    driver.execute_script("arguments[0].click();", label)
                                    print(f"勾选年份 {year}")
                                    time.sleep(0.5)
                                    break
                        except Exception as e:
                            print(f"勾选年份 {year} 时出错: {e}")
                            
                except Exception as e:
                    print(f"展开年份选项时出错: {e}")
            else:
                print("未找到年份选择元素，继续执行...")
                
        except Exception as e:
            print(f"处理年份选择时出错: {e}")
        
        # 等待页面加载
        time.sleep(3)
        
        # 在搜索框中输入"Survey of Professional Forecasters"
        try:
            print("正在搜索框中输入'Survey of Professional Forecasters'...")
            search_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.ID, "$foedb:freetext:text_search_en"))
            )
            
            # 清空搜索框并输入搜索内容
            search_input.clear()
            search_input.send_keys("Survey of Professional Forecasters")
            
            # 等待搜索结果加载
            print("等待搜索结果加载...")
            time.sleep(5)
            
        except Exception as e:
            print(f"搜索框输入时出错: {e}")
            # 如果搜索框不存在，继续执行后续逻辑
        
        # 使用缓慢、随机的小幅度滚动触发懒加载
        try:
            print("开始使用缓慢随机滚动触发懒加载")
            scroll_start_time = datetime.now()
            print(f"滚动开始时间: {scroll_start_time.strftime('%Y-%m-%d %H:%M:%S')}")
            
            last_height = driver.execute_script("return document.body.scrollHeight")
            print(f"初始页面高度: {last_height}像素")
            
            unchanged_count = 0
            max_unchanged = 20
            
            while unchanged_count < max_unchanged:
                # 随机滚动距离（小幅度）
                scroll_distance = random.randint(100, 150)
                driver.execute_script(f"window.scrollBy(0, {scroll_distance});")
                
                # 随机等待时间
                wait_time = random.uniform(0.3, 0.5)
                time.sleep(wait_time)
                
                # 检查页面高度是否变化
                new_height = driver.execute_script("return document.body.scrollHeight")
                if new_height == last_height:
                    unchanged_count += 1
                else:
                    unchanged_count = 0
                    last_height = new_height
            
            if unchanged_count >= max_unchanged:
                print(f"连续{max_unchanged}次滚动后页面高度未变化，认为已到达页面底部")
            
            # 记录滚动结束时间
            scroll_end_time = datetime.now()
            scroll_duration = scroll_end_time - scroll_start_time
            print(f"滚动结束时间: {scroll_end_time.strftime('%Y-%m-%d %H:%M:%S')}")
            print(f"滚动总耗时: {scroll_duration.total_seconds():.2f}秒")
            
            print("\n" + "-"*50)
            print("滚动已完成，现在开始查找SPF相关内容...")
            print("-"*50 + "\n")
            
            # 等待页面完全加载
            time.sleep(5)
            
        except Exception as e:
            print(f"滚动过程中出错: {e}")
        
        # 查找所有dt元素
        dt_elements = driver.find_elements(By.TAG_NAME, "dt")
        
        # 查找在日期范围内的SPF相关内容
        spf_items = []
        
        for dt in dt_elements:
            try:
                # 从dt元素的文本中解析日期
                dt_text = dt.text.strip()
                
                # 尝试解析日期
                dt_datetime = None
                try:
                    dt_datetime = datetime.strptime(dt_text, "%d %B %Y")
                except ValueError:
                    try:
                        dt_datetime = datetime.strptime(dt_text, "%B %d, %Y")
                    except ValueError:
                        print(f"无法解析日期: {dt_text}")
                        continue
                
                # 检查是否在日期范围内
                if dt_datetime and start_date <= dt_datetime <= end_date:
                    
                    # 查找紧邻的dd元素中的SPF链接
                    spf_link = None
                    
                    try:
                        # 查找dt后面紧邻的dd元素
                        next_dd = dt.find_element(By.XPATH, "following-sibling::dd[1]")
                        
                        # 由于搜索后文本被mark标签分割，需要更灵活的匹配方式
                        spf_links = []
                        
                        # 方法1：查找包含关键词的链接
                        all_links = next_dd.find_elements(By.TAG_NAME, "a")
                        for link in all_links:
                            link_html = link.get_attribute('innerHTML')
                            link_text = link.text.strip()
                            
                            # 检查是否包含SPF相关关键词
                            if (('survey' in link_text.lower() or 'survey' in link_html.lower()) and 
                                ('professional' in link_text.lower() or 'professional' in link_html.lower()) and 
                                ('forecasters' in link_text.lower() or 'forecasters' in link_html.lower())):
                                spf_links.append(link)
                        
                        # 方法2：如果方法1没找到，尝试XPath查找包含mark标签的链接
                        if not spf_links:
                            spf_links = next_dd.find_elements(By.XPATH, ".//a[contains(.//mark, 'Survey') and contains(.//mark, 'Professional') and contains(.//mark, 'Forecasters')]")
                                                
                        # 确保找到的链接确实是SPF相关的
                        for link in spf_links:
                            link_text = link.text.strip()
                            link_href = link.get_attribute('href')
                            
                            # 验证链接内容包含关键词
                            if ('survey' in link_text.lower() and 
                                'professional' in link_text.lower() and 
                                'forecasters' in link_text.lower()):
                                spf_link = link_href
                                break
                                
                    except Exception as e:
                        print(f"查找日期 {dt_text} 对应链接时出错: {e}")
                        continue
                    
                    if spf_link:
                        spf_items.append({
                            'date': dt_datetime,
                            'isodate': dt_datetime.strftime('%Y-%m-%d'),
                            'link': spf_link,
                            'date_text': dt_text
                        })
                else:
                    pass
                        
            except Exception as e:
                print(f"处理dt元素时出错: {e}")
                continue
        
        print(f"找到 {len(spf_items)} 个符合条件的SPF文件")
        
        # 爬取每个SPF文件的内容
        for i, spf_info in enumerate(spf_items, 1):

            try:
                # 访问SPF页面
                driver.get(spf_info['link'])
                
                # 等待页面加载
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                
                # 提取页面内容（使用与CES相同的方式）
                content_parts = []
                seen_texts = set()  # 用于去重
                
                # 提取标题
                try:
                    title = driver.find_element(By.TAG_NAME, "h1")
                    title_text = title.text.strip()
                    if title_text:
                        content_parts.append(f"标题: {title_text}")
                        seen_texts.add(title_text)
                except:
                    pass
                
                # 提取主要内容
                content_selectors = [
                    ".ecb-contentParagraphs",
                    ".content", 
                    ".main-content", 
                    "main"
                ]
                
                main_content = None
                for selector in content_selectors:
                    try:
                        main_content = driver.find_element(By.CSS_SELECTOR, selector)
                        break
                    except:
                        continue
                
                if main_content:
                    # 只提取段落元素，避免重复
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
                
                # 添加元数据
                metadata = [
                    f"爬取时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                    f"原始URL: {spf_info['link']}",
                    f"调查日期: {spf_info['isodate']}",
                    f"日期文本: {spf_info['date_text']}",
                    "=" * 80
                ]
                
                content = "\n\n".join(metadata + content_parts)
                
                # 新增：在 SPF 模块下按月份分目录，并用日期前缀命名子文件夹
                year_month = spf_info['isodate'][:7]
                month_dir = os.path.join(spf_dir, year_month)
                os.makedirs(month_dir, exist_ok=True)
                folder_name = f"{spf_info['isodate']}_ECB_Survey_Professional_Forecasters_results"
                folder_path = os.path.join(month_dir, folder_name)
                os.makedirs(folder_path, exist_ok=True)
                
                date_str = spf_info['isodate'].replace('-', '')
                filename = f"ECB_Survey_Professional_Forecasters_results_{date_str}.txt"
                file_path = os.path.join(folder_path, filename)
                
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(content)
                                
            except Exception as e:
                print(f"爬取内容时出错: {e}")
            
            # 添加延迟
            if i < len(spf_items):
                time.sleep(2)
        
        print(f"\n=== SPF爬取完成！总共处理了 {len(spf_items)} 个文件 ===")
        
    except Exception as e:
        print(f"SPF爬取过程中出错: {e}")
    finally:
        # 关闭浏览器
        driver.quit()

def scrape_safe_files(start_date_safe=None, end_date_safe=None):
    """使用selenium爬取欧洲央行企业融资渠道调查文件"""
    url = "https://www.ecb.europa.eu/press/pr/activities/stats/html/index.en.html"
    
    # 使用传入的参数，如果没有则使用默认值
    start_date_str = start_date_safe or START_DATE_SAFE
    end_date_str = end_date_safe or END_DATE_SAFE
    
    print(f"SAFE爬取日期范围: {start_date_str} 到 {end_date_str}")
    
    # 解析日期范围
    start_date = datetime.strptime(start_date_str, "%m/%d/%Y")
    end_date = datetime.strptime(end_date_str, "%m/%d/%Y")
    
    # 计算需要勾选的年份
    years_to_select = list(range(start_date.year, end_date.year + 1))
    print(f"需要勾选的年份: {years_to_select}")
    
    # 创建输出目录和SAFE子文件夹
    safe_dir = os.path.join(ECB_OUTPUT_DIR, 'SAFE')
    os.makedirs(safe_dir, exist_ok=True)
    
    # 启动浏览器
    driver = get_headless_browser()
    
    try:
        driver.get(url)
        print("页面加载完成")
        
        # 处理Cookie同意弹窗
        handle_cookie_consent(driver)
        
        # 等待页面加载
        WebDriverWait(driver, 60).until(
            EC.presence_of_element_located((By.TAG_NAME, "dt"))
        )
        
        # 处理年份选择
        try:
            # 查找年份选择元素
            year_elements = driver.find_elements(By.CSS_SELECTOR, "[id*='year'], .year-selector, .filter-year")
            
            if year_elements:
                year_element = year_elements[0]
                driver.execute_script("arguments[0].scrollIntoView(true);", year_element)
                time.sleep(2)
                
                # 尝试点击展开年份选项
                try:
                    year_arrow = year_element.find_element(By.CSS_SELECTOR, "span, .arrow, .dropdown-arrow")
                    driver.execute_script("arguments[0].click();", year_arrow)
                    print("已点击展开年份选项")
                    time.sleep(3)
                    
                    # 勾选指定年份
                    for year in years_to_select:
                        try:
                            labels = driver.find_elements(By.CSS_SELECTOR, "label")
                            for label in labels:
                                if str(year) in label.text:
                                    driver.execute_script("arguments[0].click();", label)
                                    print(f"勾选年份 {year}")
                                    time.sleep(0.5)
                                    break
                        except Exception as e:
                            print(f"勾选年份 {year} 时出错: {e}")
                            
                except Exception as e:
                    print(f"展开年份选项时出错: {e}")
            else:
                print("未找到年份选择元素，继续执行...")
                
        except Exception as e:
            print(f"处理年份选择时出错: {e}")
        
        # 等待页面加载
        time.sleep(3)
        
        # 在搜索框中输入"Survey on the Access to Finance of Enterprises"
        try:
            print("正在搜索框中输入'Survey on the Access to Finance of Enterprises'...")
            search_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.ID, "$foedb:freetext:text_search_en"))
            )
            
            # 清空搜索框并输入搜索内容
            search_input.clear()
            search_input.send_keys("Survey on the Access to Finance of Enterprises")
            
            # 等待搜索结果加载
            print("等待搜索结果加载...")
            time.sleep(5)
            
        except Exception as e:
            print(f"搜索框输入时出错: {e}")
        
        # 使用缓慢、随机的小幅度滚动触发懒加载
        try:
            print("开始使用缓慢随机滚动触发懒加载")
            scroll_start_time = datetime.now()
            print(f"滚动开始时间: {scroll_start_time.strftime('%Y-%m-%d %H:%M:%S')}")
            
            last_height = driver.execute_script("return document.body.scrollHeight")
            print(f"初始页面高度: {last_height}像素")
            
            unchanged_count = 0
            max_unchanged = 20
            
            while unchanged_count < max_unchanged:
                # 随机滚动距离（小幅度）
                scroll_distance = random.randint(100, 150)
                driver.execute_script(f"window.scrollBy(0, {scroll_distance});")
                
                # 随机等待时间
                wait_time = random.uniform(0.3, 0.5)
                time.sleep(wait_time)
                
                # 检查页面高度是否变化
                new_height = driver.execute_script("return document.body.scrollHeight")
                if new_height == last_height:
                    unchanged_count += 1
                else:
                    unchanged_count = 0
                    last_height = new_height
            
            if unchanged_count >= max_unchanged:
                print(f"连续{max_unchanged}次滚动后页面高度未变化，认为已到达页面底部")
            
            # 记录滚动结束时间
            scroll_end_time = datetime.now()
            scroll_duration = scroll_end_time - scroll_start_time
            print(f"滚动结束时间: {scroll_end_time.strftime('%Y-%m-%d %H:%M:%S')}")
            print(f"滚动总耗时: {scroll_duration.total_seconds():.2f}秒")
            
            print("\n" + "-"*50)
            print("滚动已完成，现在开始查找SAFE相关内容...")
            print("-"*50 + "\n")
            
            # 等待页面完全加载
            time.sleep(5)
            
        except Exception as e:
            print(f"滚动过程中出错: {e}")
        
        # 查找所有dt元素
        dt_elements = driver.find_elements(By.TAG_NAME, "dt")
        
        # 查找在日期范围内的SAFE相关内容
        safe_items = []
        
        for dt in dt_elements:
            try:
                # 从dt元素的文本中解析日期
                dt_text = dt.text.strip()
                
                # 尝试解析日期
                dt_datetime = None
                try:
                    dt_datetime = datetime.strptime(dt_text, "%d %B %Y")
                except ValueError:
                    try:
                        dt_datetime = datetime.strptime(dt_text, "%B %d, %Y")
                    except ValueError:
                        print(f"无法解析日期: {dt_text}")
                        continue
                
                # 检查是否在日期范围内
                if dt_datetime and start_date <= dt_datetime <= end_date:
                    
                    # 查找紧邻的dd元素中的SAFE链接
                    safe_link = None
                    
                    try:
                        # 查找dt后面紧邻的dd元素
                        next_dd = dt.find_element(By.XPATH, "following-sibling::dd[1]")
                        
                        # 由于搜索后文本被mark标签分割，需要更灵活的匹配方式
                        safe_links = []
                        
                        # 方法1：查找包含关键词的链接
                        all_links = next_dd.find_elements(By.TAG_NAME, "a")
                        for link in all_links:
                            link_html = link.get_attribute('innerHTML')
                            link_text = link.text.strip()
                            
                            # 检查是否包含SAFE相关关键词
                            if (('survey' in link_text.lower() or 'survey' in link_html.lower()) and 
                                ('access' in link_text.lower() or 'access' in link_html.lower()) and 
                                ('finance' in link_text.lower() or 'finance' in link_html.lower()) and
                                ('enterprises' in link_text.lower() or 'enterprises' in link_html.lower())):
                                safe_links.append(link)
                        
                        # 方法2：如果方法1没找到，尝试XPath查找包含mark标签的链接
                        if not safe_links:
                            safe_links = next_dd.find_elements(By.XPATH, ".//a[contains(.//mark, 'Survey') and contains(.//mark, 'Access') and contains(.//mark, 'Finance') and contains(.//mark, 'Enterprises')]")
                                                
                        # 确保找到的链接确实是SAFE相关的
                        for link in safe_links:
                            link_text = link.text.strip()
                            link_href = link.get_attribute('href')
                            
                            # 验证链接内容包含关键词
                            if ('survey' in link_text.lower() and 
                                'access' in link_text.lower() and 
                                'finance' in link_text.lower() and
                                'enterprises' in link_text.lower()):
                                safe_link = link_href
                                break
                                
                    except Exception as e:
                        print(f"查找日期 {dt_text} 对应链接时出错: {e}")
                        continue
                    
                    if safe_link:
                        safe_items.append({
                            'date': dt_datetime,
                            'isodate': dt_datetime.strftime('%Y-%m-%d'),
                            'link': safe_link,
                            'date_text': dt_text
                        })
                else:
                    pass
                        
            except Exception as e:
                print(f"处理dt元素时出错: {e}")
                continue
                
        # 爬取每个SAFE文件的内容
        for i, safe_info in enumerate(safe_items, 1):

            try:
                # 访问SAFE页面
                driver.get(safe_info['link'])
                
                # 等待页面加载
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                
                # 提取页面内容
                content_parts = []
                seen_texts = set()  # 用于去重
                
                # 提取标题
                try:
                    title = driver.find_element(By.TAG_NAME, "h1")
                    title_text = title.text.strip()
                    if title_text:
                        content_parts.append(f"标题: {title_text}")
                        seen_texts.add(title_text)
                except:
                    pass
                
                # 提取主要内容
                content_selectors = [
                    ".ecb-contentParagraphs",
                    ".content", 
                    ".main-content", 
                    "main"
                ]
                
                main_content = None
                for selector in content_selectors:
                    try:
                        main_content = driver.find_element(By.CSS_SELECTOR, selector)
                        break
                    except:
                        continue
                
                if main_content:
                    # 只提取段落元素，避免重复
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
                
                # 添加元数据
                metadata = [
                    f"爬取时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                    f"原始URL: {safe_info['link']}",
                    f"调查日期: {safe_info['isodate']}",
                    f"日期文本: {safe_info['date_text']}",
                    "=" * 80
                ]
                
                content = "\n\n".join(metadata + content_parts)
                
                # 新增：在 SAFE 模块下按月份分目录，并用日期前缀命名子文件夹
                year_month = safe_info['isodate'][:7]
                month_dir = os.path.join(safe_dir, year_month)
                os.makedirs(month_dir, exist_ok=True)
                folder_name = f"{safe_info['isodate']}_ECB_Survey_Access_Finance_Enterprises"
                folder_path = os.path.join(month_dir, folder_name)
                os.makedirs(folder_path, exist_ok=True)
                
                date_str = safe_info['isodate'].replace('-', '')
                filename = f"ECB_Survey_Access_Finance_Enterprises_{date_str}.txt"
                file_path = os.path.join(folder_path, filename)
                
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(content)
                                
            except Exception as e:
                print(f"爬取内容时出错: {e}")
            
            # 添加延迟
            if i < len(safe_items):
                time.sleep(2)
        
        print(f"\n=== SAFE爬取完成！总共处理了 {len(safe_items)} 个文件 ===")
        
    except Exception as e:
        print(f"SAFE爬取过程中出错: {e}")
    finally:
        # 关闭浏览器
        driver.quit()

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


# 在main函数中添加SAFE选项
if __name__ == "__main__":
    print("请选择要执行的爬虫:")
    print("1. MPD - 货币政策决定")
    print("2. CES - 消费者期望调查")
    print("3. SPF - 专业预测者调查")
    print("4. SAFE - 企业融资渠道调查")
    print("5. 全部执行")
    
    choice = input("请输入选择 (1-5): ").strip()
    
    if choice == "1":
        scrape_mpd_files()
    elif choice == "2":
        scrape_ces_files()
    elif choice == "3":
        scrape_spf_files()
    elif choice == "4":
        scrape_safe_files()
    elif choice == "5":
        print("开始执行所有爬虫...")
        scrape_mpd_files()
        scrape_ces_files()
        scrape_spf_files()
        scrape_safe_files()
    else:
        print("无效选择")