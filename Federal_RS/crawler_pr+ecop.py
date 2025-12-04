from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options  # 导入Options
import time
import os
import requests
import zipfile
import shutil
from datetime import datetime, timedelta
import sys
import os
from config import MINEU_TOKEN, FED_OUTPUT_DIR

# 动态计算日期范围：当前日期到一年前
def get_default_date_range():
    """获取默认日期范围：当前日期到一年前"""
    end_date = datetime.now()
    start_date = end_date - timedelta(days=365)
    return start_date.strftime("%m/%d/%Y"), end_date.strftime("%m/%d/%Y")

# 获取默认日期范围
default_start, default_end = get_default_date_range()

START_DATE_RELEASES = default_start
END_DATE_RELEASES = default_end
START_DATE_ECOP = default_start
END_DATE_ECOP = default_end

OUTPUT_DIR = FED_OUTPUT_DIR

# 函数: get_headless_browser
def get_headless_browser():
    """创建并返回一个无头模式的Chrome浏览器实例（基于成功配置）"""
    try:
        import platform
        chrome_options = Options()
        chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--disable-notifications")
        chrome_options.page_load_strategy = "eager"
        chrome_options.add_experimental_option("prefs", {
            "profile.managed_default_content_settings.images": 2
        })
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
    """
    处理PDF URLs列表
    :param pdf_urls: PDF URLs列表
    """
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
    """
    根据task_id下载文件
    :param results: 包含task_id的字典列表
    :param save_dir: 文件保存目录
    """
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

# 定义press releases爬虫函数
# 函数: crawl_fed_reserve_releases
def crawl_fed_reserve_releases(start_date=None, end_date=None):
    # 使用传入的参数，如果没有传入则使用全局变量
    start_date_to_use = start_date if start_date is not None else START_DATE_RELEASES
    end_date_to_use = end_date if end_date is not None else END_DATE_RELEASES
    
    # 初始化无头浏览器驱动
    driver = get_headless_browser()
    
    try:
        # 打开目标网页
        driver.get("https://www.federalreserve.gov/newsevents/pressreleases.htm#")
        print("已打开新闻发布页面")
        
        # 如果设置了起始日期，则进行日期筛选
        if start_date_to_use:
            # 等待日期输入框加载完成
            date_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search from Date']"))
            )

            time.sleep(3)
            
            # 彻底清空输入框原有日期
            date_input.clear()
            date_input.send_keys(Keys.CONTROL + "a")
            date_input.send_keys(Keys.DELETE)
            
            # 输入起始日期
            date_input.send_keys(start_date_to_use)
        
        # 如果设置了结束日期，则进行日期筛选
        if end_date_to_use:
            # 等待并找到结束日期输入框
            end_date_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search to Date']"))
            )
            
            # 彻底清空结束日期输入框
            end_date_input.clear()
            end_date_input.send_keys(Keys.CONTROL + "a")
            end_date_input.send_keys(Keys.DELETE)
            
            # 输入结束日期
            end_date_input.send_keys(end_date_to_use)
        
        # 等待并勾选Monetary Policy复选框
        monetary_policy_checkbox = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Checkbox for Monetary Policy']"))
        )
        if not monetary_policy_checkbox.is_selected():
            monetary_policy_checkbox.click()
        
        # 等待并点击Submit
        more_icon = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, "span.icon-more"))
        )
        driver.execute_script("arguments[0].click();", more_icon)
        
        # 等待结果加载
        time.sleep(1.5)
        
        # 初始化链接收集列表
        all_result_links = []
        
        # 翻页处理逻辑
        page_count = 1
        while True:
            print(f"正在处理第 {page_count} 页...")
            
            # 等待当前页面完全加载
            time.sleep(1.5)
            
            # 获取当前页面的所有链接
            current_page_links = []
            link_elements = driver.find_elements(By.CSS_SELECTOR, "a[ng-bind-html='item.title']")
            
            # 保存链接的文本和URL，而不是元素本身
            for link in link_elements:
                link_text = link.text.lower()
                # 检查链接标题是否包含经济预测相关字符
                if "economic projection" in link_text or "market committee release economic projection" in link_text:
                    print(f"跳过经济预测相关内容: {link.text}")
                    continue
                
                current_page_links.append({
                    'text': link.text,
                    'url': link.get_attribute('href')
                })
                
            # 将当前页面的链接添加到总链接列表中
            all_result_links.extend(current_page_links)
            print(f"已收集第 {page_count} 页的 {len(current_page_links)} 个链接")
            
            try:
                next_button = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "a[ng-click*='selectPage(page + 1']"))
                )
                
                # 检查Next按钮是否被禁用
                is_disabled = (
                    next_button.get_attribute("disabled") == "disabled" or 
                    next_button.get_attribute("disabled") == "true" or
                    "disabled" in (next_button.get_attribute("class") or "") or
                    next_button.get_attribute("tabindex") == "-1"
                )
                
                if is_disabled:
                    print("已到达最后一页，翻页结束")
                    break
                
                # 检查按钮是否可点击
                if not next_button.is_enabled():
                    print("Next按钮不可点击，翻页结束")
                    break
                                
                # 点击Next按钮
                driver.execute_script("arguments[0].click();", next_button)
                
                time.sleep(1.5)
                
                try:
                    WebDriverWait(driver, 10).until(
                        EC.staleness_of(next_button)
                    )
                except:
                    pass
                
                page_count += 1
                
            except Exception as e:
                print(f"翻页过程中出现错误: {e}")
                try:
                    final_check = driver.find_elements(By.CSS_SELECTOR, "a[ng-click*='selectPage(page + 1']")
                    if not final_check or final_check[0].get_attribute("disabled"):
                        print("确认已到达最后一页")
                        break
                except:
                    print("无法找到Next按钮，可能已到达最后一页")
                    break
        
        print(f"总共处理了 {page_count} 页数据")
        print(f"总共收集了 {len(all_result_links)} 个链接")
        
        # 创建press releases月目录根
        releases_root = os.path.join(OUTPUT_DIR, "press_releases")
        os.makedirs(releases_root, exist_ok=True)
        all_pdf_urls = []
        folder_paths = []
        
        # 用于跟踪已创建的文件夹名称
        created_folders = {}
        
        # 使用收集到的所有链接
        for i, link_data in enumerate(all_result_links):
            # 获取链接标题和URL
            title = link_data['text']
            url = link_data['url']
            
            # 在新标签页打开链接
            driver.execute_script("window.open(arguments[0]);", url)
            driver.switch_to.window(driver.window_handles[1])
            
            # 等待新页面加载
            time.sleep(2)
            
            # 获取页面标题(从h3元素)
            try:
                page_title_element = driver.find_element(By.CSS_SELECTOR, "h3.title")
                page_title = page_title_element.text.replace('<em>', '').replace('</em>', '')
                try:
                    date_text = driver.find_element(By.CSS_SELECTOR, "p.article__time").text
                    date_iso = parse_us_date_to_iso(date_text)
                except:
                    date_iso = "Unknown"
            except:
                page_title = f"Unknown Title {i+1}"
                date_iso = "Unknown"
            year_month = date_iso[:7] if date_iso != "Unknown" else "Unknown"
            short_title = ''.join(c for c in page_title[:30] if c.isalnum() or c in (' ', '_')).rstrip()
            folder_name = f"{date_iso}_{short_title}"
            folder_path = os.path.join(releases_root, year_month, folder_name)
            os.makedirs(folder_path, exist_ok=True)
            content = driver.find_element(By.TAG_NAME, "body").text
            pdf_urls = []
            for pdf_link in driver.find_elements(By.CSS_SELECTOR, "a[href$='.pdf']"):
                pdf_url = pdf_link.get_attribute('href')
                if not pdf_url.startswith('http'):
                    pdf_url = 'https://www.federalreserve.gov' + pdf_url
                pdf_urls.append(pdf_url)
            if pdf_urls:
                all_pdf_urls.extend(pdf_urls)
                folder_paths.append(folder_path)
            txt_path = os.path.join(folder_path, "content.txt")
            with open(txt_path, 'w', encoding='utf-8') as f:
                f.write(f"标题: {page_title}\n")
                f.write(f"日期: {date_iso}\n")
                f.write(f"URL: {url}\n")
                if pdf_urls:
                    f.write("\n相关PDF链接:\n")
                    for pdf_url in pdf_urls:
                        f.write(f"- {pdf_url}\n")
                f.write(f"\n内容:\n{content}\n")
            driver.close()
            driver.switch_to.window(driver.window_handles[0])
            time.sleep(1)
        
        # 统一处理所有PDF链接
        if all_pdf_urls:
            print(f"总共发现{len(all_pdf_urls)}个PDF链接，开始批量处理...")
            
            # 使用所有链接和文件夹路径进行处理
            if all_pdf_urls:
                print(f"处理{len(all_pdf_urls)}个PDF链接...")
                process_results = process_pdf_urls(all_pdf_urls)
                
                # 下载处理结果到各自文件夹
                for i, result in enumerate(process_results):
                    if i < len(folder_paths):  # 确保有对应的文件夹
                        download_task_files([result], save_dir=folder_paths[i])
            else:
                print("没有需要处理的PDF链接")
        
    finally:
        # 关闭浏览器
        driver.quit()

# 函数: crawl_fed_reserve_ecop
def crawl_fed_reserve_ecop(start_date=None, end_date=None):
    # 使用传入的参数，如果没有传入则使用全局变量
    start_date_to_use = start_date if start_date is not None else START_DATE_ECOP
    end_date_to_use = end_date if end_date is not None else END_DATE_ECOP

    driver = get_headless_browser()
    try:
        driver.get("https://www.federalreserve.gov/newsevents/pressreleases.htm#")
        print("已打开新闻发布页面")
        if start_date_to_use:
            date_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search from Date']"))
            )

            time.sleep(3)

            date_input.clear()
            date_input.send_keys(Keys.CONTROL + "a")
            date_input.send_keys(Keys.DELETE)
            date_input.send_keys(start_date_to_use)
            print(f"已设置起始日期: {start_date_to_use}")
        if end_date_to_use:
            end_date_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search to Date']"))
            )
            end_date_input.clear()
            end_date_input.send_keys(Keys.CONTROL + "a")
            end_date_input.send_keys(Keys.DELETE)
            end_date_input.send_keys(end_date_to_use)
            print(f"已设置结束日期: {end_date_to_use}")

        # 等待并勾选Monetary Policy复选框
        monetary_policy_checkbox = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Checkbox for Monetary Policy']"))
        )
        if not monetary_policy_checkbox.is_selected():
            monetary_policy_checkbox.click()
        
        # 等待并点击更多图标
        more_icon = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, "span.icon-more"))
        )
        driver.execute_script("arguments[0].click();", more_icon)
        time.sleep(1.5)

        economic_projection_root = os.path.join(OUTPUT_DIR, "economic_projection")
        os.makedirs(economic_projection_root, exist_ok=True)
        print(f"已创建economic_projection目录: {economic_projection_root}")

        # 步骤1：遍历所有页面，收集所有economic projection的链接
        all_ecop_links = []
        page_count = 1
        
        # 翻页处理逻辑（参考crawl_fed_reserve_releases函数）
        while True:
            print(f"正在处理第 {page_count} 页...")
            
            # 等待当前页面完全加载
            time.sleep(1.5)
            
            # 获取当前页面的链接
            link_elements = driver.find_elements(By.CSS_SELECTOR, "a[ng-bind-html='item.title']")
            for link in link_elements:
                link_text = link.text.lower()
                if "economic projection" in link_text or "economic projections" in link_text:
                    all_ecop_links.append({
                        'text': link.text,
                        'url': link.get_attribute('href')
                    })
            
            print(f"已收集第 {page_count} 页的经济预测链接")
            
            try:
                next_button = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "a[ng-click*='selectPage(page + 1']"))
                )
                
                # 检查Next按钮是否被禁用
                is_disabled = (
                    next_button.get_attribute("disabled") == "disabled" or 
                    next_button.get_attribute("disabled") == "true" or
                    "disabled" in (next_button.get_attribute("class") or "") or
                    next_button.get_attribute("tabindex") == "-1"
                )
                
                if is_disabled:
                    print("已到达最后一页，翻页结束")
                    break
                
                # 检查按钮是否可点击
                if not next_button.is_enabled():
                    print("Next按钮不可点击，翻页结束")
                    break
                                
                # 点击Next按钮
                driver.execute_script("arguments[0].click();", next_button)
                
                time.sleep(1.5)
                
                try:
                    WebDriverWait(driver, 10).until(
                        EC.staleness_of(next_button)
                    )
                except:
                    pass
                
                page_count += 1
                
            except Exception as e:
                print(f"翻页过程中出现错误: {e}")
                break

        print(f"总共找到 {len(all_ecop_links)} 个经济预测相关链接")

        # 步骤2：依次访问每个url并下载PDF
        for i, link_info in enumerate(all_ecop_links):
            print(f"\n处理第 {i+1}/{len(all_ecop_links)} 个链接: {link_info['text']}")
            # 不再在根级创建按序号命名的目录，直接进入详情页解析日期与标题
            detail_url = link_info['url']
            if not detail_url.startswith("http"):
                detail_url = "https://www.federalreserve.gov" + detail_url
            driver.get(detail_url)
            time.sleep(3)
            # 提取标题与日期
            try:
                page_title_element = driver.find_element(By.CSS_SELECTOR, "h3.title")
                page_title = page_title_element.text
            except:
                page_title = link_info['text']
            date_iso = "Unknown"
            try:
                date_text = driver.find_element(By.CSS_SELECTOR, "p.article__time").text.strip()
                date_iso = parse_us_date_to_iso(date_text)
            except:
                pass
            year_month = date_iso[:7] if date_iso != "Unknown" else "Unknown"
            safe_name = "".join(c for c in page_title if c.isalnum() or c in " ._-")[:80].rstrip()
            subfolder_name = f"{date_iso}_{safe_name}"
            subfolder_path = os.path.join(economic_projection_root, year_month, subfolder_name)
            os.makedirs(subfolder_path, exist_ok=True)
            with open(os.path.join(subfolder_path, "info.txt"), "w", encoding="utf-8") as f:
                f.write(f"标题: {page_title}\n")
                f.write(f"日期: {date_iso}\n")
                f.write(f"链接: {detail_url}\n")

            # 下载PDF到月份目录下的该条记录子目录
            pdf_links = driver.find_elements(By.CSS_SELECTOR, "a[href$='.pdf']")
            if not pdf_links:
                print("未找到PDF链接")
                with open(os.path.join(subfolder_path, "content.html"), "w", encoding="utf-8") as f:
                    f.write(driver.page_source)
            else:
                print(f"找到 {len(pdf_links)} 个PDF链接")
                for j, pdf_link in enumerate(pdf_links):
                    pdf_url = pdf_link.get_attribute("href")
                    pdf_text = pdf_link.text.strip()
                    pdf_filename = f"{j+1}_{(pdf_text.replace(' ', '_') if pdf_text else os.path.basename(pdf_url))}"
                    pdf_filename = "".join(c for c in pdf_filename if c.isalnum() or c in "._- ")
                    # 强制补齐 .pdf 扩展名（链接文本不含扩展名时）
                    if not pdf_filename.lower().endswith(".pdf"):
                        url_basename = os.path.basename(pdf_url)
                        url_ext = os.path.splitext(url_basename)[1].lower()
                        pdf_filename += url_ext if url_ext == ".pdf" else ".pdf"
                    pdf_path = os.path.join(subfolder_path, pdf_filename)
                    try:
                        response = requests.get(pdf_url, stream=True)
                        if response.status_code == 200:
                            with open(pdf_path, 'wb') as f:
                                f.write(response.content)
                        else:
                            print(f"下载PDF失败，状态码: {response.status_code}")
                    except Exception as e:
                        print(f"下载PDF时出错: {str(e)}")

        print("\n爬取完成！")
        print(f"经济预测数据已保存到: {economic_projection_root}")
    finally:
        driver.quit()




# 辅助函数: parse_us_date_to_iso
def parse_us_date_to_iso(date_text):
    try:
        return datetime.strptime(date_text.strip(), "%B %d, %Y").strftime("%Y-%m-%d")
    except Exception:
        try:
            return datetime.strptime(date_text.strip(), "%b %d, %Y").strftime("%Y-%m-%d")
        except Exception:
            import re
            m = re.search(r'(\w+)\s+(\d{1,2}),\s*(\d{4})', date_text or "")
            if m:
                month, day, year = m.groups()
                for fmt in ("%B %d, %Y", "%b %d, %Y"):
                    try:
                        return datetime.strptime(f"{month} {int(day)}, {year}", fmt).strftime("%Y-%m-%d")
                    except Exception:
                        continue
            return "Unknown"




# main函数
if __name__ == "__main__":
    crawl_fed_reserve_releases()
    crawl_fed_reserve_ecop()