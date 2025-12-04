from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
import time
import os
import requests
import zipfile
import shutil
import datetime
from datetime import datetime, timedelta
import sys
import os
from config import MINEU_TOKEN, FED_SPEAKERS, FED_OUTPUT_DIR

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

# 模块级辅助函数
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

# 动态计算日期范围：当前日期到一年前
def get_default_date_range():
    """获取默认日期范围：当前日期到一年前"""
    end_date = datetime.now()
    start_date = end_date - timedelta(days=365)
    return start_date.strftime("%m/%d/%Y"), end_date.strftime("%m/%d/%Y")

# 获取默认日期范围
default_start, default_end = get_default_date_range()

START_DATE_SPEECHES = default_start
END_DATE_SPEECHES = default_end
CHECKBOX_SPEECHES = list(FED_SPEAKERS.keys())  # 默认使用所有演讲者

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
        # 移除固定远程调试端口，避免冲突
        print("正在启动 Chrome ...")
        driver = webdriver.Chrome(options=chrome_options)
        driver.set_page_load_timeout(60)
        driver.implicitly_wait(20)
        print("Chrome 启动成功！")
        return driver
    except Exception as e:
        print(f"启动Chrome浏览器失败: {str(e)}")
        raise e

# 定义speech爬虫函数
def crawl_fed_reserve_speech(start_date=None, end_date=None, speakers=None):
    # 使用传入的参数，如果没有传入则使用全局变量
    start_date_to_use = start_date if start_date is not None else START_DATE_SPEECHES
    end_date_to_use = end_date if end_date is not None else END_DATE_SPEECHES
    speakers_to_use = speakers if speakers is not None else CHECKBOX_SPEECHES  # 修改这一行
    
    # 初始化有头浏览器驱动
    driver = get_headless_browser()
    
    try:
        # ========== 第一部分：处理speeches链接 ==========
        # 打开目标网页
        driver.get("https://www.federalreserve.gov/newsevents/speeches.htm")
        print("已打开演讲页面")
        
        # 如果设置了起始日期，则进行日期筛选
        if start_date_to_use:
            date_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search from Date']"))
            )
            
            time.sleep(3)
            
            date_input.clear()
            date_input.send_keys(Keys.CONTROL + "a")
            date_input.send_keys(Keys.DELETE)
            date_input.send_keys(start_date_to_use)
        
        # 如果设置了结束日期，则进行日期筛选
        if end_date_to_use:
            end_date_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search to Date']"))
            )
            end_date_input.clear()
            end_date_input.send_keys(Keys.CONTROL + "a")
            end_date_input.send_keys(Keys.DELETE)
            end_date_input.send_keys(end_date_to_use)
        
        # 只有当speakers_to_use不为空时才选择复选框
        if speakers_to_use:
            for speaker in speakers_to_use:
                try:
                    # 修改为包含匹配，查找所有复选框然后筛选包含speaker名称的
                    all_checkboxes = driver.find_elements(By.CSS_SELECTOR, "input[type='checkbox'][aria-label*='Checkbox for']")
                    found_checkbox = False
                    
                    for checkbox in all_checkboxes:
                        aria_label = checkbox.get_attribute('aria-label')
                        if speaker.lower() in aria_label.lower():
                            if not checkbox.is_selected():
                                driver.execute_script("arguments[0].scrollIntoView(true);", checkbox)
                                time.sleep(1)
                                driver.execute_script("arguments[0].click();", checkbox)
                                print(f"已选择演讲者: {aria_label} (匹配关键词: {speaker})")
                                found_checkbox = True
                                break
                    
                    if not found_checkbox:
                        print(f"未找到包含 '{speaker}' 的演讲者复选框")
                        
                except Exception as e:
                    print(f"选择演讲者 {speaker} 时出错: {str(e)}")
        else:
            print("未指定演讲者，将获取所有演讲")
        
        # 等待并点击更多图标
        more_icon = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, "span.icon-more"))
        )
        driver.execute_script("arguments[0].click();", more_icon)
        time.sleep(3)
        
        # 获取所有结果链接
        all_speech_links = []
        page_count = 1
        
        # 翻页处理逻辑（参考crawl_fed_reserve_releases函数）
        while True:
            print(f"正在处理第 {page_count} 页的speeches...")
            
            # 等待当前页面完全加载
            time.sleep(1.5)
            
            # 获取当前页面的链接
            current_page_links = []
            link_elements = driver.find_elements(By.CSS_SELECTOR, "a[ng-bind-html='item.title']")
            for link in link_elements:
                current_page_links.append({
                    'text': link.text,
                    'url': link.get_attribute('href'),
                    'type': 'speech'  # 标记类型
                })
            
            all_speech_links.extend(current_page_links)
            print(f"已收集第 {page_count} 页的 {len(current_page_links)} 个speech链接")
            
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
        
        print(f"总共收集了 {len(all_speech_links)} 个speech链接")
        
        # ========== 第二部分：处理testimony链接 ==========
        print("\n开始处理testimony链接...")
        
        # 打开testimony页面
        driver.get("https://www.federalreserve.gov/newsevents/testimony.htm")
        print("已打开testimony页面")
        
        # 如果设置了起始日期，则进行日期筛选
        if START_DATE_SPEECHES:
            date_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search from Date']"))
            )

            time.sleep(3)

            date_input.clear()
            date_input.send_keys(Keys.CONTROL + "a")
            date_input.send_keys(Keys.DELETE)
            date_input.send_keys(START_DATE_SPEECHES)
        
        # 如果设置了结束日期，则进行日期筛选
        if END_DATE_SPEECHES:
            end_date_input = WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[aria-label='Search to Date']"))
            )
            end_date_input.clear()
            end_date_input.send_keys(Keys.CONTROL + "a")
            end_date_input.send_keys(Keys.DELETE)
            end_date_input.send_keys(END_DATE_SPEECHES)
        
        # 只有当CHECKBOX_SPEECHES不为空时才选择复选框
        if CHECKBOX_SPEECHES:
            for speaker in CHECKBOX_SPEECHES:
                try:
                    # 使用包含匹配查找复选框
                    all_checkboxes = driver.find_elements(By.CSS_SELECTOR, "input[type='checkbox'][aria-label*='Checkbox for']")
                    found_checkbox = False
                    
                    for checkbox in all_checkboxes:
                        aria_label = checkbox.get_attribute('aria-label')
                        if speaker.lower() in aria_label.lower():
                            if not checkbox.is_selected():
                                driver.execute_script("arguments[0].scrollIntoView(true);", checkbox)
                                time.sleep(1)
                                driver.execute_script("arguments[0].click();", checkbox)
                                print(f"已选择testimony演讲者: {aria_label} (匹配关键词: {speaker})")
                                found_checkbox = True
                                break
                    
                    if not found_checkbox:
                        print(f"未找到包含 '{speaker}' 的testimony演讲者复选框")
                        
                except Exception as e:
                    print(f"选择testimony演讲者 {speaker} 时出错: {str(e)}")
        else:
            print("未指定演讲者，将获取所有testimony")
        
        # 等待并点击更多图标
        more_icon = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, "span.icon-more"))
        )
        driver.execute_script("arguments[0].click();", more_icon)
        time.sleep(3)
        
        # 获取所有testimony结果链接
        all_testimony_links = []
        page_count = 1
        
        # 翻页处理逻辑
        while True:
            print(f"正在处理第 {page_count} 页的testimony...")
            
            # 等待当前页面完全加载
            time.sleep(1.5)
            
            # 获取当前页面的链接
            current_page_links = []
            link_elements = driver.find_elements(By.CSS_SELECTOR, "a[ng-bind-html='item.title']")
            for link in link_elements:
                current_page_links.append({
                    'text': link.text,
                    'url': link.get_attribute('href'),
                    'type': 'testimony'  # 标记类型
                })
            
            all_testimony_links.extend(current_page_links)
            print(f"已收集第 {page_count} 页的 {len(current_page_links)} 个testimony链接")
            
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
        
        print(f"总共收集了 {len(all_testimony_links)} 个testimony链接")
        
        # ========== 第三部分：合并所有链接并处理 ==========
        # 合并所有链接
        all_result_links = all_speech_links + all_testimony_links
        print(f"\n总共收集了 {len(all_result_links)} 个链接 (speeches: {len(all_speech_links)}, testimony: {len(all_testimony_links)})")
        
        # 创建 speeches 根目录
        speeches_dir = os.path.join(OUTPUT_DIR, "speeches")
        os.makedirs(speeches_dir, exist_ok=True)

        # 使用收集到的所有链接，仿照 press release 的保存流程
        for i, link in enumerate(all_result_links):
            try:
                title = link['text']
                url = link['url']
                link_type = link['type']

                # 打开详情页
                driver.execute_script("window.open(arguments[0]);", url)
                driver.switch_to.window(driver.window_handles[1])
                time.sleep(2)

                # 标题
                try:
                    page_title_element = driver.find_element(By.CSS_SELECTOR, "h3.title")
                    page_title = page_title_element.text.replace('<em>', '').replace('</em>', '')
                except Exception:
                    page_title = f"Unknown {link_type.title()} Title {i+1}"

                # 日期（仿照 press release）
                date_iso = extract_page_date_iso(driver)
                year_month = date_iso[:7] if date_iso != "Unknown" else "Unknown"

                # 标题截断与清洗（与 press release 同步）
                short_title = ''.join(c for c in page_title[:30] if c.isalnum() or c in (' ', '_')).rstrip()

                folder_name = f"{date_iso}_{short_title}"
                folder_path = os.path.join(speeches_dir, year_month, folder_name)
                os.makedirs(folder_path, exist_ok=True)

                # 演讲者（若有）
                speaker = "Unknown"
                try:
                    speaker_element = driver.find_element(By.CSS_SELECTOR, "p.speaker")
                    speaker = speaker_element.text or "Unknown"
                except Exception:
                    pass

                # 页面正文
                content = driver.find_element(By.TAG_NAME, "body").text

                # 保存 content.txt
                txt_path = os.path.join(folder_path, "content.txt")
                with open(txt_path, 'w', encoding='utf-8') as f:
                    f.write(f"标题: {page_title}\n")
                    f.write(f"日期: {date_iso}\n")
                    f.write(f"类型: {link_type}\n")
                    f.write(f"演讲者: {speaker}\n")
                    f.write(f"URL: {url}\n")
                    f.write(f"\n内容:\n{content}\n")

                print(f"已保存: {folder_name} -> {folder_path}")
            except Exception as e:
                print(f"处理链接失败（第{i+1}个）: {url}，错误: {e}")
            finally:
                try:
                    driver.close()
                    driver.switch_to.window(driver.window_handles[0])
                except Exception:
                    pass
                time.sleep(0.8)
    finally:
        driver.quit()

if __name__ == "__main__":
    crawl_fed_reserve_speech()


def extract_page_date_iso(driver):
    # 仿照 press release：优先 p.article__time；不再使用“当天日期”兜底
    try:
        el = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "p.article__time"))
        )
        iso = parse_us_date_to_iso(el.text)
        if iso != "Unknown":
            return iso
    except Exception:
        pass

    # 次选：time[datetime]
    try:
        t = driver.find_element(By.CSS_SELECTOR, "time[datetime]")
        dt_attr = t.get_attribute("datetime") or ""
        iso = parse_us_date_to_iso(dt_attr)
        if iso != "Unknown":
            return iso
    except Exception:
        pass

    # 不再用“正文全文正则 + 当天日期”作为兜底，直接 Unknown
    return "Unknown"
    selectors = [
        "p.breadcrumb-date",
        "p.release-date",
        "p.article__time",
        "p.date",
        "span.breadcrumb-date",
        "span.release-date",
        "span.date",
        "time[datetime]"
    ]
    for sel in selectors:
        try:
            el = WebDriverWait(driver, 3).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, sel))
            )
            dt_attr = el.get_attribute("datetime")
            date_text = dt_attr if (el.tag_name.lower() == "time" and dt_attr) else el.text
            iso = parse_us_date_to_iso(date_text)
            if iso != "Unknown":
                return iso
        except Exception:
            pass
    try:
        body_text = driver.find_element(By.TAG_NAME, "body").text
        iso = parse_us_date_to_iso(body_text)
        if iso != "Unknown":
            return iso
    except Exception:
        pass
    return datetime.now().strftime("%Y-%m-%d")