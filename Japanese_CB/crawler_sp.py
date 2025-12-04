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
import re
from urllib.parse import urljoin, urlparse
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
START_DATE_SP = default_start
END_DATE_SP = default_end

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
def download_task_files(results, save_dir, speaker_role="Unknown Position", speaker_name="Unknown Speaker", date_str="Unknown Date"):
    # 创建保存目录
    os.makedirs(save_dir, exist_ok=True)
    
    # 用于收集所有md文件内容
    all_md_content = []
    
    for i, result in enumerate(results):
        try:
            task_id = result.get('task_id')
            if not task_id:
                print("未找到task_id, 跳过")
                continue
                
            # 为每个PDF创建独立的子文件夹
            pdf_subfolder = os.path.join(save_dir, f"PDF_{i+1}_{task_id}")
            os.makedirs(pdf_subfolder, exist_ok=True)
                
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
                                zip_path = os.path.join(pdf_subfolder, f"{task_id}.zip")
                                with open(zip_path, 'wb') as f:
                                    f.write(response.content)
                                
                                # 解压文件
                                with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                                    zip_ref.extractall(pdf_subfolder)
                                
                                # 删除zip文件
                                os.remove(zip_path)
                                print(f"任务 {task_id} 文件已下载并解压到: {pdf_subfolder}")
                                
                                # 收集md文件内容
                                for root, dirs, files in os.walk(pdf_subfolder):
                                    for file in files:
                                        if file.endswith('.md'):
                                            md_file_path = os.path.join(root, file)
                                            with open(md_file_path, 'r', encoding='utf-8') as f:
                                                md_content = f.read()
                                            # 在md内容前添加职位信息
                                            md_content_with_role = f"Role: {speaker_role}\n\n" + md_content
                                            all_md_content.append(md_content_with_role)
                                break
                            else:
                                print(f"下载任务 {task_id} 文件失败: {response.status_code}")
                                break
                        else:
                            print(f"任务 {task_id} 没有下载链接")
                            break
                    elif state == "failed":
                        print(f"任务 {task_id} 处理失败")
                        break
                    else:
                        print(f"任务 {task_id} 仍在处理中，等待...")
                        time.sleep(10)
                else:
                    print(f"检查任务 {task_id} 状态失败: {res.status_code}")
                    break
                    
        except Exception as e:
            print(f"处理任务 {i+1} 时出错: {str(e)}")
            continue
    
    # 将所有md内容合并到combined_pdf_content.txt
    if all_md_content:
        # 日期前缀文件名
        combined_txt_path = os.path.join(save_dir, f"{date_str}_combined_pdf_content.txt")
        with open(combined_txt_path, 'w', encoding='utf-8') as f:
            # 在开头添加完整的演讲者信息
            f.write(f"Role: {speaker_role}\n")
            f.write(f"Speaker name: {speaker_name}\n")  # 添加演讲者姓名
            f.write(f"Date: {date_str}\n")        # 添加日期
            f.write("=" * 50 + "\n")
            for i, content in enumerate(all_md_content, 1):
                f.write(f"\n--- PDF {i} ---\n")
                f.write(content)
                f.write("\n" + "=" * 50 + "\n")
        print(f"所有PDF内容已合并到: {combined_txt_path}")

# 爬取演讲者页面的主函数
def parse_date_from_td_improved(date_text):
    """改进的日期解析函数，参考boj_crawler._1&2.py的实现"""
    try:
        # 处理HTML实体和多余空格
        date_text = date_text.replace("&nbsp;", " ").replace("  ", " ").strip()
        
        # 处理特殊的月份缩写
        date_text = date_text.replace("Sept", "Sep")
        
        # 处理缩写月份带点号的情况
        if ". " in date_text:  # 如 "Nov. 15, 2024"
            # 移除月份缩写中的点号
            parts = date_text.split('. ')
            month_abbr = parts[0]
            rest = '. '.join(parts[1:])
            date_text = f"{month_abbr} {rest}"
            return datetime.strptime(date_text, "%b %d, %Y")
        else:  # 处理完整月份名称的情况
            try:
                return datetime.strptime(date_text, "%B %d, %Y")
            except:
                # 尝试月份缩写格式
                return datetime.strptime(date_text, "%b %d, %Y")
    except Exception as e:
        print(f"无法解析日期 '{date_text}': {str(e)}")
        return None

def is_date_in_range(date_obj, start_date_str, end_date_str):
    """检查日期是否在指定范围内"""
    if not date_obj:
        return False
    
    try:
        if start_date_str:
            start_date = datetime.strptime(start_date_str, "%m/%d/%Y")
            if date_obj < start_date:
                return False
        
        if end_date_str:
            end_date = datetime.strptime(end_date_str, "%m/%d/%Y")
            if date_obj > end_date:
                return False
        
        return True
    except:
        return False


def extract_role_from_page(driver, speaker_name):
    """从演讲者页面提取职位信息"""
    try:
        # 查找页面中的职位信息
        # 通常在页面标题或者介绍部分
        page_text = driver.find_element(By.TAG_NAME, "body").text
        
        # 检查常见的职位关键词
        if "Governor" in page_text and "Deputy" not in page_text:
            return "Governor"
        elif "Deputy Governor" in page_text:
            return "Deputy Governor"
        elif "Member of the Policy Board" in page_text or "Policy Board Member" in page_text:
            return "Member of the Policy Board"
        elif "Executive Director" in page_text:
            return "Executive Director"
        elif "Assistant Governor" in page_text:
            return "Assistant Governor"
        else:
            return "Unknown Position"
    except:
        return "Unknown Position"

def scrape_speech_content(driver, url, speaker_name, date_str, speaker_dir, speaker_role="Unknown Position"):
    """爬取演讲页面的内容，处理普通内容和PDF链接"""
    try:
        driver.get(url)
        time.sleep(2)
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        
        # 检查页面是否有h2标题
        h2_elements = driver.find_elements(By.TAG_NAME, "h2")
        
        if not h2_elements:
            # 没有h2标题的页面，通常包含PDF链接
            print(f"检测到没有<h2>标题的页面: {url}")
            
            # 查找PDF链接
            pdf_links = driver.find_elements(By.XPATH, "//a[contains(@href, '.pdf')]")
            
            if pdf_links:
                print(f"找到 {len(pdf_links)} 个PDF链接")
                
                # 收集所有PDF URL
                pdf_urls = []
                for link in pdf_links:
                    href = link.get_attribute("href")
                    if href:
                        # 处理相对链接
                        if href.startswith("/"):
                            href = "https://www.boj.or.jp" + href
                        pdf_urls.append(href)
                        print(f"PDF链接: {href}")
                
                if pdf_urls:
                    # 年/月分目录
                    year = date_str.split('-')[0]
                    month = date_str.split('-')[1]
                    pdf_dir = os.path.join(speaker_dir, year, month, f"{speaker_name}_{date_str}_PDFs")
                    os.makedirs(pdf_dir, exist_ok=True)
                    
                    # 处理PDF文件
                    try:
                        print(f"开始处理 {len(pdf_urls)} 个PDF文件...")
                        results = process_pdf_urls(pdf_urls)
                        
                        if results:
                            print(f"PDF处理完成，开始下载到: {pdf_dir}")
                            download_task_files(results, pdf_dir, speaker_role, speaker_name, date_str)  # 传递所有必要参数
                            
                            return {"type": "pdf", "folder": pdf_dir, "message": f"PDF页面已处理，共 {len(pdf_urls)} 个PDF文件"}
                        else:
                            print("PDF处理失败")
                            return {"type": "error", "message": "PDF页面检测到，但处理失败"}
                    except Exception as e:
                        print(f"处理PDF时出错: {str(e)}")
                        return {"type": "error", "message": f"PDF页面检测到，但处理出错: {str(e)}"}
                else:
                    return {"type": "error", "message": "检测到无h2标题页面，但未找到PDF链接"}
            else:
                return {"type": "error", "message": "检测到无h2标题页面，但未找到PDF链接"}
        else:
            # 年/月分目录
            year = date_str.split('-')[0]
            month = date_str.split('-')[1]
            # 有h2标题的页面，创建 YYYY-MM 目录保存内容
            ym_dir = os.path.join(speaker_dir, date_str[:7])
            os.makedirs(ym_dir, exist_ok=True)
            content_dir = ym_dir
            content_elements = driver.find_elements(By.CSS_SELECTOR, "div.main-content, div.content, main, article")
            if not content_elements:
                content_elements = [driver.find_element(By.TAG_NAME, "body")]
            
            content = ""
            for element in content_elements:
                content += element.text + "\n"
            
            return {"type": "content", "folder": content_dir, "content": content.strip()}
            
    except Exception as e:
        print(f"爬取内容时出错: {str(e)}")
        return {"type": "error", "message": str(e)}

# 移除硬编码的SPEAKER_ROLES字典，改为动态提取

def extract_speaker_roles_from_page(driver):
    """从演讲者页面动态提取演讲者和职位的映射关系"""
    speaker_roles = {}
    
    try:
        # 查找所有h2标题
        h2_elements = driver.find_elements(By.TAG_NAME, "h2")
        
        for h2 in h2_elements:
            # 获取h2标题文本，这就是职位信息
            role_text = h2.text.strip()
            
            # 跳过不相关的标题
            if "Former Officers" in role_text:
                break  # 遇到Former Officers就停止
            
            # 只处理包含职位关键词的h2标题
            if any(keyword in role_text for keyword in ["Governor", "Deputy", "Policy Board", "Executive", "Assistant"]):
                
                # 查找这个h2元素后面的ul.link-list01
                try:
                    # 使用XPath查找h2后面的兄弟元素中的ul.link-list01
                    following_elements = driver.execute_script("""
                        var h2 = arguments[0];
                        var result = [];
                        var current = h2.nextElementSibling;
                        
                        // 查找下一个h2之前的所有ul.link-list01元素
                        while (current && current.tagName !== 'H2') {
                            if (current.tagName === 'UL' && current.classList.contains('link-list01')) {
                                var links = current.querySelectorAll('a');
                                for (var i = 0; i < links.length; i++) {
                                    result.push({
                                        text: links[i].textContent.trim(),
                                        href: links[i].href
                                    });
                                }
                            }
                            current = current.nextElementSibling;
                        }
                        return result;
                    """, h2)
                    
                    # 将找到的链接与职位关联
                    for link_info in following_elements:
                        speaker_name = link_info['text']
                        speaker_roles[speaker_name] = role_text
                        
                except Exception as e:
                    print(f"处理h2元素时出错: {str(e)}")
                    continue
    
    except Exception as e:
        print(f"提取演讲者职位时出错: {str(e)}")
    
    return speaker_roles

def get_speaker_role_dynamic(speaker_name, speaker_roles_map):
    """根据动态提取的映射获取演讲者职位"""
    # 直接匹配
    if speaker_name in speaker_roles_map:
        return speaker_roles_map[speaker_name]
    
    # 模糊匹配（处理姓名格式差异）
    for name, role in speaker_roles_map.items():
        if speaker_name.upper() in name.upper() or name.upper() in speaker_name.upper():
            return role
    
    return "Unknown Position"

def crawl_speaker_page(START_DATE_SP, END_DATE_SP):
    """修改后的爬取演讲者页面函数"""
    driver = get_headless_browser()
    
    try:
        # 访问演讲者页面
        url = "https://www.boj.or.jp/en/about/press/koen_speaker/index.htm"
        driver.get(url)
        print(f"访问页面: {url}")
        
        # 等待页面加载
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.TAG_NAME, "body"))
        )
        
        # 动态提取演讲者职位映射
        print("开始提取演讲者职位映射...")
        speaker_roles_map = extract_speaker_roles_from_page(driver)
        print(f"提取到 {len(speaker_roles_map)} 个演讲者职位映射")
        
        clicked_links = []  # 存储点击的链接
        
        while True:
            # 确保我们在原始页面上
            if driver.current_url != url:
                driver.get(url)
                time.sleep(2)
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                # 重新提取职位映射（以防页面重新加载）
                speaker_roles_map = extract_speaker_roles_from_page(driver)
            
            # 只遍历h2标签查找Former Officers
            former_officers_position = float('inf')
            try:
                h2_elements = driver.find_elements(By.TAG_NAME, "h2")
                for h2 in h2_elements:
                    if "Former Officers" in h2.text:
                        former_officers_position = h2.location['y']
                        break
                        
            except Exception as e:
                print(f"查找Former Officers时出错: {str(e)}")
                former_officers_position = float('inf')
            
            # 查找所有的ul class="link-list01"中的链接
            try:
                # 查找所有的link-list01元素
                link_lists = driver.find_elements(By.CSS_SELECTOR, "ul.link-list01")
                
                # 收集所有链接
                all_links = []
                for link_list in link_lists:
                    links = link_list.find_elements(By.TAG_NAME, "a")
                    all_links.extend(links)
                
                # 找到第一个未点击且在Former Officers之前的链接
                link_found = False
                for link in all_links:
                    href = link.get_attribute("href")
                    link_text = link.text.strip()
                    
                    # 检查这个链接是否已经点击过
                    if href not in [clicked["href"] for clicked in clicked_links]:
                        # 检查链接位置是否在Former Officers之前
                        link_position = link.location['y']
                        
                        if link_position < former_officers_position:
                            
                            # 获取演讲者职位（使用动态提取的映射）
                            speaker_role = get_speaker_role_dynamic(link_text, speaker_roles_map)
                            
                            # 创建演讲者文件夹
                            speaker_name = link_text.strip()
                            speaker_dir = os.path.join(JCB_OUTPUT_DIR, "SPEECHES", speaker_name)
                            os.makedirs(speaker_dir, exist_ok=True)
                            
                            # 记录点击的链接
                            clicked_links.append({
                                "text": link_text,
                                "href": href,
                                "folder": speaker_dir,
                                "role": speaker_role
                            })
                            
                            # 点击链接进入演讲者页面
                            try:
                                driver.execute_script("arguments[0].click();", link)
                                time.sleep(2)
                                
                                # 等待页面加载
                                WebDriverWait(driver, 10).until(
                                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                                )
                                
                                # 在演讲者页面查找符合日期范围的演讲
                                rows = driver.find_elements(By.XPATH, "//tbody/tr")
                                
                                for row in rows:
                                    try:
                                        # 获取第一列的日期单元格
                                        date_cell = row.find_element(By.XPATH, "./td[1]")
                                        date_text = date_cell.text.strip()
                                        
                                        # 跳过空的日期
                                        if not date_text:
                                            continue
                                            
                                        # 使用改进的日期解析函数
                                        date_obj = parse_date_from_td_improved(date_text)
                                        
                                        if date_obj and is_date_in_range(date_obj, START_DATE_SP, END_DATE_SP):
                                            # 获取第二列的链接单元格
                                            link_cell = row.find_element(By.XPATH, "./td[2]")
                                            speech_links = link_cell.find_elements(By.TAG_NAME, "a")
                                            
                                            for speech_link in speech_links:
                                                speech_href = speech_link.get_attribute("href")
                                                if speech_href and speech_href.startswith("http"):
                                                    # 爬取演讲内容（传递职位信息）
                                                    date_str = date_obj.strftime("%Y-%m-%d")
                                                    result = scrape_speech_content(driver, speech_href, speaker_name, date_str, speaker_dir, speaker_role)
                                                    
                                                    if result and result["type"] == "content":
                                                        content_dir = result["folder"]
                                                        content = result["content"]
                                                        result_role = result.get("role", speaker_role)
                                                        # 日期前缀命名：YYYY-MM-DD_演讲者.txt
                                                        filename = f"{date_str}_{speaker_name}.txt"
                                                        filepath = os.path.join(content_dir, filename)
                                                        with open(filepath, 'w', encoding='utf-8') as f:
                                                            f.write(f"Role: {result_role}\n")
                                                            f.write(f"Speaker name: {speaker_name}\n")
                                                            f.write(f"Date: {date_str}\n")  # 改为使用统一的date_str格式
                                                            f.write("=" * 50 + "\n")
                                                            f.write(content)
                                                                                                                
                                                    elif result and result["type"] == "pdf":
                                                        # PDF页面已经处理完成
                                                        print(f"PDF页面处理完成: {result['message']}")
                                                        
                                                    elif result and result["type"] == "error":
                                                        # 处理出错
                                                        print(f"处理出错: {result['message']}")
                                                    
                                                    # 返回演讲者页面
                                                    driver.back()
                                                    time.sleep(1)
                                                    
                                    except Exception as e:
                                        # 跳过无法处理的行
                                        continue
                                        
                            except Exception as e:
                                print(f"处理演讲者页面时出错: {str(e)}")
                            
                            link_found = True
                            break
                
                if not link_found:
                    print("没有找到更多在Former Officers之前的可点击链接")
                    break
                    
            except Exception as e:
                print(f"查找链接时出错: {str(e)}")
                break
        
        return clicked_links
        
    except Exception as e:
        print(f"爬取过程中发生错误: {str(e)}")
        return []
    
    finally:
        driver.quit()

# 主程序入口
if __name__ == "__main__":
    clicked_links = crawl_speaker_page(START_DATE_SP, END_DATE_SP)