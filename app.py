from flask import Flask, render_template, request, jsonify, send_file
import threading
import os
import sys
from datetime import datetime
import logging  # 添加日志模块导入
import io
import zipfile

# 导入三个央行的管理器
from Federal_RS.fed_crawler_manager import FEDCrawlerManager
from European_CB.ecb_crawler_manager import ECBCrawlerManager
from Japanese_CB.jcb_crawler_manager import JCBCrawlerManager
# 导入配置文件中的输出目录变量
from config import FED_OUTPUT_DIR, ECB_OUTPUT_DIR, JCB_OUTPUT_DIR

app = Flask(__name__)

# 顶层辅助：统一读取 JSON/表单/Query/Path 的参数
def _get_json_body():
    try:
        return request.get_json(silent=True) or {}
    except Exception:
        return {}


def get_param(key, default=None):
    body = _get_json_body()
    if key in body:
        return body.get(key, default)
    val = request.form.get(key)
    if val is not None:
        return val
    val = request.args.get(key)
    if val is not None:
        return val
    # 兼容路径参数
    if request.view_args and key in request.view_args:
        return request.view_args.get(key, default)
    return default


def get_list(key):
    body = _get_json_body()
    if key in body:
        v = body.get(key)
        if isinstance(v, list):
            return v
        if isinstance(v, str):
            return [s.strip() for s in v.replace('，', ',').split(',') if s.strip()]
        return []
    # 表单/Query的多值或逗号分隔
    vals = request.form.getlist(key)
    if vals:
        return vals
    vals = request.args.getlist(key)
    if vals:
        return vals
    v = request.form.get(key) or request.args.get(key)
    if v:
        return [s.strip() for s in v.replace('，', ',').split(',') if s.strip()]
    return []


def parse_bool(val, default=False):
    if val is None:
        return default
    if isinstance(val, bool):
        return val
    s = str(val).strip().lower()
    if s in {'1', 'true', 'yes', 'on'}:
        return True
    if s in {'0', 'false', 'no', 'off'}:
        return False
    return default


# 全局任务状态
task_status = {
    'running': False,
    'progress': 0,
    'message': '等待开始...',
    'output_files': {},
    'current_bank': None
}

# 日本央行数据类型配置
JCB_DATA_TYPES = {
    'cgmmo': 'Change in the Guideline for Money Market Operations',
    'hoeap': 'Highlights of the Outlook for Economic Activity and Prices',
    'oeap': 'Outlook for Economic Activity and Prices',
    'sompm': 'Summary of Opinions at the Monetary Policy Meetings',
    'speeches': 'Speeches'
}

def run_fed_crawler_task(releases_start, releases_end, ecop_start, ecop_end, 
                        speech_start, speech_end, speakers):
    """运行美联储爬虫任务"""
    global task_status
    try:
        task_status.update({
            'running': True,
            'progress': 0,
            'message': '初始化美联储爬虫管理器...',
            'current_bank': 'FED'
        })
        
        # 创建输出目录
        output_dir = FED_OUTPUT_DIR
        os.makedirs(output_dir, exist_ok=True)
        
        # 初始化管理器
        manager = FEDCrawlerManager(output_dir=output_dir)
        
        # 设置日期范围
        task_status.update({'progress': 10, 'message': '设置日期范围...'})
        manager.set_releases_date_range(releases_start, releases_end)
        manager.set_ecop_date_range(ecop_start, ecop_end)
        manager.set_speech_date_range(speech_start, speech_end)
        
        # 设置演讲者
        if speakers:
            manager.set_speech_speakers(speakers)
        
        task_status.update({'progress': 20, 'message': '开始运行爬虫...'})
        
        # 运行完整工作流程
        output_files = manager.run_complete_workflow()
        
        task_status.update({
            'running': False,
            'progress': 100,
            'message': '美联储数据爬取和分析完成！',
            'output_files': output_files
        })
        
    except Exception as e:
        task_status.update({
            'running': False,
            'progress': 0,
            'message': f'错误: {str(e)}',
            'output_files': {}
        })

def run_ecb_crawler_task(mpd_start, mpd_end, ces_start, ces_end, spf_start, spf_end,
                        safe_start, safe_end, speech_start, speech_end, speakers):
    """运行欧央行爬虫任务"""
    global task_status
    try:
        task_status.update({
            'running': True,
            'progress': 0,
            'message': '初始化欧央行爬虫管理器...',
            'current_bank': 'ECB'
        })
        
        # 创建输出目录
        output_dir = ECB_OUTPUT_DIR
        os.makedirs(output_dir, exist_ok=True)
        
        # 初始化管理器
        manager = ECBCrawlerManager(output_dir=output_dir)
        
        # 设置日期范围
        task_status.update({'progress': 10, 'message': '设置日期范围...'})
        manager.set_mpd_date_range(mpd_start, mpd_end)
        manager.set_ces_date_range(ces_start, ces_end)
        manager.set_spf_date_range(spf_start, spf_end)
        manager.set_safe_date_range(safe_start, safe_end)
        manager.set_speech_date_range(speech_start, speech_end)
        
        # 设置演讲者
        if speakers:
            manager.set_speech_speakers(speakers)
        
        task_status.update({'progress': 20, 'message': '开始运行爬虫...'})
        
        # 运行完整工作流程
        output_files = manager.run_complete_workflow()
        
        task_status.update({
            'running': False,
            'progress': 100,
            'message': '欧央行数据爬取和分析完成！',
            'output_files': output_files
        })
        
    except Exception as e:
        task_status.update({
            'running': False,
            'progress': 0,
            'message': f'错误: {str(e)}',
            'output_files': {}
        })

def run_jcb_crawler_task(data_types=None, cgmmo_start=None, cgmmo_end=None, hoeap_start=None, hoeap_end=None,
                        oeap_start=None, oeap_end=None, sompm_end=None, 
                        speech_start=None, speech_end=None):
    """运行日本央行爬虫任务"""
    global task_status
    try:
        task_status.update({
            'running': True,
            'progress': 0,
            'message': '初始化日本央行爬虫管理器...',
            'current_bank': 'JCB'
        })
        
        # 创建输出目录
        output_dir = JCB_OUTPUT_DIR
        os.makedirs(output_dir, exist_ok=True)
        
        # 初始化管理器
        manager = JCBCrawlerManager(output_dir=output_dir)
        
        # 如果没有指定数据类型，默认选择所有类型
        if data_types is None or len(data_types) == 0:
            data_types = list(JCB_DATA_TYPES.keys())
        
        # 设置日期范围
        task_status.update({'progress': 10, 'message': '设置日期范围...'})
        if 'cgmmo' in data_types:
            manager.set_cgmmo_date_range(cgmmo_start, cgmmo_end)
        if 'hoeap' in data_types:
            manager.set_hoeap_date_range(hoeap_start, hoeap_end)
        if 'oeap' in data_types:
            manager.set_oeap_date_range(oeap_start, oeap_end)
        if 'sompm' in data_types:
            manager.set_sompm_date_range(sompm_end)
        if 'speeches' in data_types:
            manager.set_sp_date_range(speech_start, speech_end)
        
        task_status.update({'progress': 20, 'message': '开始运行爬虫...'})
        
        # 运行完整工作流程
        output_files = manager.run_complete_workflow()
        
        task_status.update({
            'running': False,
            'progress': 100,
            'message': '日本央行数据爬取和分析完成！',
            'output_files': output_files
        })
        
    except Exception as e:
        task_status.update({
            'running': False,
            'progress': 0,
            'message': f'错误: {str(e)}',
            'output_files': {}
        })

@app.route('/')
def index():
    # 从config.py获取演讲者配置
    from config import FED_SPEAKERS, SPEAKER_ROLES
    
    # 构建演讲者列表
    fed_speakers_list = list(FED_SPEAKERS.keys())
    ecb_speakers_list = list(SPEAKER_ROLES.keys())
    
    return render_template('index.html', 
                         jcb_data_types=JCB_DATA_TYPES,
                         fed_speakers=fed_speakers_list,
                         ecb_speakers=ecb_speakers_list)

def convert_date_format(date_str):
    """将YYYY-MM-DD格式转换为MM/DD/YYYY格式"""
    if date_str and len(date_str) == 10:
        try:
            year, month, day = date_str.split('-')
            return f"{month}/{day}/{year}"
        except ValueError:
            return date_str

# 新增：从文本中提取第一个 YYYY-MM-DD 格式日期
def extract_first_iso_date(text):
    import re
    from datetime import datetime

    def is_valid_iso(iso):
        try:
            dt = datetime.strptime(iso, "%Y-%m-%d")
            return 1900 <= dt.year <= 2100
        except Exception:
            return False

    if not text:
        return None

    # 依次尝试不同格式，找到“第一个合法日期”
    # 1) 直接 YYYY-MM-DD（不加单词边界以兼容下划线/中文等后缀）
    for m in re.finditer(r'(\d{4}-\d{2}-\d{2})', text):
        iso = m.group(1)
        if is_valid_iso(iso):
            return iso

    # 2) 兼容分隔符变体：YYYY_MM_DD、YYYY.MM.DD
    for m in re.finditer(r'(\d{4})[-_\.](\d{2})[-_\.](\d{2})', text):
        y, mn, dd = m.groups()
        iso = f"{int(y):04d}-{int(mn):02d}-{int(dd):02d}"
        if is_valid_iso(iso):
            return iso

    # 3) 兼容中文日期：YYYY年MM月DD日
    for m in re.finditer(r'(\d{4})年(\d{1,2})月(\d{1,2})日', text):
        y, mn, dd = m.groups()
        iso = f"{int(y):04d}-{int(mn):02d}-{int(dd):02d}"
        if is_valid_iso(iso):
            return iso

    # 4) 兼容紧凑格式：YYYYMMDD（加词边界，减少误匹配）
    for m in re.finditer(r'\b(\d{4})(\d{2})(\d{2})\b', text):
        y, mn, dd = m.groups()
        iso = f"{int(y):04d}-{int(mn):02d}-{int(dd):02d}"
        if is_valid_iso(iso):
            return iso

    return None

def find_max_iso_date_in_dir(dir_path):
    """遍历目录，返回最大 YYYY-MM-DD；若仅有 YYYY-MM，按该月最后一天降级"""
    import os, re, calendar
    from datetime import datetime

    def is_valid_iso(iso):
        try:
            dt = datetime.strptime(iso, "%Y-%m-%d")
            return 2010 <= dt.year <= 2030
        except Exception:
            return False

    try:
        if not dir_path or not os.path.isdir(dir_path):
            return None
        max_date = None
        for root, dirs, files in os.walk(dir_path):
            for name in dirs + files:
                # 先找“合法的日粒度”日期
                iso = extract_first_iso_date(name)

                # 若找不到，降级匹配 YYYY-MM，并补该月第一天（改动点）
                if not iso:
                    m = re.search(r'(\d{4})[-_\.](\d{2})', name)
                    if m:
                        y, mn = m.groups()
                        try:
                            candidate = f"{int(y):04d}-{int(mn):02d}-01"
                            iso = candidate if is_valid_iso(candidate) else None
                        except Exception:
                            iso = None

                if iso and ((max_date is None) or (iso > max_date)):
                    max_date = iso
        return max_date
    except Exception:
        return None

@app.route('/run_crawler', methods=['POST'])
def run_crawler():
    """全流程接口：按bank运行爬取+分析"""
    global task_status
    if task_status['running']:
        return jsonify({'error': '任务正在运行中'}), 400

    bank = get_param('bank') or get_param('bank_system')
    data_types = [t.strip().lower() for t in get_list('data_types')]
    use_provided_dates = parse_bool(get_param('use_provided_dates'), default=False)

    if bank == 'ecb':
        if use_provided_dates:
            mpd_start = convert_date_format(get_param('mpd_start_date'))
            mpd_end = convert_date_format(get_param('mpd_end_date'))
            ces_start = convert_date_format(get_param('ces_start_date'))
            ces_end = convert_date_format(get_param('ces_end_date'))
            spf_start = convert_date_format(get_param('spf_start_date'))
            spf_end = convert_date_format(get_param('spf_end_date'))
            safe_start = convert_date_format(get_param('safe_start_date'))
            safe_end = convert_date_format(get_param('safe_end_date'))
            speech_start = convert_date_format(get_param('speech_start_date'))
            speech_end = convert_date_format(get_param('speech_end_date'))
        else:
            mpd_start = mpd_end = None
            ces_start = ces_end = None
            spf_start = spf_end = None
            safe_start = safe_end = None
            speech_start = speech_end = None

        speakers = get_list('ecb_speakers') or get_list('speakers')
        thread = threading.Thread(
            target=run_ecb_crawler_task,
            args=(mpd_start, mpd_end, ces_start, ces_end, spf_start, spf_end,
                  safe_start, safe_end, speech_start, speech_end, speakers)
        )
        thread.start()

    elif bank == 'fed':
        if use_provided_dates:
            releases_start = convert_date_format(get_param('releases_start_date'))
            releases_end = convert_date_format(get_param('releases_end_date'))
            ecop_start = convert_date_format(get_param('ecop_start_date'))
            ecop_end = convert_date_format(get_param('ecop_end_date'))
            speech_start = convert_date_format(get_param('speech_start_date'))
            speech_end = convert_date_format(get_param('speech_end_date'))
        else:
            releases_start = releases_end = None
            ecop_start = ecop_end = None
            speech_start = speech_end = None

        speakers = get_list('fed_speakers') or get_list('speakers')
        thread = threading.Thread(
            target=run_fed_crawler_task,
            args=(releases_start, releases_end, ecop_start, ecop_end,
                  speech_start, speech_end, speakers)
        )
        thread.start()

    elif bank == 'jcb':
        if use_provided_dates:
            cgmmo_start = convert_date_format(get_param('cgmmo_start_date'))
            cgmmo_end = convert_date_format(get_param('cgmmo_end_date'))
            hoeap_start = convert_date_format(get_param('hoeap_start_date'))
            hoeap_end = convert_date_format(get_param('hoeap_end_date'))
            oeap_start = convert_date_format(get_param('oeap_start_date'))
            oeap_end = convert_date_format(get_param('oeap_end_date'))
            sompm_end = convert_date_format(get_param('sompm_end_date'))
            speech_start = convert_date_format(get_param('speech_start_date'))
            speech_end = convert_date_format(get_param('speech_end_date'))
        else:
            cgmmo_start = cgmmo_end = None
            hoeap_start = hoeap_end = None
            oeap_start = oeap_end = None
            sompm_end = None
            speech_start = speech_end = None

        thread = threading.Thread(
            target=run_jcb_crawler_task,
            args=(data_types, cgmmo_start, cgmmo_end, hoeap_start, hoeap_end,
                  oeap_start, oeap_end, sompm_end, speech_start, speech_end)
        )
        thread.start()

    elif bank == 'all':
        params = {
            # JCB
            'cgmmo_start': convert_date_format(get_param('cgmmo_start_date')) if use_provided_dates else None,
            'cgmmo_end': convert_date_format(get_param('cgmmo_end_date')) if use_provided_dates else None,
            'hoeap_start': convert_date_format(get_param('hoeap_start_date')) if use_provided_dates else None,
            'hoeap_end': convert_date_format(get_param('hoeap_end_date')) if use_provided_dates else None,
            'oeap_start': convert_date_format(get_param('oeap_start_date')) if use_provided_dates else None,
            'oeap_end': convert_date_format(get_param('oeap_end_date')) if use_provided_dates else None,
            'sompm_end': convert_date_format(get_param('sompm_end_date')) if use_provided_dates else None,
            'jcb_speech_start': convert_date_format(get_param('speech_start_date')) if use_provided_dates else None,
            'jcb_speech_end': convert_date_format(get_param('speech_end_date')) if use_provided_dates else None,
            # ECB
            'mpd_start': convert_date_format(get_param('mpd_start_date')) if use_provided_dates else None,
            'mpd_end': convert_date_format(get_param('mpd_end_date')) if use_provided_dates else None,
            'ces_start': convert_date_format(get_param('ces_start_date')) if use_provided_dates else None,
            'ces_end': convert_date_format(get_param('ces_end_date')) if use_provided_dates else None,
            'spf_start': convert_date_format(get_param('spf_start_date')) if use_provided_dates else None,
            'spf_end': convert_date_format(get_param('spf_end_date')) if use_provided_dates else None,
            'safe_start': convert_date_format(get_param('safe_start_date')) if use_provided_dates else None,
            'safe_end': convert_date_format(get_param('safe_end_date')) if use_provided_dates else None,
            'ecb_speech_start': convert_date_format(get_param('speech_start_date')) if use_provided_dates else None,
            'ecb_speech_end': convert_date_format(get_param('speech_end_date')) if use_provided_dates else None,
            'ecb_speakers': get_list('ecb_speakers') or get_list('speakers'),
            # FED
            'releases_start': convert_date_format(get_param('releases_start_date')) if use_provided_dates else None,
            'releases_end': convert_date_format(get_param('releases_end_date')) if use_provided_dates else None,
            'ecop_start': convert_date_format(get_param('ecop_start_date')) if use_provided_dates else None,
            'ecop_end': convert_date_format(get_param('ecop_end_date')) if use_provided_dates else None,
            'fed_speech_start': convert_date_format(get_param('speech_start_date')) if use_provided_dates else None,
            'fed_speech_end': convert_date_format(get_param('speech_end_date')) if use_provided_dates else None,
            'fed_speakers': get_list('fed_speakers') or get_list('speakers'),
        }
        thread = threading.Thread(
            target=run_all_workflow_task,
            args=(data_types, use_provided_dates, params)
        )
        thread.start()
    else:
        return jsonify({'error': '未知的央行类型'}), 400

    return jsonify({'message': '任务已启动'}), 200

def run_all_workflow_task(data_types, use_provided_dates, params):
    """ALL模式：顺序执行三家完整工作流，并聚合输出"""
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化全部工作流...', 'current_bank': 'ALL', 'output_files': {}})
        today_mmdd = datetime.today().strftime("%m/%d/%Y")

        # JCB
        task_status.update({'progress': 5, 'message': 'JCB 工作流准备...', 'current_bank': 'JCB'})
        jcb_manager = JCBCrawlerManager(output_dir=JCB_OUTPUT_DIR)
        jcb_dirs = {
            'cgmmo': os.path.join(JCB_OUTPUT_DIR, 'CGMMO'),
            'hoeap': os.path.join(JCB_OUTPUT_DIR, 'HOEAP'),
            'oeap': os.path.join(JCB_OUTPUT_DIR, 'OEAP'),
            'sompm': os.path.join(JCB_OUTPUT_DIR, 'SOMPM'),
            'speeches': os.path.join(JCB_OUTPUT_DIR, 'SPEECHES'),
        }
        types = [t.lower() for t in data_types] if data_types else []
        # 增量日期（未提供时，从模块最大日期→今天）
        if ('cgmmo' in types) or (not data_types):
            start = params['cgmmo_start'] or convert_date_format(find_max_iso_date_in_dir(jcb_dirs['cgmmo']))
            end = params['cgmmo_end'] or today_mmdd
            jcb_manager.set_cgmmo_date_range(start, end)
        if ('hoeap' in types) or (not data_types):
            start = params['hoeap_start'] or convert_date_format(find_max_iso_date_in_dir(jcb_dirs['hoeap']))
            end = params['hoeap_end'] or today_mmdd
            jcb_manager.set_hoeap_date_range(start, end)
        if ('oeap' in types) or (not data_types):
            start = params['oeap_start'] or convert_date_format(find_max_iso_date_in_dir(jcb_dirs['oeap']))
            end = params['oeap_end'] or today_mmdd
            jcb_manager.set_oeap_date_range(start, end)
        if ('sompm' in types) or (not data_types):
            end = params['sompm_end'] or (convert_date_format(find_max_iso_date_in_dir(jcb_dirs['sompm'])) or today_mmdd)
            jcb_manager.set_sompm_date_range(end)
        if ('speeches' in types or 'speech' in types) or (not data_types):
            start = params['jcb_speech_start'] or convert_date_format(find_max_iso_date_in_dir(jcb_dirs['speeches']))
            end = params['jcb_speech_end'] or today_mmdd
            jcb_manager.set_sp_date_range(start, end)
        jcb_out = jcb_manager.run_complete_workflow()

        task_status.update({'progress': 33, 'message': 'JCB 工作流完成', 'current_bank': 'ECB'})

        # ECB
        ecb_manager = ECBCrawlerManager(output_dir=ECB_OUTPUT_DIR)
        ecb_dirs = {
            'mpd': os.path.join(ECB_OUTPUT_DIR, 'MPD'),
            'ces': os.path.join(ECB_OUTPUT_DIR, 'CES'),
            'spf': os.path.join(ECB_OUTPUT_DIR, 'SPF'),
            'safe': os.path.join(ECB_OUTPUT_DIR, 'SAFE'),
            'speeches': os.path.join(ECB_OUTPUT_DIR, 'SPEECHES'),
        }
        if ('mpd' in types) or (not data_types):
            start = params['mpd_start'] or convert_date_format(find_max_iso_date_in_dir(ecb_dirs['mpd']))
            end = params['mpd_end'] or today_mmdd
            ecb_manager.set_mpd_date_range(start, end)
        if ('ces' in types) or (not data_types):
            start = params['ces_start'] or convert_date_format(find_max_iso_date_in_dir(ecb_dirs['ces']))
            end = params['ces_end'] or today_mmdd
            ecb_manager.set_ces_date_range(start, end)
        if ('spf' in types) or (not data_types):
            start = params['spf_start'] or convert_date_format(find_max_iso_date_in_dir(ecb_dirs['spf']))
            end = params['spf_end'] or today_mmdd
            ecb_manager.set_spf_date_range(start, end)
        if ('safe' in types) or (not data_types):
            start = params['safe_start'] or convert_date_format(find_max_iso_date_in_dir(ecb_dirs['safe']))
            end = params['safe_end'] or today_mmdd
            ecb_manager.set_safe_date_range(start, end)
        if ('speeches' in types or 'speech' in types) or (not data_types):
            start = params['ecb_speech_start'] or convert_date_format(find_max_iso_date_in_dir(ecb_dirs['speeches']))
            end = params['ecb_speech_end'] or today_mmdd
            ecb_manager.set_speech_date_range(start, end)
            if params['ecb_speakers']:
                ecb_manager.set_speech_speakers(params['ecb_speakers'])
        ecb_out = ecb_manager.run_complete_workflow()

        task_status.update({'progress': 66, 'message': 'ECB 工作流完成', 'current_bank': 'FED'})

        # FED
        fed_manager = FEDCrawlerManager(output_dir=FED_OUTPUT_DIR)
        fed_dirs = {
            'press_releases': os.path.join(FED_OUTPUT_DIR, 'press_releases'),
            'economic_projection': os.path.join(FED_OUTPUT_DIR, 'economic_projection'),
            'speeches': os.path.join(FED_OUTPUT_DIR, 'speeches'),
        }
        if ('press_releases' in types or 'releases' in types) or (not data_types):
            start = params['releases_start'] or convert_date_format(find_max_iso_date_in_dir(fed_dirs['press_releases']))
            end = params['releases_end'] or today_mmdd
            fed_manager.set_releases_date_range(start, end)
        if ('economic_projection' in types or 'ecop' in types) or (not data_types):
            start = params['ecop_start'] or convert_date_format(find_max_iso_date_in_dir(fed_dirs['economic_projection']))
            end = params['ecop_end'] or today_mmdd
            fed_manager.set_ecop_date_range(start, end)
        if ('speeches' in types or 'speech' in types) or (not data_types):
            start = params['fed_speech_start'] or convert_date_format(find_max_iso_date_in_dir(fed_dirs['speeches']))
            end = params['fed_speech_end'] or today_mmdd
            fed_manager.set_speech_date_range(start, end)
            if params['fed_speakers']:
                fed_manager.set_speech_speakers(params['fed_speakers'])
        fed_out = fed_manager.run_complete_workflow()

        # 聚合输出，为兼容目前下载逻辑，默认excel/word指向ECB
        aggregated = {
            'jcb_excel': jcb_out.get('excel'),
            'jcb_word': jcb_out.get('word'),
            'ecb_excel': ecb_out.get('excel'),
            'ecb_word': ecb_out.get('word'),
            'fed_excel': fed_out.get('excel'),
            'fed_word': fed_out.get('word'),
        }
        if ecb_out.get('excel'):
            aggregated['excel'] = ecb_out.get('excel')
        if ecb_out.get('word'):
            aggregated['word'] = ecb_out.get('word')

        task_status.update({'running': False, 'progress': 100, 'message': '全部工作流完成', 'current_bank': 'ALL', 'output_files': aggregated})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

@app.route('/crawl', methods=['POST'])
def crawl():
    """总爬虫接口：通过 bank + data_types 选择性执行"""
    global task_status
    if task_status['running']:
        return jsonify({'error': '任务正在运行中'}), 400

    bank = get_param('bank') or get_param('bank_system')
    data_types = [t.strip().lower() for t in get_list('data_types')]
    use_provided_dates = parse_bool(get_param('use_provided_dates'), default=False)

    if bank == 'jcb':
        if use_provided_dates:
            cgmmo_start = convert_date_format(get_param('cgmmo_start_date'))
            cgmmo_end = convert_date_format(get_param('cgmmo_end_date'))
            hoeap_start = convert_date_format(get_param('hoeap_start_date'))
            hoeap_end = convert_date_format(get_param('hoeap_end_date'))
            oeap_start = convert_date_format(get_param('oeap_start_date'))
            oeap_end = convert_date_format(get_param('oeap_end_date'))
            sompm_end = convert_date_format(get_param('sompm_end_date'))
            speech_start = convert_date_format(get_param('speech_start_date'))
            speech_end = convert_date_format(get_param('speech_end_date'))
        else:
            cgmmo_start = cgmmo_end = None
            hoeap_start = hoeap_end = None
            oeap_start = oeap_end = None
            sompm_end = None
            speech_start = speech_end = None

        thread = threading.Thread(
            target=run_jcb_crawl_only_task,
            args=(data_types, cgmmo_start, cgmmo_end, hoeap_start, hoeap_end,
                  oeap_start, oeap_end, sompm_end, speech_start, speech_end)
        )
        thread.start()

    elif bank == 'ecb':
        if use_provided_dates:
            mpd_start = convert_date_format(get_param('mpd_start_date'))
            mpd_end = convert_date_format(get_param('mpd_end_date'))
            ces_start = convert_date_format(get_param('ces_start_date'))
            ces_end = convert_date_format(get_param('ces_end_date'))
            spf_start = convert_date_format(get_param('spf_start_date'))
            spf_end = convert_date_format(get_param('spf_end_date'))
            safe_start = convert_date_format(get_param('safe_start_date'))
            safe_end = convert_date_format(get_param('safe_end_date'))
            speech_start = convert_date_format(get_param('speech_start_date'))
            speech_end = convert_date_format(get_param('speech_end_date'))
        else:
            mpd_start = mpd_end = None
            ces_start = ces_end = None
            spf_start = spf_end = None
            safe_start = safe_end = None
            speech_start = speech_end = None

        speakers = get_list('ecb_speakers') or get_list('speakers')
        thread = threading.Thread(
            target=run_ecb_crawl_only_task,
            args=(data_types, mpd_start, mpd_end, ces_start, ces_end, spf_start, spf_end,
                  safe_start, safe_end, speech_start, speech_end, speakers)
        )
        thread.start()

    elif bank == 'fed':
        if use_provided_dates:
            releases_start = convert_date_format(get_param('releases_start_date'))
            releases_end = convert_date_format(get_param('releases_end_date'))
            ecop_start = convert_date_format(get_param('ecop_start_date'))
            ecop_end = convert_date_format(get_param('ecop_end_date'))
            speech_start = convert_date_format(get_param('speech_start_date'))
            speech_end = convert_date_format(get_param('speech_end_date'))
        else:
            releases_start = releases_end = None
            ecop_start = ecop_end = None
            speech_start = speech_end = None

        speakers = get_list('fed_speakers') or get_list('speakers')
        thread = threading.Thread(
            target=run_fed_crawl_only_task,
            args=(data_types, releases_start, releases_end, ecop_start, ecop_end,
                  speech_start, speech_end, speakers)
        )
        thread.start()

    elif bank == 'all':
        params = {
            # JCB
            'cgmmo_start': convert_date_format(get_param('cgmmo_start_date')) if use_provided_dates else None,
            'cgmmo_end': convert_date_format(get_param('cgmmo_end_date')) if use_provided_dates else None,
            'hoeap_start': convert_date_format(get_param('hoeap_start_date')) if use_provided_dates else None,
            'hoeap_end': convert_date_format(get_param('hoeap_end_date')) if use_provided_dates else None,
            'oeap_start': convert_date_format(get_param('oeap_start_date')) if use_provided_dates else None,
            'oeap_end': convert_date_format(get_param('oeap_end_date')) if use_provided_dates else None,
            'sompm_end': convert_date_format(get_param('sompm_end_date')) if use_provided_dates else None,
            'jcb_speech_start': convert_date_format(get_param('speech_start_date')) if use_provided_dates else None,
            'jcb_speech_end': convert_date_format(get_param('speech_end_date')) if use_provided_dates else None,
            # ECB
            'mpd_start': convert_date_format(get_param('mpd_start_date')) if use_provided_dates else None,
            'mpd_end': convert_date_format(get_param('mpd_end_date')) if use_provided_dates else None,
            'ces_start': convert_date_format(get_param('ces_start_date')) if use_provided_dates else None,
            'ces_end': convert_date_format(get_param('ces_end_date')) if use_provided_dates else None,
            'spf_start': convert_date_format(get_param('spf_start_date')) if use_provided_dates else None,
            'spf_end': convert_date_format(get_param('spf_end_date')) if use_provided_dates else None,
            'safe_start': convert_date_format(get_param('safe_start_date')) if use_provided_dates else None,
            'safe_end': convert_date_format(get_param('safe_end_date')) if use_provided_dates else None,
            'ecb_speech_start': convert_date_format(get_param('speech_start_date')) if use_provided_dates else None,
            'ecb_speech_end': convert_date_format(get_param('speech_end_date')) if use_provided_dates else None,
            'ecb_speakers': get_list('ecb_speakers') or get_list('speakers'),
            # FED
            'releases_start': convert_date_format(get_param('releases_start_date')) if use_provided_dates else None,
            'releases_end': convert_date_format(get_param('releases_end_date')) if use_provided_dates else None,
            'ecop_start': convert_date_format(get_param('ecop_start_date')) if use_provided_dates else None,
            'ecop_end': convert_date_format(get_param('ecop_end_date')) if use_provided_dates else None,
            'fed_speech_start': convert_date_format(get_param('speech_start_date')) if use_provided_dates else None,
            'fed_speech_end': convert_date_format(get_param('speech_end_date')) if use_provided_dates else None,
            'fed_speakers': get_list('fed_speakers') or get_list('speakers'),
        }

        thread = threading.Thread(
            target=run_all_crawl_only_task,
            args=(data_types, params['cgmmo_start'], params['cgmmo_end'],
                  params['hoeap_start'], params['hoeap_end'], params['oeap_start'],
                  params['oeap_end'], params['sompm_end'], params['jcb_speech_start'],
                  params['jcb_speech_end'], params['mpd_start'], params['mpd_end'],
                  params['ces_start'], params['ces_end'], params['spf_start'],
                  params['spf_end'], params['safe_start'], params['safe_end'],
                  params['ecb_speech_start'], params['ecb_speech_end'], params['ecb_speakers'],
                  params['releases_start'], params['releases_end'], params['ecop_start'],
                  params['ecop_end'], params['fed_speech_start'], params['fed_speech_end'],
                  params['fed_speakers'])
        )
        thread.start()
    else:
        return jsonify({'error': '未知的央行类型'}), 400

    return jsonify({'message': '任务已启动'}), 200

@app.route('/analyze', methods=['POST'])
def analyze():
    """总分析接口：通过 bank + data_types 选择性执行"""
    global task_status
    if task_status['running']:
        return jsonify({'error': '任务正在运行中'}), 400

    bank = (get_param('bank') or get_param('bank_system') or '').lower()
    data_types = [t.strip().lower() for t in get_list('data_types')]

    if bank == 'jcb':
        thread = threading.Thread(
            target=run_jcb_analyze_only_task,
            args=(data_types,)
        )
        thread.start()

    elif bank == 'ecb':
        thread = threading.Thread(
            target=run_ecb_analyze_only_task,
            args=(data_types,)
        )
        thread.start()

    elif bank == 'fed':
        thread = threading.Thread(
            target=run_fed_analyze_only_task,
            args=(data_types,)
        )
        thread.start()

    elif bank == 'all':
        thread = threading.Thread(
            target=run_all_analyze_only_task,
            args=(data_types,)
        )
        thread.start()
    else:
        return jsonify({'error': '缺少或无效的银行参数'}), 400

    return jsonify({'message': '分析任务已启动'})

@app.route('/crawl/<bank>', methods=['POST'])
def crawl_bank(bank):
    """央行专属爬虫接口：/crawl/fed|ecb|jcb"""
    request.form = request.form.copy()
    request.form['bank'] = bank
    return crawl()

@app.route('/analyze/<bank>', methods=['POST'])
def analyze_bank(bank):
    """央行专属分析接口：/analyze/fed|ecb|jcb"""
    request.form = request.form.copy()
    request.form['bank'] = bank
    return analyze()

# 新增：全部模式的顺序执行（爬虫）
def run_all_crawl_only_task(
    data_types,
    # JCB
    cgmmo_start, cgmmo_end, hoeap_start, hoeap_end,
    oeap_start, oeap_end, sompm_end, jcb_speech_start, jcb_speech_end,
    # ECB
    mpd_start, mpd_end, ces_start, ces_end, spf_start, spf_end,
    safe_start, safe_end, ecb_speech_start, ecb_speech_end, ecb_speakers,
    # FED
    releases_start, releases_end, ecop_start, ecop_end,
    fed_speech_start, fed_speech_end, fed_speakers
):
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化全部爬虫...', 'current_bank': 'ALL', 'output_files': {}})

        today_mmdd = datetime.today().strftime("%m/%d/%Y")

        # JCB
        task_status.update({'progress': 5, 'message': 'JCB 爬虫准备...', 'current_bank': 'JCB'})
        jcb_manager = JCBCrawlerManager(output_dir=JCB_OUTPUT_DIR)
        jcb_dirs = {
            'cgmmo': os.path.join(JCB_OUTPUT_DIR, 'CGMMO'),
            'hoeap': os.path.join(JCB_OUTPUT_DIR, 'HOEAP'),
            'oeap': os.path.join(JCB_OUTPUT_DIR, 'OEAP'),
            'sompm': os.path.join(JCB_OUTPUT_DIR, 'SOMPM'),
            'speeches': os.path.join(JCB_OUTPUT_DIR, 'SPEECHES'),
        }
        types = [t.lower() for t in data_types] if data_types else []
        if ('cgmmo' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(jcb_dirs['cgmmo'])
            print(f"[JCB:CGMMO] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not cgmmo_start: cgmmo_start = convert_date_format(max_iso) if max_iso else cgmmo_start
            if not cgmmo_end: cgmmo_end = today_mmdd
            print(f"[JCB:CGMMO] 爬取范围(MM/DD/YYYY): {cgmmo_start} 到 {cgmmo_end}")
            jcb_manager.set_cgmmo_date_range(cgmmo_start, cgmmo_end)
        if ('hoeap' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(jcb_dirs['hoeap'])
            print(f"[JCB:HOEAP] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not hoeap_start: hoeap_start = convert_date_format(max_iso) if max_iso else hoeap_start
            if not hoeap_end: hoeap_end = today_mmdd
            print(f"[JCB:HOEAP] 爬取范围(MM/DD/YYYY): {hoeap_start} 到 {hoeap_end}")
            jcb_manager.set_hoeap_date_range(hoeap_start, hoeap_end)
        if ('oeap' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(jcb_dirs['oeap'])
            print(f"[JCB:OEAP] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not oeap_start: oeap_start = convert_date_format(max_iso) if max_iso else oeap_start
            if not oeap_end: oeap_end = today_mmdd
            print(f"[JCB:OEAP] 爬取范围(MM/DD/YYYY): {oeap_start} 到 {oeap_end}")
            jcb_manager.set_oeap_date_range(oeap_start, oeap_end)
        if ('sompm' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(jcb_dirs['sompm'])
            print(f"[JCB:SOMPM] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not sompm_end: sompm_end = convert_date_format(max_iso) if max_iso else today_mmdd
            print(f"[JCB:SOMPM] 目标日期(MM/DD/YYYY): {sompm_end}")
            jcb_manager.set_sompm_date_range(sompm_end)
        if ('speeches' in types or 'speech' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(jcb_dirs['speeches'])
            print(f"[JCB:SPEECHES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not jcb_speech_start: jcb_speech_start = convert_date_format(max_iso) if max_iso else jcb_speech_start
            if not jcb_speech_end: jcb_speech_end = today_mmdd
            print(f"[JCB:SPEECHES] 爬取范围(MM/DD/YYYY): {jcb_speech_start} 到 {jcb_speech_end}")
            jcb_manager.set_sp_date_range(jcb_speech_start, jcb_speech_end)

        jcb_manager.run_selected_crawlers(data_types)
        task_status.update({'progress': 33, 'message': 'JCB 爬虫完成', 'current_bank': 'ECB'})

        # ECB
        ecb_manager = ECBCrawlerManager(output_dir=ECB_OUTPUT_DIR)
        ecb_dirs = {
            'mpd': os.path.join(ECB_OUTPUT_DIR, 'MPD'),
            'ces': os.path.join(ECB_OUTPUT_DIR, 'CES'),
            'spf': os.path.join(ECB_OUTPUT_DIR, 'SPF'),
            'safe': os.path.join(ECB_OUTPUT_DIR, 'SAFE'),
            'speeches': os.path.join(ECB_OUTPUT_DIR, 'SPEECHES'),
        }
        types = [t.lower() for t in data_types] if data_types else []
        if ('mpd' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(ecb_dirs['mpd'])
            print(f"[ECB:MPD] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not mpd_start: mpd_start = convert_date_format(max_iso) if max_iso else mpd_start
            if not mpd_end: mpd_end = today_mmdd
            print(f"[ECB:MPD] 爬取范围(MM/DD/YYYY): {mpd_start} 到 {mpd_end}")
            ecb_manager.set_mpd_date_range(mpd_start, mpd_end)
        if ('ces' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(ecb_dirs['ces'])
            print(f"[ECB:CES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not ces_start: ces_start = convert_date_format(max_iso) if max_iso else ces_start
            if not ces_end: ces_end = today_mmdd
            print(f"[ECB:CES] 爬取范围(MM/DD/YYYY): {ces_start} 到 {ces_end}")
            ecb_manager.set_ces_date_range(ces_start, ces_end)
        if ('spf' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(ecb_dirs['spf'])
            print(f"[ECB:SPF] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not spf_start: spf_start = convert_date_format(max_iso) if max_iso else spf_start
            if not spf_end: spf_end = today_mmdd
            print(f"[ECB:SPF] 爬取范围(MM/DD/YYYY): {spf_start} 到 {spf_end}")
            ecb_manager.set_spf_date_range(spf_start, spf_end)
        if ('safe' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(ecb_dirs['safe'])
            print(f"[ECB:SAFE] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not safe_start: safe_start = convert_date_format(max_iso) if max_iso else safe_start
            if not safe_end: safe_end = today_mmdd
            print(f"[ECB:SAFE] 爬取范围(MM/DD/YYYY): {safe_start} 到 {safe_end}")
            ecb_manager.set_safe_date_range(safe_start, safe_end)
        if ('speeches' in types or 'speech' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(ecb_dirs['speeches'])
            print(f"[ECB:SPEECHES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not ecb_speech_start: ecb_speech_start = convert_date_format(max_iso) if max_iso else ecb_speech_start
            if not ecb_speech_end: ecb_speech_end = today_mmdd
            print(f"[ECB:SPEECHES] 爬取范围(MM/DD/YYYY): {ecb_speech_start} 到 {ecb_speech_end}")
            ecb_manager.set_speech_date_range(ecb_speech_start, ecb_speech_end)
            if ecb_speakers:
                ecb_manager.set_speech_speakers(ecb_speakers)

        ecb_manager.run_selected_crawlers(data_types)
        task_status.update({'progress': 66, 'message': 'ECB 爬虫完成', 'current_bank': 'FED'})

        # FED
        fed_manager = FEDCrawlerManager(output_dir=FED_OUTPUT_DIR)
        fed_dirs = {
            'press_releases': os.path.join(FED_OUTPUT_DIR, 'press_releases'),
            'economic_projection': os.path.join(FED_OUTPUT_DIR, 'economic_projection'),
            'speeches': os.path.join(FED_OUTPUT_DIR, 'speeches'),
        }
        types = [t.lower() for t in data_types] if data_types else []
        if ('press_releases' in types or 'releases' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(fed_dirs['press_releases'])
            print(f"[FED:PRESS_RELEASES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not releases_start: releases_start = convert_date_format(max_iso) if max_iso else releases_start
            if not releases_end: releases_end = today_mmdd
            print(f"[FED:PRESS_RELEASES] 爬取范围(MM/DD/YYYY): {releases_start} 到 {releases_end}")
            fed_manager.set_releases_date_range(releases_start, releases_end)
        if ('economic_projection' in types or 'ecop' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(fed_dirs['economic_projection'])
            print(f"[FED:ECONOMIC_PROJECTION] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not ecop_start: ecop_start = convert_date_format(max_iso) if max_iso else ecop_start
            if not ecop_end: ecop_end = today_mmdd
            print(f"[FED:ECONOMIC_PROJECTION] 爬取范围(MM/DD/YYYY): {ecop_start} 到 {ecop_end}")
            fed_manager.set_ecop_date_range(ecop_start, ecop_end)
        if ('speeches' in types or 'speech' in types) or (not data_types):
            max_iso = find_max_iso_date_in_dir(fed_dirs['speeches'])
            print(f"[FED:SPEECHES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not fed_speech_start: fed_speech_start = convert_date_format(max_iso) if max_iso else fed_speech_start
            if not fed_speech_end: fed_speech_end = today_mmdd
            print(f"[FED:SPEECHES] 爬取范围(MM/DD/YYYY): {fed_speech_start} 到 {fed_speech_end}")
            fed_manager.set_speech_date_range(fed_speech_start, fed_speech_end)
            if fed_speakers:
                fed_manager.set_speech_speakers(fed_speakers)

        fed_manager.run_selected_crawlers(data_types)

        task_status.update({'running': False, 'progress': 100, 'message': '全部爬虫完成', 'current_bank': 'ALL', 'output_files': {}})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

# 新增：全部模式的顺序执行（分析与输出聚合）
def run_all_analyze_only_task(data_types):
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化全部分析...', 'current_bank': 'ALL', 'output_files': {}})

        aggregated = {}

        # JCB
        task_status.update({'progress': 5, 'message': 'JCB 分析开始...', 'current_bank': 'JCB'})
        jcb_manager = JCBCrawlerManager(output_dir=JCB_OUTPUT_DIR)
        jcb_manager.run_selected_analysis(data_types)
        jcb_files = jcb_manager.get_output_files() or {}
        for k, v in jcb_files.items():
            aggregated[f'jcb_{k}'] = v
        task_status.update({'progress': 33, 'message': 'JCB 分析完成', 'current_bank': 'ECB'})

        # ECB
        ecb_manager = ECBCrawlerManager(output_dir=ECB_OUTPUT_DIR)
        ecb_manager.run_selected_analysis(data_types)
        ecb_files = ecb_manager.get_output_files() or {}
        for k, v in ecb_files.items():
            aggregated[f'ecb_{k}'] = v
        task_status.update({'progress': 66, 'message': 'ECB 分析完成', 'current_bank': 'FED'})

        # FED（保留必要预处理）
        fed_manager = FEDCrawlerManager(output_dir=FED_OUTPUT_DIR)
        fed_manager.run_selected_processing(data_types)
        fed_manager.run_selected_analysis(data_types)
        fed_files = fed_manager.get_output_files() or {}
        for k, v in fed_files.items():
            aggregated[f'fed_{k}'] = v

        task_status.update({'running': False, 'progress': 100, 'message': '全部分析完成', 'current_bank': 'ALL', 'output_files': aggregated})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

def run_jcb_crawl_only_task(data_types, cgmmo_start, cgmmo_end, hoeap_start, hoeap_end,
                            oeap_start, oeap_end, sompm_end, speech_start, speech_end):
    """仅运行JCB爬虫（选择性）"""
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化JCB爬虫...', 'current_bank': 'JCB'})
        manager = JCBCrawlerManager(output_dir=JCB_OUTPUT_DIR)
        if not data_types:
            data_types = ['cgmmo', 'hoeap', 'oeap', 'sompm', 'speeches']

        # 新增：增量日期计算（仅针对选择的模块；包含最大日期）
        today_mmdd = datetime.today().strftime("%m/%d/%Y")
        def mmdd_from_dir(subdir):
            iso = find_max_iso_date_in_dir(subdir)
            return convert_date_format(iso) if iso else None
        jcb_dirs = {
            'cgmmo': os.path.join(JCB_OUTPUT_DIR, 'CGMMO'),
            'hoeap': os.path.join(JCB_OUTPUT_DIR, 'HOEAP'),
            'oeap': os.path.join(JCB_OUTPUT_DIR, 'OEAP'),
            'sompm': os.path.join(JCB_OUTPUT_DIR, 'SOMPM'),
            'speeches': os.path.join(JCB_OUTPUT_DIR, 'SPEECHES'),
        }

        # 设置日期（仅对选择的类型）并打印最大日期与最终范围
        if 'cgmmo' in data_types:
            max_iso = find_max_iso_date_in_dir(jcb_dirs['cgmmo'])
            print(f"[JCB:CGMMO] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not cgmmo_start:
                cgmmo_start = convert_date_format(max_iso) if max_iso else cgmmo_start
            if not cgmmo_end:
                cgmmo_end = today_mmdd
            print(f"[JCB:CGMMO] 爬取范围(MM/DD/YYYY): {cgmmo_start} 到 {cgmmo_end}")
            manager.set_cgmmo_date_range(cgmmo_start, cgmmo_end)
        if 'hoeap' in data_types:
            max_iso = find_max_iso_date_in_dir(jcb_dirs['hoeap'])
            print(f"[JCB:HOEAP] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not hoeap_start:
                hoeap_start = convert_date_format(max_iso) if max_iso else hoeap_start
            if not hoeap_end:
                hoeap_end = today_mmdd
            print(f"[JCB:HOEAP] 爬取范围(MM/DD/YYYY): {hoeap_start} 到 {hoeap_end}")
            manager.set_hoeap_date_range(hoeap_start, hoeap_end)
        if 'oeap' in data_types:
            max_iso = find_max_iso_date_in_dir(jcb_dirs['oeap'])
            print(f"[JCB:OEAP] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not oeap_start:
                oeap_start = convert_date_format(max_iso) if max_iso else oeap_start
            if not oeap_end:
                oeap_end = today_mmdd
            print(f"[JCB:OEAP] 爬取范围(MM/DD/YYYY): {oeap_start} 到 {oeap_end}")
            manager.set_oeap_date_range(oeap_start, oeap_end)
        if 'sompm' in data_types:
            max_iso = find_max_iso_date_in_dir(jcb_dirs['sompm'])
            print(f"[JCB:SOMPM] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not sompm_end:
                sompm_end = convert_date_format(max_iso) if max_iso else today_mmdd
            print(f"[JCB:SOMPM] 目标日期(MM/DD/YYYY): {sompm_end}")
            manager.set_sompm_date_range(sompm_end)
        if 'speeches' in data_types or 'speech' in data_types:
            max_iso = find_max_iso_date_in_dir(jcb_dirs['speeches'])
            print(f"[JCB:SPEECHES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not speech_start:
                speech_start = convert_date_format(max_iso) if max_iso else speech_start
            if not speech_end:
                speech_end = today_mmdd
            print(f"[JCB:SPEECHES] 爬取范围(MM/DD/YYYY): {speech_start} 到 {speech_end}")
            manager.set_sp_date_range(speech_start, speech_end)

        task_status.update({'progress': 20, 'message': '开始选择性爬取...'})
        manager.run_selected_crawlers(data_types)
        task_status.update({'running': False, 'progress': 100, 'message': 'JCB爬虫完成', 'output_files': {}})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

def run_jcb_analyze_only_task(data_types):
    """仅运行JCB分析（选择性）"""
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化JCB分析...', 'current_bank': 'JCB'})
        manager = JCBCrawlerManager(output_dir=JCB_OUTPUT_DIR)
        if not data_types:
            data_types = ['cgmmo', 'hoeap', 'oeap', 'sompm', 'speeches']
        task_status.update({'progress': 20, 'message': '开始选择性分析...'})
        manager.run_selected_analysis(data_types)
        # 不合并，仅返回现有输出（若之前已生成）
        task_status.update({'running': False, 'progress': 100, 'message': 'JCB分析完成', 'output_files': manager.get_output_files()})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

def run_ecb_crawl_only_task(data_types, mpd_start, mpd_end, ces_start, ces_end, spf_start, spf_end,
                            safe_start, safe_end, speech_start, speech_end, speakers):
    """仅运行ECB爬虫（选择性）"""
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化ECB爬虫...', 'current_bank': 'ECB'})
        manager = ECBCrawlerManager(output_dir=ECB_OUTPUT_DIR)
        if not data_types:
            data_types = ['mpd', 'ces', 'spf', 'safe', 'speeches']

        # 新增：增量日期计算（仅针对选择的模块；包含最大日期）
        today_mmdd = datetime.today().strftime("%m/%d/%Y")
        def mmdd_from_dir(subdir):
            iso = find_max_iso_date_in_dir(subdir)
            return convert_date_format(iso) if iso else None
        ecb_dirs = {
            'mpd': os.path.join(ECB_OUTPUT_DIR, 'MPD'),
            'ces': os.path.join(ECB_OUTPUT_DIR, 'CES'),
            'spf': os.path.join(ECB_OUTPUT_DIR, 'SPF'),
            'safe': os.path.join(ECB_OUTPUT_DIR, 'SAFE'),
            'speeches': os.path.join(ECB_OUTPUT_DIR, 'SPEECHES'),
        }

        # 设置日期（仅对选择的类型）并打印最大日期与最终范围
        types = [t.lower() for t in data_types]
        if 'mpd' in types:
            max_iso = find_max_iso_date_in_dir(ecb_dirs['mpd'])
            print(f"[ECB:MPD] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not mpd_start:
                mpd_start = convert_date_format(max_iso) if max_iso else mpd_start
            if not mpd_end:
                mpd_end = today_mmdd
            print(f"[ECB:MPD] 爬取范围(MM/DD/YYYY): {mpd_start} 到 {mpd_end}")
            manager.set_mpd_date_range(mpd_start, mpd_end)
        if 'ces' in types:
            max_iso = find_max_iso_date_in_dir(ecb_dirs['ces'])
            print(f"[ECB:CES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not ces_start:
                ces_start = convert_date_format(max_iso) if max_iso else ces_start
            if not ces_end:
                ces_end = today_mmdd
            print(f"[ECB:CES] 爬取范围(MM/DD/YYYY): {ces_start} 到 {ces_end}")
            manager.set_ces_date_range(ces_start, ces_end)
        if 'spf' in types:
            max_iso = find_max_iso_date_in_dir(ecb_dirs['spf'])
            print(f"[ECB:SPF] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not spf_start:
                spf_start = convert_date_format(max_iso) if max_iso else spf_start
            if not spf_end:
                spf_end = today_mmdd
            print(f"[ECB:SPF] 爬取范围(MM/DD/YYYY): {spf_start} 到 {spf_end}")
            manager.set_spf_date_range(spf_start, spf_end)
        if 'safe' in types:
            max_iso = find_max_iso_date_in_dir(ecb_dirs['safe'])
            print(f"[ECB:SAFE] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not safe_start:
                safe_start = convert_date_format(max_iso) if max_iso else safe_start
            if not safe_end:
                safe_end = today_mmdd
            print(f"[ECB:SAFE] 爬取范围(MM/DD/YYYY): {safe_start} 到 {safe_end}")
            manager.set_safe_date_range(safe_start, safe_end)
        if 'speeches' in types or 'speech' in types:
            max_iso = find_max_iso_date_in_dir(ecb_dirs['speeches'])
            print(f"[ECB:SPEECHES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not speech_start:
                speech_start = convert_date_format(max_iso) if max_iso else speech_start
            if not speech_end:
                speech_end = today_mmdd
            print(f"[ECB:SPEECHES] 爬取范围(MM/DD/YYYY): {speech_start} 到 {speech_end}")
            manager.set_speech_date_range(speech_start, speech_end)

        task_status.update({'progress': 20, 'message': '开始选择性爬取...'})
        manager.run_selected_crawlers(data_types)
        task_status.update({'running': False, 'progress': 100, 'message': 'ECB爬虫完成', 'output_files': {}})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

def run_ecb_analyze_only_task(data_types):
    """仅运行ECB分析（选择性）"""
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化ECB分析...', 'current_bank': 'ECB'})
        manager = ECBCrawlerManager(output_dir=ECB_OUTPUT_DIR)
        if not data_types:
            data_types = ['mpd', 'ces', 'spf', 'safe', 'speeches']
        task_status.update({'progress': 20, 'message': '开始选择性分析...'})
        manager.run_selected_analysis(data_types)
        task_status.update({'running': False, 'progress': 100, 'message': 'ECB分析完成', 'output_files': manager.get_output_files()})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

def run_fed_crawl_only_task(data_types, releases_start, releases_end, ecop_start, ecop_end, speech_start, speech_end, speakers):
    """仅运行FED爬虫（选择性）"""
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化FED爬虫...', 'current_bank': 'FED'})
        manager = FEDCrawlerManager(output_dir=FED_OUTPUT_DIR)
        if not data_types:
            data_types = ['press_releases', 'economic_projection', 'speeches']

        # 增量日期计算
        today_mmdd = datetime.today().strftime("%m/%d/%Y")
        fed_dirs = {
            'press_releases': os.path.join(FED_OUTPUT_DIR, 'press_releases'),
            'economic_projection': os.path.join(FED_OUTPUT_DIR, 'economic_projection'),
            'speeches': os.path.join(FED_OUTPUT_DIR, 'speeches'),
        }

        types = [t.lower() for t in data_types]
        if 'press_releases' in types or 'releases' in types:
            max_iso = find_max_iso_date_in_dir(fed_dirs['press_releases'])
            print(f"[FED:PRESS_RELEASES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not releases_start:
                releases_start = convert_date_format(max_iso) if max_iso else releases_start
            if not releases_end:
                releases_end = today_mmdd
            print(f"[FED:PRESS_RELEASES] 爬取范围(MM/DD/YYYY): {releases_start} 到 {releases_end}")
            manager.set_releases_date_range(releases_start, releases_end)
        if 'economic_projection' in types or 'ecop' in types:
            max_iso = find_max_iso_date_in_dir(fed_dirs['economic_projection'])
            print(f"[FED:ECONOMIC_PROJECTION] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not ecop_start:
                ecop_start = convert_date_format(max_iso) if max_iso else ecop_start
            if not ecop_end:
                ecop_end = today_mmdd
            print(f"[FED:ECONOMIC_PROJECTION] 爬取范围(MM/DD/YYYY): {ecop_start} 到 {ecop_end}")
            manager.set_ecop_date_range(ecop_start, ecop_end)
        if 'speeches' in types or 'speech' in types:
            max_iso = find_max_iso_date_in_dir(fed_dirs['speeches'])
            print(f"[FED:SPEECHES] 模块最大日期(YYYY-MM-DD): {max_iso if max_iso else 'None'}")
            if not speech_start:
                speech_start = convert_date_format(max_iso) if max_iso else speech_start
            if not speech_end:
                speech_end = today_mmdd
            print(f"[FED:SPEECHES] 爬取范围(MM/DD/YYYY): {speech_start} 到 {speech_end}")
            manager.set_speech_date_range(speech_start, speech_end)
            if speakers:
                manager.set_speech_speakers(speakers)

        task_status.update({'progress': 20, 'message': '开始选择性爬取...'})
        manager.run_selected_crawlers(data_types)
        task_status.update({'running': False, 'progress': 100, 'message': 'FED爬虫完成', 'output_files': {}})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

def run_fed_analyze_only_task(data_types):
    """仅运行FED分析（选择性）"""
    global task_status
    try:
        task_status.update({'running': True, 'progress': 0, 'message': '初始化FED分析...', 'current_bank': 'FED'})
        manager = FEDCrawlerManager(output_dir=FED_OUTPUT_DIR)
        if not data_types:
            data_types = ['press_releases', 'economic_projection', 'speeches']
        task_status.update({'progress': 20, 'message': '开始选择性分析...'})
        manager.run_selected_processing(data_types)
        manager.run_selected_analysis(data_types)
        task_status.update({'running': False, 'progress': 100, 'message': 'FED分析完成', 'output_files': manager.get_output_files()})
    except Exception as e:
        task_status.update({'running': False, 'progress': 0, 'message': f'错误: {str(e)}', 'output_files': {}})

@app.route('/task_status')
def get_task_status():
    return jsonify(task_status)

@app.route('/download/<file_type>')
def download_file(file_type):
    if file_type in task_status['output_files']:
        file_path = task_status['output_files'][file_type]
        if os.path.exists(file_path):
            return send_file(file_path, as_attachment=True)
        else:
            return jsonify({'error': '文件不存在'}), 404
    else:
        return jsonify({'error': '无效的文件类型'}), 400

# 新增：打包所有央行 individual analysis 目录为一个 ZIP 并返回（支持 bank、year、month 过滤）

def build_individual_analysis_zip(bank=None, year=None, month=None, data_types=None, filenames=None, filename_contains=None):
    # 在原有 bank/year/month 过滤基础上，新增 data_types/filenames/filename_contains 过滤
    bank_dirs = {
        'fed': os.path.join(FED_OUTPUT_DIR, 'individual analysis'),
        'ecb': os.path.join(ECB_OUTPUT_DIR, 'individual analysis'),
        'jcb': os.path.join(JCB_OUTPUT_DIR, 'individual analysis'),
    }

    bank_key = (bank or '').lower()
    banks = [bank_key] if bank_key in bank_dirs else list(bank_dirs.keys())

    # 归一化类型、文件名与关键字
    type_set = None
    if data_types:
        if isinstance(data_types, str):
            type_set = set([t.strip().lower() for t in data_types.split(',') if t.strip()])
        elif isinstance(data_types, (list, tuple)):
            type_set = set([str(t).strip().lower() for t in data_types if str(t).strip()])
    name_set = None
    if filenames:
        if isinstance(filenames, str):
            name_set = set([fn.strip() for fn in filenames.split(',') if fn.strip()])
        elif isinstance(filenames, (list, tuple)):
            name_set = set([str(fn).strip() for fn in filenames if str(fn).strip()])
    contains_list = None
    if filename_contains:
        if isinstance(filename_contains, str):
            contains_list = [kw.strip().lower() for kw in filename_contains.split(',') if kw.strip()]
        elif isinstance(filename_contains, (list, tuple)):
            contains_list = [str(kw).strip().lower() for kw in filename_contains if str(kw).strip()]

    def infer_type(b, fn_lower):
        # 美联储类型通过文件名后缀识别
        if b == 'fed':
            if fn_lower.endswith('_press_release.xlsx'):
                return 'press_release'
            if fn_lower.endswith('_ecop.xlsx'):
                return 'ecop'
            if '_speech' in fn_lower and fn_lower.endswith('.xlsx'):
                return 'speech'
        # 欧洲央行：能识别 speech；其它需靠 filename_contains
        if b == 'ecb':
            if '_speech' in fn_lower:
                return 'speech'
        # 日本央行：能识别 speech；其它需靠 filename_contains
        if b == 'jcb':
            if '_speech' in fn_lower:
                return 'speech'
        return None

    mem = io.BytesIO()
    with zipfile.ZipFile(mem, 'w', zipfile.ZIP_DEFLATED) as zf:
        for b in banks:
            base = bank_dirs[b]
            os.makedirs(base, exist_ok=True)

            scan_root = base
            if year is not None:
                scan_root = os.path.join(scan_root, str(year))
            if month is not None:
                scan_root = os.path.join(scan_root, f"{int(month):02d}")

            if not os.path.isdir(scan_root):
                continue

            for r, _, fs in os.walk(scan_root):
                for fn in fs:
                    full = os.path.join(r, fn)
                    fn_lower = fn.lower()

                    # 类型过滤：仅当传入 data_types 才校验
                    if type_set is not None:
                        t = infer_type(b, fn_lower)
                        # 对无法推断类型的文件：如果还传了 contains 关键字，则允许通过 contains；否则丢弃
                        if t is None:
                            if contains_list is None:
                                continue
                        else:
                            if t not in type_set:
                                continue

                    # 精确文件名过滤（可不带扩展名）
                    if name_set is not None:
                        stem = os.path.splitext(fn)[0]
                        if fn not in name_set and stem not in name_set:
                            continue

                    # 文件名包含关键字过滤（忽略大小写）
                    if contains_list is not None:
                        if not any(kw in fn_lower for kw in contains_list):
                            continue

                    rel = os.path.relpath(full, base).replace('\\', '/')
                    arc = f'{b}/{rel}'
                    try:
                        zf.write(full, arcname=arc)
                    except Exception:
                        continue
    mem.seek(0)
    return mem

@app.route('/api/individual-analysis/download/all', methods=['GET'])
def api_download_individual_all():
    bank = request.args.get('bank')
    year = request.args.get('year')
    month = request.args.get('month')

    try:
        year = int(year) if year else None
    except Exception:
        year = None
    try:
        month = int(month) if month else None
    except Exception:
        month = None

    mem = build_individual_analysis_zip(bank=bank, year=year, month=month)

    # 动态文件名：individual_analysis_[bank]_[year]_[month].zip
    name_parts = ['individual_analysis']
    if bank:
        name_parts.append(bank.lower())
    if year is not None:
        name_parts.append(str(year))
    if month is not None:
        name_parts.append(f"{month:02d}")
    download_name = '_'.join(name_parts) + '.zip'

    return send_file(mem, as_attachment=True, download_name=download_name, mimetype='application/zip')

@app.route('/api/individual-analysis/download', methods=['GET', 'POST'])
def api_download_individual_filtered():
    # 支持 GET query 或 POST JSON 两种方式
    body = None
    try:
        body = request.get_json(silent=True)
    except Exception:
        body = None

    def pick(k, default=None):
        if body and k in body:
            return body.get(k, default)
        return request.args.get(k, default)

    def pick_list(k):
        # 支持 a=1&a=2 或 a=1,2 两种形式
        if body and k in body:
            v = body.get(k)
            if isinstance(v, list):
                return v
            if isinstance(v, str):
                return [s for s in v.split(',') if s.strip()]
            return []
        vals = request.args.getlist(k)
        if vals:
            return vals
        v = request.args.get(k)
        if v:
            return [s for s in v.split(',') if s.strip()]
        return []

    bank = pick('bank')
    year = pick('year')
    month = pick('month')

    # 解析数字
    try:
        year = int(year) if year else None
    except Exception:
        year = None
    try:
        month = int(month) if month else None
    except Exception:
        month = None

    data_types = pick_list('data_types')  # e.g. ["press_release","speech"] 或 "press_release,speech"
    filenames = pick_list('filenames')    # 精确文件名（可不带扩展名）
    filename_contains = pick_list('filename_contains')  # 关键词（Powell, OEAP, 等）

    mem = build_individual_analysis_zip(
        bank=bank,
        year=year,
        month=month,
        data_types=data_types if data_types else None,
        filenames=filenames if filenames else None,
        filename_contains=filename_contains if filename_contains else None,
    )

    # 动态文件名：individual_analysis_[bank]_[types]_[kw]_[year]_[month].zip
    name_parts = ['individual_analysis']
    if bank:
        name_parts.append(bank.lower())
    if data_types:
        name_parts.append('types=' + '-'.join([str(t).lower() for t in data_types]))
    if filename_contains:
        name_parts.append('kw=' + '-'.join([str(k) for k in filename_contains]))
    if year is not None:
        name_parts.append(str(year))
    if month is not None:
        name_parts.append(f"{month:02d}")
    download_name = '_'.join(name_parts) + '.zip'

    return send_file(mem, as_attachment=True, download_name=download_name, mimetype='application/zip')

if __name__ == '__main__':
    # 配置日志输出到标准输出
    logging.basicConfig(stream=sys.stdout, level=logging.INFO)
    port = int(os.environ.get("PORT", 8080))
    app.run(debug=True, host="0.0.0.0", port=port)