# -*- coding: utf-8 -*-
"""
武汉英语岗位招聘聚合器 - Flask服务器
功能：爬虫实时更新 + API接口 + 页面服务
"""

import json
import os
import re
import time
import threading
import traceback
from datetime import datetime

from flask import Flask, jsonify, render_template_string, request
import requests
from bs4 import BeautifulSoup
import xlrd

app = Flask(__name__)

# ============ 配置 ============
DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'data')
os.makedirs(DATA_DIR, exist_ok=True)
JOBS_FILE = os.path.join(DATA_DIR, 'jobs.json')
SCHEDULE_FILE = os.path.join(DATA_DIR, 'schedule.json')
LOG_FILE = os.path.join(DATA_DIR, 'crawl_log.json')

# ============ 数据源URL ============
SOURCES = {
    'wh_gov': {
        'name': '武汉市人民政府·招考录用',
        'url': 'https://www.wuhan.gov.cn/zwgk/xxgk/rsxx/gwyzl/',
        'type': 'government'
    },
    'whptc': {
        'name': '武汉市人事考试院',
        'url': 'http://www.whptc.org/ncms/index.shtml',
        'type': 'exam'
    },
    'hb_gov': {
        'name': '湖北省人事考试院',
        'url': 'http://www.hbsrsksy.cn/',
        'type': 'government'
    }
}

# ============ 爬虫模块 ============

def log_crawl(source, status, message, detail=''):
    """记录爬取日志"""
    logs = []
    if os.path.exists(LOG_FILE):
        with open(LOG_FILE, 'r', encoding='utf-8') as f:
            logs = json.load(f)
    logs.insert(0, {
        'time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'source': source,
        'status': status,
        'message': message,
        'detail': detail[:500] if detail else ''
    })
    logs = logs[:100]  # 保留最近100条
    with open(LOG_FILE, 'w', encoding='utf-8') as f:
        json.dump(logs, f, ensure_ascii=False, indent=2)


def crawl_government_announcements():
    """从武汉市政府网站爬取招聘公告和日期信息"""
    results = []
    schedule = []
    
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
        
        # 1. 爬取公告列表
        resp = requests.get(SOURCES['wh_gov']['url'], headers=headers, timeout=15)
        resp.encoding = 'utf-8'
        soup = BeautifulSoup(resp.text, 'html.parser')
        
        announcements = []
        for link in soup.find_all('a', href=True):
            text = link.get_text(strip=True)
            href = link['href']
            if '2026' in text and ('招聘' in text or '招考' in text or '录用' in text):
                if href.startswith('/'):
                    href = 'https://www.wuhan.gov.cn' + href
                announcements.append({'title': text, 'url': href})
        
        log_crawl('武汉市政府', 'success', f'发现{len(announcements)}条2026年相关公告')
        
        # 2. 解析每条公告获取日期
        for ann in announcements[:10]:
            try:
                resp2 = requests.get(ann['url'], headers=headers, timeout=15)
                resp2.encoding = 'utf-8'
                content = resp2.text
                
                dates = extract_dates_from_text(content, ann['title'])
                if dates:
                    schedule.extend(dates)
                
                xls_links = re.findall(r'href="([^"]*\.xls[^"]*)"', content)
                for xls_url in xls_links:
                    if xls_url.startswith('/'):
                        xls_url = 'https://www.wuhan.gov.cn' + xls_url
                    results.append({
                        'source': '武汉市政府',
                        'title': ann['title'],
                        'url': ann['url'],
                        'xls_url': xls_url,
                        'dates': dates
                    })
                    
            except Exception as e:
                log_crawl('武汉市政府', 'error', f'解析公告失败: {ann["title"]}', str(e))
        
        # 3. 如果爬取失败（动态渲染），使用已知数据作为fallback
        if not schedule:
            log_crawl('系统', 'info', '使用已知公告日期数据（官网为动态渲染）')
            schedule = get_known_schedule()
        
        save_schedule(schedule)
            
    except Exception as e:
        log_crawl('武汉市政府', 'error', '爬取失败，使用已知数据', str(e))
        schedule = get_known_schedule()
        save_schedule(schedule)
    
    return results


def get_known_schedule():
    """已知公告日期数据（从已爬取的公告中提取）"""
    return [
        {'type': '报名时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月3日-2月10日', 'detail': '2月3日8:00至2月10日17:00'},
        {'type': '资格初审', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月3日-2月11日', 'detail': '登录武汉市人事考试院官网查询'},
        {'type': '缴费时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月3日-2月12日', 'detail': '2月3日8:00至2月12日17:00'},
        {'type': '加分申请', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月12日17:00前', 'detail': '向相应审核单位提出申请'},
        {'type': '改报岗位', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月14日12:00前', 'detail': '岗位取消后改报其他岗位'},
        {'type': '准考证打印', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '3月24日-3月28日', 'detail': 'A类/专业知识测试：3月24日9:00至3月28日8:30'},
        {'type': '准考证打印', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '3月24日-3月29日', 'detail': 'B/C/D/E类：3月24日9:00至3月29日8:30'},
        {'type': '笔试时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '3月28日（周六）', 'detail': 'A类 + 专业知识测试：8:30-10:00 / 10:00-12:00'},
        {'type': '笔试时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '3月29日（周日）', 'detail': 'B/C/D/E类：8:30-10:00 / 10:00-12:00'},
        {'type': '成绩查询', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '笔试阅卷结束后', 'detail': '登录武汉市人事考试院官网查询'},
        {'type': '资格复审', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '笔试成绩公布后', 'detail': '由招聘单位及主管部门通知'},
        {'type': '面试时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '4月-5月', 'detail': '具体以面试公告为准'},
        {'type': '体检时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '5月-6月', 'detail': '参照公务员录用体检标准'},
        {'type': '公示时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '6月-7月', 'detail': '公示期5个工作日'},
        {'type': '录用时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '7月-8月', 'detail': '收到通知后一个月内到岗'},
        {'type': '报名时间', 'source': '武汉市2026年有关事业单位公开招聘公告（4月20日发布）', 'date_range': '4月下旬（待确认）', 'detail': '补充招聘，关注武汉市人事考试院官网'},
    ]


def extract_dates_from_text(text, title=''):
    """从文本中提取招聘相关日期"""
    dates = []
    
    # 常见日期模式
    patterns = [
        # 报名时间
        (r'报名时间为(\d{1,2})月(\d{1,2})日[^至]*?至(\d{1,2})月(\d{1,2})日', '报名时间'),
        (r'(\d{1,2})月(\d{1,2})日[^至]{0,10}至[^至]{0,10}(\d{1,2})月(\d{1,2})日.*?报名', '报名时间'),
        # 笔试时间
        (r'笔试.*?(\d{1,2})月(\d{1,2})日', '笔试时间'),
        (r'(\d{1,2})月(\d{1,2})日.*?笔试', '笔试时间'),
        # 面试时间
        (r'面试.*?(\d{1,2})月(\d{1,2})日', '面试时间'),
        # 缴费时间
        (r'缴费.*?(\d{1,2})月(\d{1,2})日[^至]*?至(\d{1,2})月(\d{1,2})日', '缴费时间'),
        # 准考证打印
        (r'准考证.*?(\d{1,2})月(\d{1,2})日[^至]*?至(\d{1,2})月(\d{1,2})日', '准考证打印'),
        # 成绩查询
        (r'成绩.*?(\d{1,2})月(\d{1,2})日', '成绩查询'),
        # 资格复审
        (r'资格复审.*?(\d{1,2})月(\d{1,2})日', '资格复审'),
        # 体检
        (r'体检.*?(\d{1,2})月(\d{1,2})日', '体检时间'),
        # 公示
        (r'公示.*?(\d{1,2})月(\d{1,2})日', '公示时间'),
    ]
    
    seen = set()
    for pattern, label in patterns:
        matches = re.findall(pattern, text)
        for m in matches:
            if len(m) == 4:
                key = f"{label}:{m[0]}月{m[1]}日-{m[2]}月{m[3]}日"
            elif len(m) == 2:
                key = f"{label}:{m[0]}月{m[1]}日"
            else:
                continue
            if key not in seen:
                seen.add(key)
                dates.append({
                    'type': label,
                    'source': title[:50],
                    'date_range': key.split(':', 1)[1] if ':' in key else key
                })
    
    return dates


def crawl_xls_data(xls_url):
    """下载并解析XLS岗位数据"""
    jobs = []
    try:
        headers = {'User-Agent': 'Mozilla/5.0'}
        resp = requests.get(xls_url, headers=headers, timeout=30)
        
        # 保存临时文件
        tmp_file = os.path.join(DATA_DIR, 'temp.xls')
        with open(tmp_file, 'wb') as f:
            f.write(resp.content)
        
        # 解析XLS
        wb = xlrd.open_workbook(tmp_file)
        sheet = wb.sheet_by_index(0)
        
        # 找到表头行
        header_row = 2
        headers = []
        for c in range(sheet.ncols):
            val = sheet.cell_value(header_row, c)
            headers.append(str(val).replace('\n', '').strip())
        
        # 解析数据行
        for r in range(header_row + 1, sheet.nrows):
            row_data = {}
            for c in range(sheet.ncols):
                val = sheet.cell_value(r, c)
                if isinstance(val, float) and val == int(val):
                    val = int(val)
                row_data[headers[c] if c < len(headers) else f'col_{c}'] = str(val).strip()
            
            if row_data.get('岗位名称', ''):
                jobs.append(row_data)
        
        log_crawl('XLS解析', 'success', f'解析到{len(jobs)}条岗位数据')
        os.remove(tmp_file)
        
    except Exception as e:
        log_crawl('XLS解析', 'error', '解析失败', str(e))
    
    return jobs


def filter_english_jobs(jobs):
    """筛选英语相关岗位"""
    english_jobs = []
    for j in jobs:
        title = j.get('岗位名称', '')
        major = j.get('专业要求', '')
        note = j.get('备注', '')
        cert = j.get('执业资格、技术资格、技术等级', '')
        duty = j.get('岗位职责描述', '')
        combined = (title + major + note + cert + duty).lower()
        
        eng_keywords = ['英语', 'english', '外语', '翻译', '国际传播', '国际交流', '外事', '雅思', 'ielts', '专八', 'tem-8', '口译', '笔译']
        if not any(k in combined for k in eng_keywords):
            continue
        
        # 排除大学岗位
        unit = j.get('招聘单位', '')
        if '大学' in unit and '中学' not in unit and '小学' not in unit and '附属' not in unit:
            continue
        
        # 标准化字段名
        english_jobs.append({
            'id': len(english_jobs) + 1,
            'district': j.get('市 | 区', j.get('市|区', '')),
            'department': j.get('主管部门', ''),
            'unit': j.get('招聘单位', ''),
            'code': j.get('岗位代码', ''),
            'title': j.get('岗位名称', ''),
            'level': j.get('岗位等级', j.get('岗位\n等级', '')),
            'duty': j.get('岗位职责描述', ''),
            'count': int(float(j.get('招聘人数', 0))),
            'target': j.get('招聘对象', j.get('招聘\n对象', '')),
            'age': j.get('年龄', ''),
            'education': j.get('最低学历', j.get('最低\n学历', '')),
            'degree': j.get('最低学位', j.get('最低\n学位', '')),
            'major': j.get('专业要求', ''),
            'cert': j.get('执业资格、技术资格、技术等级', ''),
            'experience': j.get('工作经历要求', ''),
            'note': j.get('备注', ''),
            'exam_type': j.get('测试科目', j.get('测试\n科目', '')),
            'ratio': j.get('竞争比例', j.get('竞争\n比例', ''))
        })
    
    return english_jobs


def save_jobs(jobs):
    """保存岗位数据"""
    with open(JOBS_FILE, 'w', encoding='utf-8') as f:
        json.dump(jobs, f, ensure_ascii=False, indent=2)


def load_jobs():
    """加载岗位数据"""
    if os.path.exists(JOBS_FILE):
        with open(JOBS_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []


def save_schedule(schedule):
    """保存时间表数据"""
    existing = load_schedule()
    existing_keys = set(s.get('type', '') + s.get('date_range', '') + s.get('source', '') for s in existing)
    for s in schedule:
        key = s.get('type', '') + s.get('date_range', '') + s.get('source', '')
        if key not in existing_keys:
            existing.append(s)
    with open(SCHEDULE_FILE, 'w', encoding='utf-8') as f:
        json.dump(existing, f, ensure_ascii=False, indent=2)


def load_schedule():
    """加载时间表数据"""
    if os.path.exists(SCHEDULE_FILE):
        with open(SCHEDULE_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []


def load_logs():
    """加载爬取日志"""
    if os.path.exists(LOG_FILE):
        with open(LOG_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []


# ============ 搜狗微信爬虫 ============

WECHAT_FILE = os.path.join(DATA_DIR, 'wechat_articles.json')

QUERIES = [
    '武汉 英语 教师 招聘 2026',
    '武汉 英语 翻译 招聘 2026',
    '武汉 外语 招聘 2026',
    '武汉 教育局 教师 招聘 英语',
    '武汉 区 社会招聘 教师 英语 2026',
]

DISTRICTS = ['蔡甸', '洪山', '江汉', '江岸', '武昌', '汉阳', '青山', '东西湖',
             '江夏', '黄陂', '新洲', '汉南', '光谷', '经开', '硚口', '东湖']


def crawl_wechat_articles():
    """通过搜狗微信搜索爬取各区公众号英语岗位文章"""
    all_articles = []
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
    }

    for q in QUERIES:
        try:
            url = f'https://weixin.sogou.com/weixin?type=2&query={q}'
            resp = requests.get(url, headers=headers, timeout=15)
            resp.encoding = 'utf-8'
            soup = BeautifulSoup(resp.text, 'html.parser')

            items = soup.find_all('div', class_='txt-box')

            for item in items:
                title_tag = item.find('h3')
                if not title_tag:
                    continue
                title = title_tag.get_text(strip=True)

                link_tag = title_tag.find('a')
                link = link_tag['href'] if link_tag else ''

                p_tag = item.find('p', class_='txt-info')
                summary = p_tag.get_text(strip=True) if p_tag else ''

                # 提取来源
                account = ''
                account_tag = item.find('div', class_='s-p')
                if account_tag:
                    at = account_tag.get_text(strip=True)
                    m = re.search(r'来源[：:]\s*(\S+)', at)
                    account = m.group(1).strip() if m else at[:20]

                # 提取日期
                date_match = re.search(r'(\d{4}-\d{1,2}-\d{1,2}|\d{4}年\d{1,2}月\d{1,2}日|\d+天前)', summary)
                date = date_match.group(1) if date_match else ''

                # 识别区域
                district = '武汉市'
                for d in DISTRICTS:
                    if d in title or d in summary:
                        district = d
                        break

                # 只保留英语相关
                combined = (title + summary).lower()
                if not any(k in combined for k in ['英语', '外语', '翻译', 'english', 'ielts', '专八']):
                    continue

                article = {
                    'title': title,
                    'summary': summary[:300],
                    'account': account,
                    'date': date,
                    'district': district,
                    'link': link,
                    'query': q,
                    'crawl_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                }

                if not any(a['title'] == title for a in all_articles):
                    all_articles.append(article)

            time.sleep(1)  # 避免被封

        except Exception as e:
            log_crawl('搜狗微信', 'error', f'搜索失败: {q}', str(e))

    # 保存
    with open(WECHAT_FILE, 'w', encoding='utf-8') as f:
        json.dump(all_articles, f, ensure_ascii=False, indent=2)

    log_crawl('搜狗微信', 'success', f'爬取完成，共{len(all_articles)}条公众号文章')
    return all_articles


def load_wechat_articles():
    if os.path.exists(WECHAT_FILE):
        with open(WECHAT_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []


# ============ 私营岗位爬虫（搜狗网页搜索） ============

PRIVATE_FILE = os.path.join(DATA_DIR, 'private_jobs.json')

PRIVATE_QUERIES = [
    'site:zhipin.com 武汉 英语 招聘',
    'site:liepin.com 武汉 英语 招聘',
    'site:51job.com 武汉 英语 招聘',
    'site:zhaopin.com 武汉 英语 招聘',
    '武汉 英语 私营 企业 招聘 2026',
    '武汉 英语培训 招聘 2026',
    '武汉 外贸 英语 招聘 2026',
    '武汉 翻译公司 招聘 英语 2026',
    '武汉 国际贸易 英语 招聘 2026',
    '武汉 新媒体 英语 运营 招聘',
]


def crawl_private_jobs():
    """通过搜狗网页搜索爬取私营单位英语岗位"""
    all_jobs = []
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
    }

    for q in PRIVATE_QUERIES:
        try:
            url = f'https://www.sogou.com/web?query={q}'
            resp = requests.get(url, headers=headers, timeout=15)
            resp.encoding = 'utf-8'
            soup = BeautifulSoup(resp.text, 'html.parser')

            results = soup.find_all('div', class_='vrwrap') or soup.find_all('div', class_='rb')

            for item in results[:8]:
                title_tag = item.find('h3')
                if not title_tag:
                    continue
                title = title_tag.get_text(strip=True)

                link_tag = title_tag.find('a')
                link = link_tag['href'] if link_tag else ''

                p_tag = item.find('p', class_='str_info') or item.find('div', class_='str_info') or item.find('p', class_='ft')
                summary = p_tag.get_text(strip=True) if p_tag else ''

                # 来源识别
                source = '其他'
                if 'zhipin.com' in link or 'BOSS直聘' in title:
                    source = 'BOSS直聘'
                elif 'liepin.com' in link or '猎聘' in title:
                    source = '猎聘'
                elif '51job.com' in link or '前程无忧' in title:
                    source = '前程无忧'
                elif 'zhaopin.com' in link or '智联招聘' in title:
                    source = '智联招聘'
                elif '58.com' in link:
                    source = '58同城'

                # 薪资
                salary = ''
                sal_match = re.search(r'(\d+[kK]?[-~]\d*[kK]?/?(?:月|天|年)|[\d.]+万?/年|\d+元)', summary)
                if sal_match:
                    salary = sal_match.group(1)

                # 公司名
                company = ''
                comp_match = re.search(r'([\u4e00-\u9fff]+(?:公司|集团|学校|教育|科技|贸易|文化|传媒|培训|咨询|商务|中心))', summary)
                if comp_match:
                    company = comp_match.group(1)

                # 区域
                district = '武汉'
                for d in DISTRICTS:
                    if d in title or d in summary:
                        district = d
                        break

                # 分类
                category = '其他'
                if any(k in title for k in ['教师', '教学', '培训', '老师']):
                    category = '教育培训'
                elif any(k in title for k in ['翻译', '口译', '笔译']):
                    category = '翻译'
                elif any(k in title for k in ['外贸', '贸易', '出口', '进口']):
                    category = '外贸'
                elif any(k in title for k in ['编辑', '运营', '新媒体', '内容']):
                    category = '新媒体'
                elif any(k in title for k in ['助理', '秘书', '行政']):
                    category = '行政助理'
                elif any(k in title for k in ['销售', '商务', '客户']):
                    category = '销售商务'

                job = {
                    'title': title,
                    'company': company,
                    'salary': salary,
                    'district': district,
                    'category': category,
                    'source': source,
                    'summary': summary[:200],
                    'link': link,
                    'crawl_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                }

                if not any(j['title'] == title for j in all_jobs):
                    all_jobs.append(job)

            time.sleep(0.5)

        except Exception as e:
            log_crawl('私营岗位', 'error', f'搜索失败: {q}', str(e))

    with open(PRIVATE_FILE, 'w', encoding='utf-8') as f:
        json.dump(all_jobs, f, ensure_ascii=False, indent=2)

    log_crawl('私营岗位', 'success', f'爬取完成，共{len(all_jobs)}个私营岗位')
    return all_jobs


def load_private_jobs():
    if os.path.exists(PRIVATE_FILE):
        with open(PRIVATE_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []


def run_full_crawl():
    """执行完整爬取流程"""
    log_crawl('系统', 'info', '开始执行完整爬取...')

    # 1. 爬取政府公告
    announcements = crawl_government_announcements()

    # 2. 下载并解析XLS
    all_jobs = []
    xls_urls = set()
    for ann in announcements:
        if ann.get('xls_url'):
            xls_urls.add(ann['xls_url'])

    if not xls_urls:
        xls_urls.add('https://www.wuhan.gov.cn/zwgk/xxgk/rsxx/gwyzl/202602/P020260202599443453573.xls')

    for xls_url in xls_urls:
        jobs = crawl_xls_data(xls_url)
        if jobs:
            all_jobs.extend(jobs)

    # 3. 筛选英语岗位
    if all_jobs:
        english_jobs = filter_english_jobs(all_jobs)
        save_jobs(english_jobs)
        log_crawl('系统', 'success', f'政府岗位爬取完成，共{len(english_jobs)}个英语相关岗位')
    else:
        english_jobs = load_jobs()
        log_crawl('系统', 'info', f'使用已有岗位数据，共{len(english_jobs)}个岗位')

    # 4. 爬取搜狗微信公众号文章
    wechat_count = 0
    try:
        articles = crawl_wechat_articles()
        wechat_count = len(articles)
    except Exception as e:
        log_crawl('搜狗微信', 'error', '公众号爬取失败', str(e))

    # 5. 爬取私营岗位
    private_count = 0
    try:
        private = crawl_private_jobs()
        private_count = len(private)
    except Exception as e:
        log_crawl('私营岗位', 'error', '私营岗位爬取失败', str(e))

    # 6. 时间表
    schedule = load_schedule()

    return english_jobs, schedule, wechat_count, private_count


# ============ API路由 ============

@app.route('/')
def index():
    """主页"""
    return render_template_string(HTML_TEMPLATE)


@app.route('/api/jobs')
def api_jobs():
    """获取岗位数据API"""
    jobs = load_jobs()
    return jsonify({
        'total': len(jobs),
        'total_hires': sum(j.get('count', 0) for j in jobs),
        'jobs': jobs,
        'update_time': datetime.fromtimestamp(os.path.getmtime(JOBS_FILE)).strftime('%Y-%m-%d %H:%M:%S') if os.path.exists(JOBS_FILE) else '未更新'
    })


@app.route('/api/schedule')
def api_schedule():
    """获取时间表API"""
    schedule = load_schedule()
    return jsonify({
        'schedule': schedule,
        'update_time': datetime.fromtimestamp(os.path.getmtime(SCHEDULE_FILE)).strftime('%Y-%m-%d %H:%M:%S') if os.path.exists(SCHEDULE_FILE) else '未更新'
    })


@app.route('/api/logs')
def api_logs():
    """获取爬取日志API"""
    logs = load_logs()
    return jsonify({'logs': logs})


@app.route('/api/crawl', methods=['POST'])
def api_crawl():
    """手动触发爬取API"""
    try:
        jobs, schedule, wechat_count, private_count = run_full_crawl()
        return jsonify({
            'status': 'success',
            'message': f'爬取完成，{len(jobs)}个政府岗位 + {wechat_count}条公众号 + {private_count}个私营岗位',
            'job_count': len(jobs),
            'schedule_count': len(schedule),
            'wechat_count': wechat_count,
            'private_count': private_count
        })
    except Exception as e:
        log_crawl('API', 'error', '手动爬取失败', str(e))
        return jsonify({
            'status': 'error',
            'message': str(e)
        }), 500


@app.route('/api/wechat')
def api_wechat():
    """获取微信公众号文章API"""
    articles = load_wechat_articles()
    return jsonify({
        'total': len(articles),
        'articles': articles,
        'update_time': datetime.fromtimestamp(os.path.getmtime(WECHAT_FILE)).strftime('%Y-%m-%d %H:%M:%S') if os.path.exists(WECHAT_FILE) else '未更新'
    })


@app.route('/api/private')
def api_private():
    """获取私营岗位API"""
    jobs = load_private_jobs()
    return jsonify({
        'total': len(jobs),
        'jobs': jobs,
        'update_time': datetime.fromtimestamp(os.path.getmtime(PRIVATE_FILE)).strftime('%Y-%m-%d %H:%M:%S') if os.path.exists(PRIVATE_FILE) else '未更新'
    })


@app.route('/api/status')
def api_status():
    """获取系统状态API"""
    jobs = load_jobs()
    schedule = load_schedule()
    logs = load_logs()
    wechat = load_wechat_articles()
    private = load_private_jobs()
    return jsonify({
        'job_count': len(jobs),
        'schedule_count': len(schedule),
        'wechat_count': len(wechat),
        'private_count': len(private),
        'log_count': len(logs),
        'last_update': datetime.fromtimestamp(os.path.getmtime(JOBS_FILE)).strftime('%Y-%m-%d %H:%M:%S') if os.path.exists(JOBS_FILE) else '未更新',
        'server_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    })


# ============ HTML模板 ============

HTML_TEMPLATE = '''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>武汉英语岗位招聘聚合器 2026</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Hiragino Sans GB","Microsoft YaHei",sans-serif;background:#f5f7fa;color:#333}

/* Top Nav */
.top-nav{position:fixed;top:0;left:0;right:0;z-index:100;background:linear-gradient(135deg,#0f3460,#16213e);color:white;padding:12px 20px;display:flex;align-items:center;justify-content:space-between;box-shadow:0 2px 20px rgba(0,0,0,0.3)}
.top-nav h1{font-size:1.05em;font-weight:700}
.top-nav .badge{background:#e94560;padding:2px 10px;border-radius:20px;font-size:0.8em;margin-left:8px}
.top-nav .update-info{font-size:0.75em;opacity:0.8}
.crawl-btn{padding:6px 14px;background:rgba(255,255,255,0.15);border:1px solid rgba(255,255,255,0.3);color:white;border-radius:20px;font-size:0.78em;cursor:pointer;transition:all 0.2s}
.crawl-btn:hover{background:rgba(255,255,255,0.25)}
.crawl-btn.loading{opacity:0.6;pointer-events:none}

/* Search Bar */
.search-bar{position:fixed;top:52px;left:0;right:0;z-index:99;background:white;padding:10px 20px;display:flex;gap:8px;box-shadow:0 2px 10px rgba(0,0,0,0.1)}
.search-bar input{flex:1;padding:10px 16px;border:2px solid #e0e0e0;border-radius:25px;font-size:0.95em;outline:none;transition:border-color 0.3s}
.search-bar input:focus{border-color:#0f3460}
.search-bar select{padding:10px 14px;border:2px solid #e0e0e0;border-radius:25px;font-size:0.85em;outline:none;background:white;cursor:pointer}
.search-bar .search-btn{padding:10px 20px;background:#0f3460;color:white;border:none;border-radius:25px;font-size:0.9em;cursor:pointer;white-space:nowrap}

/* Main */
.main{padding-top:110px;padding-bottom:30px}

/* Stats Bar */
.stats-bar{display:flex;gap:12px;padding:16px 20px;overflow-x:auto;-webkit-overflow-scrolling:touch}
.stats-bar::-webkit-scrollbar{display:none}
.stat-chip{flex-shrink:0;padding:8px 18px;background:white;border-radius:20px;font-size:0.85em;box-shadow:0 1px 4px rgba(0,0,0,0.08);display:flex;align-items:center;gap:6px}
.stat-chip .num{font-weight:700;color:#e94560;font-size:1.1em}

/* Quick Links */
.quick-links{padding:12px 20px}

/* WeChat Articles */
.wechat-feed{display:flex;flex-direction:column;gap:10px}

/* Private Jobs */
.private-feed{display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:12px}
.private-card{background:white;border-radius:12px;padding:16px;box-shadow:0 1px 4px rgba(0,0,0,0.05);cursor:pointer;transition:all 0.2s;border:1px solid #f0f0f0;overflow:hidden;position:relative}
.private-card:hover{box-shadow:0 6px 20px rgba(0,0,0,0.08);transform:translateY(-2px);border-color:transparent}
.private-card .pc-top{display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:8px}
.private-card .pc-title{font-size:0.9em;font-weight:600;color:#1a1a2e;line-height:1.4;flex:1}
.private-card .pc-salary{flex-shrink:0;color:#e94560;font-size:0.9em;font-weight:700;margin-left:8px}
.private-card .pc-company{font-size:0.8em;color:#888;margin-bottom:8px}
.private-card .pc-tags{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:8px}
.private-card .pc-tag{padding:2px 8px;border-radius:4px;font-size:0.68em;font-weight:500}
.private-card .pc-tag.source{background:#e3f2fd;color:#1565c0}
.private-card .pc-tag.cat{background:#f3e5f5;color:#7b1fa2}
.private-card .pc-tag.district{background:#e8f5e9;color:#2e7d32}
.private-card .pc-tag.salary{background:#fff3e0;color:#e65100}
.private-card .pc-summary{font-size:0.75em;color:#aaa;line-height:1.4;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.pfilter-btn{padding:6px 14px;border:1px solid #e0e0e0;border-radius:20px;font-size:0.78em;cursor:pointer;background:white;color:#666;transition:all 0.2s;white-space:nowrap}
.pfilter-btn:hover{border-color:#0f3460;color:#0f3460}
.pfilter-btn.active{background:#0f3460;color:white;border-color:#0f3460}
.wechat-card{background:white;border-radius:12px;padding:14px 16px;box-shadow:0 1px 4px rgba(0,0,0,0.05);cursor:pointer;transition:all 0.2s;border-left:3px solid #07c160;display:flex;gap:12px;align-items:flex-start}
.wechat-card:hover{box-shadow:0 4px 12px rgba(0,0,0,0.08);transform:translateX(2px)}
.wechat-card .wc-icon{font-size:1.4em;flex-shrink:0;margin-top:2px}
.wechat-card .wc-body{flex:1;min-width:0}
.wechat-card .wc-title{font-size:0.88em;font-weight:600;color:#1a1a2e;margin-bottom:4px;line-height:1.4;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.wechat-card .wc-summary{font-size:0.78em;color:#888;line-height:1.4;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;margin-bottom:6px}
.wechat-card .wc-meta{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.wechat-card .wc-tag{padding:2px 8px;border-radius:4px;font-size:0.68em;font-weight:500}
.wechat-card .wc-tag.district{background:#e8f5e9;color:#2e7d32}
.wechat-card .wc-tag.account{background:#f3e5f5;color:#7b1fa2}
.wechat-card .wc-tag.date{background:#fff3e0;color:#e65100}
.wechat-card .wc-new{color:#e94560;font-size:0.7em;font-weight:600}
.quick-links h3{font-size:0.9em;color:#888;margin-bottom:10px}
.links-scroll{display:flex;gap:12px;overflow-x:auto;padding-bottom:8px;-webkit-overflow-scrolling:touch}
.links-scroll::-webkit-scrollbar{display:none}
.link-card{flex-shrink:0;width:160px;padding:16px;background:white;border-radius:16px;box-shadow:0 2px 8px rgba(0,0,0,0.06);cursor:pointer;transition:transform 0.2s,box-shadow 0.2s;text-decoration:none;color:#333}
.link-card:hover{transform:translateY(-2px);box-shadow:0 4px 16px rgba(0,0,0,0.12)}
.link-card .icon{font-size:1.8em;margin-bottom:8px}
.link-card .name{font-size:0.85em;font-weight:600;margin-bottom:4px}
.link-card .desc{font-size:0.72em;color:#999}

/* Section */
.section{padding:16px 20px}
.section-title{font-size:1em;font-weight:700;color:#1a1a2e;margin-bottom:12px;display:flex;align-items:center;gap:8px}
.section-title .count{font-size:0.75em;background:#f0f2ff;color:#0f3460;padding:2px 10px;border-radius:12px}

/* Schedule Cards */
.schedule-feed{display:flex;flex-direction:column;gap:10px}
.schedule-card{background:white;border-radius:14px;padding:14px 16px;box-shadow:0 1px 6px rgba(0,0,0,0.06);display:flex;align-items:center;gap:12px;border-left:4px solid #0f3460}
.schedule-card .s-icon{font-size:1.5em;flex-shrink:0}
.schedule-card .s-info{flex:1}
.schedule-card .s-type{font-size:0.78em;font-weight:700;color:#0f3460;margin-bottom:2px}
.schedule-card .s-date{font-size:0.95em;font-weight:600;color:#e94560;margin-bottom:2px}
.schedule-card .s-source{font-size:0.72em;color:#999}
.schedule-card.expired{opacity:0.5;border-left-color:#ccc}
.schedule-card.active{border-left-color:#4caf50;background:#f8fff8}
.schedule-card.upcoming{border-left-color:#ff9800;background:#fffdf5}

/* Job Cards - Project 50 Flat Style */
.job-feed{display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:16px;padding:4px}
.job-card{background:white;border-radius:12px;padding:0;cursor:pointer;transition:all 0.25s cubic-bezier(.4,0,.2,1);border:1px solid #f0f0f0;overflow:hidden;position:relative}
.job-card:hover{transform:translateY(-4px);box-shadow:0 12px 32px rgba(0,0,0,0.08);border-color:transparent}
.job-card .card-accent{height:4px;width:100%}
.job-card .card-body{padding:18px 20px 16px}
.job-card .card-top{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px}
.job-card .title{font-size:0.95em;font-weight:600;color:#1a1a2e;letter-spacing:0.01em}
.job-card .count-badge{flex-shrink:0;background:#0f3460;color:white;padding:3px 12px;border-radius:20px;font-size:0.75em;font-weight:600;letter-spacing:0.02em}
.job-card .unit{font-size:0.8em;color:#888;margin-bottom:12px;display:flex;align-items:center;gap:4px}
.job-card .unit::before{content:"";display:inline-block;width:3px;height:3px;border-radius:50%;background:#ccc}
.job-card .meta-grid{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-bottom:12px}
.job-card .meta-item{display:flex;flex-direction:column;gap:2px}
.job-card .meta-label{font-size:0.68em;color:#aaa;text-transform:uppercase;letter-spacing:0.05em;font-weight:500}
.job-card .meta-value{font-size:0.82em;color:#333;font-weight:500}
.job-card .card-tags{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:10px}
.job-card .tag{padding:4px 10px;border-radius:6px;font-size:0.72em;font-weight:500;letter-spacing:0.01em}
.job-card .tag.edu{background:#f0f7ff;color:#1565c0}
.job-card .tag.age{background:#f0faf0;color:#2e7d32}
.job-card .tag.cert{background:#fff5f5;color:#c62828}
.job-card .tag.exam{background:#f5f0ff;color:#6a1b9a}
.job-card .major{font-size:0.75em;color:#999;line-height:1.5;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;border-top:1px solid #f5f5f5;padding-top:10px;margin-top:2px}
.job-card .card-footer{padding:10px 20px;background:#fafafa;border-top:1px solid #f0f0f0;display:flex;justify-content:space-between;align-items:center}
.job-card .card-footer .exam-badge{padding:3px 10px;border-radius:4px;font-size:0.7em;font-weight:600}
.job-card .card-footer .detail-link{font-size:0.75em;color:#0f3460;font-weight:500;opacity:0;transition:opacity 0.2s}
.job-card:hover .card-footer .detail-link{opacity:1}

/* Accent colors by exam type */
.accent-d{background:linear-gradient(90deg,#1565c0,#42a5f5)}
.accent-a{background:linear-gradient(90deg,#e65100,#ff9800)}
.accent-b{background:linear-gradient(90deg,#283593,#5c6bc0)}
.accent-other{background:linear-gradient(90deg,#455a64,#78909c)}

/* Exam Type Colors */
.type-a{background:#fff3e0;color:#e65100}
.type-b{background:#e8eaf6;color:#283593}
.type-d{background:#e3f2fd;color:#1565c0}
.type-other{background:#f5f5f5;color:#666}

/* Load More */
.load-more{text-align:center;padding:20px}
.load-more button{padding:12px 40px;background:white;border:2px solid #0f3460;color:#0f3460;border-radius:25px;font-size:0.9em;cursor:pointer;transition:all 0.2s}
.load-more button:hover{background:#0f3460;color:white}

/* Empty */
.empty{text-align:center;padding:60px 20px;color:#999}
.empty .icon{font-size:3em;margin-bottom:16px}

/* Modal */
.modal-overlay{display:none;position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,0.5);z-index:200;justify-content:center;align-items:flex-end}
.modal-overlay.active{display:flex}
.modal{background:white;border-radius:20px 20px 0 0;width:100%;max-width:600px;max-height:85vh;overflow-y:auto;padding:24px;animation:slideUp 0.3s ease}
@keyframes slideUp{from{transform:translateY(100%)}to{transform:translateY(0)}}
.modal-close{position:sticky;top:0;background:white;display:flex;justify-content:space-between;align-items:center;padding-bottom:12px;border-bottom:1px solid #eee;z-index:1}
.modal-close h2{font-size:1.15em;color:#1a1a2e}
.modal-close button{width:32px;height:32px;border-radius:50%;border:none;background:#f0f0f0;font-size:1.2em;cursor:pointer}
.modal-body{padding-top:16px}
.detail-row{display:flex;padding:10px 0;border-bottom:1px solid #f5f5f5}
.detail-row .label{width:90px;flex-shrink:0;color:#999;font-size:0.85em}
.detail-row .value{flex:1;font-size:0.9em;color:#333;line-height:1.5;word-break:break-all}

/* District Grid */
.district-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:8px}
.district-item{padding:10px;background:white;border-radius:12px;text-align:center;font-size:0.82em;box-shadow:0 1px 4px rgba(0,0,0,0.06);cursor:pointer;transition:all 0.2s}
.district-item:hover{background:#0f3460;color:white}
.district-item .name{font-weight:600}
.district-item .cnt{font-size:0.75em;color:#999;margin-top:2px}
.district-item:hover .cnt{color:#ccc}

/* Timeline */
.timeline{padding-left:20px;border-left:2px solid #e0e0e0}
.timeline-item{position:relative;padding:0 0 20px 20px}
.timeline-item::before{content:"";position:absolute;left:-26px;top:4px;width:10px;height:10px;border-radius:50%;background:#0f3460}
.timeline-item .time{font-size:0.8em;color:#0f3460;font-weight:600}
.timeline-item .event{font-size:0.85em;color:#666;margin-top:4px}

/* Checklist */
.checklist{display:flex;flex-direction:column;gap:8px}
.check-item{display:flex;align-items:center;gap:10px;padding:12px 16px;background:white;border-radius:12px;font-size:0.88em}
.check-item .icon{font-size:1.2em}
.check-item .text{flex:1}
.check-item .status{font-size:0.75em;padding:2px 8px;border-radius:10px}
.check-item .status.done{background:#e8f5e9;color:#2e7d32}
.check-item .status.pending{background:#fff3e0;color:#e65100}

/* Crawl Log */
.log-feed{display:flex;flex-direction:column;gap:6px;max-height:300px;overflow-y:auto}
.log-item{padding:8px 12px;background:white;border-radius:8px;font-size:0.78em;display:flex;gap:8px;align-items:flex-start}
.log-item .log-time{color:#999;flex-shrink:0;white-space:nowrap}
.log-item .log-source{color:#0f3460;font-weight:600;flex-shrink:0}
.log-item .log-msg{color:#666;flex:1}
.log-item.error .log-msg{color:#e94560}
.log-item.success .log-msg{color:#4caf50}

/* Toast */
.toast{position:fixed;top:110px;left:50%;transform:translateX(-50%);background:#333;color:white;padding:10px 24px;border-radius:25px;font-size:0.85em;z-index:300;opacity:0;transition:opacity 0.3s;pointer-events:none}
.toast.show{opacity:1}

/* Responsive */
@media(max-width:480px){
    .district-grid{grid-template-columns:repeat(3,1fr)}
    .search-bar select{display:none}
}
</style>
</head>
<body>

<div class="top-nav">
    <div>
        <h1>武汉英语岗位招聘聚合器 <span class="badge">2026</span></h1>
        <div class="update-info" id="updateInfo">数据加载中...</div>
    </div>
    <button class="crawl-btn" id="crawlBtn" onclick="triggerCrawl()">🔄 实时更新</button>
</div>

<div class="search-bar">
    <input type="text" id="searchInput" placeholder="搜索岗位、单位、专业..." oninput="doSearch()">
    <select id="districtFilter" onchange="doSearch()"><option value="">全部区域</option></select>
    <select id="typeFilter" onchange="doSearch()">
        <option value="">全部类型</option>
        <option value="教师">教师岗</option>
        <option value="翻译">翻译岗</option>
        <option value="编辑">编辑岗</option>
        <option value="其他">其他</option>
    </select>
    <button class="search-btn" onclick="doSearch()">搜索</button>
</div>

<div class="main">
    <!-- Stats -->
    <div class="stats-bar">
        <div class="stat-chip"><span class="num" id="statJobs">-</span>个岗位</div>
        <div class="stat-chip"><span class="num" id="statHires">-</span>人招聘</div>
        <div class="stat-chip"><span class="num" id="statDistricts">-</span>个区域</div>
        <div class="stat-chip"><span class="num" id="statSchedule">-</span>个时间节点</div>
        <div class="stat-chip"><span class="num" id="statWechat">-</span>条公众号</div>
        <div class="stat-chip"><span class="num" id="statPrivate">-</span>个私营岗</div>
    </div>

    <!-- WeChat Articles -->
    <div class="section">
        <div class="section-title">📱 公众号实时招聘信息 <span class="count" id="wechatCount">加载中</span></div>
        <div class="wechat-feed" id="wechatFeed"><div class="empty"><div class="icon">📱</div><p>加载中...</p></div></div>
        <div class="load-more" id="loadMoreWechat" style="display:none"><button onclick="loadMoreWechat()">加载更多</button></div>
    </div>

    <!-- Private Jobs Section -->
    <div class="section">
        <div class="section-title">🏢 私营单位合集区 <span class="count" id="privateCount">加载中</span></div>
        <div style="display:flex;gap:8px;margin-bottom:12px;overflow-x:auto;padding-bottom:4px" id="privateFilterBar">
            <button class="pfilter-btn active" onclick="filterPrivate('')" data-cat="">全部</button>
            <button class="pfilter-btn" onclick="filterPrivate('教育培训')" data-cat="教育培训">教育培训</button>
            <button class="pfilter-btn" onclick="filterPrivate('翻译')" data-cat="翻译">翻译</button>
            <button class="pfilter-btn" onclick="filterPrivate('外贸')" data-cat="外贸">外贸</button>
            <button class="pfilter-btn" onclick="filterPrivate('新媒体')" data-cat="新媒体">新媒体</button>
            <button class="pfilter-btn" onclick="filterPrivate('销售商务')" data-cat="销售商务">销售商务</button>
            <button class="pfilter-btn" onclick="filterPrivate('行政助理')" data-cat="行政助理">行政助理</button>
            <button class="pfilter-btn" onclick="filterPrivate('其他')" data-cat="其他">其他</button>
        </div>
        <div class="private-feed" id="privateFeed"><div class="empty"><div class="icon">🏢</div><p>加载中...</p></div></div>
        <div class="load-more" id="loadMorePrivate" style="display:none"><button onclick="loadMorePrivate()">加载更多</button></div>
    </div>

    <!-- Quick Links -->
    <div class="quick-links">
        <h3>官方查询渠道（横向滑动查看更多）</h3>
        <div class="links-scroll">
            <a class="link-card" href="http://www.whptc.org" target="_blank">
                <div class="icon">🏛️</div><div class="name">武汉市人事考试院</div><div class="desc">事业单位统一招聘入口</div>
            </a>
            <a class="link-card" href="https://www.wuhan.gov.cn/zwgk/xxgk/rsxx/gwyzl/" target="_blank">
                <div class="icon">🏢</div><div class="name">武汉市政府·招考录用</div><div class="desc">岗位一览表、考试大纲</div>
            </a>
            <a class="link-card" href="http://www.hbsrsksy.cn" target="_blank">
                <div class="icon">📋</div><div class="name">湖北省人事考试院</div><div class="desc">省直事业单位、公务员</div>
            </a>
            <a class="link-card" href="https://www.wuhan.gov.cn/hdjl/ywzsk/" target="_blank">
                <div class="icon">💬</div><div class="name">武汉市长信箱</div><div class="desc">政策咨询、问题反馈</div>
            </a>
            <a class="link-card" href="https://mp.weixin.qq.com" target="_blank">
                <div class="icon">📱</div><div class="name">微信公众号</div><div class="desc">搜索「武汉人事考试院」关注</div>
            </a>
        </div>
    </div>

    <!-- Schedule Section -->
    <div class="section">
        <div class="section-title">📅 重要时间节点 <span class="count" id="scheduleCount">加载中</span></div>
        <div class="schedule-feed" id="scheduleFeed"><div class="empty"><div class="icon">⏳</div><p>加载中...</p></div></div>
    </div>

    <!-- Job Feed -->
    <div class="section">
        <div class="section-title">📋 英语相关岗位 <span class="count" id="filterCount">加载中</span></div>
        <div class="job-feed" id="jobFeed"><div class="empty"><div class="icon">⏳</div><p>数据加载中，请稍候...</p></div></div>
        <div class="load-more" id="loadMore" style="display:none"><button onclick="loadMoreJobs()">加载更多</button></div>
    </div>

    <!-- District Filter -->
    <div class="section">
        <div class="section-title">📍 按区域筛选</div>
        <div class="district-grid" id="districtGrid"></div>
    </div>

    <!-- Timeline -->
    <div class="section">
        <div class="section-title">📅 招聘时间线（参考）</div>
        <div class="timeline">
            <div class="timeline-item"><div class="time">1月-2月</div><div class="event">武汉市事业单位统一招聘公告发布（含教师岗）</div></div>
            <div class="timeline-item"><div class="time">2月3日-2月10日</div><div class="event">网上报名（8:00-17:00）</div></div>
            <div class="timeline-item"><div class="time">2月3日-2月11日</div><div class="event">资格初审结果查询</div></div>
            <div class="timeline-item"><div class="time">2月3日-2月12日</div><div class="event">网上缴费确认（17:00截止）</div></div>
            <div class="timeline-item"><div class="time">2月14日12:00前</div><div class="event">岗位取消后改报其他岗位</div></div>
            <div class="timeline-item"><div class="time">3月24日-3月28日</div><div class="event">准考证打印（A类/专业知识测试）</div></div>
            <div class="timeline-item"><div class="time">3月28日（周六）</div><div class="event">笔试：A类 + 专业知识测试</div></div>
            <div class="timeline-item"><div class="time">3月29日（周日）</div><div class="event">笔试：B/C/D/E类</div></div>
            <div class="timeline-item"><div class="time">4月-5月</div><div class="event">笔试成绩公布、资格复审、面试</div></div>
            <div class="timeline-item"><div class="time">6月-7月</div><div class="event">体检、考察、公示</div></div>
            <div class="timeline-item"><div class="time">7月-8月</div><div class="event">录用审批、报到上岗</div></div>
        </div>
    </div>

    <!-- Checklist -->
    <div class="section">
        <div class="section-title">📝 证书准备清单</div>
        <div class="checklist">
            <div class="check-item"><div class="icon">📘</div><div class="text"><strong>教师资格证</strong> — 相应学段及以上</div><span class="status pending">必备</span></div>
            <div class="check-item"><div class="icon">🎓</div><div class="text"><strong>学历学位证</strong> — 本科/硕士及以上</div><span class="status pending">必备</span></div>
            <div class="check-item"><div class="icon">📄</div><div class="text"><strong>英语专业八级(TEM-8)</strong></div><span class="status done">加分</span></div>
            <div class="check-item"><div class="icon">🌍</div><div class="text"><strong>IELTS雅思 7.0+</strong> — 可替代专八</div><span class="status done">加分</span></div>
            <div class="check-item"><div class="icon">🗣️</div><div class="text"><strong>普通话等级证</strong> — 二乙及以上</div><span class="status pending">教师必备</span></div>
            <div class="check-item"><div class="icon">💻</div><div class="text"><strong>计算机等级证</strong></div><span class="status done">加分</span></div>
        </div>
    </div>

    <!-- Exam Subjects -->
    <div class="section">
        <div class="section-title">📖 考试科目参考</div>
        <div style="display:flex;flex-direction:column;gap:10px">
            <div style="padding:14px 16px;background:white;border-radius:12px"><div style="font-weight:700;margin-bottom:6px">A类（综合管理类）</div><div style="font-size:0.85em;color:#666">《职业能力倾向测验》+ 《综合应用能力》| 笔试：3月28日</div></div>
            <div style="padding:14px 16px;background:white;border-radius:12px"><div style="font-weight:700;margin-bottom:6px">B类（社会科学专技类）</div><div style="font-size:0.85em;color:#666">《职业能力倾向测验》+ 《综合应用能力》| 笔试：3月29日</div></div>
            <div style="padding:14px 16px;background:white;border-radius:12px"><div style="font-weight:700;margin-bottom:6px">D类（中小学教师类）</div><div style="font-size:0.85em;color:#666">《职业能力倾向测验(D类)》+ 《综合应用能力(D类)》| 笔试：3月29日</div></div>
            <div style="padding:14px 16px;background:white;border-radius:12px"><div style="font-weight:700;margin-bottom:6px">免笔试岗位</div><div style="font-size:0.85em;color:#666">博士研究生或高级职称人员，直接进入面试/考核环节</div></div>
        </div>
    </div>

    <!-- Crawl Log -->
    <div class="section">
        <div class="section-title">🔧 爬取日志</div>
        <div class="log-feed" id="logFeed"><div class="empty"><p>暂无日志</p></div></div>
    </div>

    <!-- Footer -->
    <div style="text-align:center;padding:30px 20px;color:#bbb;font-size:0.8em">
        <p>数据来源：武汉市人事考试院、武汉市人民政府</p>
        <p>本页面仅做信息聚合，具体招聘信息以官方最新公告为准</p>
    </div>
</div>

<!-- Modal -->
<div class="modal-overlay" id="modalOverlay" onclick="closeModal(event)">
    <div class="modal" onclick="event.stopPropagation()">
        <div class="modal-close">
            <h2 id="modalTitle">岗位详情</h2>
            <button onclick="closeModal()">&times;</button>
        </div>
        <div class="modal-body" id="modalBody"></div>
    </div>
</div>

<!-- Toast -->
<div class="toast" id="toast"></div>

<script>
let ALL_JOBS = [];
let ALL_SCHEDULE = [];
let displayCount = 20;
let filteredJobs = [];

// ============ Init ============
document.addEventListener('DOMContentLoaded', function() {
    loadAllData();
});

async function loadAllData() {
    try { await loadJobs(); } catch(e) { console.error('Jobs error:', e); }
    try { await loadSchedule(); } catch(e) { console.error('Schedule error:', e); }
    try { await loadLogs(); } catch(e) { console.error('Logs error:', e); }
    try { await loadWechat(); } catch(e) { console.error('Wechat error:', e); }
    try { await loadPrivate(); } catch(e) { console.error('Private error:', e); }
}

async function loadJobs() {
    try {
        const resp = await fetch('/api/jobs');
        const data = await resp.json();
        ALL_JOBS = data.jobs;
        
        document.getElementById('statJobs').textContent = data.total;
        document.getElementById('statHires').textContent = data.total_hires;
        document.getElementById('updateInfo').textContent = '最后更新: ' + data.update_time;
        
        // Fill district filter
        const districts = [...new Set(ALL_JOBS.map(j => j.district))].sort();
        const sel = document.getElementById('districtFilter');
        districts.forEach(d => {
            const opt = document.createElement('option');
            opt.value = d; opt.textContent = d;
            sel.appendChild(opt);
        });
        document.getElementById('statDistricts').textContent = districts.length;
        
        // Build district grid
        const grid = document.getElementById('districtGrid');
        districts.forEach(d => {
            const cnt = ALL_JOBS.filter(j => j.district === d).length;
            const div = document.createElement('div');
            div.className = 'district-item';
            div.innerHTML = '<div class="name">' + esc(d) + '</div><div class="cnt">' + cnt + '岗</div>';
            div.onclick = function() {
                document.getElementById('districtFilter').value = d;
                doSearch();
                window.scrollTo({top: 0, behavior: 'smooth'});
            };
            grid.appendChild(div);
        });
        
        doSearch();
    } catch(e) {
        document.getElementById('jobFeed').innerHTML = '<div class="empty"><div class="icon">❌</div><p>数据加载失败，请点击「实时更新」重试</p></div>';
    }
}

async function loadSchedule() {
    try {
        const resp = await fetch('/api/schedule');
        const data = await resp.json();
        ALL_SCHEDULE = data.schedule;
        document.getElementById('statSchedule').textContent = ALL_SCHEDULE.length;
        renderSchedule();
    } catch(e) {
        console.error('Schedule load error:', e);
    }
}

async function loadLogs() {
    try {
        const resp = await fetch('/api/logs');
        const data = await resp.json();
        renderLogs(data.logs);
    } catch(e) {
        console.error('Logs load error:', e);
    }
}

// ============ Render Schedule ============
function renderSchedule() {
    const feed = document.getElementById('scheduleFeed');
    if (!ALL_SCHEDULE.length) {
        feed.innerHTML = '<div class="empty"><div class="icon">📭</div><p>暂无时间节点数据</p></div>';
        document.getElementById('scheduleCount').textContent = '0条';
        return;
    }
    
    document.getElementById('scheduleCount').textContent = ALL_SCHEDULE.length + '条';
    
    const typeIcons = {
        '报名时间': '📝', '笔试时间': '✏️', '面试时间': '🎤', '缴费时间': '💰',
        '准考证打印': '🖨️', '成绩查询': '📊', '资格复审': '📋', '体检时间': '🏥',
        '公示时间': '📢', '录用时间': '🎉'
    };
    
    const now = new Date();
    
    feed.innerHTML = ALL_SCHEDULE.map(s => {
        const icon = typeIcons[s.type] || '📌';
        const status = getDateStatus(s.date_range);
        return '<div class="schedule-card ' + status + '">' +
            '<div class="s-icon">' + icon + '</div>' +
            '<div class="s-info">' +
                '<div class="s-type">' + esc(s.type) + '</div>' +
                '<div class="s-date">' + esc(s.date_range) + '</div>' +
                '<div class="s-source">' + esc(s.source || '') + '</div>' +
            '</div>' +
        '</div>';
    }).join('');
}

function getDateStatus(dateRange) {
    // Simple status detection based on month
    const now = new Date();
    const currentMonth = now.getMonth() + 1;
    const match = dateRange.match(/(\d{1,2})月/);
    if (match) {
        const month = parseInt(match[1]);
        if (month < currentMonth) return 'expired';
        if (month === currentMonth) return 'active';
        return 'upcoming';
    }
    return '';
}

// ============ Search & Filter ============
function doSearch() {
    displayCount = 20;
    const dist = document.getElementById('districtFilter').value;
    const type = document.getElementById('typeFilter').value;
    const search = document.getElementById('searchInput').value.toLowerCase();

    filteredJobs = ALL_JOBS.filter(j => {
        if (dist && j.district !== dist) return false;
        if (type) {
            if (type === '教师' && !j.title.includes('教师')) return false;
            if (type === '翻译' && !j.title.includes('翻译')) return false;
            if (type === '编辑' && !j.title.includes('编辑') && !j.title.includes('采编')) return false;
            if (type === '其他' && (j.title.includes('教师') || j.title.includes('翻译') || j.title.includes('编辑') || j.title.includes('采编'))) return false;
        }
        if (search) {
            const t = [j.title, j.unit, j.department, j.major, j.note, j.duty, j.cert].join(' ').toLowerCase();
            if (!t.includes(search)) return false;
        }
        return true;
    });

    const totalHires = filteredJobs.reduce((s,j) => s + (j.count || 0), 0);
    document.getElementById('filterCount').textContent = filteredJobs.length + '岗/' + totalHires + '人';
    document.getElementById('statJobs').textContent = filteredJobs.length;
    document.getElementById('statHires').textContent = totalHires;

    renderJobs();
}

function getExamClass(t) {
    if (!t) return 'type-other';
    if (t.includes('D类')) return 'type-d';
    if (t.includes('A类')) return 'type-a';
    if (t.includes('B类')) return 'type-b';
    return 'type-other';
}

function getAccentClass(t) {
    if (!t) return 'accent-other';
    if (t.includes('D类')) return 'accent-d';
    if (t.includes('A类')) return 'accent-a';
    if (t.includes('B类')) return 'accent-b';
    return 'accent-other';
}

function getExamBg(t) {
    if (!t) return '#78909c';
    if (t.includes('D类')) return '#1565c0';
    if (t.includes('A类')) return '#e65100';
    if (t.includes('B类')) return '#283593';
    if (t.includes('C类')) return '#00695c';
    if (t.includes('E类')) return '#4527a0';
    return '#455a64';
}

function renderJobs() {
    const feed = document.getElementById('jobFeed');
    const page = filteredJobs.slice(0, displayCount);

    if (page.length === 0) {
        feed.innerHTML = '<div class="empty"><div class="icon">🔍</div><p>没有匹配的岗位，试试调整筛选条件</p></div>';
        document.getElementById('loadMore').style.display = 'none';
        return;
    }

    feed.innerHTML = page.map(j => {
        const examClass = getExamClass(j.exam_type);
        const accentClass = getAccentClass(j.exam_type);
        const examBg = getExamBg(j.exam_type);
        return '<div class="job-card" onclick="showDetail(' + j.id + ')">' +
            '<div class="card-accent ' + accentClass + '"></div>' +
            '<div class="card-body">' +
                '<div class="card-top">' +
                    '<div class="title">' + esc(j.title) + '</div>' +
                    '<div class="count-badge">' + (j.count || 0) + '人</div>' +
                '</div>' +
                '<div class="unit">' + esc(j.unit) + '</div>' +
                '<div class="meta-grid">' +
                    '<div class="meta-item"><div class="meta-label">学历</div><div class="meta-value">' + esc(j.education || '-') + '</div></div>' +
                    '<div class="meta-item"><div class="meta-label">年龄</div><div class="meta-value">' + esc(j.age || '-') + '</div></div>' +
                    '<div class="meta-item"><div class="meta-label">区域</div><div class="meta-value">' + esc(j.district || '-') + '</div></div>' +
                    '<div class="meta-item"><div class="meta-label">竞争比</div><div class="meta-value">' + esc(j.ratio || '-') + '</div></div>' +
                '</div>' +
                '<div class="card-tags">' +
                    (j.cert ? '<span class="tag cert">需证书</span>' : '') +
                    (j.experience ? '<span class="tag exam">需经验</span>' : '') +
                '</div>' +
                (j.major ? '<div class="major">' + esc(j.major) + '</div>' : '') +
            '</div>' +
            '<div class="card-footer">' +
                '<span class="exam-badge" style="background:' + examBg + ';color:white">' + esc(j.exam_type || '-') + '</span>' +
                '<span class="detail-link">查看详情 →</span>' +
            '</div>' +
        '</div>';
    }).join('');

    document.getElementById('loadMore').style.display = displayCount < filteredJobs.length ? 'block' : 'none';
}

function loadMoreJobs() {
    displayCount += 20;
    renderJobs();
}

function esc(s) {
    if (!s) return '';
    return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

// ============ Detail Modal ============
function showDetail(id) {
    const j = ALL_JOBS.find(x => x.id === id);
    if (!j) return;

    document.getElementById('modalTitle').textContent = j.title;
    const body = document.getElementById('modalBody');

    const rows = [
        ['招聘单位', j.unit],
        ['主管部门', j.department],
        ['所属区域', j.district],
        ['岗位代码', j.code],
        ['岗位等级', j.level],
        ['招聘人数', (j.count || 0) + '人'],
        ['招聘对象', j.target],
        ['年龄要求', j.age],
        ['学历要求', j.education],
        ['学位要求', j.degree],
        ['专业要求', j.major],
        ['资格要求', j.cert],
        ['工作经历', j.experience || '无要求'],
        ['考试类别', j.exam_type],
        ['竞争比例', j.ratio],
        ['岗位职责', j.duty],
        ['备注', j.note || '无']
    ];

    body.innerHTML = rows.map(r =>
        '<div class="detail-row"><div class="label">' + r[0] + '</div><div class="value">' + esc(r[1] || '-') + '</div></div>'
    ).join('');

    document.getElementById('modalOverlay').classList.add('active');
    document.body.style.overflow = 'hidden';
}

function closeModal(e) {
    if (e && e.target !== document.getElementById('modalOverlay')) return;
    document.getElementById('modalOverlay').classList.remove('active');
    document.body.style.overflow = '';
}

// ============ Crawl Trigger ============
async function triggerCrawl() {
    const btn = document.getElementById('crawlBtn');
    btn.classList.add('loading');
    btn.textContent = '⏳ 更新中...';
    showToast('正在从官网爬取最新数据...');

    try {
        const resp = await fetch('/api/crawl', { method: 'POST' });
        const data = await resp.json();
        
        if (data.status === 'success') {
            showToast('✅ ' + data.message);
            await loadAllData();
        } else {
            showToast('❌ 更新失败: ' + data.message);
        }
    } catch(e) {
        showToast('❌ 网络错误，请重试');
    }

    btn.classList.remove('loading');
    btn.textContent = '🔄 实时更新';
}

function showToast(msg) {
    const toast = document.getElementById('toast');
    toast.textContent = msg;
    toast.classList.add('show');
    setTimeout(() => toast.classList.remove('show'), 3000);
}

// ============ Render Logs ============
function renderLogs(logs) {
    const feed = document.getElementById('logFeed');
    if (!logs || !logs.length) {
        feed.innerHTML = '<div class="empty"><p>暂无日志</p></div>';
        return;
    }
    feed.innerHTML = logs.slice(0, 30).map(l =>
        '<div class="log-item ' + l.status + '">' +
            '<span class="log-time">' + esc(l.time) + '</span>' +
            '<span class="log-source">' + esc(l.source) + '</span>' +
            '<span class="log-msg">' + esc(l.message) + '</span>' +
        '</div>'
    ).join('');
}

// ============ WeChat Articles ============
let ALL_WECHAT = [];
let wechatDisplayCount = 15;

async function loadWechat() {
    try {
        const resp = await fetch('/api/wechat');
        const data = await resp.json();
        ALL_WECHAT = data.articles;
        document.getElementById('statWechat').textContent = data.total;
        document.getElementById('wechatCount').textContent = data.total + '条';
        renderWechat();
    } catch(e) {
        document.getElementById('wechatFeed').innerHTML = '<div class="empty"><div class="icon">📱</div><p>点击「实时更新」获取公众号信息</p></div>';
    }
}

function renderWechat() {
    const feed = document.getElementById('wechatFeed');
    const page = ALL_WECHAT.slice(0, wechatDisplayCount);

    if (!page.length) {
        feed.innerHTML = '<div class="empty"><div class="icon">📱</div><p>暂无公众号文章，点击「实时更新」获取</p></div>';
        document.getElementById('loadMoreWechat').style.display = 'none';
        return;
    }

    feed.innerHTML = page.map(a => {
        const isNew = a.date && (a.date.includes('天前') || isRecent(a.date));
        const district = a.district || '武汉市';
        return '<div class="wechat-card" onclick="window.open(\'' + esc(a.link) + '\', \'_blank\')">' +
            '<div class="wc-icon">📱</div>' +
            '<div class="wc-body">' +
                '<div class="wc-title">' + esc(a.title) + (isNew ? ' <span class="wc-new">NEW</span>' : '') + '</div>' +
                (a.summary ? '<div class="wc-summary">' + esc(a.summary) + '</div>' : '') +
                '<div class="wc-meta">' +
                    '<span class="wc-tag district">' + esc(district) + '</span>' +
                    (a.account ? '<span class="wc-tag account">' + esc(a.account) + '</span>' : '') +
                    (a.date ? '<span class="wc-tag date">' + esc(a.date) + '</span>' : '') +
                '</div>' +
            '</div>' +
        '</div>';
    }).join('');

    document.getElementById('loadMoreWechat').style.display = wechatDisplayCount < ALL_WECHAT.length ? 'block' : 'none';
}

function loadMoreWechat() {
    wechatDisplayCount += 15;
    renderWechat();
}

function isRecent(dateStr) {
    if (dateStr.includes('天前')) {
        const days = parseInt(dateStr);
        return days <= 7;
    }
    return false;
}

// ============ Private Jobs ============
let ALL_PRIVATE = [];
let privateDisplayCount = 20;
let privateFilter = '';

async function loadPrivate() {
    try {
        const resp = await fetch('/api/private');
        const data = await resp.json();
        ALL_PRIVATE = data.jobs;
        document.getElementById('statPrivate').textContent = data.total;
        document.getElementById('privateCount').textContent = data.total + '个';
        renderPrivate();
    } catch(e) {
        document.getElementById('privateFeed').innerHTML = '<div class="empty"><div class="icon">🏢</div><p>点击「实时更新」获取私营岗位</p></div>';
    }
}

function filterPrivate(cat) {
    privateFilter = cat;
    privateDisplayCount = 20;
    document.querySelectorAll('.pfilter-btn').forEach(b => {
        b.classList.toggle('active', b.dataset.cat === cat);
    });
    renderPrivate();
}

function renderPrivate() {
    const feed = document.getElementById('privateFeed');
    let filtered = ALL_PRIVATE;
    if (privateFilter) {
        filtered = ALL_PRIVATE.filter(j => j.category === privateFilter);
    }
    const page = filtered.slice(0, privateDisplayCount);

    if (!page.length) {
        feed.innerHTML = '<div class="empty"><div class="icon">🏢</div><p>暂无匹配的私营岗位</p></div>';
        document.getElementById('loadMorePrivate').style.display = 'none';
        return;
    }

    feed.innerHTML = page.map(j => {
        return '<div class="private-card" onclick="window.open(\'' + esc(j.link) + '\', \'_blank\')">' +
            '<div class="pc-top">' +
                '<div class="pc-title">' + esc(j.title) + '</div>' +
                (j.salary ? '<div class="pc-salary">' + esc(j.salary) + '</div>' : '') +
            '</div>' +
            (j.company ? '<div class="pc-company">' + esc(j.company) + '</div>' : '') +
            '<div class="pc-tags">' +
                '<span class="pc-tag source">' + esc(j.source) + '</span>' +
                '<span class="pc-tag cat">' + esc(j.category) + '</span>' +
                '<span class="pc-tag district">' + esc(j.district) + '</span>' +
            '</div>' +
            (j.summary ? '<div class="pc-summary">' + esc(j.summary) + '</div>' : '') +
        '</div>';
    }).join('');

    document.getElementById('loadMorePrivate').style.display = privateDisplayCount < filtered.length ? 'block' : 'none';
}

function loadMorePrivate() {
    privateDisplayCount += 20;
    renderPrivate();
}
</script>
</body>
</html>'''


# ============ 启动 ============
# Render等云平台通过环境变量 PORT 指定端口
PORT = int(os.environ.get('PORT', 5000))

# 导入预嵌入数据
try:
    from embedded_data import get_embedded_jobs, get_embedded_schedule, get_embedded_wechat, get_embedded_private
    HAS_EMBEDDED = True
except ImportError:
    HAS_EMBEDDED = False

def ensure_data_exists():
    """确保数据文件存在，如果爬虫失败则使用预嵌入数据"""
    if os.path.exists(JOBS_FILE) and os.path.getsize(JOBS_FILE) > 100:
        return  # 已有数据
    
    if not HAS_EMBEDDED:
        return  # 没有嵌入数据，尝试爬取
    
    print('使用预嵌入数据作为初始数据...')
    jobs = get_embedded_jobs()
    schedule = get_embedded_schedule()
    wechat = get_embedded_wechat()
    private = get_embedded_private()
    
    save_jobs(jobs)
    save_schedule(schedule)
    
    import json
    with open(WECHAT_FILE, 'w', encoding='utf-8') as f:
        json.dump(wechat, f, ensure_ascii=False, indent=2)
    with open(PRIVATE_FILE, 'w', encoding='utf-8') as f:
        json.dump(private, f, ensure_ascii=False, indent=2)
    
    log_crawl('系统', 'info', f'已加载预嵌入数据: {len(jobs)}岗位, {len(schedule)}时间节点, {len(wechat)}公众号, {len(private)}私营岗位')

ensure_data_exists()

# 首次启动时执行爬取（如果数据还是空的）
if not os.path.exists(JOBS_FILE) or os.path.getsize(JOBS_FILE) < 100:
    print('首次启动，执行数据爬取...')
    try:
        run_full_crawl()
    except Exception as e:
        print(f'爬取失败: {e}，使用预嵌入数据')
        ensure_data_exists()

if __name__ == '__main__':
    print('=' * 50)
    print('武汉英语岗位招聘聚合器 已启动！')
    print('请打开浏览器访问: http://localhost:' + str(PORT))
    print('=' * 50)
    app.run(host='0.0.0.0', port=PORT, debug=False)
