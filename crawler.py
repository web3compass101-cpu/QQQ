# -*- coding: utf-8 -*-
"""
独立爬虫脚本 - 供GitHub Actions定时运行
爬取完成后自动更新embedded_data.py
"""
import json
import os
import re
import time
import traceback
from datetime import datetime

import requests
from bs4 import BeautifulSoup
import xlrd

# ============ 配置 ============
DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'data')
os.makedirs(DATA_DIR, exist_ok=True)

DISTRICTS = ['蔡甸', '洪山', '江汉', '江岸', '武昌', '汉阳', '青山', '东西湖',
             '江夏', '黄陂', '新洲', '汉南', '光谷', '经开', '硚口', '东湖']

QUERIES_WECHAT = [
    '武汉 英语 教师 招聘 2026',
    '武汉 英语 翻译 招聘 2026',
    '武汉 外语 招聘 2026',
    '武汉 教育局 教师 招聘 英语',
    '武汉 区 社会招聘 教师 英语 2026',
]

QUERIES_PRIVATE = [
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

XLS_URL = 'https://www.wuhan.gov.cn/zwgk/xxgk/rsxx/gwyzl/202602/P020260202599443453573.xls'

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
}


def log(msg):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")


def crawl_xls_jobs():
    """爬取政府XLS岗位数据"""
    log("开始爬取政府XLS岗位数据...")
    jobs = []
    try:
        resp = requests.get(XLS_URL, headers=HEADERS, timeout=30)
        tmp = os.path.join(DATA_DIR, 'temp.xls')
        with open(tmp, 'wb') as f:
            f.write(resp.content)
        wb = xlrd.open_workbook(tmp)
        sheet = wb.sheet_by_index(0)
        header_row = 2
        headers = []
        for c in range(sheet.ncols):
            headers.append(str(sheet.cell_value(header_row, c)).replace('\n', '').strip())
        for r in range(header_row + 1, sheet.nrows):
            row = {}
            for c in range(sheet.ncols):
                val = sheet.cell_value(r, c)
                if isinstance(val, float) and val == int(val):
                    val = int(val)
                row[headers[c] if c < len(headers) else f'col_{c}'] = str(val).strip()
            if row.get('岗位名称', ''):
                jobs.append(row)
        os.remove(tmp)
        log(f"XLS解析完成: {len(jobs)}条")
    except Exception as e:
        log(f"XLS爬取失败: {e}")
        traceback.print_exc()
    return jobs


def filter_english(jobs):
    """筛选英语岗位"""
    result = []
    for j in jobs:
        title = j.get('岗位名称', '')
        major = j.get('专业要求', '')
        note = j.get('备注', '')
        cert = j.get('执业资格、技术资格、技术等级', '')
        combined = (title + major + note + cert).lower()
        if not any(k in combined for k in ['英语', 'english', '外语', '翻译', '国际传播', '国际交流', '外事', '雅思', 'ielts', '专八', 'tem-8', '口译', '笔译']):
            continue
        unit = j.get('招聘单位', '')
        if '大学' in unit and '中学' not in unit and '小学' not in unit and '附属' not in unit:
            continue
        result.append({
            'id': len(result) + 1,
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
    return result


def crawl_wechat():
    """爬取搜狗微信文章"""
    log("开始爬取搜狗微信...")
    articles = []
    for q in QUERIES_WECHAT:
        try:
            url = f'https://weixin.sogou.com/weixin?type=2&query={q}'
            resp = requests.get(url, headers=HEADERS, timeout=15)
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
                account = ''
                account_tag = item.find('div', class_='s-p')
                if account_tag:
                    at = account_tag.get_text(strip=True)
                    m = re.search(r'来源[：:]\s*(\S+)', at)
                    account = m.group(1).strip() if m else at[:20]
                date_match = re.search(r'(\d{4}-\d{1,2}-\d{1,2}|\d{4}年\d{1,2}月\d{1,2}日|\d+天前)', summary)
                date = date_match.group(1) if date_match else ''
                district = '武汉市'
                for d in DISTRICTS:
                    if d in title or d in summary:
                        district = d
                        break
                combined = (title + summary).lower()
                if not any(k in combined for k in ['英语', '外语', '翻译', 'english', 'ielts', '专八']):
                    continue
                article = {
                    'title': title, 'summary': summary[:300], 'account': account,
                    'date': date, 'district': district, 'link': link,
                    'crawl_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                }
                if not any(a['title'] == title for a in articles):
                    articles.append(article)
            time.sleep(1)
        except Exception as e:
            log(f"微信搜索失败 '{q}': {e}")
    log(f"微信爬取完成: {len(articles)}条")
    return articles


def crawl_private():
    """爬取私营岗位"""
    log("开始爬取私营岗位...")
    all_jobs = []
    for q in QUERIES_PRIVATE:
        try:
            url = f'https://www.sogou.com/web?query={q}'
            resp = requests.get(url, headers=HEADERS, timeout=15)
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
                source = '其他'
                if 'zhipin.com' in link or 'BOSS直聘' in title:
                    source = 'BOSS直聘'
                elif 'liepin.com' in link or '猎聘' in title:
                    source = '猎聘'
                elif '51job.com' in link or '前程无忧' in title:
                    source = '前程无忧'
                elif 'zhaopin.com' in link or '智联招聘' in title:
                    source = '智联招聘'
                salary = ''
                sal_match = re.search(r'(\d+[kK]?[-~]\d*[kK]?/?(?:月|天|年)|[\d.]+万?/年|\d+元)', summary)
                if sal_match:
                    salary = sal_match.group(1)
                company = ''
                comp_match = re.search(r'([\u4e00-\u9fff]+(?:公司|集团|学校|教育|科技|贸易|文化|传媒|培训|咨询|商务|中心))', summary)
                if comp_match:
                    company = comp_match.group(1)
                district = '武汉'
                for d in DISTRICTS:
                    if d in title or d in summary:
                        district = d
                        break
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
                    'title': title, 'company': company, 'salary': salary,
                    'district': district, 'category': category, 'source': source,
                    'summary': summary[:200], 'link': link,
                    'crawl_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                }
                if not any(j['title'] == title for j in all_jobs):
                    all_jobs.append(job)
            time.sleep(0.5)
        except Exception as e:
            log(f"私营搜索失败 '{q}': {e}")
    log(f"私营岗位爬取完成: {len(all_jobs)}个")
    return all_jobs


def get_known_schedule():
    """已知公告日期"""
    return [
        {'type': '报名时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月3日-2月10日', 'detail': '2月3日8:00至2月10日17:00'},
        {'type': '资格初审', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月3日-2月11日', 'detail': '登录武汉市人事考试院官网查询'},
        {'type': '缴费时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月3日-2月12日', 'detail': '2月3日8:00至2月12日17:00'},
        {'type': '加分申请', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月12日17:00前', 'detail': '向相应审核单位提出申请'},
        {'type': '改报岗位', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '2月14日12:00前', 'detail': '岗位取消后改报其他岗位'},
        {'type': '准考证打印', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '3月24日-3月28日', 'detail': 'A类/专业知识测试'},
        {'type': '准考证打印', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '3月24日-3月29日', 'detail': 'B/C/D/E类'},
        {'type': '笔试时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '3月28日（周六）', 'detail': 'A类 + 专业知识测试'},
        {'type': '笔试时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '3月29日（周日）', 'detail': 'B/C/D/E类'},
        {'type': '成绩查询', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '笔试阅卷结束后', 'detail': '登录武汉市人事考试院官网查询'},
        {'type': '资格复审', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '笔试成绩公布后', 'detail': '由招聘单位及主管部门通知'},
        {'type': '面试时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '4月-5月', 'detail': '具体以面试公告为准'},
        {'type': '体检时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '5月-6月', 'detail': '参照公务员录用体检标准'},
        {'type': '公示时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '6月-7月', 'detail': '公示期5个工作日'},
        {'type': '录用时间', 'source': '武汉市2026年度事业单位公开招聘公告', 'date_range': '7月-8月', 'detail': '收到通知后一个月内到岗'},
    ]


def generate_embedded_data(jobs, schedule, wechat, private):
    """生成embedded_data.py"""
    jobs_str = json.dumps(jobs, ensure_ascii=False)
    schedule_str = json.dumps(schedule, ensure_ascii=False)
    wechat_str = json.dumps(wechat, ensure_ascii=False)
    private_str = json.dumps(private, ensure_ascii=False)

    lines = [
        '# -*- coding: utf-8 -*-',
        f'"""自动更新于 {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}"""',
        'import json',
        '',
        f'_JOBS_STR = {repr(jobs_str)}',
        f'_SCHEDULE_STR = {repr(schedule_str)}',
        f'_WECHAT_STR = {repr(wechat_str)}',
        f'_PRIVATE_STR = {repr(private_str)}',
        '',
        'def get_embedded_jobs(): return json.loads(_JOBS_STR)',
        'def get_embedded_schedule(): return json.loads(_SCHEDULE_STR)',
        'def get_embedded_wechat(): return json.loads(_WECHAT_STR)',
        'def get_embedded_private(): return json.loads(_PRIVATE_STR)',
    ]

    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'embedded_data.py')
    with open(path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    log(f"embedded_data.py 已更新: {len(jobs)}岗位, {len(schedule)}时间, {len(wechat)}公众号, {len(private)}私营")


def main():
    log("=" * 50)
    log("开始定时爬取任务")
    log("=" * 50)

    # 1. 政府岗位
    all_jobs_raw = crawl_xls_jobs()
    jobs = filter_english(all_jobs_raw) if all_jobs_raw else []
    log(f"英语岗位: {len(jobs)}个")

    # 2. 时间表
    schedule = get_known_schedule()

    # 3. 公众号
    wechat = crawl_wechat()

    # 4. 私营岗位
    private = crawl_private()

    # 5. 生成embedded_data.py
    generate_embedded_data(jobs, schedule, wechat, private)

    # 6. 保存原始数据
    with open(os.path.join(DATA_DIR, 'jobs.json'), 'w', encoding='utf-8') as f:
        json.dump(jobs, f, ensure_ascii=False, indent=2)
    with open(os.path.join(DATA_DIR, 'schedule.json'), 'w', encoding='utf-8') as f:
        json.dump(schedule, f, ensure_ascii=False, indent=2)
    with open(os.path.join(DATA_DIR, 'wechat_articles.json'), 'w', encoding='utf-8') as f:
        json.dump(wechat, f, ensure_ascii=False, indent=2)
    with open(os.path.join(DATA_DIR, 'private_jobs.json'), 'w', encoding='utf-8') as f:
        json.dump(private, f, ensure_ascii=False, indent=2)

    log("=" * 50)
    log(f"爬取完成！共 {len(jobs)}岗位 + {len(wechat)}公众号 + {len(private)}私营岗")
    log("=" * 50)


if __name__ == '__main__':
    main()
