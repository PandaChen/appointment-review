#!/usr/bin/env python3
"""
广东省任命及纪委审查信息爬虫
按日期/日期区间/月份抓取多网站公开信息，输出Excel
"""

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
import re
import time
import os
import sys
from typing import Optional, Tuple, List, Dict
from urllib.parse import urljoin, urlparse

# ============================================================
# 关键字配置
# ============================================================
RENAME_KEYWORDS = [
    "任命", "任免", "任职", "免职", "聘用", "解聘",
    "挂职", "试用", "转正", "晋升", "调任", "兼任",
    "辞去", "辞职", "退休", "离任", "当选", "选举",
]
REVIEW_KEYWORDS = [
    "纪律审查", "监察调查", "双开", "开除党籍", "开除公职",
    "留党察看", "严重违纪", "违法", "涉嫌", "处分", "问责",
    "移送", "逮捕", "审查起诉", "违纪违法", "违纪被查",
]
EXCLUDE_KEYWORDS = [
    "招标", "采购", "公告", "公示", "更正", "说明",
    "培训", "会议", "通知", "活动", "比赛", "招聘",
    "结果", "名单", "名单公示", "遴选", "调剂",
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml",
    "Accept-Language": "zh-CN,zh;q=0.9",
}


# ============================================================
# 日期解析
# ============================================================
def parse_date_input(date_input: str):
    date_input = date_input.strip()
    if '-' in date_input and len(date_input) == 17:
        start = datetime.strptime(date_input[:8], "%Y%m%d")
        end = datetime.strptime(date_input[9:], "%Y%m%d")
    elif len(date_input) == 6:
        y, m = int(date_input[:4]), int(date_input[4:6])
        start = datetime(y, m, 1)
        end = datetime(y if m < 12 else y + 1, m + 1 if m < 12 else 1, 1) - timedelta(days=1)
    elif len(date_input) == 8:
        start = end = datetime.strptime(date_input, "%Y%m%d")
    else:
        raise ValueError(f"无法识别的日期格式: {date_input}")
    return start, end


def in_date_range(date_str: str, start: datetime, end: datetime) -> bool:
    """判断日期字符串是否在范围内"""
    if not date_str:
        return True  # 无日期默认通过
    for fmt in ["%Y-%m-%d", "%Y/%m/%d", "%Y%m%d", "%Y年%m月%d日"]:
        try:
            dt = datetime.strptime(date_str.strip(), fmt)
            return start <= dt <= end
        except ValueError:
            continue
    return True  # 无法解析日期默认通过


def match_article_type(title: str) -> str:
    title_l = title.lower()
    for kw in REVIEW_KEYWORDS:
        if kw in title_l:
            return "纪律审查/监察调查"
    for kw in RENAME_KEYWORDS:
        if kw in title_l:
            return "人事任命/任免"
    return "其他"


def is_relevant(title: str) -> bool:
    t = title.lower()
    for kw in EXCLUDE_KEYWORDS:
        if kw in t:
            return False
    return any(kw in t for kw in RENAME_KEYWORDS + REVIEW_KEYWORDS)


# ============================================================
# HTTP 工具
# ============================================================
def safe_get(url: str, timeout=15) -> Tuple[Optional[str], str]:
    try:
        r = requests.get(url, headers=HEADERS, timeout=timeout, allow_redirects=True)
        r.encoding = r.apparent_encoding or 'utf-8'
        return r.text if r.status_code == 200 else None, f"HTTP {r.status_code}"
    except Exception as e:
        return None, str(e)[:60]


# ============================================================
# URL 解析
# ============================================================
def resolve_url(href: str, base: str = "") -> str:
    if not href:
        return ""
    if href.startswith('http'):
        return href
    if href.startswith('//'):
        return 'https:' + href
    if base and href.startswith('/'):
        p = urlparse(base)
        return f"{p.scheme}://{p.netloc}{href}"
    if base:
        return urljoin(base, href)
    return ""


# ============================================================
# 列表页解析
# ============================================================
def parse_list_page(html: str, base_url: str = "") -> List[Dict]:
    """解析列表页，返回文章条目列表"""
    soup = BeautifulSoup(html, 'html.parser')
    results = []

    # 收集所有候选链接
    seen = set()
    for a in soup.find_all('a', href=True):
        title = a.get_text(strip=True)
        if len(title) < 6:
            continue
        href = resolve_url(a.get('href', ''), base_url)
        if not href:
            continue
        if href in seen:
            continue
        # 从周围文本提取日期
        date_str = extract_date_near(a)
        results.append({'title': title, 'url': href, 'date': date_str})
        seen.add(href)
        if len(results) > 100:
            break

    return results


def extract_date_near(el) -> str:
    """从元素附近提取日期"""
    for scope in [el.parent, el.find_parent()]:
        if not scope:
            continue
        text = scope.get_text()
        m = re.search(r'(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?)', text)
        if m:
            return m.group(1).replace('年', '-').replace('月', '-').replace('日', '').replace('/', '-')
    return ""


# ============================================================
# 详情页人名提取
# ============================================================
def extract_names(html: str, title: str, art_type: str = "") -> list[str]:
    """从网页内容中提取人名"""
    if not html:
        return []
    soup = BeautifulSoup(html, 'html.parser')
    text = soup.get_text()

    SURNAMES = frozenset({
        '张','王','李','刘','陈','杨','黄','赵','吴','周','徐','孙','马','朱','胡','郭','何',
        '高','林','罗','郑','梁','谢','宋','唐','许','韩','邓','冯','曹','彭','曾','肖','田',
        '董','袁','潘','于','蒋','蔡','余','杜','叶','程','苏','魏','吕','丁','任','沈','姚',
        '卢','姜','崔','钟','谭','陆','汪','范','金','石','廖','贾','夏','韦','傅','段','雷',
        '钱','汤','尹','黎','易','常','武','乔','贺','赖','龚','文','庞','樊','兰','殷','施',
        '陶','洪','翟','安','顾'
    })

    names = set()

    def add_name(n: str) -> None:
        if len(n) < 2 or len(n) > 4:
            return
        if n[0] not in SURNAMES:
            return
        junk = {
            '人民政府','委员会','办公室','宣传部','组织部','纪委','监委','纪检','监察','审计',
            '机关','党委','党组','支部','工委','人社','人社厅','财政','卫生','公安','检察',
            '法院','司法','法制','办公厅','研究室','巡视组','督导组','党中央','国务院',
            '省委','市委','区委','县政府','市政府','省政府','被查','被开','涉嫌','违法',
            '违纪','审查','调查','监察','问责','处分','决定','通报','公告','公示','通知',
            '简历','任职','中央','地方','各级','林业','安局','安县','常委','田头',
        }
        for j in junk:
            if n.startswith(j) or j in n:
                return
        names.add(n)

    # 标题提取
    for m in re.finditer(r'([' + ''.join(SURNAMES) + r'][一-龥]?)(?:接受|被|严重违纪|严重违法|被开除|开除|逮捕|公诉|移送)(?!\w)', title):
        add_name(m.group(1))
    for m in re.finditer(r'([' + ''.join(SURNAMES) + r'][一-龥]{0,2})(?:同志|委员|书记|主任|部长|厅长|局长|处长|行长|主席)', title):
        add_name(m.group(1))

    # 表格提取
    for table in soup.find_all('table'):
        for td in table.find_all(['td', 'th']):
            td_text = td.get_text(strip=True)
            if 2 <= len(td_text) <= 6:
                add_name(td_text)

    # 正文提取
    for m in re.finditer(r'([' + ''.join(SURNAMES) + r'][一-龥]{0,2})(?:同志|委员|书记|主任|部长|厅长|局长|处长|行长|主席)', text):
        add_name(m.group(1))
    for m in re.finditer(r'([' + ''.join(SURNAMES) + r'][一-龥]{0,2})(?:涉嫌)', text):
        add_name(m.group(1))
    for m in re.finditer(r'([' + ''.join(SURNAMES) + r'][一-龥]{0,2})(?:接受纪律审查|接受监察调查|接受调查)', text):
        add_name(m.group(1))
    for m in re.finditer(r'([' + ''.join(SURNAMES) + r'][一-龥]{0,2})(?:被开除|严重违纪|严重违法|违纪违法|双开)', text):
        add_name(m.group(1))

    # 截断后缀碎片
    result = []
    for n in names:
        original = n
        for suffix in ['涉嫌','接受','被开','严重','开除','违法','违纪','调查','审查','移送']:
            if n.endswith(suffix):
                n = n[:-len(suffix)]
                break
        if len(n) >= 2:
            add_name(n)
        else:
            add_name(original)

    return list(names)[:6]


# ============================================================
# 单个网站爬取
# ============================================================
def crawl_site(name: str, url: str, start: datetime, end: datetime) -> Tuple[List[Dict], str]:
    print(f"  正在爬取: {name} ...")
    html, err = safe_get(url)
    if not html:
        return [], f"获取失败: {err}"

    items = parse_list_page(html, url)
    if not items:
        return [], "列表页解析失败或无链接"

    results = []
    matched_count = 0
    for item in items:
        title = item['title']
        art_date = item['date']

        if not is_relevant(title):
            continue
        matched_count += 1

        if not in_date_range(art_date, start, end):
            continue

        art_type = match_article_type(title)
        detail_html, _ = safe_get(item['url'])
        names = extract_names(detail_html or '', title, art_type) if detail_html else []

        for name_val in (names if names else ['（见原文）']):
            results.append({
                '姓名': name_val,
                '变更内容': art_type,
                '来源': title,
                '来源网址': item['url'],
            })
        time.sleep(0.3)

    if results:
        return results, f"成功({matched_count}条匹配)"
    elif matched_count > 0:
        return [], f"日期不符({matched_count}条匹配但不在时间范围)"
    else:
        return [], "无符合条件记录"


# ============================================================
# Excel 输出
# ============================================================
def make_excel(results: List[Dict], date_display: str, start: datetime, end: datetime,
               crawl_log: List[Dict], output_path: str):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---- Sheet1: 数据 ----
    ws = wb.create_sheet("公开信息")
    cols = ['序号', '姓名', '变更内容', '来源', '来源网址']
    for ci, h in enumerate(cols, 1):
        c = ws.cell(1, ci, h)
        c.font = Font(name='微软雅黑', bold=True, color='FFFFFF', size=11)
        c.fill = PatternFill('solid', fgColor='2E75B6')
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )

    for ri, r in enumerate(results, 2):
        row_data = [ri - 1, r['姓名'], r['变更内容'], r['来源'], r['来源网址']]
        for ci, v in enumerate(row_data, 1):
            c = ws.cell(ri, ci, v)
            c.font = Font(name='微软雅黑', size=10)
            c.alignment = Alignment(horizontal='center' if ci == 1 else 'left', vertical='center', wrap_text=True)
            c.border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )

    # 调整列宽
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 22
    ws.column_dimensions['D'].width = 50
    ws.column_dimensions['E'].width = 60

    # ---- Sheet2: 采集说明 ----
    ws2 = wb.create_sheet("采集说明")
    # 标题
    c = ws2.cell(1, 1, f"广东省任命及纪委审查信息采集说明")
    c.font = Font(name='微软雅黑', bold=True, size=13, color='FFFFFF')
    c.fill = PatternFill('solid', fgColor='1F4E79')
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws2.merge_cells('A1:D1')
    ws2.row_dimensions[1].height = 30

    # 副标题
    date_range = f"{start.strftime('%Y-%m-%d')} 至 {end.strftime('%Y-%m-%d')}（{date_display}）"
    c2 = ws2.cell(2, 1, f"采集时间范围：{date_range}")
    c2.font = Font(name='微软雅黑', size=10, italic=True)
    c2.alignment = Alignment(horizontal='left', vertical='center')
    ws2.merge_cells('A2:D2')

    # 表头
    log_cols = ['网站名称', '分类', '爬取状态', '备注']
    for ci, h in enumerate(log_cols, 1):
        c = ws2.cell(3, ci, h)
        c.font = Font(name='微软雅黑', bold=True, color='FFFFFF', size=11)
        c.fill = PatternFill('solid', fgColor='4472C4')
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )

    # 数据行
    for ri, log in enumerate(crawl_log, 4):
        status_color = {'成功': 'C6EFCE', '未找到匹配记录': 'FFEB9C', '获取失败': 'FFC7CE'}.get(log['status'], 'FFFFFF')
        for ci, v in enumerate([log['name'], log['category'], log['status'], log.get('note', '')], 1):
            c = ws2.cell(ri, ci, v)
            c.font = Font(name='微软雅黑', size=10)
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c.border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )
            if ci == 3:
                c.fill = PatternFill('solid', fgColor=status_color)

    ws2.column_dimensions['A'].width = 30
    ws2.column_dimensions['B'].width = 15
    ws2.column_dimensions['C'].width = 18
    ws2.column_dimensions['D'].width = 40

    wb.save(output_path)
    print(f"\n✅ Excel 已保存: {output_path}")


# ============================================================
# 主程序入口
# ============================================================
def main(date_input: str):
    print(f"\n{'='*60}")
    print(f"广东省任命及纪委审查信息采集程序")
    print(f"{'='*60}\n")

    # 解析日期
    start, end = parse_date_input(date_input)
    date_display = date_input
    print(f"采集范围：{start.strftime('%Y-%m-%d')} ~ {end.strftime('%Y-%m-%d')}")
    print()

    # 网站列表 (名称, 分类, URL)
    WEBSITES = [
        # 全国媒体
        ("中央纪委国家监委网站", "全国媒体", "https://www.ccdi.gov.cn/scdcn/zggb/zjsc/"),
        ("人民日报", "全国媒体", "http://paper.people.com.cn/rmrb/pc/layout/"),

        # 省媒体 - 省政府/人大/政协
        ("广东省人民政府-人事任免", "省级-政府", "https://www.gd.gov.cn/zwgk/rsxx/index.html"),
        ("广东省人大-人事任免", "省级-人大", "https://www.gdpc.gov.cn/gdrdw/rdlz/rsrm/"),
        ("广东省政协-人事任免", "省级-政协", "https://www.gdszx.gov.cn/tzgg/rsxx/"),
        ("南方网", "省级-媒体", "https://news.southcn.com/node_af367dbc73"),
        ("南粤清风-违纪审查", "省级-纪委", "https://www.gdjct.gd.gov.cn/zjsc/"),
        ("南粤清风-处分通报", "省级-纪委", "https://www.gdjct.gd.gov.cn/djzwcf/"),
        ("省人社厅-人事任免", "省级-人社", "https://hrss.gd.gov.cn/zwgk/rsrm/"),

        # 地市纪委
        ("广州市纪委监委", "地市-广州", "https://www.gzjjjc.gov.cn/ljgzw/scdc/jlscjcdc/index.html"),
        ("深圳市纪委监委", "地市-深圳", "http://www.ljsz.gov.cn/scdc/zjsc/index.html"),
        ("珠海市纪委监委", "地市-珠海", "http://www.zhjj.gov.cn/xxgk/scdc/zjsc/"),
        ("汕头市纪委监委", "地市-汕头", "https://jw.shantou.gov.cn/cl/1/170/248"),
        ("佛山市纪委监委", "地市-佛山", "http://fsjjjc.foshan.gov.cn/xxgk2/scdc/scdc/index.html"),
        ("韶关市纪委监委", "地市-韶关", "https://www.sglz.gov.cn/xxgk/scdc/zjsc/"),
        ("河源市纪委监委", "地市-河源", "https://www.hywlqf.gov.cn/list/scdc"),
        ("梅州市纪委监委", "地市-梅州", "https://jw.meizhou.gov.cn/scdc/scdc1/index.htm"),
        ("惠州市纪委监委", "地市-惠州", "http://hzsjwjw.gov.cn/pages/cms/hzjw/html/artList.html?cataId=c9117a0e55a44c2d805bdeb5d2c97512"),
        ("汕尾市纪委监委", "地市-汕尾", "http://www.swjjjc.gov.cn/swjjjc/scdc2/list2.shtml"),
        ("东莞市纪委监委", "地市-东莞", "https://dgjj.dg.gov.cn/dgjj/newscdc/list.shtml"),
        ("中山市纪委监委", "地市-中山", "http://www.zsjjjc.gov.cn/news/index/lists/id/76.html"),
        ("江门市纪委监委", "地市-江门", "http://jmlz.jiangmen.cn/yasd/zjsc/"),
        ("阳江市纪委监委", "地市-阳江", "https://www.yjlz.gov.cn/xxgk/yangjiang/scdc/jlscjcdc/"),
        ("湛江市纪委监委", "地市-湛江", "https://www.ljzj.gov.cn/plus/list.php?tid=89"),
        ("茂名市纪委监委", "地市-茂名", "http://mmlz.maoming.gov.cn/scdc/scdc/zh-cn/index.html?orgId=1321813127284699138"),
        ("肇庆市纪委监委", "地市-肇庆", "https://www.zqqf.gov.cn/gzdt/scdc/scjg/"),
        ("清远市纪委监委", "地市-清远", "http://www.qyjj.gov.cn/listnew.thtml?cid=10940"),
        ("潮州市纪委监委", "地市-潮州", "https://www.cyqf.gov.cn/newslist.asp?groupid=46"),
        ("揭阳市纪委监委", "地市-揭阳", "http://www.jyqfw.gov.cn/index/index/list/CID/107.html"),
        ("云浮市纪委监委", "地市-云浮", "https://www.sdqf.gov.cn/Category_516/Index.aspx"),

        # 地市人事任免
        ("广州市政府-人事任免", "地市-广州-政府", "https://www.gz.gov.cn/zwgk/rsgz/index.html"),
        ("深圳市政府-人事任免", "地市-深圳-政府", "https://www.sz.gov.cn/cn/xxgk/zfxxgj/rsxx/rsrm/"),
        ("珠海市政府-人事任免", "地市-珠海-政府", "https://www.zhuhai.gov.cn/zw/rsxx/rsrm/"),
        ("汕头市政府-人事任免", "地市-汕头-政府", "https://www.shantou.gov.cn/cnst/rsxx/rsrm/index.html"),
        ("佛山市政府-人事任免", "地市-佛山-政府", "https://www.foshan.gov.cn/zwgk/rsxx/gbrm/"),
        ("韶关市政府-人事任免", "地市-韶关-政府", "https://www.sg.gov.cn/zw/rsgz/rsrm/index.html"),
        ("河源市政府-人事任免", "地市-河源-政府", "http://www.heyuan.gov.cn/zwgk/rsxx/"),
        ("梅州市政府-人事任免", "地市-梅州-政府", "https://www.meizhou.gov.cn/zwgk/zfjg/srlzyhshbzj/ztzl/rsrm/"),
        ("惠州市政府-人事任免", "地市-惠州-政府", "https://www.huizhou.gov.cn/zwgk/rsxx/rsrm/"),
        ("汕尾市政府-人事任免", "地市-汕尾-政府", "https://www.shanwei.gov.cn/shanwei/zwgk/jcxx/rsxx/"),
        ("东莞市政府-人事任免", "地市-东莞-政府", "https://dg.gov.cn/gkmlpt/index#705"),
        ("中山市政府-人事任免", "地市-中山-政府", "https://www.zs.gov.cn/zwgk/rsxx/rsrm/"),
        ("江门市政府-人事任免", "地市-江门-政府", "https://www.jiangmen.gov.cn/newzwgk/rsxx/rsrm/"),
        ("阳江市政府-人事任免", "地市-阳江-政府", "http://www.yangjiang.gov.cn/yj/zwgk/rsxx/rsrm/index.html"),
        ("茂名市政府-人事任免", "地市-茂名-政府", "http://www.maoming.gov.cn/zwgk/rsxx/rsrm/index.html"),
        ("肇庆市政府-人事任免", "地市-肇庆-政府", "https://www.zhaoqing.gov.cn/xxgk/rsgz/rsrm/"),
        ("清远市政府-人事任免", "地市-清远-政府", "https://www.gdqy.gov.cn/gdqy/newxxgk/rsxx/rsrm/"),
        ("潮州市政府-人事任免", "地市-潮州-政府", "https://www.chaozhou.gov.cn/zwgk/rsxx/rsrm/index.html"),
        ("揭阳市政府-人事任免", "地市-揭阳-政府", "http://www.jieyang.gov.cn/zwgk/jcxxgk/rsxx/rsrm/"),
        ("云浮市政府-人事任免", "地市-云浮-政府", "https://www.yunfu.gov.cn/zwgk/rsxx/rsrm/"),
    ]

    all_results = []
    crawl_log = []

    for name, category, url in WEBSITES:
        try:
            results, status = crawl_site(name, url, start, end)
            all_results.extend(results)
            crawl_log.append({'name': name, 'category': category, 'status': status, 'url': url})
            print(f"  → {name}: {status}（{len(results)}条）")
            time.sleep(0.5)
        except Exception as e:
            crawl_log.append({'name': name, 'category': category, 'status': f'异常: {str(e)[:30]}', 'url': url})
            print(f"  → {name}: 异常: {e}")

    print(f"\n共采集到 {len(all_results)} 条记录（去重前）")

    # 生成输出文件名
    date_str = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_filename = f"广东省任命及纪委审查公开信息-({date_display}).xlsx"
    output_path = os.path.join(os.getcwd(), output_filename)

    make_excel(all_results, date_display, start, end, crawl_log, output_path)

    print(f"\n总计：{len(all_results)} 条记录")
    return output_path


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python scraper.py <日期>")
        print("  示例: python scraper.py 20260331")
        print("  示例: python scraper.py 20260322-20260331")
        print("  示例: python scraper.py 202603")
        sys.exit(1)
    main(sys.argv[1])
