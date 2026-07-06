#!/usr/bin/env python3
"""
EB1A 证据链术语提取器 v6
核心理念：术语 = 完整的专有名称，不从句子中间截取

设计原则：
1. 从句子边界提取，而非从句子内部截取
2. 强特征分类：组织名、奖项名、项目名、媒体名、地址
3. 频率确认：2次+直接收录；1次按特征强度判断
4. 泛化描述排除："公司优秀项目"、"公司知名工程师"等不收录
"""

import json
import os
import re
import sys
from pathlib import Path
from docx import Document
from collections import Counter, defaultdict

CATEGORIES = [
    '公司/组织名称',
    '活动大赛与奖项',
    '著作/文件/课题名称',
    '媒体报道',
    '地址',
    '不常见术语'
]

os.environ['PYTHONIOENCODING'] = 'utf-8'
sys.stdout.reconfigure(encoding='utf-8')

# ============ 强特征词标记 ============

ORG_MARKERS = {
    '有限公司', '股份有限公司', '有限责任公司',
    '研究院', '研究所', '设计院', '规划院', '建筑事务所',
    '大学', '学院', '学校',
    '医院', '卫生中心', '医疗中心',
    '协会', '联盟', '委员会', '分会',
    '中心', '实验室', '工作室', '代表处', '联络处',
    '局', '部', '厅', '署', '委员会',
    '科学院', '工程院', '社会科学院',
}

AWARD_MARKERS = {
    '一等奖', '二等奖', '三等奖', '优秀奖', '金奖', '银奖', '铜奖', '特等奖', '提名奖',
    '大赛', '竞赛', '评选', '评审', '排名',
    '荣誉称号', '荣誉证书', '获奖项目',
}

PROJECT_MARKERS = {
    '项目', '工程', '课题', '园区', '基地', '设施',
    '总体规划', '概念规划', '控制性详细规划', '修建性详细规划',
    '城市设计', '景观设计', '建筑设计', '室内设计', '幕墙设计',
    '规划方案', '设计方案', '施工图', '效果图',
}

MEDIA_MARKERS = {
    '网', '新闻', '日报', '晚报', '晨报', '周报', '月刊', '期刊',
    '杂志', '出版社', '新闻社', '电视台', '广播台',
    '融媒体', '新媒体', '自媒体',
}

ADDR_MARKERS = {
    '路', '街', '大道', '巷', '弄', '号', '幢', '栋', '楼', '层', '室',
    '省', '市', '区', '县',
}

# ============ 泛化描述（不收录） ============
GENERIC_EXCLUDE = {
    '公司优秀项目', '公司知名工程', '公司知名工程师',
    '单位官网', '优秀项目', '知名项目', '重点项目',
    '著名项目', '重大项目', '大型项目',
    '工程中心', '技术中心', '研发中心'  # 太短太泛
}

GENERIC_PREFIXES = {
    '本', '该', '此', '这', '那',
    '甲方', '乙方', '用人单位', '劳动者',
    '本合同', '本协议', '本条款', '本项目', '本工程',
    '上述', '以下', '包括但不限于',
}

# ============ 句子切分 ============

def split_into_sentences(text):
    """按标点/符号切分为独立句子"""
    # 按句号、逗号、分号、回车、顿号切分
    sentences = re.split(r'[，。；\n\r、，；：？！""''（）【】《》——…·]+', text)
    result = []
    for s in sentences:
        s = s.strip()
        if s and len(s) >= 2:
            result.append(s)
    return result

def is_generic_phrase(text):
    """判断是否为泛化描述"""
    t = text.strip()
    for g in GENERIC_EXCLUDE:
        if g in t:
            return True
    for p in GENERIC_PREFIXES:
        if t.startswith(p):
            return True
    return False

def extract_organizations(sentence):
    """从句子中提取组织名称"""
    results = []

    # 模式1：城市前缀 + 含ORG_MARKER的名称
    pattern1 = re.compile(r'(?:上海|北京|深圳|广州|杭州|南京|武汉|成都|重庆|西安|苏州|天津|青岛|长沙|郑州|昆明|沈阳|济南|大连|哈尔滨|长春|福州|厦门|南昌|合肥|贵阳|南宁|太原|兰州|乌鲁木齐|呼和浩特|拉萨|银川|海口|三亚|浙江|江苏|广东|四川|湖北|湖南|山东|河南|河北|安徽|陕西)[一-龥]{1,20}(?:有限公司|股份有限公司|有限责任公司|研究院|研究所|设计院|规划院|大学|学院|医院|中心|协会|联盟|委员会)')
    for m in pattern1.finditer(sentence):
        term = m.group()
        if not is_generic_phrase(term) and len(term) >= 4:
            results.append(term)

    # 模式2：中国/中华前缀 + 组织名
    pattern2 = re.compile(r'(?:中国|中华)[一-龥]{0,15}(?:科学院|工程院|社会科学院|农业大学|医科大学|工业大学|商业大学|师范大学|大学|学院|研究院|研究所|协会|学会|委员会|联盟|促进会|联合会|商会|基金会)')
    for m in pattern2.finditer(sentence):
        term = m.group()
        if not is_generic_phrase(term) and len(term) >= 4:
            results.append(term)

    # 模式3：直接以ORG_MARKER结尾的独立词组（从句子开头匹配）
    pattern3 = re.compile(r'[一-龥]{3,30}(?:有限公司|股份有限公司|有限责任公司|研究院|研究所|设计院|规划院|建筑事务所|工作室|中心|实验室|大学|学院|医院)')
    for m in pattern3.finditer(sentence):
        term = m.group()
        if not is_generic_phrase(term) and len(term) >= 4:
            results.append(term)

    return results

def extract_awards(sentence):
    """从句子中提取奖项名称"""
    results = []

    # 完整奖项名：年份 + 级别 + 奖种 + 等级
    patterns = [
        # 2021年度全国优秀城市规划设计一等奖
        re.compile(r'(202[0-9]|201[0-9])年度(?:全国|国际|省|市|区)?[一-龥]{0,10}(?:优秀|最佳|杰出)[一-龥]{0,10}(?:规划设计|建筑设计|景观设计|城市设计|建筑|项目|工程)(?:一等奖|二等奖|三等奖|优秀奖|金奖|银奖|铜奖|特等奖)'),
        # 全国优秀城市规划设计一等奖
        re.compile(r'(?:全国|国际|亚洲|欧洲|美洲|全球|世界|市级|省级|部级|国家级)[一-龥]{0,8}(?:优秀|杰出|著名|领先|一流)?[一-龥]{0,10}(?:规划设计|建筑设计|景观设计|城市设计|建筑|地产|项目|工程)(?:一等奖|二等奖|三等奖|优秀奖|金奖|银奖|铜奖|特等奖)'),
        # 短奖项名（需完整）
        re.compile(r'[一-龥]{2,8}(?:奖|大赛|竞赛|评选|评审)(?:[一二三]等奖)?'),
        re.compile(r'[一-龥]*(?:金|银|铜|一|二|三)[等奖]'),
    ]

    for p in patterns:
        for m in p.finditer(sentence):
            term = m.group()
            if not is_generic_phrase(term) and len(term) >= 4:
                results.append(term)

    return results

def extract_projects(sentence):
    """从句子中提取项目/课题名称"""
    results = []

    patterns = [
        # 具体项目名：项目/工程/规划名称
        re.compile(r'[一-龥]{2,20}(?:项目|工程|园区|基地|设施|大夏|大厦|广场|中心|会所|商业|住宅|办公|综合体)'),
        # 规划名称
        re.compile(r'[一-龥]{2,15}(?:总体|概念|控制性|修建性|分区|单元)[一-龥]{0,10}规划'),
        re.compile(r'[一-龥]{2,15}(?:城市设计|景观设计|建筑设计|室内设计|幕墙设计)'),
        re.compile(r'[一-龥]{2,20}(?:规划方案|设计方案|研究报告)'),
    ]

    for p in patterns:
        for m in p.finditer(sentence):
            term = m.group()
            # 排除泛化描述
            if not is_generic_phrase(term) and len(term) >= 6:
                # 排除太短的
                if len(term) <= 40:
                    results.append(term)

    return results

def extract_media(sentence):
    """从句子中提取媒体报道名称"""
    results = []

    pattern = re.compile(r'[一-龥]{2,15}(?:网|新闻|日报|晚报|晨报|周报|月刊|期刊|杂志|出版社|新闻社|电视台|广播台|融媒体|新媒体)')
    for m in pattern.finditer(sentence):
        term = m.group()
        if not is_generic_phrase(term) and len(term) >= 4:
            results.append(term)

    return results

def extract_addresses(sentence):
    """从句子中提取地址"""
    results = []

    pattern = re.compile(r'(?:上海市|北京市|深圳市|广州市|杭州市|南京市|成都市|武汉市|重庆市|西安市|苏州市)[一-龥]{2,15}(?:路|街|大道|巷|弄|号|幢|栋)')
    for m in pattern.finditer(sentence):
        term = m.group()
        if len(term) >= 6:
            results.append(term)

    return results

def classify_sentence(sentence):
    """将句子作为整体分类，返回术语列表"""
    terms = []
    terms += extract_organizations(sentence)
    terms += extract_awards(sentence)
    terms += extract_projects(sentence)
    terms += extract_media(sentence)
    terms += extract_addresses(sentence)
    return terms

def dedupe_terms(terms):
    """去重合并（归一化比较）"""
    result = []
    for term in terms:
        norm = term.strip().replace(' ', '')
        is_dup = False
        for i, existing in enumerate(result):
            exist_norm = existing.strip().replace(' ', '')
            # 相同或一个是另一个的前缀
            if norm == exist_norm or norm.startswith(exist_norm) or exist_norm.startswith(norm):
                if len(term) > len(existing):
                    result[i] = term
                is_dup = True
                break
        if not is_dup:
            result.append(term)
    return result

def extract_text_from_docx(path):
    """提取 docx 全文"""
    try:
        doc = Document(path)
        parts = []
        for para in doc.paragraphs:
            if para.text.strip():
                parts.append(para.text.strip())
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        parts.append(cell.text.strip())
        return '\n'.join(parts)
    except Exception as e:
        print(f"    [跳过] {path.name}: {e}")
        return ""

def scan_folder(folder):
    folder = Path(folder)
    docx_files = list(folder.rglob("*.docx"))
    print(f"找到 {len(docx_files)} 个 docx 文件\n")

    term_freq = Counter()  # term -> count
    term_cats = {}          # term -> category

    for fp in docx_files:
        print(f"  Reading: {fp.name}")
        text = extract_text_from_docx(fp)
        sentences = split_into_sentences(text)

        for sent in sentences:
            terms = classify_sentence(sent)
            deduped = dedupe_terms(terms)
            for term in deduped:
                term_freq[term] += 1
                if term not in term_cats:
                    # 简单分类
                    if any(m in term for m in ORG_MARKERS):
                        term_cats[term] = '公司/组织名称'
                    elif any(m in term for m in AWARD_MARKERS):
                        term_cats[term] = '活动大赛与奖项'
                    elif any(m in term for m in PROJECT_MARKERS):
                        term_cats[term] = '著作/文件/课题名称'
                    elif any(m in term for m in MEDIA_MARKERS):
                        term_cats[term] = '媒体报道'
                    elif any(m in term for m in ADDR_MARKERS):
                        term_cats[term] = '地址'
                    else:
                        term_cats[term] = '其他'

    print(f"\n提取到候选词: {len(term_freq)} 个")

    # 分类决策
    confirmed = defaultdict(list)
    rare = []

    for term, freq in term_freq.items():
        cat = term_cats.get(term, '其他')
        if freq >= 2:
            confirmed[cat].append(term)
        else:
            # 单次出现但属于强特征类别 → 收录
            if cat in ('公司/组织名称', '活动大赛与奖项', '地址'):
                if len(term) >= 6:  # 确保长度足够
                    confirmed[cat].append(term)
                else:
                    rare.append((term, freq, cat))
            elif cat == '著作/文件/课题名称' and len(term) >= 8:
                confirmed[cat].append(term)
            elif cat == '媒体报道' and len(term) >= 4:
                confirmed[cat].append(term)
            else:
                rare.append((term, freq, cat))

    # 排序+去重
    for cat in confirmed:
        confirmed[cat] = sorted(set(confirmed[cat]))

    return confirmed, rare

def main():
    folder = r"D:\WORK\客户信息\熊志远\熊志远 EB1A证据链\CN版\Exhibit 1 在享有盛誉的组织中担任领导或关键职务"
    output_dir = r"D:\WORK\客户信息\熊志远"

    print(f"扫描文件夹: {folder}\n")
    confirmed, rare = scan_folder(folder)

    terms_output = {cat: [] for cat in CATEGORIES}
    for cat, items in confirmed.items():
        if cat in terms_output:
            terms_output[cat] = items
    terms_output['不常见术语'] = [t for t, f, c in rare]

    json_path = os.path.join(output_dir, "Exhibit1术语_v6.json")
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(terms_output, f, ensure_ascii=False, indent=2)

    confirmed_total = sum(len(v) for v in confirmed.values())

    print(f"\n===== 提取结果 =====")
    print(f"确认收录: {confirmed_total} 条")
    for cat in CATEGORIES:
        count = len(terms_output[cat])
        if count > 0:
            print(f"  {cat}: {count} 条")
    print(f"待复审（不常见术语）: {len(rare)} 条")
    print(f"\n术语表已保存: {json_path}")

if __name__ == '__main__':
    main()