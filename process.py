#!/usr/bin/env python3
"""
简历处理自动化脚本
1. 读取邮箱"简历处理"文件夹邮件（按日期）
2. 下载简历PDF附件
3. 提取简历关键信息
4. 生成/追加Excel表格

使用方法:
  python3 process.py              # 拉取当天邮件
  python3 process.py 2026-03-27  # 拉取指定日期的邮件
  python3 process.py -3          # 拉取最近3天的邮件
"""

import os
import re
import warnings
import sys
from datetime import datetime, timedelta, date as date_class

# 解析命令行参数
def parse_date_arg():
    """解析日期参数"""
    if len(sys.argv) > 1:
        arg = sys.argv[1]
        # 格式: 2026-03-27
        if '-' in arg and len(arg) == 10:
            try:
                date = datetime.strptime(arg, '%Y-%m-%d').date()
                return date, date  # 开始日期=结束日期=指定日期
            except:
                pass
        # 格式: -3 (最近3天)
        if arg.startswith('-'):
            try:
                days = int(arg[1:])
                end_date = datetime.now().date()
                start_date = end_date - timedelta(days=days-1)
                return start_date, end_date
            except:
                pass
    # 默认：当天
    today = datetime.now().date()
    return today, today

start_date, end_date = parse_date_arg()

# 忽略 pdfplumber 的字体警告
warnings.filterwarnings("ignore", message=".*FontBBox.*")
warnings.filterwarnings("ignore", message=".*get FontBBox.*")
warnings.filterwarnings("ignore", category=DeprecationWarning)

def _env(key, default=None):
    v = os.environ.get(key)
    if v is None or v == "":
        return default
    return v


# 配置（可通过环境变量覆盖，见技能 SKILL.md）
RESUME_DIR = os.path.expanduser(_env("RESUME_DIR", "~/Downloads/resume"))
_excel_override = _env("RESUME_EXCEL_FILE")
EXCEL_FILE = (
    os.path.expanduser(_excel_override)
    if _excel_override
    else os.path.join(RESUME_DIR, "招聘台账.xlsx")
)

IMAP_HOST = _env("IMAP_HOST", "imap.exmail.qq.com")
IMAP_USER = _env("IMAP_USER", "")
IMAP_PASS = _env("IMAP_PASS", "")

_fc = _env("IMAP_FOLDER_CANDIDATES", "其他文件夹/简历处理,简历处理")
IMAP_FOLDER_CANDIDATES = [x.strip() for x in _fc.split(",") if x.strip()]

IMAP_FETCH_LIMIT = int(_env("IMAP_FETCH_LIMIT", "50"))

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_DEFAULT_SCHOOL_DB = os.path.join(_SCRIPT_DIR, "school.db")
KNOWLEDGE_GRAPH_DB = os.path.expanduser(
    _env("KNOWLEDGE_GRAPH_DB", _DEFAULT_SCHOOL_DB)
)

EXCEL_HEADERS = [
    "姓名",
    "性别",
    "年龄",
    "最高学历",
    "毕业院校",
    "院校综合排序",
    "办学层次",
    "校友会全国排名",
    "工作年限",
    "曾任职公司",
    "简历收取时间",
    "文件类型",
    "项目类型标签",
    "专业技能标签",
    "编程语言",
    "加分项",
    "是否约面",
]

# 从简历全文匹配的「专业技能」展示名（按列表顺序优先匹配，最多保留 MAX_SKILL_TAGS 个）
_SKILL_TAG_RULES = [
    (re.compile(r"spring\s*cloud", re.I), "Spring Cloud"),
    (re.compile(r"spring\s*boot", re.I), "Spring Boot"),
    (re.compile(r"spring\s*mvc", re.I), "Spring MVC"),
    (re.compile(r"\bspring\b", re.I), "Spring"),
    (re.compile(r"\bdubbo\b", re.I), "Dubbo"),
    (re.compile(r"zookeeper|zoo\s*keeper", re.I), "ZooKeeper"),
    (re.compile(r"mybatis[-\s]?plus|mybatis", re.I), "MyBatis"),
    (re.compile(r"mongodb|\bmongo\b", re.I), "MongoDB"),
    (re.compile(r"\bredis\b", re.I), "Redis"),
    (re.compile(r"rabbitmq|rabbit\s*mq", re.I), "RabbitMQ"),
    (re.compile(r"\bkafka\b", re.I), "Kafka"),
    (re.compile(r"rocketmq|rocket\s*mq", re.I), "RocketMQ"),
    (re.compile(r"\bmysql\b|mariadb", re.I), "MySQL"),
    (re.compile(r"\boracle\b", re.I), "Oracle"),
    (re.compile(r"postgresql|postgres", re.I), "PostgreSQL"),
    (re.compile(r"elasticsearch|elastic\s*search", re.I), "Elasticsearch"),
    (re.compile(r"\bnginx\b", re.I), "Nginx"),
    (re.compile(r"\bdocker\b", re.I), "Docker"),
    (re.compile(r"kubernetes|\bk8s\b", re.I), "Kubernetes"),
    (re.compile(r"\bnacos\b", re.I), "Nacos"),
    (re.compile(r"\bseata\b", re.I), "Seata"),
    (re.compile(r"sentinel", re.I), "Sentinel"),
    (re.compile(r"\bfeign\b", re.I), "Feign"),
    (re.compile(r"gateway", re.I), "Gateway"),
    (re.compile(r"\btomcat\b", re.I), "Tomcat"),
    (re.compile(r"\bmaven\b", re.I), "Maven"),
    (re.compile(r"\bgradle\b", re.I), "Gradle"),
    (re.compile(r"\bgit\b", re.I), "Git"),
    (re.compile(r"\blinux\b", re.I), "Linux"),
    (re.compile(r"\bhbase\b", re.I), "HBase"),
    (re.compile(r"\bhive\b", re.I), "Hive"),
    (re.compile(r"\bspark\b", re.I), "Spark"),
    (re.compile(r"\bflink\b", re.I), "Flink"),
    (re.compile(r"\betcd\b", re.I), "etcd"),
    (re.compile(r"\bconsul\b", re.I), "Consul"),
    (re.compile(r"\bgrpc\b", re.I), "gRPC"),
    (re.compile(r"\bnetty\b", re.I), "Netty"),
    (re.compile(r"\bshiro\b", re.I), "Shiro"),
    (re.compile(r"\bjwt\b|oauth", re.I), "JWT/OAuth"),
    (re.compile(r"xxl[-\s]?job", re.I), "XXL-Job"),
    (re.compile(r"\bcanal\b", re.I), "Canal"),
    (re.compile(r"\btidb\b", re.I), "TiDB"),
    (re.compile(r"clickhouse", re.I), "ClickHouse"),
    (re.compile(r"activemq|active\s*mq", re.I), "ActiveMQ"),
    (re.compile(r"zero\s*mq|zeromq", re.I), "ZeroMQ"),
]

_LANG_RULES = [
    (re.compile(r"\bjava\b", re.I), "Java"),
    (re.compile(r"c\+\+", re.I), "C++"),
    (re.compile(r"\bc\s*#\b", re.I), "C#"),
    (re.compile(r"\bpython\b", re.I), "Python"),
    (re.compile(r"\bjavascript\b", re.I), "JavaScript"),
    (re.compile(r"typescript", re.I), "TypeScript"),
    (re.compile(r"\bgolang\b|go\s*语言", re.I), "Go"),
    (re.compile(r"\brust\b", re.I), "Rust"),
    (re.compile(r"\bphp\b", re.I), "PHP"),
    (re.compile(r"\bruby\b", re.I), "Ruby"),
    (re.compile(r"\bswift\b", re.I), "Swift"),
    (re.compile(r"\bscala\b", re.I), "Scala"),
    (re.compile(r"\bkotlin\b", re.I), "Kotlin"),
    (re.compile(r"\bshell\b|\bbash\b", re.I), "Shell/Bash"),
    (re.compile(r"\bsql\b", re.I), "SQL"),
]

_BONUS_RULES = [
    (re.compile(r"英语四级|大学英语四级|cet[-\s]?4|cet4", re.I), "英语四级"),
    (re.compile(r"英语六级|大学英语六级|cet[-\s]?6|cet6", re.I), "英语六级"),
    (re.compile(r"专八|英语专业八级"), "英语专八"),
    (re.compile(r"托福|toefl|雅思|ielts|\bgre\b|\bgmat\b", re.I), "托福/雅思/GRE/GMAT"),
    (
        re.compile(
            r"职业\s*技能\s*证书|职业资格|软考|计算机等级|"
            r"PMP|思科|华为认证|阿里云|腾讯云|AWS|CKA|CKS|红帽|oracle\s*认证",
            re.I,
        ),
        "职业技能/认证",
    ),
    (re.compile(r"大数据|hadoop|数据\s*仓库|数仓|数据湖", re.I), "大数据"),
    (re.compile(r"spring\s*ai", re.I), "Spring AI"),
    (re.compile(r"langchain|lang\s*graph|llamaindex", re.I), "LangChain/LlamaIndex"),
    (
        re.compile(
            r"大模型|\bllm\b|向量数据库|\bRAG\b|提示工程|AIGC|"
            r"深度学习|机器学习|tensorflow|pytorch|openai",
            re.I,
        ),
        "AI/大模型相关",
    ),
]

MAX_SKILL_TAGS = 20

# 仅在「项目经历/项目经验」等区块内匹配；顺序优先，去重，最多 MAX_PROJECT_TYPE_TAGS 个
# 可按业务在列表中增删 (正则, 展示标签)
MAX_PROJECT_TYPE_TAGS = 20
_PROJECT_TYPE_TAG_RULES = [
    (re.compile(r"电商|电子商务平台|B2B|B2C|C2C|秒杀|订单中心|购物车"), "电商"),
    (re.compile(r"支付|清算|收银|聚合支付|第三方支付|钱包"), "支付/清结算"),
    (re.compile(r"风控|反欺诈|反洗钱|信贷审批|征信"), "风控/信贷"),
    (re.compile(r"供应链|仓储|\bWMS\b|\bTMS\b|物流跟踪", re.I), "供应链/物流"),
    (re.compile(r"\bCRM\b|客户关系|营销中台|会员体系", re.I), "CRM/营销"),
    (re.compile(r"\bOA\b|协同办公|审批流|工作流|\bBPM\b", re.I), "OA/协同"),
    (re.compile(r"数据中台|数据平台|\bBI\b|报表引擎|数据治理", re.I), "数据平台/BI"),
    (re.compile(r"物联网|\bIOT\b|设备接入|边缘计算", re.I), "物联网"),
    (
        re.compile(r"证券|期货|柜台|行情|撮合|交易系统|交易引擎|量化"),
        "金融交易/证券期货",
    ),
    (re.compile(r"音视频|直播|点播|\bRTC\b|即时通讯|\bIM\b", re.I), "音视频/IM"),
    (re.compile(r"推荐系统|搜索引擎|画像|标签体系"), "推荐/搜索"),
]

RESUME_ATTACHMENT_EXTS = (".pdf", ".doc", ".docx")


def apply_resume_tags_from_text(text, info):
    """根据全文提取专业技能标签（最多 MAX_SKILL_TAGS）、编程语言、加分项，写入 info。"""
    info["专业技能标签"] = ""
    info["编程语言"] = ""
    info["加分项"] = ""
    if not text or not text.strip():
        return

    found_skills = []
    seen_skill = set()
    for rx, label in _SKILL_TAG_RULES:
        if len(found_skills) >= MAX_SKILL_TAGS:
            break
        if rx.search(text):
            if label == "Spring" and seen_skill & {"Spring Boot", "Spring Cloud", "Spring MVC"}:
                continue
            if label not in seen_skill:
                seen_skill.add(label)
                found_skills.append(label)
    info["专业技能标签"] = "、".join(found_skills)

    langs = []
    seen_lang = set()
    for rx, label in _LANG_RULES:
        if rx.search(text):
            if label not in seen_lang:
                seen_lang.add(label)
                langs.append(label)
    info["编程语言"] = "、".join(langs)

    bonus = []
    seen_b = set()
    for rx, label in _BONUS_RULES:
        if rx.search(text):
            if label not in seen_b:
                seen_b.add(label)
                bonus.append(label)
    info["加分项"] = "、".join(bonus)


def attachment_looks_like_resume(filename):
    """是否与简历附件常见命名/后缀匹配（大小写不敏感）。"""
    if not filename:
        return False
    fn = filename.lower()
    if fn.endswith(RESUME_ATTACHMENT_EXTS):
        return True
    if any(k in filename for k in ("简历", "履历")):
        return True
    return any(k in fn for k in ("resume", "cv", "curriculum"))


# 院校解析：行内出现这些词时大幅降权（培训/课程等，避免误当毕业院校）
_SCHOOL_CONTEXT_NEGATIVE_SUBSTR = (
    "培训",
    "认证课程",
    "研修",
    "公开课",
    "辅导班",
    "教育机构",
    "课程顾问",
    "上课",
    "学时",
)

_SCHOOL_TOKEN_RE = re.compile(r"([^\s，。,；;\|]{4,45}(?:大学|学院|学校))")

_EDU_DEGREE_IN_LINE = {
    "博士": ("博士", "博士研究生"),
    "硕士": ("硕士", "研究生"),
    "本科": ("本科", "学士"),
    "大专": ("大专", "专科"),
    "高中": ("高中",),
    "中专": ("中专",),
    "初中": ("初中",),
}


def _strip_leading_degree_words(s):
    """去掉误贴在校名前的学历词（如「本科南京大学」）。"""
    if not s:
        return s
    prefixes = (
        "博士研究生",
        "研究生",
        "全日制",
        "统招",
        "学历",
        "博士",
        "硕士",
        "本科",
        "大专",
        "专科",
        "高中",
        "中专",
        "初中",
    )
    t = s
    while True:
        stripped = False
        for p in prefixes:
            if t.startswith(p):
                t = t[len(p) :].lstrip(" ，、")
                stripped = True
                break
        if not stripped:
            break
    return t

def _clean_school_name(s):
    if not s:
        return None
    s = re.sub(
        r"^\d{2,4}[\.\-]?\d{0,2}.*?[\~\-至]\d{2,4}[\.\-]?\d{0,2}[\s_\-~：:]*", "", s
    )
    s = re.sub(r"\s*\d{2,4}[\.\-]?\d{0,2}.*$", "", s)
    s = re.sub(r"\d{7,}.*$", "", s)
    s = re.sub(r"^[^\u4e00-\u9fff]+", "", s)
    s = re.sub(r"[^\u4e00-\u9fff]+$", "", s)
    s = s.strip()
    s = _strip_leading_degree_words(s)
    if s and len(s) >= 4 and not s[0].isdigit():
        return s
    return None


def _extract_education_block(text):
    """取第一个「教育*」标题到下一 major 章节之间的正文（多行）。"""
    headers = ("教育经历", "教育背景", "学习经历", "学业经历")
    first_idx = None
    h_len = 0
    for h in headers:
        idx = text.find(h)
        if idx == -1:
            continue
        if first_idx is None or idx < first_idx:
            first_idx = idx
            h_len = len(h)
    if first_idx is None:
        return None
    sub = text[first_idx + h_len :]
    sub = re.sub(r"^[：:\s\r\n]+", "", sub)
    end_markers = (
        "工作经历",
        "项目经历",
        "项目经验",
        "工作经验",
        "实习经历",
        "自我评价",
        "专业技能",
        "个人优势",
        "证书",
        "兴趣爱好",
        "求职意向",
        "任职经历",
        "职业经历",
        "社会活动",
    )
    end_pos = len(sub)
    for em in end_markers:
        p = sub.find(em)
        if p != -1 and p < end_pos:
            end_pos = p
    chunk = sub[:end_pos].strip()
    return chunk or None


def _extract_work_experience_block(text):
    """取第一个「工作/任职*」标题到下一章节之间的正文（多行）。"""
    headers = ("工作经历", "工作经验", "任职经历", "职业经历", "工作履历", "实习经历")
    first_idx = None
    h_len = 0
    for h in headers:
        idx = text.find(h)
        if idx == -1:
            continue
        if first_idx is None or idx < first_idx:
            first_idx = idx
            h_len = len(h)
    if first_idx is None:
        return None
    sub = text[first_idx + h_len :]
    sub = re.sub(r"^[：:\s\r\n]+", "", sub)
    end_markers = (
        "教育经历",
        "教育背景",
        "学习经历",
        "学业经历",
        "项目经历",
        "项目经验",
        "校园经历",
        "自我评价",
        "专业技能",
        "个人优势",
        "证书",
        "获奖",
        "兴趣爱好",
        "求职意向",
        "社会活动",
    )
    end_pos = len(sub)
    for em in end_markers:
        p = sub.find(em)
        if p != -1 and p < end_pos:
            end_pos = p
    chunk = sub[:end_pos].strip()
    return chunk or None


def _extract_project_block(text):
    """取第一个「项目*」标题到下一章节之间的正文（多行）。"""
    headers = ("项目经历", "项目经验", "核心项目", "主要项目")
    first_idx = None
    h_len = 0
    for h in headers:
        idx = text.find(h)
        if idx == -1:
            continue
        if first_idx is None or idx < first_idx:
            first_idx = idx
            h_len = len(h)
    if first_idx is None:
        return None
    sub = text[first_idx + h_len :]
    sub = re.sub(r"^[：:\s\r\n]+", "", sub)
    end_markers = (
        "教育经历",
        "教育背景",
        "学习经历",
        "学业经历",
        "工作经历",
        "工作经验",
        "任职经历",
        "职业经历",
        "工作履历",
        "实习经历",
        "校园经历",
        "自我评价",
        "专业技能",
        "个人优势",
        "证书",
        "获奖",
        "兴趣爱好",
        "求职意向",
        "社会活动",
    )
    end_pos = len(sub)
    for em in end_markers:
        p = sub.find(em)
        if p != -1 and p < end_pos:
            end_pos = p
    chunk = sub[:end_pos].strip()
    return chunk or None


def apply_project_type_tags_from_text(text, info):
    """仅在项目经历区块内匹配 _PROJECT_TYPE_TAG_RULES，写入 info「项目类型标签」。"""
    info["项目类型标签"] = ""
    if not text or not str(text).strip():
        return
    block = _extract_project_block(text) or ""
    if not block.strip():
        return
    found = []
    seen = set()
    for rx, label in _PROJECT_TYPE_TAG_RULES:
        if len(found) >= MAX_PROJECT_TYPE_TAGS:
            break
        if rx.search(block):
            if label not in seen:
                seen.add(label)
                found.append(label)
    info["项目类型标签"] = "、".join(found)


_COMPANY_SKIP = frozenset(
    {
        "本公司",
        "贵公司",
        "该公司",
        "此公司",
        "招聘单位",
        "用人单位",
        "原公司",
        "就职公司",
    }
)

# 含法人组织形式后缀的公司名（工作经历块内扫描）
_COMPANY_CORP_RE = re.compile(
    r"([\u4e00-\u9fff0-9A-Za-z（）()&][\u4e00-\u9fff0-9A-Za-z（）()&\-·]{0,38}?"
    r"(?:有限公司|股份有限公司|有限责任公司|科技有限公司|科技股份有限公司|"
    r"科技有限责任公司|信息技术有限公司|网络科技有限公司|软件有限公司|"
    r"集团股份有限公司|集团有限公司|控股集团|事务所))"
)

_COMPANY_LABEL_RE = re.compile(
    r"(?:工作单位|就职单位|任职单位|公司名称|单位名称|雇主|任职公司)[：:\s]+"
    r"([^\n|，。;；]{2,42})"
)


def extract_companies_from_resume_text(text):
    """从简历正文提取曾任职公司，去重后「、」连接。优先工作经历区块。"""
    if not text or not str(text).strip():
        return ""

    def _norm(name):
        n = name.strip()
        n = re.sub(r"^[：:\s·\-|]+", "", n)
        n = re.sub(r"\s+", "", n)
        if not (2 <= len(n) <= 42):
            return ""
        return n

    def _maybe_add(bucket, seen, raw):
        n = _norm(raw)
        if not n or n in seen or n in _COMPANY_SKIP:
            return
        if ("大学" in n or "学院" in n) and "公司" not in n and "有限" not in n:
            return
        seen.add(n)
        bucket.append(n)

    seen = set()
    out = []

    work = _extract_work_experience_block(text) or ""
    scan_bodies = [work] if work else []

    for body in scan_bodies:
        for m in _COMPANY_LABEL_RE.finditer(body):
            _maybe_add(out, seen, m.group(1))
        for line in body.splitlines():
            line = line.strip()
            if not line:
                continue
            for m in _COMPANY_CORP_RE.finditer(line):
                _maybe_add(out, seen, m.group(1))

    if not out:
        for m in _COMPANY_LABEL_RE.finditer(text):
            _maybe_add(out, seen, m.group(1))
        for line in text.splitlines():
            line = line.strip()
            if not line:
                continue
            for m in _COMPANY_CORP_RE.finditer(line):
                _maybe_add(out, seen, m.group(1))

    return "、".join(out)


def _score_school_line(line, school, highest_edu):
    if not line or not school:
        return -999
    score = 0
    if any(k in line for k in _SCHOOL_CONTEXT_NEGATIVE_SUBSTR):
        score -= 120
    if re.search(r"20\d{2}", line):
        score += 25
    if "毕业" in line or "就读于" in line or "就读" in line:
        score += 15
    if highest_edu and highest_edu in _EDU_DEGREE_IN_LINE:
        for kw in _EDU_DEGREE_IN_LINE[highest_edu]:
            if kw in line:
                score += 45
                break
    if "博士" in line:
        score += 15
    if "硕士" in line or "研究生" in line:
        score += 10
    ln = len(school)
    if 4 <= ln <= 22:
        score += 5
    return score


def _best_school_from_scored_lines(text_body, highest_edu, reject_below=-50):
    """在多行文本中找所有「xx大学/学院/学校」候选，按行上下文打分后取最优。"""
    if not text_body:
        return None
    candidates = []
    for line in text_body.splitlines():
        line_stripped = line.strip()
        if not line_stripped:
            continue
        line_ns = re.sub(r"\s", "", line_stripped)
        for m in _SCHOOL_TOKEN_RE.finditer(line_ns):
            sch = _clean_school_name(m.group(1).strip())
            if not sch:
                continue
            sc = _score_school_line(line_stripped, sch, highest_edu)
            candidates.append((sc, sch))
    if not candidates:
        return None
    candidates.sort(key=lambda x: (-x[0], -len(x[1])))
    top_sc, top_sch = candidates[0]
    if top_sc < reject_below:
        return None
    return top_sch


def _max_score_for_school_in_body(text_body, school, highest_edu):
    """在正文各行中找包含该校名的行，返回最高上下文分。"""
    if not text_body or not school:
        return -999
    school_ns = re.sub(r"\s", "", school)
    best = -999
    for line in text_body.splitlines():
        ls = line.strip()
        if not ls:
            continue
        if school_ns in re.sub(r"\s", "", ls):
            best = max(best, _score_school_line(ls, school, highest_edu))
    return best


def extract_resume_info_from_pdf(filepath):
    """从PDF提取详细信息（支持OCR）"""
    import pdfplumber

    info = {
        "姓名": "",
        "性别": "",
        "年龄": "",
        "最高学历": "",
        "毕业院校": "",
        "工作年限": "",
        "曾任职公司": "",
        "项目类型标签": "",
        "专业技能标签": "",
        "编程语言": "",
        "加分项": "",
        "是否约面": "",
    }

    # 用 pdfplumber 提取文字
    text = ""
    image_count = 0
    page_count = 0
    try:
        with pdfplumber.open(filepath) as pdf:
            page_count = len(pdf.pages)
            for page in pdf.pages:
                if hasattr(page, 'images'):
                    image_count += len(page.images)
                text += page.extract_text() or ""
    except Exception as e:
        print(f"  PDF读取失败: {e}")
        apply_resume_tags_from_text("", info)
        apply_project_type_tags_from_text("", info)
        return info

    if not text:
        apply_resume_tags_from_text("", info)
        apply_project_type_tags_from_text("", info)
        return info
    
    # 判断文件类型：没有图片 + 中文字符比例足够 = 文字版
    chinese_chars = [c for c in text if '\u4e00' <= c <= '\u9fff']
    chinese_ratio = len(chinese_chars) / len(text) if text else 0
    
    # 文字版标准：没有图片 且 中文字符比例 > 30%
    is_text_based = image_count == 0 and len(text) > 0 and chinese_ratio > 0.30
    info["文件类型"] = "文字版" if is_text_based else "扫描件"
    
    try:
        name_patterns = [
            r'姓\s*名[：:]\s*(\S{2,5})',
            r'姓名[：:]\s*(\S{2,5})',
        ]
        for pattern in name_patterns:
            name_match = re.search(pattern, text)
            if name_match:
                name = name_match.group(1).strip()
                if name and len(name) >= 2:
                    info["姓名"] = name
                    break

        # 提取性别
        if "男" in text:
            info["性别"] = "男"
        elif "女" in text:
            info["性别"] = "女"

        # 提取年龄（优化：支持多种格式）
        age_patterns = [
            r'(\d{1,2})岁',
            r'年龄[：:]\s*(\d{1,2})',
            r'(\d{2})周岁',
            r'(\d{2})/',  # 如 28/30
        ]
        for pattern in age_patterns:
            age_match = re.search(pattern, text)
            if age_match:
                age_val = age_match.group(1)
                # 合理年龄范围判断
                if 18 <= int(age_val) <= 65:
                    info["年龄"] = age_val + "岁"
                    break

        # 提取学历（优化：更精确的匹配，考虑上下文）
        edu_keywords = ["博士", "硕士", "本科", "大专", "高中", "中专", "初中"]
        # 先尝试找"最高学历"字段
        edu_field_match = re.search(r'最高学历[：:]\s*(博士|硕士|本科|大专|高中|中专|初中)', text)
        if edu_field_match:
            info["最高学历"] = edu_field_match.group(1)
        else:
            # 从全文匹配学历关键词
            for edu in edu_keywords:
                if edu in text:
                    info["最高学历"] = edu
                    break

        # 提取毕业院校：收紧显式字段（须以大学/学院/学校结尾）；「学历：」仅在与学历词相邻后再取校名；
        # 教育经历块内多候选打分，必要时覆盖弱正则命中；全文兜底同样打分。
        text_no_space = re.sub(r'(?<=[^\s])\s(?=[^\s])', '', text)

        school_patterns_tight = [
            r'毕业院校[：:\s]*([^\s，。,\n]{2,40}(?:大学|学院|学校))',
            r'毕业于\s*([^\s，。,\n]{2,40}(?:大学|学院|学校))',
            r'学校[：:\s]*([^\s，。,\n]{2,40}(?:大学|学院|学校))',
            r'学历[：:\s]*(?:博士|硕士|本科|大专|高中|中专|初中|专科)[\s，,、]{0,8}([^\s，。,\n]{2,40}(?:大学|学院|学校))',
            r'教育背景[：:\s\n]*([^\s，。,\n]{2,40}(?:大学|学院|学校))',
            r'教育经历[：:\s\n]*([^\s，。,\n]{2,40}(?:大学|学院|学校))',
        ]

        for pattern in school_patterns_tight:
            school_match = re.search(pattern, text_no_space)
            if school_match:
                school = _clean_school_name(school_match.group(1).strip())
                if school:
                    info["毕业院校"] = school
                    break

        if not info["毕业院校"]:
            for pattern in school_patterns_tight:
                school_match = re.search(pattern, text)
                if school_match:
                    school = _clean_school_name(
                        re.sub(r'\s', '', school_match.group(1).strip())
                    )
                    if school:
                        info["毕业院校"] = school
                        break

        highest = info["最高学历"]
        edu_block = _extract_education_block(text) or ""
        block_best = _best_school_from_scored_lines(
            edu_block, highest, reject_below=-999
        )
        if block_best:
            block_sc = _max_score_for_school_in_body(edu_block, block_best, highest)
            if not info["毕业院校"]:
                info["毕业院校"] = block_best
            else:
                cur_sc = _max_score_for_school_in_body(text, info["毕业院校"], highest)
                if block_sc > cur_sc + 12:
                    info["毕业院校"] = block_best

        if not info["毕业院校"]:
            fallback = _best_school_from_scored_lines(
                text, highest, reject_below=-50
            )
            if fallback:
                info["毕业院校"] = fallback

    except Exception as e:
        print(f"  解析PDF失败: {e}")

    if text.strip():
        info["曾任职公司"] = extract_companies_from_resume_text(text)
    else:
        info["曾任职公司"] = ""

    apply_resume_tags_from_text(text, info)
    apply_project_type_tags_from_text(text, info)
    return info

def ocr_pdf(filepath):
    """使用 tesseract OCR 从图片版 PDF 提取文本"""
    import subprocess
    import os
    import tempfile

    try:
        # 尝试使用 pdfimages 将 PDF 转为图片，或者用 pdftoppm
        # 检查是否有 poppler
        result = subprocess.run(['which', 'pdftoppm'], capture_output=True, text=True)

        if result.returncode == 0:
            # 使用 pdftoppm 转为图片
            with tempfile.TemporaryDirectory() as tmpdir:
                # 转为 png 图片
                subprocess.run([
                    'pdftoppm', '-png', '-r', '300', filepath,
                    os.path.join(tmpdir, 'page')
                ], capture_output=True)

                # 对每张图片进行 OCR
                text_parts = []
                for i in sorted(os.listdir(tmpdir)):
                    if i.endswith('.png'):
                        img_path = os.path.join(tmpdir, i)
                        # 使用 tesseract OCR，优先中文
                        result = subprocess.run([
                            'tesseract', img_path, 'stdout',
                            '-l', 'chi_sim+eng', '--psm', '6'
                        ], capture_output=True, text=True)
                        if result.stdout:
                            text_parts.append(result.stdout)

                return '\n'.join(text_parts)
        else:
            # 没有 poppler，尝试直接用 tesseract（如果有 PDF 页面图片）
            result = subprocess.run([
                'tesseract', filepath, 'stdout',
                '-l', 'chi_sim+eng', '--psm', '6'
            ], capture_output=True, text=True)
            return result.stdout if result.stdout else ""

    except Exception as e:
        print(f"  OCR失败: {e}")
        return ""

def extract_from_filename(filename):
    """从文件名提取信息"""
    info = {}

    # 姓名
    name_match = re.search(r'】(.+?)_', filename)
    if name_match:
        info["姓名"] = name_match.group(1)
    else:
        name_match = re.search(r'^(.+?)_', filename)
        if name_match:
            info["姓名"] = name_match.group(1)

    # 工作年限
    years_match = re.search(r'_(\d+)年', filename)
    if years_match:
        info["工作年限"] = years_match.group(1) + "年"

    return info


def query_school_info(school_name):
    """从本地知识图谱 SQLite 查询学校信息。"""
    if not school_name:
        return {"院校综合排序": "未知", "办学层次": "未知", "校友会全国排名": "未知"}

    import sqlite3

    db_path = KNOWLEDGE_GRAPH_DB

    try:
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()

        cursor.execute(
            """
            SELECT name, 综合排序, 办学层次, 校友会全国排名
            FROM universities
            WHERE name = ?
        """,
            (school_name,),
        )
        result = cursor.fetchone()

        if not result:
            cursor.execute(
                """
                SELECT name, 综合排序, 办学层次, 校友会全国排名
                FROM universities
                WHERE name LIKE ?
                LIMIT 1
            """,
                (f"%{school_name}%",),
            )
            result = cursor.fetchone()

        conn.close()

        if result:
            return {
                "院校综合排序": str(result[1]) if result[1] else "未知",
                "办学层次": result[2] if result[2] else "未知",
                "校友会全国排名": str(result[3]) if result[3] else "未知",
            }
    except Exception as e:
        print(f"  查询学校信息失败: {e}")

    return {"院校综合排序": "未知", "办学层次": "未知", "校友会全国排名": "未知"}


def process_resumes():
    """主处理函数"""
    from imap_tools import MailBox, AND

    # 确保目录存在
    os.makedirs(RESUME_DIR, exist_ok=True)

    output = []

    with MailBox(IMAP_HOST).login(IMAP_USER, IMAP_PASS) as mailbox:
        # 定位简历处理文件夹
        target_folder = None
        for fname in IMAP_FOLDER_CANDIDATES:
            try:
                mailbox.folder.set(fname)
                target_folder = fname
                print(f"使用文件夹: {fname}")
                break
            except Exception as e:
                print(f"  无法打开文件夹 {fname!r}: {e}")
                continue

        if not target_folder:
            print("配置的文件夹均无法打开，改用 INBOX。请对照下方列表修正 IMAP_FOLDER_CANDIDATES。")
            try:
                all_folders = mailbox.folder.list()
                print("服务器上的文件夹名称（复制整行到环境变量，多个用英文逗号分隔）:")
                for fi in all_folders:
                    print(f"    {fi.name}")
            except Exception as e:
                print(f"  (列出文件夹失败: {e})")
            target_folder = "INBOX"
            mailbox.folder.set("INBOX")
            print("使用文件夹: INBOX")

        # 获取邮件（按日期范围）
        date_str = f"{start_date} 至 {end_date}" if start_date != end_date else str(start_date)
        print(f"拉取日期: {date_str}")
        
        # 拉取未读邮件，无需日期过滤（未读邮件不会重复）
        # 只在指定了日期参数时才按日期过滤
        is_date_specified = len(sys.argv) > 1 and sys.argv[1][0].isdigit()
        
        if is_date_specified:
            all_msgs = list(mailbox.fetch(AND(seen=False), limit=IMAP_FETCH_LIMIT, reverse=True))
            filtered_msgs = []
            for msg in all_msgs:
                if msg.date:
                    msg_date = msg.date.date()
                    if start_date <= msg_date <= end_date:
                        filtered_msgs.append(msg)
        else:
            # 未指定日期，拉取所有未读邮件
            filtered_msgs = list(mailbox.fetch(AND(seen=False), limit=IMAP_FETCH_LIMIT, reverse=True))

        print(
            f"本文件夹内未读邮件 {len(filtered_msgs)} 封（上限 {IMAP_FETCH_LIMIT}，"
            f"仅统计当前文件夹 {target_folder!r}）"
        )
        if len(filtered_msgs) == 0:
            print(
                "提示：网页上显示的「未读」常是全局未读；若此处为 0，说明当前 IMAP 文件夹里没有未读，"
                "请确认邮件是否在「其他文件夹/简历处理」或调整 IMAP_FOLDER_CANDIDATES。"
            )

        for msg in filtered_msgs:
            subj = (getattr(msg, "subject", None) or "").replace("\r", " ").replace("\n", " ")[:80]
            if not msg.attachments:
                print(f"  跳过(无附件): {subj}")
                continue

            att_names = [a.filename for a in msg.attachments if a.filename]
            resume_atts = [a for a in msg.attachments if attachment_looks_like_resume(a.filename)]
            if not resume_atts:
                print(f"  跳过(无简历类附件 .pdf/.doc/.docx 或文件名含简历等): {subj}")
                if att_names:
                    print(f"    附件列表: {', '.join(att_names[:12])}{' ...' if len(att_names) > 12 else ''}")
                continue

            for att in resume_atts:
                if not att.filename:
                    continue

                print(f"处理: {att.filename}")

                # 保存附件
                filepath = os.path.join(RESUME_DIR, att.filename)
                with open(filepath, 'wb') as f:
                    f.write(att.payload)

                lower = att.filename.lower()
                if lower.endswith(".pdf"):
                    pdf_info = extract_resume_info_from_pdf(filepath)
                    info = pdf_info
                else:
                    info = {
                        "姓名": "",
                        "性别": "",
                        "年龄": "",
                        "最高学历": "",
                        "毕业院校": "",
                        "工作年限": "",
                        "曾任职公司": "",
                        "项目类型标签": "",
                        "专业技能标签": "",
                        "编程语言": "",
                        "加分项": "",
                        "是否约面": "",
                        "文件类型": "Word" if lower.endswith((".doc", ".docx")) else "非PDF",
                    }

                # 用文件名信息填充空值
                filename_info = extract_from_filename(att.filename)
                for k, v in filename_info.items():
                    if v and not info.get(k):
                        info[k] = v

                # 从知识库查询学校信息
                school_name = info.get("毕业院校", "")
                if school_name:
                    school_info = query_school_info(school_name)
                    info.update(school_info)
                else:
                    info["院校综合排序"] = "未知"
                    info["办学层次"] = "未知"
                    info["校友会全国排名"] = "未知"

                # 添加简历收取时间（datetime，写入 Excel 为日期时间类型）
                dt = None
                if msg.date:
                    dt = msg.date
                elif getattr(msg, "datetime", None):
                    dt = msg.datetime
                if dt is not None:
                    if isinstance(dt, datetime):
                        info["简历收取时间"] = (
                            dt.replace(tzinfo=None) if dt.tzinfo else dt
                        )
                    elif isinstance(dt, date_class):
                        info["简历收取时间"] = datetime(
                            dt.year, dt.month, dt.day
                        )
                info.setdefault("是否约面", "")

                output.append(info)
                print(f"  -> {info.get('姓名')}")
                
                # 处理完后标记为已读（避免重复处理）
                try:
                    if msg.uid:
                        # 使用底层IMAP命令设置已读标志
                        mailbox.client.uid('STORE', msg.uid, '+FLAGS', r'\Seen')
                except Exception as e:
                    pass

    return output


def _excel_numeric_ranking(value):
    """
    将「院校综合排序」「校友会全国排名」转为 Excel 数字（int/float）；
    无法解析或为「未知」时返回 None，对应单元格留空。
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value
    s = str(value).strip()
    if not s or s in ("未知", "-", "/", "—"):
        return None
    try:
        x = float(s.replace(",", "").replace("，", ""))
        return int(x) if x == int(x) else x
    except ValueError:
        pass
    for pat in (
        r"第\s*(\d+)\s*名",
        r"第\s*(\d+)\s*位",
        r"排名[：:\s]+(\d+)",
        r"全国\s*第\s*(\d+)",
    ):
        m = re.search(pat, s)
        if m:
            return int(m.group(1))
    return None


def _excel_datetime_value(value):
    """
    简历收取时间写入 Excel：转为 naive datetime；无法解析则 None（空单元格）。
    兼容历史数据中字符串格式。
    """
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None) if value.tzinfo else value
    if isinstance(value, date_class):
        return datetime(value.year, value.month, value.day)
    s = str(value).strip()
    if not s:
        return None
    for fmt, n in (
        ("%Y-%m-%d %H:%M:%S", 19),
        ("%Y-%m-%d %H:%M", 16),
        ("%Y-%m-%d", 10),
    ):
        try:
            return datetime.strptime(s[:n], fmt)
        except ValueError:
            continue
    return None


def append_to_excel(data):
    """追加数据到Excel"""
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, Alignment

    headers = EXCEL_HEADERS
    _numeric_headers = frozenset(("院校综合排序", "校友会全国排名"))

    # 如果文件已存在则追加，否则创建新文件
    if os.path.exists(EXCEL_FILE):
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        # 检查表头是否存在，不存在则添加
        existing_headers = [cell.value for cell in ws[1]]
        while existing_headers and existing_headers[-1] is None:
            existing_headers.pop()
        if not existing_headers or existing_headers[0] is None:
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center')
        else:
            # 在「工作年限」后插入「曾任职公司」列，避免旧台账已有数据整体错位
            if (
                "工作年限" in existing_headers
                and "曾任职公司" not in existing_headers
            ):
                try:
                    wi = existing_headers.index("工作年限")
                    ws.insert_cols(wi + 2, 1)
                except ValueError:
                    pass
                existing_headers = [cell.value for cell in ws[1]]
                while existing_headers and existing_headers[-1] is None:
                    existing_headers.pop()

            # 在「文件类型」后插入「项目类型标签」列
            if (
                "文件类型" in existing_headers
                and "项目类型标签" not in existing_headers
            ):
                try:
                    fi = existing_headers.index("文件类型")
                    ws.insert_cols(fi + 2, 1)
                except ValueError:
                    pass
                existing_headers = [cell.value for cell in ws[1]]
                while existing_headers and existing_headers[-1] is None:
                    existing_headers.pop()

            # 旧台账缺少新列时，在第 1 行补齐表头（如专业技能标签、编程语言、加分项）
            for col, header in enumerate(headers, 1):
                c = ws.cell(row=1, column=col)
                if c.value != header:
                    c.value = header
                    c.font = Font(bold=True)
                    c.alignment = Alignment(horizontal='center')
        start_row = ws.max_row + 1
        print(f"追加数据到Excel，现有时{start_row-1}行")
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "招聘台账"
        # 写入表头
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center')
        start_row = 2
        print(f"创建新Excel文件")

    # 写入数据
    for row_idx, resume in enumerate(data, start_row):
        for col, header in enumerate(headers, 1):
            value = resume.get(header, "")
            if header == "简历收取时间":
                value = _excel_datetime_value(value)
            elif header in _numeric_headers:
                value = _excel_numeric_ranking(value)
            cell = ws.cell(row=row_idx, column=col, value=value)
            if header == "简历收取时间" and isinstance(value, datetime):
                cell.number_format = "yyyy-mm-dd hh:mm"

    # 自动调整列宽（毕业院校列更宽）
    for col in ws.columns:
        column = col[0].column_letter
        max_length = 0
        for cell in col:
            try:
                if cell.value and len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        # 毕业院校(E列)更宽；曾任职公司(J列)中等宽度
        if column == "E":
            ws.column_dimensions[column].width = max(25, min(max_length + 4, 80))
        elif column == "J":
            ws.column_dimensions[column].width = max(22, min(max_length + 4, 65))
        elif column == "M":
            ws.column_dimensions[column].width = max(18, min(max_length + 4, 55))
        else:
            ws.column_dimensions[column].width = max(15, min(max_length + 4, 40))

    wb.save(EXCEL_FILE)
    print(f"已保存 {len(data)} 条数据到Excel: {EXCEL_FILE}")

if __name__ == "__main__":
    print("=" * 50)
    print("简历自动化处理")
    print("=" * 50)

    if not IMAP_USER or not IMAP_PASS:
        print(
            "错误: 请设置环境变量 IMAP_USER 与 IMAP_PASS（可选 IMAP_HOST、"
            "RESUME_DIR 等）。说明见技能 resume-automation 的 SKILL.md。"
        )
        sys.exit(1)

    # 处理简历
    resumes = process_resumes()

    print(f"\n共处理 {len(resumes)} 份简历")

    if resumes:
        # 追加到Excel
        append_to_excel(resumes)
        print(f"\n完成! Excel: {EXCEL_FILE}")

        # 输出摘要
        for r in resumes:
            print(f"  - {r.get('姓名')}")
    else:
        print("\n未找到简历")
