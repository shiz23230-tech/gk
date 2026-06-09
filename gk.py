import html
import csv
import io
import pandas as pd
import socket
import sys
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse
import urllib.request

HOST = "127.0.0.1"
DEFAULT_PORT = 8511
NATIONAL_CATALOG_URL = "https://raw.githubusercontent.com/chenbjin/schoolCard/master/data/sch_gov.csv"
_NATIONAL_CATALOG_CACHE = None
_NATIONAL_CATALOG_ERROR = None
ZJZS_2025_FIRST_XLS_URL = "https://www.zjzs.net/attach/0/c4110ef9c01a4b6ba1e231c2b5d2462f.xls"
ZJZS_2025_SECOND_XLS_URL = "https://www.zjzs.net/attach/0/ba3d7d5ee3814ed0b2b926715a9d09f8.xls"
_ZJ_2025_MIN_SCORE = None
_ZJ_2025_MIN_RANK = None
_ZJ_2025_MIN_ERROR = None

SCHOOL_DATA = [
    {"院校代码": "10857", "院校名称": "金华职业技术大学", "专业名称": "临床医学", "2025位次": 148000, "2025分数": 546, "选科要求": "物理+化学+生物", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10857", "院校名称": "金华职业技术大学", "专业名称": "护理", "2025位次": 160000, "2025分数": 536, "选科要求": "化学+生物", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10857", "院校名称": "金华职业技术大学", "专业名称": "学前教育", "2025位次": 155000, "2025分数": 540, "选科要求": "不限", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12038", "院校名称": "杭州职业技术学院", "专业名称": "数控技术", "2025位次": 172000, "2025分数": 528, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12038", "院校名称": "杭州职业技术学院", "专业名称": "物联网应用技术", "2025位次": 186000, "2025分数": 517, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14496", "院校名称": "杭州科技职业技术学院", "专业名称": "学前教育", "2025位次": 182000, "2025分数": 520, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14496", "院校名称": "杭州科技职业技术学院", "专业名称": "建筑室内设计", "2025位次": 236000, "2025分数": 474, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10860", "院校名称": "浙江交通职业技术学院", "专业名称": "航海技术", "2025位次": 178000, "2025分数": 522, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10860", "院校名称": "浙江交通职业技术学院", "专业名称": "道路与桥梁工程技术", "2025位次": 188000, "2025分数": 515, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12037", "院校名称": "浙江金融职业学院", "专业名称": "金融服务与管理", "2025位次": 185000, "2025分数": 518, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12037", "院校名称": "浙江金融职业学院", "专业名称": "大数据与会计", "2025位次": 190000, "2025分数": 513, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12039", "院校名称": "浙江经贸职业技术学院", "专业名称": "电子商务", "2025位次": 195000, "2025分数": 510, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12039", "院校名称": "浙江经贸职业技术学院", "专业名称": "国际经济与贸易", "2025位次": 204000, "2025分数": 502, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12040", "院校名称": "浙江商业职业技术学院", "专业名称": "烹饪工艺与营养", "2025位次": 206000, "2025分数": 500, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12041", "院校名称": "浙江旅游职业学院", "专业名称": "旅游管理", "2025位次": 205000, "2025分数": 500, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12041", "院校名称": "浙江旅游职业学院", "专业名称": "酒店管理与数字化运营", "2025位次": 212000, "2025分数": 494, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10862", "院校名称": "浙江机电职业技术大学", "专业名称": "机械制造及自动化", "2025位次": 175000, "2025分数": 526, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10865", "院校名称": "浙江建设职业技术学院", "专业名称": "建筑工程技术", "2025位次": 240000, "2025分数": 470, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13742", "院校名称": "浙江电力职业技术学院", "专业名称": "供用电技术", "2025位次": 202000, "2025分数": 504, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14493", "院校名称": "浙江特殊教育职业学院", "专业名称": "康复治疗技术", "2025位次": 268000, "2025分数": 440, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14492", "院校名称": "浙江体育职业技术学院", "专业名称": "运动训练", "2025位次": 325000, "2025分数": 380, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13111", "院校名称": "浙江育英职业技术学院", "专业名称": "空中乘务", "2025位次": 320000, "2025分数": 385, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "14495", "院校名称": "浙江长征职业技术学院", "专业名称": "软件技术", "2025位次": 310000, "2025分数": 395, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12887", "院校名称": "浙江同济科技职业学院", "专业名称": "水利工程", "2025位次": 225000, "2025分数": 485, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12888", "院校名称": "浙江经济职业技术学院", "专业名称": "现代物流管理", "2025位次": 198000, "2025分数": 508, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10858", "院校名称": "宁波职业技术学院", "专业名称": "应用化工技术", "2025位次": 168000, "2025分数": 530, "选科要求": "化学", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12878", "院校名称": "浙江工商职业技术学院", "专业名称": "电子商务", "2025位次": 205000, "2025分数": 500, "选科要求": "不限", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12879", "院校名称": "浙江纺织服装职业技术学院", "专业名称": "服装设计与工艺", "2025位次": 223000, "2025分数": 486, "选科要求": "不限", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12880", "院校名称": "宁波城市职业技术学院", "专业名称": "园艺技术", "2025位次": 235000, "2025分数": 475, "选科要求": "不限", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12881", "院校名称": "宁波卫生职业技术学院", "专业名称": "护理", "2025位次": 212000, "2025分数": 494, "选科要求": "化学+生物", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13323", "院校名称": "宁波幼儿师范高等专科学校", "专业名称": "学前教育", "2025位次": 208000, "2025分数": 498, "选科要求": "不限", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12886", "院校名称": "浙江医药高等专科学校", "专业名称": "药学", "2025位次": 238000, "2025分数": 472, "选科要求": "化学", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10861", "院校名称": "温州职业技术学院", "专业名称": "机械制造与自动化", "2025位次": 190000, "2025分数": 514, "选科要求": "物理+化学", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10861", "院校名称": "温州职业技术学院", "专业名称": "服装设计与工艺", "2025位次": 210000, "2025分数": 496, "选科要求": "不限", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10866", "院校名称": "浙江工贸职业技术学院", "专业名称": "眼视光技术", "2025位次": 185000, "2025分数": 518, "选科要求": "物理+化学", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14491", "院校名称": "温州科技职业学院", "专业名称": "动物医学", "2025位次": 245000, "2025分数": 465, "选科要求": "不限", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14490", "院校名称": "浙江安防职业技术学院", "专业名称": "无人机应用技术", "2025位次": 298000, "2025分数": 408, "选科要求": "不限", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14494", "院校名称": "浙江东方职业技术学院", "专业名称": "智慧康养服务与管理", "2025位次": 335000, "2025分数": 370, "选科要求": "不限", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12872", "院校名称": "嘉兴职业技术学院", "专业名称": "现代农业技术", "2025位次": 285000, "2025分数": 422, "选科要求": "不限", "层次": "专科", "城市": "嘉兴", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12875", "院校名称": "湖州职业技术学院", "专业名称": "建筑装饰工程技术", "2025位次": 275000, "2025分数": 432, "选科要求": "不限", "层次": "专科", "城市": "湖州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12882", "院校名称": "浙江宇翔职业技术学院", "专业名称": "护理", "2025位次": 318000, "2025分数": 388, "选科要求": "不限", "层次": "专科", "城市": "湖州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12871", "院校名称": "浙江工业职业技术学院", "专业名称": "电气自动化技术", "2025位次": 235000, "2025分数": 475, "选科要求": "物理+化学", "层次": "专科", "城市": "绍兴", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12883", "院校名称": "浙江农业商贸职业学院", "专业名称": "电子商务", "2025位次": 252000, "2025分数": 460, "选科要求": "不限", "层次": "专科", "城市": "绍兴", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14210", "院校名称": "浙江邮电职业技术学院", "专业名称": "现代通信技术", "2025位次": 290000, "2025分数": 415, "选科要求": "物理+化学", "层次": "专科", "城市": "绍兴", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14211", "院校名称": "绍兴职业技术学院", "专业名称": "计算机应用技术", "2025位次": 288000, "2025分数": 418, "选科要求": "不限", "层次": "专科", "城市": "绍兴", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12874", "院校名称": "义乌工商职业技术学院", "专业名称": "跨境电子商务", "2025位次": 215000, "2025分数": 492, "选科要求": "不限", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12889", "院校名称": "浙江横店影视职业学院", "专业名称": "影视表演", "2025位次": 328000, "2025分数": 378, "选科要求": "不限", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12876", "院校名称": "衢州职业技术学院", "专业名称": "针灸推拿", "2025位次": 230000, "2025分数": 480, "选科要求": "不限", "层次": "专科", "城市": "衢州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13024", "院校名称": "浙江舟山群岛新区旅游健康职业学院", "专业名称": "护理", "2025位次": 255000, "2025分数": 458, "选科要求": "不限", "层次": "专科", "城市": "舟山", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12884", "院校名称": "浙江国际海运职业技术学院", "专业名称": "航海技术", "2025位次": 238000, "2025分数": 472, "选科要求": "物理+化学", "层次": "专科", "城市": "舟山", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12877", "院校名称": "台州职业技术学院", "专业名称": "模具设计与制造", "2025位次": 260000, "2025分数": 448, "选科要求": "物理+化学", "层次": "专科", "城市": "台州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13022", "院校名称": "台州科技职业学院", "专业名称": "园艺技术", "2025位次": 305000, "2025分数": 400, "选科要求": "不限", "层次": "专科", "城市": "台州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12885", "院校名称": "浙江汽车职业技术学院", "专业名称": "新能源汽车技术", "2025位次": 315000, "2025分数": 390, "选科要求": "不限", "层次": "专科", "城市": "台州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "13023", "院校名称": "丽水职业技术学院", "专业名称": "林业技术", "2025位次": 315000, "2025分数": 390, "选科要求": "不限", "层次": "专科", "城市": "丽水", "省份": "浙江", "办学性质": "公办"},
]


def check_subject_requirement(requirement, selected):
    if requirement == "不限":
        return True
    needed = requirement.split("+")
    return all(item in selected for item in needed)


def get_risk_level(school_rank, user_rank):
    if school_rank < user_rank * 0.92:
        return "冲"
    if school_rank <= user_rank * 1.08:
        return "稳"
    return "保"


def load_national_catalog():
    global _NATIONAL_CATALOG_CACHE, _NATIONAL_CATALOG_ERROR
    if _NATIONAL_CATALOG_CACHE is not None:
        return _NATIONAL_CATALOG_CACHE, _NATIONAL_CATALOG_ERROR

    try:
        with urllib.request.urlopen(NATIONAL_CATALOG_URL, timeout=12) as resp:
            text = resp.read().decode("utf-8", errors="replace")
        lines = text.splitlines()
        header_idx = None
        for i, line in enumerate(lines):
            if line.startswith("序号,学校名称,"):
                header_idx = i
                break
        if header_idx is None:
            raise ValueError("未找到全国学校名录表头")
        reader = csv.DictReader(io.StringIO("\n".join(lines[header_idx:])))
        rows = []
        for rec in reader:
            name = (rec.get("学校名称") or "").strip()
            level = (rec.get("办学层次") or "").strip()
            location = (rec.get("所在地") or "").strip()
            if not name:
                continue
            if level not in ("本科", "专科"):
                continue
            rows.append(
                {
                    "院校代码": str(rec.get("序号") or ""),
                    "院校名称": name,
                    "专业名称": "（院校）",
                    "2025位次": None,
                    "2025分数": None,
                    "选科要求": "不限",
                    "层次": level,
                    "城市": location or "未知",
                    "省份": location or "未知",
                    "办学性质": "未知",
                }
            )
        _NATIONAL_CATALOG_CACHE = rows
        _NATIONAL_CATALOG_ERROR = None
    except Exception as exc:
        _NATIONAL_CATALOG_CACHE = []
        _NATIONAL_CATALOG_ERROR = str(exc)

    return _NATIONAL_CATALOG_CACHE, _NATIONAL_CATALOG_ERROR


def load_zj_2025_min_scores():
    global _ZJ_2025_MIN_SCORE, _ZJ_2025_MIN_RANK, _ZJ_2025_MIN_ERROR
    if _ZJ_2025_MIN_SCORE is not None:
        return _ZJ_2025_MIN_SCORE, _ZJ_2025_MIN_RANK, _ZJ_2025_MIN_ERROR

    try:
        all_frames = []
        for url in [ZJZS_2025_FIRST_XLS_URL, ZJZS_2025_SECOND_XLS_URL]:
            raw = urllib.request.urlopen(url, timeout=25).read()
            df = pd.read_excel(io.BytesIO(raw), engine="xlrd")
            all_frames.append(df)
        df_all = pd.concat(all_frames, ignore_index=True)

        df_all = df_all.rename(
            columns={
                "学校名称": "学校名称",
                "专业名称": "专业名称",
                "分数线": "分数线",
                "位次": "位次",
            }
        )
        needed = ["学校名称", "专业名称", "分数线", "位次"]
        missing = [col for col in needed if col not in df_all.columns]
        if missing:
            raise ValueError(f"浙江投档线表缺少列：{', '.join(missing)}")

        df_all = df_all[needed].copy()
        df_all["学校名称"] = df_all["学校名称"].astype(str).str.strip()
        df_all["分数线"] = pd.to_numeric(df_all["分数线"], errors="coerce")
        df_all["位次"] = pd.to_numeric(df_all["位次"], errors="coerce")
        df_all = df_all.dropna(subset=["学校名称", "分数线"])
        df_all = df_all[df_all["学校名称"] != ""]

        idx = df_all.groupby("学校名称")["分数线"].idxmin()
        df_min = df_all.loc[idx].copy()
        df_min = df_min.sort_values(["学校名称", "分数线"])
        min_score = {}
        min_rank = {}
        for _, rec in df_min.iterrows():
            name = rec["学校名称"]
            score = int(rec["分数线"])
            rank_val = rec["位次"]
            min_score[name] = score
            min_rank[name] = int(rank_val) if pd.notna(rank_val) else None

        _ZJ_2025_MIN_SCORE = min_score
        _ZJ_2025_MIN_RANK = min_rank
        _ZJ_2025_MIN_ERROR = None
    except Exception as exc:
        _ZJ_2025_MIN_SCORE = {}
        _ZJ_2025_MIN_RANK = {}
        _ZJ_2025_MIN_ERROR = str(exc)

    return _ZJ_2025_MIN_SCORE, _ZJ_2025_MIN_RANK, _ZJ_2025_MIN_ERROR


def render_page(query):
    mode = query.get("mode", ["zj"])[0]
    keyword = query.get("keyword", [""])[0].strip()
    city = query.get("city", ["全部"])[0]
    nature = query.get("nature", ["全部"])[0]
    level = query.get("level", ["全部"])[0]
    risk = query.get("risk", ["全部"])[0]
    min_score = int(query.get("min_score", ["360"])[0] or 360)
    user_rank = int(query.get("rank", ["200000"])[0] or 200000)
    user_score = int(query.get("score", ["500"])[0] or 500)
    selected_subjects = query.get("subjects") or ["物理", "化学", "技术"]
    only_match = query.get("only_match", ["0"])[0] == "1"
    only_zj = query.get("only_zj", ["1" if mode == "all" else "0"])[0] == "1"

    data_error = None
    if mode == "all":
        data, data_error = load_national_catalog()
    else:
        data = SCHOOL_DATA

    school_min_score, school_min_rank, zj_error = load_zj_2025_min_scores()
    if not school_min_score:
        school_min_score = {}
        school_min_rank = {}
        for item in SCHOOL_DATA:
            name = item.get("院校名称") or ""
            score = item.get("2025分数")
            rank = item.get("2025位次")
            if not name or not isinstance(score, int):
                continue
            if (name not in school_min_score) or (score < school_min_score[name]):
                school_min_score[name] = score
                school_min_rank[name] = rank if isinstance(rank, int) else None

    cities = sorted({item.get("城市") or "未知" for item in data})
    rows = []
    school_names = set()
    for row in data:
        school_names.add(row.get("院校名称") or "")
        matched = check_subject_requirement(row.get("选科要求") or "不限", selected_subjects)
        row_rank = row.get("2025位次")
        row_score = row.get("2025分数")
        if mode == "all":
            school_name = row.get("院校名称") or ""
            row_min_score = school_min_score.get(school_name)
            row_min_rank = school_min_rank.get(school_name)
            if only_zj and not isinstance(row_min_score, int):
                continue
            if not isinstance(row_score, int) and isinstance(row_min_score, int):
                row_score = row_min_score
            if not isinstance(row_rank, int) and isinstance(row_min_rank, int):
                row_rank = row_min_rank
        row_risk = get_risk_level(row_rank, user_rank) if isinstance(row_rank, int) else "未知"
        if keyword and keyword not in (row.get("院校名称") or "") and keyword not in (row.get("专业名称") or "") and keyword not in (row.get("城市") or ""):
            continue
        if level != "全部" and (row.get("层次") or "") != level:
            continue
        if city != "全部" and (row.get("城市") or "") != city:
            continue
        if nature != "全部" and (row.get("办学性质") or "") != nature:
            continue
        if risk != "全部" and row_risk != risk:
            continue
        if isinstance(row_score, int) and row_score < min_score:
            continue
        if only_match and not matched:
            continue
        rows.append((row, matched, row_risk, row_score, row_rank))
    rows.sort(key=lambda item: item[4] if isinstance(item[4], int) else 10**9)

    row_html = []
    for row, matched, row_risk, row_score, row_rank in rows:
        score_text = str(row_score) if isinstance(row_score, int) else "-"
        rank_text = str(row_rank) if isinstance(row_rank, int) else "-"
        score_diff = f"{row_score - user_score:+d}" if isinstance(row_score, int) else "-"
        rank_diff = f"{row_rank - user_rank:+d}" if isinstance(row_rank, int) else "-"
        school_name = row.get("院校名称") or ""
        min_score_value = school_min_score.get(school_name)
        min_rank_value = school_min_rank.get(school_name)
        min_score_text = str(min_score_value) if isinstance(min_score_value, int) else "-"
        min_rank_text = str(min_rank_value) if isinstance(min_rank_value, int) else "-"
        row_html.append(
            "<tr>"
            f"<td><span class='pill {row_risk}'>{row_risk}</span></td>"
            f"<td class='{'good' if matched else 'bad'}'>{'✅' if matched else '❌'}</td>"
            f"<td><strong>{html.escape(row.get('院校名称') or '')}</strong><div class='muted'>{html.escape(row.get('院校代码') or '')}</div></td>"
            f"<td>{html.escape(row.get('专业名称') or '')}</td>"
            f"<td>{html.escape(row.get('层次') or '')}</td>"
            f"<td>{html.escape(row.get('办学性质') or '')}</td>"
            f"<td>{html.escape(row.get('省份') or '')}</td>"
            f"<td>{html.escape(row.get('城市') or '')}</td>"
            f"<td>{html.escape(row.get('选科要求') or '')}</td>"
            f"<td>{score_text}</td>"
            f"<td>{rank_text}</td>"
            f"<td>{min_score_text}</td>"
            f"<td>{min_rank_text}</td>"
            f"<td>{score_diff}</td>"
            f"<td>{rank_diff}</td>"
            "</tr>"
        )
    if not row_html:
        row_html.append("<tr><td colspan='15' class='empty'>暂无匹配结果，请放宽筛选条件。</td></tr>")

    city_options = ["<option value='全部'>全部</option>"]
    for item in cities:
        selected = " selected" if item == city else ""
        city_options.append(f"<option value='{html.escape(item)}'{selected}>{html.escape(item)}</option>")

    nature_options = []
    for item in ["全部", "公办", "民办"]:
        selected = " selected" if item == nature else ""
        nature_options.append(f"<option value='{item}'{selected}>{item}</option>")

    mode_options = []
    for value, label in [("zj", "浙江招生数据(含分数位次)"), ("all", "全国学校名录(仅学校层次)")]:
        selected = " selected" if value == mode else ""
        mode_options.append(f"<option value='{value}'{selected}>{label}</option>")

    level_options = []
    for item in ["全部", "本科", "专科"]:
        selected = " selected" if item == level else ""
        level_options.append(f"<option value='{item}'{selected}>{item}</option>")

    risk_options = []
    risk_items = ["全部", "冲", "稳", "保"]
    for item in risk_items:
        selected = " selected" if item == risk else ""
        risk_options.append(f"<option value='{item}'{selected}>{item}</option>")

    subject_checks = []
    for item in ["物理", "化学", "生物", "政治", "历史", "地理", "技术"]:
        checked = " checked" if item in selected_subjects else ""
        subject_checks.append(
            f"<label class='chip'><input type='checkbox' name='subjects' value='{item}'{checked}> {item}</label>"
        )

    hint_text = ""
    if mode == "all":
        hint_text = "全国学校名录模式下：2025分数/位次/梯度取自浙江省教育考试院发布的 2025 普通类平行投档分数线（按学校取最低分）。"
    if zj_error:
        hint_text = f"浙江投档线加载失败：{html.escape(zj_error)}"
    if data_error:
        hint_text = f"全国学校名录加载失败：{html.escape(data_error)}"

    return f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>GK 全国本专科查询</title>
<style>
:root{{--bg:#0f172a;--card:#111827;--line:#334155;--text:#e5e7eb;--muted:#94a3b8;--brand:#38bdf8;--ok:#22c55e;--bad:#ef4444}}
*{{box-sizing:border-box}}body{{margin:0;font-family:"Microsoft YaHei",sans-serif;background:linear-gradient(180deg,#0b1220,#111827);color:var(--text)}}
.wrap{{max-width:1400px;margin:0 auto;padding:24px}}.card{{background:#111827;border:1px solid var(--line);border-radius:16px;padding:16px}}
.grid{{display:grid;grid-template-columns:380px 1fr;gap:16px}}.muted{{color:var(--muted)}}.stats{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:16px 0}}
.stat{{background:#0b1324;border:1px solid var(--line);border-radius:14px;padding:14px}}.stat strong{{font-size:24px;display:block;margin-top:6px}}
label{{display:block;font-size:13px;color:var(--muted);margin-bottom:6px}}input,select{{width:100%;padding:10px 12px;border-radius:12px;border:1px solid var(--line);background:#0b1324;color:var(--text)}}
.row2{{display:grid;grid-template-columns:1fr 1fr;gap:12px}}.checks{{display:flex;gap:8px;flex-wrap:wrap}}.chip{{border:1px solid var(--line);padding:7px 10px;border-radius:999px;background:#0b1324}}.chip input{{width:auto;margin-right:6px}}
button{{border:0;border-radius:12px;padding:10px 14px;background:var(--brand);color:#082f49;font-weight:700;cursor:pointer}}.secondary{{background:#1e293b;color:var(--text);border:1px solid var(--line)}}
.table{{overflow:auto;border:1px solid var(--line);border-radius:16px}}table{{width:100%;border-collapse:collapse;min-width:1180px}}th,td{{padding:12px 10px;border-bottom:1px solid #1f2937;text-align:left;font-size:14px}}
thead th{{position:sticky;top:0;background:#0b1324}}.pill{{padding:4px 8px;border-radius:999px;font-size:12px;font-weight:700}}.冲{{background:#3f1d1d;color:#fca5a5}}.稳{{background:#3b2f0e;color:#fde68a}}.保{{background:#052e16;color:#86efac}}
.good{{color:var(--ok);font-weight:700}}.bad{{color:var(--bad);font-weight:700}}.empty{{padding:32px;text-align:center;color:var(--muted)}}
@media (max-width:1100px){{.grid{{grid-template-columns:1fr}}.stats{{grid-template-columns:repeat(2,1fr)}}}}
</style>
</head>
<body>
<div class="wrap">
  <h1>全国本专科院校查询网页</h1>
  <div class="muted">文件 `gk.py` 可直接运行。当前数据：{len(school_names)} 所学校、{len(data)} 条记录。</div>
  <div class="muted">{hint_text}</div>
  <div class="stats">
    <div class="stat"><div class="muted">学校数</div><strong>{len(school_names)}</strong></div>
    <div class="stat"><div class="muted">记录数</div><strong>{len(data)}</strong></div>
    <div class="stat"><div class="muted">当前结果</div><strong>{len(rows)}</strong></div>
    <div class="stat"><div class="muted">默认位次</div><strong>{user_rank}</strong></div>
  </div>
  <div class="grid">
    <section class="card">
      <form method="get">
        <div class="row2">
          <div><label>数据范围</label><select name="mode">{''.join(mode_options)}</select></div>
          <div><label>层次</label><select name="level">{''.join(level_options)}</select></div>
        </div>
        <div class="row2">
          <div><label>仅显示在浙有数据</label><select name="only_zj"><option value="1"{' selected' if only_zj else ''}>是</option><option value="0"{' selected' if not only_zj else ''}>否</option></select></div>
          <div><label>梯度</label><select name="risk">{''.join(risk_options)}</select></div>
        </div>
        <div class="row2">
          <div><label>文化分</label><input name="score" type="number" value="{user_score}"></div>
          <div><label>全省位次</label><input name="rank" type="number" value="{user_rank}"></div>
        </div>
        <div class="row2" style="margin-top:12px">
          <div><label>关键词</label><input name="keyword" value="{html.escape(keyword)}" placeholder="如：护理、温州、金融"></div>
          <div><label>城市</label><select name="city">{''.join(city_options)}</select></div>
        </div>
        <div class="row2" style="margin-top:12px">
          <div><label>办学性质</label><select name="nature">{''.join(nature_options)}</select></div>
          <div><label>&nbsp;</label><div class="muted">全国名录的性质字段可能为“未知”，可用关键词/层次/梯度筛选。</div></div>
        </div>
        <div class="row2" style="margin-top:12px">
          <div><label>最低分</label><input name="min_score" type="number" value="{min_score}"></div>
          <div><label>仅看选科匹配</label><select name="only_match"><option value="0"{' selected' if not only_match else ''}>否</option><option value="1"{' selected' if only_match else ''}>是</option></select></div>
        </div>
        <div style="margin-top:12px">
          <label>选考科目</label>
          <div class="checks">{''.join(subject_checks)}</div>
        </div>
        <div class="row2" style="margin-top:14px">
          <button type="submit">更新结果</button>
          <a href="/" class="secondary" style="text-decoration:none;display:inline-flex;align-items:center;justify-content:center">重置</a>
        </div>
      </form>
    </section>
    <section class="card">
      <div class="table">
        <table>
          <thead><tr><th>梯度</th><th>匹配</th><th>院校</th><th>专业</th><th>层次</th><th>性质</th><th>省份</th><th>城市</th><th>选科要求</th><th>2025分数</th><th>2025位次</th><th>2025在浙最低分</th><th>2025在浙最低位次</th><th>分数差</th><th>位次差</th></tr></thead>
          <tbody>{''.join(row_html)}</tbody>
        </table>
      </div>
    </section>
  </div>
</div>
</body>
</html>"""


def find_free_port(start_port: int) -> int:
    for port in range(start_port, start_port + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            if sock.connect_ex((HOST, port)) != 0:
                return port
    raise RuntimeError("未找到可用端口")


class AppHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path not in ("/", "/index.html"):
            self.send_error(404)
            return
        body = render_page(parse_qs(parsed.query)).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, format, *args):
        return


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else find_free_port(DEFAULT_PORT)
    url = f"http://{HOST}:{port}/"
    print(f"GK 网页已启动: {url}")
    webbrowser.open(url)
    server = ThreadingHTTPServer((HOST, port), AppHandler)
    server.serve_forever()
