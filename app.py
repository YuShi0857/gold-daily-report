import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
import hashlib
import datetime
import smtplib
from email.mime.text import MIMEText
import random
import string
import io
import base64
import time
import re
import json
import plotly.express as px
from openpyxl.styles import Font, PatternFill, Alignment
from PIL import Image

st.set_page_config(page_title="每日工作回報系統", layout="wide", page_icon="📝")

st.markdown("""
    <style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    .stAppDeployButton {display: none;}
    </style>
""", unsafe_allow_html=True)

TW_TZ = datetime.timezone(datetime.timedelta(hours=8))

def get_tw_now():
    return datetime.datetime.now(TW_TZ)

def get_tw_today():
    return get_tw_now().date()

# ================= 預設直播台清單 =================
DEFAULT_STREAMS = [
    "OnLy Yu韓女孩", "天藍小舖 SkyBlue", "Mina & Princess korea", "盧俊陞直播粉絲團", "香水人生",
    "Tml直播購物頻道", "Fw．金鑽精品 服飾名坊", "肥大叔", "高市享生活", "宥凱",
    "山中茶事", "台灣義大利", "張峯華直播台", "茶香四溢", "軍備酷服飾(雲流)",
    "hanmin國際代購", "健哥沒毛病", "保養天后跨境直播", "廣天", "Moment時刻",
    "饅頭丸", "一樓闆爸", "九四愛新鮮", "一姐好狂", "養心閣",
    "俊廷直播", "慧慧姐來了", "200%立闆", "Vivi girls韓國服飾批發 雜貨 生活用品 家電 代理", "Debby闆娘",
    "Go時尚國際精品", "李憲探險直播台", "天才兔", "ASEDO 台灣亞斯多 專業織造", "Dephie 達飛美國代購",
    "姐姐金愛水", "一姐好狂(雲飛小少)", "33直播", "真響亮殺無赦", "許新爐",
    "BACK TO BRITISH TRAMY崔咪", "瀚軒小豪", "魁kui 日韓精品服飾", "幸福直播", "香榭國際精品",
    "士林Shock Funny Live", "Ms.BoBo style 2018", "愷市多", "Ev國際精品-桃園店", "透明二奢",
    "小茉莉", "水兄弟精品百貨直播", "瑞祥水果rx.fruit", "超A女神x泡泡兒直播", "JO女王",
    "Miurico", "老爺配佩佩", "太平公主", "柒柒底家", "Bear Doll進口童裝",
    "水水惹人愛", "菲比世界選務", "Womei我美中大尺碼2.0", "美葳國際", "K&Q 美麗無極限",
    "Parisa’s Luxe Finds 派瑞莎二手精品", "阿軒牌直播粉絲團", "跟著阿美來保養 M’long", "ZIH Korea", "牛肉教父",
    "HERMOSA荷夢莎", "chichi服飾", "cin fy", "mydress.com.tw", "跟著Via趣旅行～Part II",
    "H&J", "Meet me", "miya人妻妹紙", "閻33", "羿鑫老師來了",
    "高仕享生活", "我是詩芸", "迷飾你直播", "永恆天詩-尋佛求道", "茱茱姐",
    "我在義大利 SONO IN ITALY", "壹零壹貓頭鷹北美代購", "吳宗憲", "Hikari studio", "全台水晶批發 水晶/玉石/翡翠珠寶大批發",
    "阿荷的直播殿堂", "閃電師兄在西藏", "睿鑫", "泰龍武鈞", "水產教父",
    "拾光珠寶", "凱薇打勾勾", "MM Style", "Onni Korea Fashion 韓國姊姊", "順仔代購",
    "裕豐無敵生活美學", "梅天都要買", "哈洛但", "唏唏來了", "何湘嵐Lilianlala shop",
    "顏金佩精品直播", "御喜中大尺碼", "回頭女神 - 童裝／女裝／國際代購", "WATER mama", "ZoZo.狂愛刺繡女孩兒",
    "何依霈", "大元氣寵物", "莉亞國際全新/二手精品代購", "山茶飲－台灣峰頂的極致高山茶", "阿鑫直播",
    "辛蒂姐直播", "馮凱言言直播代購", "洽肆你的溫柔", "GirlStory女孩故事", "喬妞媽咪愛購社",
    "西西李大碼女裝"
]

# ================= 標題列定義 =================
USER_HEADERS = ["登入帳號", "密碼雜湊", "真實姓名", "綁定信箱", "系統權限", "建立時間", "所屬部門"]

REPORT_HEADERS = [
    "回報單號", "送出時間", "回報日期", "帳號", "姓名",
    "上班時間", "下班時間", "包貨開始", "包貨結束", "包貨件數", "包貨總分鐘", "單件包貨耗時(分)",
    "客服開始", "客服結束", "客服總分鐘", "寄貨件數", "直播開始", "直播結束", "直播總分鐘",
    "有無客訴", "客訴_Who", "客訴_Where", "客訴_When", "客訴_What", "客訴_Why", "客訴_How",
    "有無8D", "8D檔名", "8D檔案編碼", "今日處理事項", "提案改善", "對同仁想法", "上班總分鐘"
]

COMPACT_HEADERS = [
    "回報日期", "姓名", "上下班時段(含工時)", "包貨紀錄(時段/件數/單件耗時)", 
    "寄貨件數", "客服紀錄(時段/時數)", "直播紀錄(時段/時數)", 
    "今日處理事項明細", "提案改善", "對同仁想法", "有無客訴", "回報單號"
]

COMPLAINT_HEADERS = [
    "回報日期", "填表同仁", "1.客人(Who)", "2.管道(Where)", 
    "3.訂單與客訴日(When)", "4.問題詳情(What)", "5.原因分析(Why)", 
    "6.解決與改善(How)", "有無附8D報告", "8D檔案名稱", "回報單號"
]

CAOTAI_HEADERS = [
    "回報單號", "送出時間", "回報日期", "帳號", "姓名",
    "工作機或賴名稱", "上班時間", "下班時間", "上班總分鐘", "上班總時數(小時)",
    "有無操台", "直播台名稱", "直播台粉專網址", "操台時間", "操台時數(小時)",
    "總留言_點讚_分享", "直播需求", "直播需求是否達成",
    "有無客訴", "客訴_Who", "客訴_Where", "客訴_When", "客訴_What", "客訴_Why", "客訴_How",
    "直播中客訴", "操台外處理事項",
    "找照片數量", "找照片分鐘", "每小時找照片數",
    "驗證照片數量", "驗證照片分鐘", "每小時驗證照片數",
    "系統改名數量", "系統改名分鐘", "每小時系統改名數",
    "生成驗證照數量", "生成驗證照分鐘", "每小時生成驗證照數",
    "直播台整體操台感受", "主管提醒改善事項", "提案改善",
    "需求截圖檔名", "需求截圖編碼", "有無8D", "8D檔名", "8D檔案編碼",
    "操台結構JSON", "前段交接紀錄"
]

CAOTAI_COMPACT_HEADERS = [
    "回報日期", "姓名", "工作機/賴名稱", "上下班時間(當日工時)",
    "有無操台", "直播台名稱", "操台時間(時數)", "前段交接紀錄(不計總時數)", "留言/點讚/分享",
    "找照片(張/分/時速)", "驗證照片(張/分/時速)",
    "系統改名(隻/分/時速)", "生成驗證照(張/分/時速)",
    "直播需求", "是否達成", "有無客訴", "操台外處理事項",
    "整體操台感受", "主管提醒改善事項", "提案改善", "回報單號"
]

CAOTAI_COMPLAINT_HEADERS = [
    "回報日期", "填表同仁", "1.操台人員(Who)", "2.直播台名稱(Where)", 
    "3.發生時間點_賴群反映(When)", "4.客訴問題詳情(What)", "5.背後原因分析(Why)", 
    "6.處理方式與結果(How)", "有無附8D報告", "8D檔案名稱", "回報單號"
]

EN_TO_ZH_MAP = {
    "report_id": "回報單號", "submit_time": "送出時間", "report_date": "回報日期",
    "username": "帳號", "name": "姓名", "work_start": "上班時間", "work_end": "下班時間",
    "pack_start": "包貨開始", "pack_end": "包貨結束", "pack_count": "包貨件數",
    "pack_duration_min": "包貨總分鐘", "min_per_pack": "單件包貨耗時(分)",
    "cs_start": "客服開始", "cs_end": "客服結束", "cs_duration_min": "客服總分鐘",
    "ship_count": "寄貨件數", "live_start": "直播開始", "live_end": "直播結束",
    "live_duration_min": "直播總分鐘", "has_complaint": "有無客訴",
    "c_who": "客訴_Who", "c_where": "客訴_Where", "c_when": "客訴_When",
    "c_what": "客訴_What", "c_why": "客訴_Why", "c_how": "客訴_How",
    "has_8d": "有無8D", "file_8d_name": "8D檔名", "file_8d_b64": "8D檔案編碼",
    "daily_tasks": "今日處理事項", "improvement_proposal": "提案改善", "peer_feedback": "對同仁想法",
    "username_u": "登入帳號", "password_hash": "密碼雜湊", "email": "綁定信箱", "role": "系統權限", "created_at": "建立時間"
}

# ================= 1. 權限判斷與時數換算函數 =================
def is_super_admin_user(u_info):
    if not u_info:
        return False
    return str(u_info.get("username", "")).strip() == "admin" or str(u_info.get("role", "")).strip() == "super_admin"

def is_any_admin_user(u_info):
    if not u_info:
        return False
    return is_super_admin_user(u_info) or str(u_info.get("role", "")).strip() == "admin"

def safe_float(val, default=0.0):
    try:
        if val is None or str(val).strip() in ["", "無", "nan", "NaN", "None"]:
            return float(default)
        v = pd.to_numeric(val, errors="coerce")
        return float(default) if pd.isna(v) else float(v)
    except:
        return float(default)

def safe_int(val, default=0):
    return int(round(safe_float(val, default)))

def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()

def make_auth_token(username, pass_hash):
    return hashlib.sha256(f"{username}_{pass_hash}_gold_stay_logged_in".encode()).hexdigest()[:16]

def col_num_to_letter(n):
    res = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res

def calc_minutes(t_start, t_end):
    dt1 = datetime.datetime.combine(get_tw_today(), t_start)
    dt2 = datetime.datetime.combine(get_tw_today(), t_end)
    if dt2 < dt1:
        dt2 += datetime.timedelta(days=1)
    return round((dt2 - dt1).total_seconds() / 60.0, 2)

def calc_op_hours_20min_rule(total_minutes):
    """操台進位規則：過 20 分鐘算半小時（每 30 分鐘為一單位，餘數 >= 20 分鐘進 0.5H）"""
    m = safe_float(total_minutes, 0.0)
    if m <= 0:
        return 0.0
    m_int = int(round(m))
    half_blocks = m_int // 30
    if (m_int % 30) >= 20:
        half_blocks += 1
    return round(half_blocks * 0.5, 1)

def format_hours_clean(h_val):
    v = safe_float(h_val, 0.0)
    return f"{int(v)}" if v == int(v) else f"{round(v, 1)}"

def format_op_formula(base_h, mult):
    """單純依『單場時數 × 計費人數倍率 (1~4)』顯示：1人顯示 3H；2~4人顯示 3H*2=6H"""
    m = max(1, min(4, safe_int(mult, 1)))
    tot_h = round(safe_float(base_h, 0.0) * m, 1)
    if m > 1:
        return f"{format_hours_clean(base_h)}H*{m}={format_hours_clean(tot_h)}H"
    return f"{format_hours_clean(tot_h)}H"

def extract_clean_operator_names(ops_str):
    """僅供後台下拉篩選名單提取人名（如備註寫『小明3H/小華2H』，選單可單選『小明』或『小華』，不影響原備註文字與時數計算）"""
    if not ops_str:
        return []
    parts = re.split(r'[/／、,，\s]+', str(ops_str))
    clean_names = []
    for p in parts:
        n = re.sub(r'[\(\（]?\d+(?:\.\d+)?\s*(?:小時|[hH])[\)\）]?$', '', p.strip()).strip()
        if n and n not in clean_names:
            clean_names.append(n)
    return clean_names

def extract_hhmm(s):
    m = re.search(r'(\d{1,2}:\d{2})', str(s))
    return m.group(1) if m else ""

def calc_minutes_str(s1, s2):
    if not s1 or not s2:
        return 0
    lines1 = [x.strip() for x in str(s1).split("\n") if x.strip() and x.strip() != "無"]
    lines2 = [x.strip() for x in str(s2).split("\n") if x.strip() and x.strip() != "無"]
    if not lines1 or not lines2:
        return 0
    total_m = 0.0
    for l1, l2 in zip(lines1, lines2):
        t1_s, t2_s = extract_hhmm(l1), extract_hhmm(l2)
        if not t1_s or not t2_s or (t1_s == "00:00" and t2_s == "00:00"):
            continue
        try:
            t1 = datetime.datetime.strptime(t1_s, "%H:%M").time()
            t2 = datetime.datetime.strptime(t2_s, "%H:%M").time()
            total_m += calc_minutes(t1, t2)
        except:
            pass
    return round(total_m, 2)

def parse_single_op_hours(text):
    if not text or str(text).strip() in ["無", "當日無操台", ""]:
        return 0.0
    s = str(text)
    eq_m = re.search(r'=\s*(\d+(?:\.\d+)?)\s*[hH小時]', s)
    if eq_m:
        return round(float(eq_m.group(1)), 1)
    mult_m = re.search(r'(\d+(?:\.\d+)?)\s*[hH小時]?\s*[\*xX×]\s*([1-4])', s)
    if mult_m:
        return round(float(mult_m.group(1)) * int(mult_m.group(2)), 1)
    t_matches = re.findall(r'(\d{1,2}:\d{2})\s*[-~～至]\s*(\d{1,2}:\d{2})', s)
    if t_matches:
        return round(sum(calc_op_hours_20min_rule(calc_minutes_str(t1, t2)) for t1, t2 in t_matches), 1)
    h_matches = re.findall(r'[\(\（]\s*(\d+(?:\.\d+)?)\s*[hH小時]+[\)\）]', s)
    if h_matches:
        return round(sum(float(x) for x in h_matches), 1)
    return 0.0

def parse_caotai_hours(text):
    if not text or str(text).strip() in ["無", "當日無操台", ""]:
        return 0.0
    lines = [line.strip() for line in str(text).split("\n") if line.strip()]
    return round(sum(parse_single_op_hours(line) for line in lines), 1)

def parse_caotai_sessions_from_row(row):
    has_op = "無" if (str(row.get("有無操台", "")).strip() == "無" or str(row.get("直播台名稱", "")).strip() in ["當日無操台", "前段交接(不計入總時數)", "無", ""]) else "有"
    if has_op == "無":
        return []

    raw_json = str(row.get("操台結構JSON", "")).strip()
    if raw_json:
        try:
            items = json.loads(raw_json)
            if isinstance(items, list) and len(items) > 0:
                valid_items = []
                for it in items:
                    st_t = extract_hhmm(it.get("start", "19:00")) or "19:00"
                    ed_t = extract_hhmm(it.get("end", "22:00")) or "22:00"
                    raw_m = calc_minutes_str(st_t, ed_t)
                    base_h = calc_op_hours_20min_rule(raw_m)
                    mult = max(1, min(4, safe_int(it.get("multiplier", 1), 1)))
                    tot_h = round(base_h * mult, 1)
                    ops_val = str(it.get("operators", "")).strip() or str(row.get("姓名", "")).strip()
                    t1 = parse_time_safe(st_t, datetime.time(19, 0))
                    t2 = parse_time_safe(ed_t, datetime.time(22, 0))
                    valid_items.append({
                        "stream": str(it.get("stream", "")).strip(),
                        "start": st_t,
                        "end": ed_t,
                        "cross": (t2 < t1),
                        "raw_min": int(round(raw_m)),
                        "base_hours": base_h,
                        "multiplier": mult,
                        "hours": tot_h,
                        "formula_str": format_op_formula(base_h, mult),
                        "operators": ops_val
                    })
                return valid_items
        except:
            pass

    s_names = [x.strip() for x in re.split(r'[、,，/]', str(row.get("直播台名稱", ""))) if x.strip() and x.strip() not in ["當日無操台", "無"]]
    opt_lines = [x.strip() for x in str(row.get("操台時間", "")).split("\n") if x.strip() and x.strip() != "無"]
    reporter = str(row.get("姓名", "")).strip()
    sessions = []

    if opt_lines:
        for idx, line in enumerate(opt_lines):
            m_tag = re.match(r'^【([^】]+)】(.*)$', line)
            if m_tag:
                sn, rest = m_tag.group(1).strip(), m_tag.group(2).strip()
            else:
                sn = s_names[idx] if idx < len(s_names) else (s_names[0] if s_names else "未命名直播台")
                rest = line

            m_op = re.search(r'\[操作[:：]\s*([^\]]+)\]', rest)
            ops = m_op.group(1).strip() if m_op else reporter
            rest_no_op = re.sub(r'\[操作[:：]\s*[^\]]+\]', '', rest)

            mult_m = re.search(r'[\*xX×]\s*([2-4])', rest_no_op)
            mult = int(mult_m.group(1)) if mult_m else 1

            t_m = re.search(r'(\d{1,2}:\d{2})\s*[-~～至]\s*(\d{1,2}:\d{2})', rest_no_op)
            if t_m:
                st_t = parse_time_safe(t_m.group(1)).strftime("%H:%M")
                ed_t = parse_time_safe(t_m.group(2)).strftime("%H:%M")
                raw_m = calc_minutes_str(st_t, ed_t)
                base_h = calc_op_hours_20min_rule(raw_m)
                cross = parse_time_safe(ed_t) < parse_time_safe(st_t)
            else:
                st_t, ed_t, cross = "", "", False
                parsed_h = parse_single_op_hours(rest_no_op)
                base_h = round(parsed_h / mult, 1) if mult > 1 else parsed_h
                raw_m = int(base_h * 60)

            tot_h = round(base_h * mult, 1)
            sessions.append({
                "stream": sn,
                "start": st_t,
                "end": ed_t,
                "cross": cross,
                "raw_min": int(round(raw_m)),
                "base_hours": base_h,
                "multiplier": mult,
                "hours": tot_h,
                "formula_str": format_op_formula(base_h, mult),
                "operators": ops
            })
    return sessions

def build_op_time_summary_from_sessions(sessions):
    if not sessions:
        return "無", "當日無操台", 0.0
    is_multi = len(sessions) > 1
    names = "、".join([s["stream"] for s in sessions if s["stream"]])
    lines = []
    tot_h = 0.0
    for s in sessions:
        mult = max(1, min(4, safe_int(s.get("multiplier", 1), 1)))
        base_h = safe_float(s.get("base_hours", s.get("hours", 0.0)), 0.0)
        calc_tot = round(base_h * mult, 1)
        tot_h += calc_tot
        cr_lbl = "(跨日)" if s.get("cross") else ""
        f_str = format_op_formula(base_h, mult)
        ops_val = str(s.get("operators", "")).strip()
        op_note = f" [操作:{ops_val}]" if ops_val else ""
        t_part = f"{s['start']}-{s['end']}{cr_lbl}({f_str}){op_note}" if s.get("start") and s.get("end") else f"({f_str}){op_note}"
        lines.append(f"【{s['stream']}】{t_part}" if is_multi else t_part)
    return "\n".join(lines), names, round(tot_h, 1)

def compress_uploaded_files_for_sheet(file_items, max_total_chars=45000):
    if not file_items:
        return "", ""
    per_file_budget = max(8000, (max_total_chars - 500) // len(file_items))
    processed_list, names_list = [], []
    for item in file_items:
        uf = item["file"]
        prefix = item.get("prefix", "")
        raw_bytes = uf.getvalue()
        fname = f"{prefix}_{uf.name}" if prefix else uf.name
        ext = uf.name.lower().split(".")[-1]
        if ext in ["png", "jpg", "jpeg"]:
            img = Image.open(io.BytesIO(raw_bytes))
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            max_w, quality = 1000, 72
            b64_str = ""
            while max_w >= 250:
                temp_img = img.copy()
                if temp_img.width > max_w:
                    ratio = max_w / float(temp_img.width)
                    temp_img = temp_img.resize((max_w, int(temp_img.height * ratio)), Image.Resampling.LANCZOS)
                buf = io.BytesIO()
                temp_img.save(buf, format="JPEG", quality=quality, optimize=True)
                b64_str = base64.b64encode(buf.getvalue()).decode("utf-8")
                if len(b64_str) <= per_file_budget:
                    break
                max_w -= 200
                quality = max(35, quality - 15)
            fname = fname.rsplit(".", 1)[0] + ".jpg"
        else:
            b64_str = base64.b64encode(raw_bytes).decode("utf-8")
            if len(b64_str) > per_file_budget:
                raise ValueError(f"檔案「{uf.name}」體積過大，請改傳圖片截圖或壓縮至 35KB 以下！")
        names_list.append(fname)
        processed_list.append({"name": fname, "b64": b64_str})
    if len(processed_list) == 1:
        return names_list[0], processed_list[0]["b64"]
    return " / ".join(names_list), "MULTI_JSON:" + json.dumps(processed_list, ensure_ascii=False)

def extract_legacy_extra_stats(text):
    if not text or str(text).strip() in ["", "無"]:
        return 0, 0.0, 0, 0.0, 0, 0.0, 0, 0.0
    f_cnt, f_min, v_cnt, v_min, r_cnt, r_min, g_cnt, g_min = 0, 0.0, 0, 0.0, 0, 0.0, 0, 0.0
    lines = [l.strip() for l in str(text).split("\n") if l.strip()]
    for line in lines:
        has_gen = bool(re.search(r'(生成驗證|生成照片|生圖|AI照|AI生成|產圖|生成圖片)', line))
        line_without_gen = re.sub(r'(生成驗證照|生成驗證圖片|生成驗證|生成照片)', '', line)
        has_ver = bool(re.search(r'(驗證|過驗證|解驗證|認證)', line_without_gen))
        has_find = bool(re.search(r'(找照片|找圖|抓圖|抓照片|蒐集照片|找頭貼|找生活照|找素材)', line))
        has_ren = bool(re.search(r'(改名|系統改名|改姓名|換名|改帳名)', line))
        active_cats = sum([has_find, has_ver, has_ren, has_gen])
        if active_cats == 0:
            continue
        line_dur = 0.0
        t_rng = re.search(r'(\d{1,2}:\d{2})\s*[-~～至到]\s*(\d{1,2}:\d{2})', line)
        if t_rng:
            line_dur = calc_minutes_str(t_rng.group(1), t_rng.group(2))
        else:
            h_m = re.search(r'(\d+(?:\.\d+)?)\s*(?:小時|[hH]|hr|HR)', line)
            m_m = re.search(r'(\d+(?:\.\d+)?)\s*(?:分鐘|分|min)', line)
            if h_m: line_dur += float(h_m.group(1)) * 60.0
            if m_m: line_dur += float(m_m.group(1))
        clean_line = re.sub(r'\d{1,2}:\d{2}\s*[-~～至到]\s*\d{1,2}:\d{2}', ' ', line)
        clean_line = re.sub(r'\d+(?:\.\d+)?\s*(?:小時|[hH]|hr|HR|分鐘|分|min)', ' ', clean_line)
        matched_vals = {}
        if has_gen:
            m = re.search(r'(?:生成驗證照|生成驗證|生成照片|生圖|AI照|AI生成|生成圖片)[^0-9]{0,6}(\d+)', clean_line) or (re.search(r'(\d+)\s*(?:張|個|隻|組|筆|p|P)', clean_line) if active_cats == 1 else None)
            if m and 0 < int(m.group(1)) < 10000: matched_vals["gen"] = int(m.group(1))
        if has_ren:
            m = re.search(r'(?:系統改名|改名字|改名|改姓名|換名)[^0-9]{0,6}(\d+)', clean_line) or (re.search(r'(\d+)\s*(?:隻|支|個|帳|號|筆|台)', clean_line) if active_cats == 1 else None)
            if m and 0 < int(m.group(1)) < 10000: matched_vals["ren"] = int(m.group(1))
        if has_find:
            m = re.search(r'(?:找照片|找圖|抓圖|抓照片|找頭貼|找生活照|找素材)[^0-9]{0,6}(\d+)', clean_line) or (re.search(r'(\d+)\s*(?:張|個|隻|組|筆|p|P)', clean_line) if active_cats == 1 else None)
            if m and 0 < int(m.group(1)) < 10000: matched_vals["find"] = int(m.group(1))
        if has_ver:
            clean_no_gen = re.sub(r'(?:生成驗證照|生成驗證|生成照片)[^0-9]{0,6}\d+', ' ', clean_line)
            m = re.search(r'(?:驗證照片|過驗證|解驗證|驗證|認證)[^0-9]{0,6}(\d+)', clean_no_gen) or (re.search(r'(\d+)\s*(?:張|個|隻|組|筆|號|支)', clean_no_gen) if active_cats == 1 else None)
            if m and 0 < int(m.group(1)) < 10000: matched_vals["ver"] = int(m.group(1))
        if matched_vals:
            share_dur = round(line_dur / len(matched_vals), 1) if line_dur > 0 else 0.0
            if "find" in matched_vals: f_cnt += matched_vals["find"]; f_min += share_dur
            if "ver" in matched_vals: v_cnt += matched_vals["ver"]; v_min += share_dur
            if "ren" in matched_vals: r_cnt += matched_vals["ren"]; r_min += share_dur
            if "gen" in matched_vals: g_cnt += matched_vals["gen"]; g_min += share_dur
    return f_cnt, round(f_min, 1), v_cnt, round(v_min, 1), r_cnt, round(r_min, 1), g_cnt, round(g_min, 1)

def resolve_extra_metrics_row(r):
    fc, fm = safe_int(r.get("找照片數量", 0)), safe_float(r.get("找照片分鐘", 0))
    vc, vm = safe_int(r.get("驗證照片數量", 0)), safe_float(r.get("驗證照片分鐘", 0))
    rc, rm = safe_int(r.get("系統改名數量", 0)), safe_float(r.get("系統改名分鐘", 0))
    gc, gm = safe_int(r.get("生成驗證照數量", 0)), safe_float(r.get("生成驗證照分鐘", 0))
    is_legacy_parsed = False
    if fc == 0 and vc == 0 and rc == 0 and gc == 0:
        l_fc, l_fm, l_vc, l_vm, l_rc, l_rm, l_gc, l_gm = extract_legacy_extra_stats(r.get("操台外處理事項", ""))
        if any([l_fc > 0, l_vc > 0, l_rc > 0, l_gc > 0]):
            fc, fm, vc, vm, rc, rm, gc, gm = l_fc, l_fm, l_vc, l_vm, l_rc, l_rm, l_gc, l_gm
            is_legacy_parsed = True
    f_rate = round(fc / (fm / 60.0), 1) if (fc > 0 and fm > 0) else 0.0
    v_rate = round(vc / (vm / 60.0), 1) if (vc > 0 and vm > 0) else 0.0
    r_rate = round(rc / (rm / 60.0), 1) if (rc > 0 and rm > 0) else 0.0
    g_rate = round(gc / (gm / 60.0), 1) if (gc > 0 and gm > 0) else 0.0
    return pd.Series([int(fc), float(fm), float(f_rate), int(vc), float(vm), float(v_rate), int(rc), float(rm), float(r_rate), int(gc), float(gm), float(g_rate), bool(is_legacy_parsed)])

def calc_weighted_hourly_rate(sub_df, cnt_col, min_col):
    valid = sub_df[(sub_df[cnt_col] > 0) & (sub_df[min_col] > 0)]
    if valid.empty:
        return 0.0
    tot_c, tot_m = float(valid[cnt_col].sum()), float(valid[min_col].sum())
    return round(tot_c / (tot_m / 60.0), 1) if tot_m > 0 else 0.0

def format_shifts_display(ws_val, we_val, sep=" / "):
    if str(ws_val).strip() == "補打紀錄":
        return "管理員補打(不計出勤工時)"
    l1 = [extract_hhmm(x) for x in str(ws_val).split("\n") if extract_hhmm(x)]
    l2 = [extract_hhmm(x) for x in str(we_val).split("\n") if extract_hhmm(x)]
    if not l1 or not l2:
        return f"{ws_val} ~ {we_val}"
    pairs = []
    for idx, (a, b) in enumerate(zip(l1, l2)):
        try:
            t1 = datetime.datetime.strptime(a, "%H:%M").time()
            t2 = datetime.datetime.strptime(b, "%H:%M").time()
            cross = "(跨日)" if t2 < t1 else ""
        except:
            cross = ""
        pairs.append(f"第{idx+1}段 {a}~{b}{cross}" if len(l1) > 1 else f"{a}~{b}{cross}")
    return sep.join(pairs)

def is_caotai_row_complaint(r):
    if str(r.get("有無客訴", "")).strip() == "有":
        return True
    return str(r.get("直播中客訴", "")).strip() not in ["", "無", "否"]

def parse_time_safe(t_str, default_time=datetime.time(9, 0)):
    try:
        clean_s = extract_hhmm(t_str)
        return datetime.datetime.strptime(clean_s, "%H:%M").time() if clean_s else default_time
    except:
        return default_time

def parse_date_safe(d_str):
    try:
        return pd.to_datetime(str(d_str).strip()).date()
    except:
        return get_tw_today()

def normalize_date_str(d_str):
    try:
        return pd.to_datetime(str(d_str).strip()).strftime("%Y-%m-%d")
    except:
        return str(d_str).strip()

def parse_vals_to_df(all_vals):
    if not all_vals or len(all_vals) <= 1:
        return pd.DataFrame()
    raw_headers = [EN_TO_ZH_MAP.get(h.strip(), h.strip()) for h in all_vals[0]]
    valid_cols, clean_headers, seen = [], [], set()
    for i, h in enumerate(raw_headers):
        if h != "" and h not in seen:
            valid_cols.append(i)
            clean_headers.append(h)
            seen.add(h)
    data = []
    for r in all_vals[1:]:
        if not any(str(cell).strip() for cell in r):
            continue
        row_padded = r + [""] * max(0, len(raw_headers) - len(r))
        data.append([row_padded[i] for i in valid_cols])
    df = pd.DataFrame(data, columns=clean_headers)
    if "回報日期" in df.columns:
        df["回報日期"] = df["回報日期"].apply(normalize_date_str)
    return df

# ================= 2. 資料庫連線、直播台清單與快取 =================
def beautify_google_sheet(ws, num_cols):
    try:
        ws.freeze(rows=1)
        end_col = col_num_to_letter(min(num_cols, 26))
        ws.format(f"A1:{end_col}1", {
            "backgroundColor": {"red": 0.12, "green": 0.31, "blue": 0.47},
            "textFormat": {"foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}, "bold": True, "fontSize": 11},
            "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE"
        })
        ws.format(f"A2:{end_col}500", {"wrapStrategy": "WRAP", "verticalAlignment": "TOP"})
    except:
        pass

@st.cache_resource
def get_worksheets_cached():
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=scopes)
    client = gspread.authorize(creds)
    sh = client.open(st.secrets.get("sheet_name", "黃金部門工作回報系統"))
    ws_users = sh.worksheet("users")
    ws_reports = sh.worksheet("reports")
    try:
        ws_compact = sh.worksheet("📊 每日作業總覽")
    except:
        ws_compact = sh.add_worksheet(title="📊 每日作業總覽", rows="1000", cols="14")
        ws_compact.append_row(COMPACT_HEADERS)
    try:
        ws_comp = sh.worksheet("🚨 客訴與異常紀錄")
    except:
        ws_comp = sh.add_worksheet(title="🚨 客訴與異常紀錄", rows="500", cols="12")
        ws_comp.append_row(COMPLAINT_HEADERS)
    try:
        ws_caotai = sh.worksheet("caotai_reports")
    except:
        ws_caotai = sh.add_worksheet(title="caotai_reports", rows="1000", cols="55")
        ws_caotai.append_row(CAOTAI_HEADERS)
        try: ws_caotai.hide()
        except: pass
    try:
        ws_caotai_compact = sh.worksheet("🎛️ 操台作業總覽")
    except:
        ws_caotai_compact = sh.add_worksheet(title="🎛️ 操台作業總覽", rows="1000", cols="25")
        ws_caotai_compact.append_row(CAOTAI_COMPACT_HEADERS)
        beautify_google_sheet(ws_caotai_compact, len(CAOTAI_COMPACT_HEADERS))
    try:
        ws_caotai_comp = sh.worksheet("🚨 操台客訴紀錄")
    except:
        ws_caotai_comp = sh.add_worksheet(title="🚨 操台客訴紀錄", rows="500", cols="14")
        ws_caotai_comp.append_row(CAOTAI_COMPLAINT_HEADERS)
        beautify_google_sheet(ws_caotai_comp, len(CAOTAI_COMPLAINT_HEADERS))
    try:
        ws_streams = sh.worksheet("stream_list")
    except:
        ws_streams = sh.add_worksheet(title="stream_list", rows="500", cols="3")
        init_rows = [["直播台名稱", "新增人員", "新增時間"]] + [[s, "系統預設", ""] for s in DEFAULT_STREAMS]
        ws_streams.update(raw=False, range_name=f"A1:C{len(init_rows)}", values=init_rows)

    return ws_users, ws_reports, ws_compact, ws_comp, ws_caotai, ws_caotai_compact, ws_caotai_comp, ws_streams

@st.cache_data(ttl=180)
def load_stream_list():
    ws_streams = get_worksheets_cached()[7]
    for attempt in range(3):
        try:
            col_vals = ws_streams.col_values(1)
            db_streams = [x.strip() for x in col_vals[1:] if x.strip() and x.strip() not in ["直播台名稱", "問題類型"]]
            merged, seen = [], set()
            for s in db_streams + DEFAULT_STREAMS:
                if s and s not in seen:
                    merged.append(s)
                    seen.add(s)
            return merged
        except Exception:
            if attempt == 2:
                return DEFAULT_STREAMS[:]
            time.sleep(1.2)

def add_new_stream_to_sheet(new_stream_name, operator_name):
    ws_streams = get_worksheets_cached()[7]
    clean_n = str(new_stream_name).strip()
    if not clean_n:
        return False, "直播台名稱不可為空白！"
    curr_list = load_stream_list()
    if clean_n in curr_list:
        return False, f"「{clean_n}」已經在下拉選單裡囉！"
    ws_streams.append_row([clean_n, operator_name, get_tw_now().strftime("%Y-%m-%d %H:%M:%S")])
    load_stream_list.clear()
    return True, f"✅ 已成功將「{clean_n}」加入直播台下拉選單！"

@st.cache_data(ttl=180)
def load_users_df():
    ws_users = get_worksheets_cached()[0]
    for attempt in range(3):
        try:
            all_vals = ws_users.get_all_values()
            if all_vals and len(all_vals[0]) < 7:
                if ws_users.col_count < 7:
                    ws_users.add_cols(7 - ws_users.col_count)
                ws_users.update(raw=False, range_name="A1:G1", values=[USER_HEADERS])
                all_vals[0] = USER_HEADERS
            df = parse_vals_to_df(all_vals)
            if "帳號" in df.columns and "登入帳號" not in df.columns:
                df.rename(columns={"帳號": "登入帳號", "姓名": "真實姓名"}, inplace=True)
            if not df.empty:
                if "所屬部門" not in df.columns:
                    df["所屬部門"] = "黃金部門"
                else:
                    df["所屬部門"] = df["所屬部門"].apply(lambda x: x.strip() if str(x).strip() else "黃金部門")
            return df
        except Exception as e:
            if attempt == 2: raise e
            time.sleep(1.5)

@st.cache_data(ttl=180)
def load_reports_df():
    ws_reports = get_worksheets_cached()[1]
    for attempt in range(3):
        try: return parse_vals_to_df(ws_reports.get_all_values())
        except Exception as e:
            if attempt == 2: raise e
            time.sleep(1.5)

@st.cache_data(ttl=180)
def load_caotai_df():
    ws_caotai = get_worksheets_cached()[4]
    for attempt in range(3):
        try: return parse_vals_to_df(ws_caotai.get_all_values())
        except Exception as e:
            if attempt == 2: raise e
            time.sleep(1.5)

def clear_all_caches():
    load_users_df.clear()
    load_reports_df.clear()
    load_caotai_df.clear()
    load_stream_list.clear()

def write_dict_to_sheet(ws, expected_headers, data_dict, target_report_id=None):
    for attempt in range(3):
        try:
            if target_report_id is None:
                first_row = ws.row_values(1)
                if not first_row:
                    if ws.col_count < len(expected_headers):
                        ws.add_cols(len(expected_headers) - ws.col_count + 2)
                    ws.append_row(expected_headers)
                    headers = expected_headers
                else:
                    headers = [EN_TO_ZH_MAP.get(h.strip(), h.strip()) for h in first_row]
                    missing_cols = [h for h in expected_headers if h not in headers]
                    if missing_cols:
                        headers = headers + missing_cols
                        if ws.col_count < len(headers):
                            ws.add_cols(len(headers) - ws.col_count + 2)
                        ws.update(raw=False, range_name=f"A1:{col_num_to_letter(len(headers))}1", values=[headers])
                row_to_write = [str(data_dict.get(h, ""))[:49500] if isinstance(data_dict.get(h, ""), str) else data_dict.get(h, "") for h in headers]
                if ws.col_count < len(row_to_write):
                    ws.add_cols(len(row_to_write) - ws.col_count + 2)
                ws.append_row(row_to_write)
                return True
            else:
                first_row = ws.row_values(1)
                headers = [EN_TO_ZH_MAP.get(h.strip(), h.strip()) for h in first_row]
                missing_cols = [h for h in expected_headers if h not in headers]
                if missing_cols:
                    headers = headers + missing_cols
                    if ws.col_count < len(headers):
                        ws.add_cols(len(headers) - ws.col_count + 2)
                    ws.update(raw=False, range_name=f"A1:{col_num_to_letter(len(headers))}1", values=[headers])
                row_to_write = [str(data_dict.get(h, ""))[:49500] if isinstance(data_dict.get(h, ""), str) else data_dict.get(h, "") for h in headers]
                col_ids = ws.col_values(1)
                for idx in range(1, len(col_ids)):
                    if str(col_ids[idx]).strip() == str(target_report_id).strip():
                        r_num = idx + 1
                        ws.update(raw=False, range_name=f"A{r_num}:{col_num_to_letter(len(headers))}{r_num}", values=[row_to_write])
                        return True
                return False
        except Exception as e:
            if attempt == 2:
                raise e
            time.sleep(2)

def delete_existing_same_day_report(ws, username, report_date_str):
    try:
        ids_col = ws.col_values(1)
        dates_col = ws.col_values(3)
        users_col = ws.col_values(4)
        overwritten = False
        target_d = normalize_date_str(report_date_str)
        max_len = min(len(ids_col), len(dates_col), len(users_col))
        for idx in range(max_len - 1, 0, -1):
            r_id_val = str(ids_col[idx]).strip()
            if r_id_val.startswith("CT_ADD_"):
                continue
            if normalize_date_str(dates_col[idx]) == target_d and str(users_col[idx]).strip() == str(username).strip():
                ws.delete_rows(idx + 1)
                overwritten = True
        return overwritten
    except:
        return False

def sync_pretty_sheets(ws_reports, ws_compact, ws_comp, apply_style=False):
    df = parse_vals_to_df(ws_reports.get_all_values())
    compact_rows, comp_rows = [COMPACT_HEADERS], [COMPLAINT_HEADERS]
    if not df.empty:
        for _, r in df.sort_values(by=["回報日期", "送出時間"], ascending=[False, False]).iterrows():
            w_hr = round(calc_minutes_str(r.get("上班時間", "09:00"), r.get("下班時間", "18:00")) / 60.0, 2)
            p_cnt = safe_int(r.get("包貨件數", 0))
            p_dur = safe_float(r.get("包貨總分鐘", 0))
            if p_dur <= 0 and p_cnt > 0:
                p_dur = calc_minutes_str(r.get("包貨開始", "無"), r.get("包貨結束", "無"))
            m_per_p = round(p_dur / p_cnt, 2) if p_cnt > 0 else 0
            cs_min = safe_float(r.get("客服總分鐘", 0)) or calc_minutes_str(r.get("客服開始", "無"), r.get("客服結束", "無"))
            lv_min = safe_float(r.get("直播總分鐘", 0)) or calc_minutes_str(r.get("直播開始", "無"), r.get("直播結束", "無"))
            pack_str = f"{r.get('包貨開始','無')}~{r.get('包貨結束','無')}\n({p_cnt}件 / {m_per_p}分)" if p_cnt > 0 else "無"
            cs_str = f"{r.get('客服開始','無')}~{r.get('客服結束','無')}\n({round(cs_min/60, 1)}小時)" if cs_min > 0 else "無"
            lv_str = f"{r.get('直播開始','無')}~{r.get('直播結束','無')}\n({round(lv_min/60, 1)}小時)" if lv_min > 0 else "無"
            compact_rows.append([
                str(r.get("回報日期", "")), str(r.get("姓名", "")),
                f"{r.get('上班時間', '')} ~ {r.get('下班時間', '')}\n({w_hr}小時)",
                pack_str, str(safe_int(r.get("寄貨件數", 0))), cs_str, lv_str,
                str(r.get("今日處理事項", ""))[:45000], str(r.get("提案改善", ""))[:45000] or "無",
                str(r.get("對同仁想法", ""))[:45000] or "無", str(r.get("有無客訴", "無")), str(r.get("回報單號", ""))
            ])
            if r.get("有無客訴") == "有" or r.get("有無8D") == "是":
                comp_rows.append([
                    str(r.get("回報日期", "")), str(r.get("姓名", "")), str(r.get("客訴_Who", "")),
                    str(r.get("客訴_Where", "")), str(r.get("客訴_When", "")), str(r.get("客訴_What", ""))[:45000],
                    str(r.get("客訴_Why", ""))[:45000], str(r.get("客訴_How", ""))[:45000], str(r.get("有無8D", "否")),
                    str(r.get("8D檔名", "")), str(r.get("回報單號", ""))
                ])
    if ws_compact.col_count < len(COMPACT_HEADERS):
        ws_compact.add_cols(len(COMPACT_HEADERS) - ws_compact.col_count + 1)
    ws_compact.clear(); ws_compact.update(compact_rows)
    if ws_comp.col_count < len(COMPLAINT_HEADERS):
        ws_comp.add_cols(len(COMPLAINT_HEADERS) - ws_comp.col_count + 1)
    ws_comp.clear(); ws_comp.update(comp_rows)
    if apply_style:
        beautify_google_sheet(ws_compact, len(COMPACT_HEADERS))
        beautify_google_sheet(ws_comp, len(COMPLAINT_HEADERS))

def find_user_row_idx(ws_users, target_username):
    for idx, val in enumerate(ws_users.col_values(1)):
        if idx > 0 and val.strip() == str(target_username).strip():
            return idx + 1
    return None

def delete_report_by_id(ws_reports, ws_compact, ws_comp, target_report_id):
    col_vals = ws_reports.col_values(1)
    deleted = False
    for idx in range(len(col_vals) - 1, 0, -1):
        if str(col_vals[idx]).strip() == str(target_report_id).strip():
            ws_reports.delete_rows(idx + 1)
            deleted = True
    if deleted:
        clear_all_caches()
    return deleted

def delete_caotai_by_id(ws_caotai, ws_caotai_compact, ws_caotai_comp, target_report_id):
    col_vals = ws_caotai.col_values(1)
    deleted = False
    for idx in range(len(col_vals) - 1, 0, -1):
        if str(col_vals[idx]).strip() == str(target_report_id).strip():
            ws_caotai.delete_rows(idx + 1)
            deleted = True
    if deleted:
        clear_all_caches()
    return deleted

def get_quarter_label(date_str):
    try:
        dt = pd.to_datetime(date_str)
        return f"{dt.year}-Q{(dt.month - 1) // 3 + 1}"
    except:
        return "未知季度"

def style_excel_File(writer):
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    for sheet_name in writer.sheets:
        ws = writer.sheets[sheet_name]
        ws.views.sheetView[0].showGridLines = True
        for col in ws.columns:
            max_len = 0
            col_letter = col[0].column_letter
            for cell in col:
                cell.alignment = Alignment(wrap_text=True, vertical="center")
                if cell.row == 1:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                lines = str(cell.value or "").split("\n")
                line_max = max([len(l.encode("utf-8")) for l in lines]) if lines else 0
                if line_max > max_len:
                    max_len = line_max
            ws.column_dimensions[col_letter].width = min(max(max_len * 0.65 + 4, 12), 48)

def send_reset_email(receiver_email, new_pass):
    try:
        sender_email = st.secrets["smtp"]["sender_email"]
        sender_password = st.secrets["smtp"]["app_password"]
        msg = MIMEText(f"您好，\n\n您的「每日工作回報系統」密碼已重設。\n臨時新密碼為：{new_pass}\n\n請登入後至左側選單「修改密碼」更新。", "plain", "utf-8")
        msg["Subject"] = "【系統通知】每日工作回報系統 - 密碼重設"
        msg["From"] = sender_email
        msg["To"] = receiver_email
        server = smtplib.SMTP("smtp.gmail.com", 587)
        server.starttls()
        server.login(sender_email, sender_password)
        server.sendmail(sender_email, [receiver_email], msg.as_string())
        server.quit()
        return True
    except Exception as e:
        st.error(f"郵件發送失敗：{e}")
        return False

def render_stream_manager_box(operator_name, box_key="sm"):
    with st.expander("➕ 【管理員專屬】新增直播台名稱至下拉選單（新增後全體同仁立即可選）"):
        sm_c1, sm_c2 = st.columns([3, 1.2])
        new_sn = sm_c1.text_input("輸入要新增的直播台名稱", placeholder="例如：某某嚴選直播台", key=f"new_sn_inp_{box_key}")
        sm_c2.write("")
        if sm_c2.button("➕ 立即新增直播台", key=f"new_sn_btn_{box_key}", type="primary", use_container_width=True):
            ok, msg = add_new_stream_to_sheet(new_sn, operator_name)
            if ok:
                st.success(msg)
                time.sleep(0.5)
                st.rerun()
            else:
                st.warning(msg)
        st.caption(f"目前下拉選單內共有 **{len(load_stream_list())}** 個直播台選項。")

# ================= 3. 狀態管理與防掉線自動登入 =================
for k, v in {
    "logged_in": False, "user_info": {}, "task_rows": 3,
    "ct_shift_rows": 1, "ct_task_rows": 3, "ct_stream_rows": 1, "ct_handover_rows": 1,
    "mgr_add_rows": 1, "mgr_add_ver": 0, "mgr_add_msg": "",
    "form_ver": 0, "submit_success_msg": "", "confirm_del_id": None, "edit_report_id": None,
    "verify_edit_id": None
}.items():
    if k not in st.session_state:
        st.session_state[k] = v

if not st.session_state.logged_in:
    saved_u = st.query_params.get("u", "")
    saved_t = st.query_params.get("t", "")
    if saved_u and saved_t:
        try:
            users_df = load_users_df()
            if not users_df.empty and saved_u in users_df["登入帳號"].values:
                urow = users_df[users_df["登入帳號"] == saved_u].iloc[0]
                if saved_t == make_auth_token(saved_u, urow["密碼雜湊"]):
                    st.session_state.logged_in = True
                    st.session_state.user_info = {
                        "username": urow["登入帳號"], "password_hash": urow["密碼雜湊"],
                        "name": urow["真實姓名"], "email": urow["綁定信箱"],
                        "role": urow["系統權限"], "dept": urow.get("所屬部門", "黃金部門")
                    }
        except:
            pass

# ================= 4. 未登入畫面 =================
if not st.session_state.logged_in:
    st.title("📝 每日工作回報系統")
    tab1, tab2, tab3 = st.tabs(["🔑 登入系統", "📝 新人註冊", "❓ 忘記密碼"])
    
    with tab1:
        st.subheader("員工 / 管理員登入")
        with st.form("login_form"):
            login_user = st.text_input("帳號")
            login_pass = st.text_input("密碼", type="password")
            login_submit = st.form_submit_button("🔑 登入系統", type="primary", use_container_width=True)
        if login_submit:
            with st.spinner("🔄 正在驗證帳號..."):
                users_df = load_users_df()
                if not users_df.empty and login_user.strip() in users_df["登入帳號"].values:
                    user_row = users_df[users_df["登入帳號"] == login_user.strip()].iloc[0]
                    if user_row["密碼雜湊"] == hash_password(login_pass.strip()):
                        st.session_state.logged_in = True
                        st.session_state.user_info = {
                            "username": user_row["登入帳號"], "password_hash": user_row["密碼雜湊"],
                            "name": user_row["真實姓名"], "email": user_row["綁定信箱"],
                            "role": user_row["系統權限"], "dept": user_row.get("所屬部門", "黃金部門")
                        }
                        st.query_params["u"] = user_row["登入帳號"]
                        st.query_params["t"] = make_auth_token(user_row["登入帳號"], user_row["密碼雜湊"])
                        st.rerun()
                    else:
                        st.error("❌ 密碼錯誤！")
                else:
                    st.error("❌ 找不到此帳號，請先切換至「📝 新人註冊」建立帳號！")

    with tab2:
        st.subheader("註冊新帳號")
        with st.form("register_form"):
            reg_dept = st.selectbox("請選擇您的所屬部門", ["黃金部門", "操台部門", "跨部門(兩部門皆可填寫)"])
            reg_name = st.text_input("真實姓名 (將自動綁定未來的回報單)")
            reg_email = st.text_input("常用信箱 (忘記密碼寄信用，請務必填寫正確)")
            reg_user = st.text_input("設定登入帳號")
            reg_pass1 = st.text_input("設定密碼", type="password")
            reg_pass2 = st.text_input("再次確認密碼", type="password")
            reg_submit = st.form_submit_button("📝 立即註冊帳號", type="primary", use_container_width=True)
        if reg_submit:
            if not all([reg_name.strip(), reg_email.strip(), reg_user.strip(), reg_pass1.strip(), reg_pass2.strip()]):
                st.warning("⚠️ 所有欄位皆為必填！")
            elif reg_pass1 != reg_pass2:
                st.error("❌ 兩次輸入的密碼不一致，請重新確認！")
            else:
                with st.spinner("🔄 正在建立您的帳號..."):
                    ws_users = get_worksheets_cached()[0]
                    users_df = load_users_df()
                    if not users_df.empty and reg_user.strip() in users_df["登入帳號"].values:
                        st.error("❌ 此帳號已被註冊，請換一個！")
                    else:
                        if ws_users.col_count < 7:
                            ws_users.add_cols(7 - ws_users.col_count)
                        ws_users.append_row([
                            reg_user.strip(), hash_password(reg_pass1.strip()), reg_name.strip(),
                            reg_email.strip(), "staff", get_tw_now().strftime("%Y-%m-%d %H:%M:%S"), reg_dept
                        ])
                        clear_all_caches()
                        st.success(f"✅ 註冊成功（所屬部門：{reg_dept}）！請切換至左上角「🔑 登入系統」進行登入。")

    with tab3:
        st.subheader("忘記密碼 / 重新寄送臨時密碼")
        with st.form("fp_form"):
            fp_user = st.text_input("請輸入您的帳號")
            fp_email = st.text_input("請輸入註冊時綁定的信箱")
            fp_submit = st.form_submit_button("📧 寄送重設密碼信", type="primary")
        if fp_submit:
            with st.spinner("🔄 正在驗證信箱並發送郵件..."):
                ws_users = get_worksheets_cached()[0]
                users_df = load_users_df()
                if not users_df.empty:
                    match = users_df[(users_df["登入帳號"] == fp_user.strip()) & (users_df["綁定信箱"] == fp_email.strip())]
                    if not match.empty:
                        new_temp_pass = ''.join(random.choices(string.ascii_letters + string.digits, k=8))
                        row_idx = find_user_row_idx(ws_users, fp_user.strip())
                        if row_idx:
                            ws_users.update_cell(row_idx, 2, hash_password(new_temp_pass))
                            clear_all_caches()
                            if send_reset_email(fp_email.strip(), new_temp_pass):
                                st.success("✅ 臨時新密碼已寄出！請至信箱收信並重新登入。")
                    else:
                        st.error("❌ 帳號與綁定信箱不符合！")
                else:
                    st.error("❌ 系統尚無使用者資料！")

# ================= 5. 已登入畫面（三級權限分流） =================
else:
    try:
        ws_users, ws_reports, ws_compact, ws_comp, ws_caotai, ws_caotai_compact, ws_caotai_comp, ws_streams = get_worksheets_cached()
    except Exception:
        st.warning("⏳ 系統正在冷卻連線頻率，請等待約 10 秒後按 F5 重新整理網頁（登入狀態已鎖定保護，不會被登出）！")
        st.stop()

    user = st.session_state.user_info
    is_super = is_super_admin_user(user)
    is_mgr = is_any_admin_user(user)

    user_dept = "跨部門(兩部門皆可填寫)" if is_super else user.get("dept", "操台部門")

    role_badge = "🌟 最高管理員 (全權限)" if is_super else ("🛡️ 一般管理員 (核對/補打/新增直播台)" if is_mgr else f"👤 {user_dept}")
    st.sidebar.title(f"👋 您好，{user['name']}")
    st.sidebar.caption(f"身份：{role_badge}")
    st.sidebar.caption(f"🕒 台灣時間：{get_tw_now().strftime('%Y-%m-%d %H:%M')}")
    st.sidebar.success("🔒 防掉線保護已啟動（重整不登出）")
    
    menu_options = []
    if is_super:
        menu_options.append("📊 主管後台數據中心")
    if is_mgr:
        menu_options.append("📋 操台時數核對與匯出專頁")
    if is_super:
        menu_options.append("👥 帳號與權限管理")

    if user_dept in ["黃金部門", "跨部門(兩部門皆可填寫)"]:
        menu_options.append("📝 黃金部門 - 每日工作回報")
    if user_dept in ["操台部門", "跨部門(兩部門皆可填寫)"] or (is_mgr and not is_super and user_dept == "操台部門"):
        if "🎛️ 操台部門 - 每日工作回報" not in menu_options:
            menu_options.append("🎛️ 操台部門 - 每日工作回報")
    menu_options.append("🔒 修改密碼")
        
    choice = st.sidebar.radio("功能選單", menu_options)
    
    if st.sidebar.button("🚪 登出系統"):
        st.session_state.logged_in = False
        st.session_state.user_info = {}
        st.query_params.clear()
        st.rerun()

    # =========================================================================
    # ---------------- 專頁：📋 操台時數核對與匯出專頁 ----------------
    # =========================================================================
    if choice == "📋 操台時數核對與匯出專頁" and is_mgr:
        curr_ym = get_tw_today().strftime("%Y-%m")
        vh1, vh2 = st.columns([3.5, 1.2])
        vh1.title("📋 操台時數核對、補打與匯出專頁")
        with vh2:
            st.write("")
            if st.button("🔄 立即刷新操台最新數據", use_container_width=True):
                clear_all_caches()
                st.rerun()

        if st.session_state.mgr_add_msg:
            st.success(st.session_state.mgr_add_msg)
            st.session_state.mgr_add_msg = ""

        st.caption("⏱️ **時數計算規則**：依起訖時間「過 20 分鐘算半小時」自動進位；若同台配置 2～4 人協作，顯示為 **`3H*2=6H`** 並累加入總表。操作人員欄僅作備註顯示（如 `小明3H/小華2H`）。")

        all_streams_master = load_stream_list()
        stream_sel_opts = ["請選擇直播台..."] + all_streams_master

        render_stream_manager_box(user["name"], box_key="verify_page")

        with st.expander("➕ 【管理員專屬】直接補打／代填漏報之操台紀錄（免填日常打卡，直接計入操台總表且不覆蓋原日報）", expanded=False):
            st.info("💡 當同仁忘記填報或少填某一台時，管理員可在此直接補打！若超過兩組以上人員操台，由一筆代表填寫並在操作人員欄備註（如：`小明3H/小華2H`）即可。")
            mv = st.session_state.mgr_add_ver

            mb_c1, mb_c2, _ = st.columns([1.8, 1.5, 3.5])
            if mb_c1.button(f"➕ 增加一筆同日補打台數 (目前 {st.session_state.mgr_add_rows} 台)", key="m_add_r_btn", use_container_width=True):
                st.session_state.mgr_add_rows += 1
                st.rerun()
            if mb_c2.button("➖ 減少最後一台", key="m_sub_r_btn", disabled=(st.session_state.mgr_add_rows <= 1), use_container_width=True):
                st.session_state.mgr_add_rows = max(1, st.session_state.mgr_add_rows - 1)
                st.rerun()

            m_top1, m_top2 = st.columns([1.5, 3.5])
            m_date = m_top1.date_input("📅 補打歸屬日期 *", get_tw_today(), key=f"ma_dt_{mv}")
            m_note = m_top2.text_input("📝 補打備註說明 (選填)", placeholder="例如：漏報由管理員核對補登", key=f"ma_nt_{mv}")

            mgr_backfill_items = []
            for m_i in range(st.session_state.mgr_add_rows):
                with st.container(border=True):
                    mc1, mc2, mc3, mc4, mc5, mc6 = st.columns([2.2, 1.05, 1.05, 1.05, 2.0, 1.65])
                    m_sn_sel = mc1.selectbox(f"🎥 直播台名稱 #{m_i+1} *", stream_sel_opts, index=0, key=f"ma_sn_{mv}_{m_i}")
                    m_sn = "" if m_sn_sel == "請選擇直播台..." else m_sn_sel
                    m_st = mc2.time_input(f"開始時間 #{m_i+1} *", datetime.time(19, 0), step=60, key=f"ma_st_{mv}_{m_i}")
                    m_ed = mc3.time_input(f"結束時間 #{m_i+1} *", datetime.time(22, 0), step=60, key=f"ma_ed_{mv}_{m_i}")
                    m_mult = mc4.selectbox(
                        f"計費人數 #{m_i+1}",
                        [1, 2, 3, 4],
                        index=0,
                        format_func=lambda x: f"{x} 人" if x == 1 else f"{x} 人 (*{x})",
                        key=f"ma_mult_{mv}_{m_i}"
                    )
                    m_ops = mc5.text_input(
                        f"👤 實際操作人員備註 #{m_i+1} *",
                        placeholder="如：小明 或 小明3H/小華2H",
                        key=f"ma_ops_{mv}_{m_i}"
                    )
                    
                    raw_m_val = calc_minutes(m_st, m_ed)
                    base_h_val = calc_op_hours_20min_rule(raw_m_val)
                    tot_h_val = round(base_h_val * m_mult, 1)
                    f_disp_val = format_op_formula(base_h_val, m_mult)
                    is_cr_val = (m_ed < m_st)
                    with mc6:
                        st.write("")
                        st.success(f"{'🌙跨日｜' if is_cr_val else ''}{int(raw_m_val)}分 ➔ **{f_disp_val}**")

                    mgr_backfill_items.append({
                        "idx": m_i + 1, "stream": m_sn, "start": m_st, "end": m_ed,
                        "cross": is_cr_val, "raw_min": int(round(raw_m_val)),
                        "base_hours": base_h_val, "multiplier": m_mult,
                        "hours": tot_h_val, "operators": m_ops.strip()
                    })

            if st.button("🚀 確認無誤，立即寫入補打操台紀錄", type="primary", use_container_width=True, key="ma_submit_btn"):
                miss_m = next((x["idx"] for x in mgr_backfill_items if not x["stream"] or not x["operators"]), None)
                if miss_m is not None:
                    st.error(f"❌ 補打第 #{miss_m} 台請務必選擇「直播台名稱」並填寫「實際操作人員備註」！")
                else:
                    with st.spinner("🔄 正在寫入補打操台紀錄..."):
                        sess_json = []
                        for x in mgr_backfill_items:
                            sess_json.append({
                                "stream": x["stream"],
                                "start": x["start"].strftime("%H:%M"),
                                "end": x["end"].strftime("%H:%M"),
                                "cross": x["cross"],
                                "raw_min": x["raw_min"],
                                "base_hours": x["base_hours"],
                                "multiplier": x["multiplier"],
                                "hours": x["hours"],
                                "operators": x["operators"]
                            })
                        opts_summary, names_joined, op_hr = build_op_time_summary_from_sessions(sess_json)
                        clean_op_list = extract_clean_operator_names(mgr_backfill_items[0]["operators"])
                        first_op_name = clean_op_list[0] if clean_op_list else user["name"]
                        clean_mdate = normalize_date_str(m_date)
                        now_tw = get_tw_now()
                        add_rid = f"CT_ADD_{now_tw.strftime('%Y%m%d%H%M%S')}_{user['username']}"
                        note_text = m_note.strip() or f"由管理員 {user['name']} 補登操台時數"

                        backfill_dict = {
                            "回報單號": add_rid,
                            "送出時間": now_tw.strftime("%Y-%m-%d %H:%M:%S"),
                            "回報日期": clean_mdate,
                            "帳號": f"mgr_add_{user['username']}",
                            "姓名": first_op_name,
                            "工作機或賴名稱": f"管理員補單({user['name']})",
                            "上班時間": "補打紀錄",
                            "下班時間": "補打紀錄",
                            "上班總分鐘": 0,
                            "上班總時數(小時)": 0,
                            "有無操台": "有",
                            "直播台名稱": names_joined,
                            "直播台粉專網址": "管理員補登",
                            "操台時間": opts_summary,
                            "操台時數(小時)": op_hr,
                            "總留言_點讚_分享": "管理員補登",
                            "直播需求": note_text,
                            "直播需求是否達成": "管理員補登",
                            "有無客訴": "無",
                            "直播中客訴": "無",
                            "操台外處理事項": f"【管理員補打紀錄】{note_text}",
                            "找照片數量": 0, "找照片分鐘": 0, "每小時找照片數": 0,
                            "驗證照片數量": 0, "驗證照片分鐘": 0, "每小時驗證照片數": 0,
                            "系統改名數量": 0, "系統改名分鐘": 0, "每小時系統改名數": 0,
                            "生成驗證照數量": 0, "生成驗證照分鐘": 0, "每小時生成驗證照數": 0,
                            "直播台整體操台感受": note_text,
                            "主管提醒改善事項": "無",
                            "提案改善": "無",
                            "有無8D": "否",
                            "操台結構JSON": json.dumps(sess_json, ensure_ascii=False),
                            "前段交接紀錄": "無"
                        }
                        write_dict_to_sheet(ws_caotai, CAOTAI_HEADERS, backfill_dict)
                        clear_all_caches()
                        st.session_state.mgr_add_rows = 1
                        st.session_state.mgr_add_ver += 1
                        st.session_state.mgr_add_msg = f"✅ 已成功補打 {clean_mdate}【{names_joined}】計入總時數 {format_hours_clean(op_hr)}H（備註人員：{mgr_backfill_items[0]['operators']}）！"
                        st.rerun()

        df_ct_raw = load_caotai_df()

        if df_ct_raw.empty:
            st.info("目前尚無任何操台回報紀錄。")
        else:
            flat_records = []
            handover_logs = []
            df_ct_sorted_asc = df_ct_raw.sort_values(by=["回報日期", "送出時間"], ascending=[True, True]).reset_index(drop=True)

            for _, r in df_ct_sorted_asc.iterrows():
                r_id = str(r.get("回報單號", ""))
                r_date = normalize_date_str(r.get("回報日期", ""))
                r_ym = r_date[:7]
                is_mgr_backfill = r_id.startswith("CT_ADD_")
                reporter_raw = str(r.get("姓名", "")).strip()
                reporter = f"{reporter_raw} (管理員補登)" if is_mgr_backfill else reporter_raw

                ho_txt = str(r.get("前段交接紀錄", "")).strip()
                if ho_txt and ho_txt != "無":
                    handover_logs.append({
                        "回報日期": r_date, "月份": r_ym, "填表同仁": reporter_raw,
                        "前段交接明細(不計入總時數)": ho_txt, "回報單號": r_id
                    })

                sessions = parse_caotai_sessions_from_row(r)
                for s_i, sess in enumerate(sessions):
                    st_str, ed_str = sess["start"], sess["end"]
                    cr_tag = "(跨日)" if sess["cross"] else ""
                    time_range_str = f"{st_str}~{ed_str}{cr_tag}" if (st_str and ed_str) else str(r.get("操台時間", "")).strip()
                    flat_records.append({
                        "回報單號": r_id,
                        "台序": s_i + 1,
                        "月份": r_ym,
                        "日期": r_date,
                        "直播台名稱": sess["stream"],
                        "時間區間": time_range_str,
                        "開始時間": st_str,
                        "結束時間": ed_str,
                        "實際分鐘": sess["raw_min"],
                        "單場時數(H)": sess["base_hours"],
                        "計費人數": sess["multiplier"],
                        "時數顯示": sess["formula_str"],
                        "計入總時數(H)": sess["hours"],
                        "操作人員(備註)": sess["operators"],
                        "來源/結算人": reporter
                    })

            df_flat = pd.DataFrame(flat_records)
            avail_months = ["全部月份"] + sorted(list(set((df_flat["月份"].unique().tolist() if not df_flat.empty else []) + [curr_ym])), reverse=True)

            st.markdown("### 🔍 篩選條件設定（可依月份、直播台、人員或日期個別篩選與匯出）")
            vf1, vf2, vf3, vf4 = st.columns(4)
            sel_v_ym = vf1.selectbox("📅 1. 選擇月份 (預設當月)", avail_months, index=avail_months.index(curr_ym), key="vf_ym")

            df_ym_sub = df_flat[df_flat["月份"] == sel_v_ym].copy() if (not df_flat.empty and sel_v_ym != "全部月份") else df_flat.copy()

            if not df_ym_sub.empty:
                df_ym_sub = df_ym_sub.sort_values(by=["日期", "開始時間", "直播台名稱"], ascending=[True, True, True]).reset_index(drop=True)
                df_ym_sub["同台當月累計(H)"] = df_ym_sub.groupby(["月份", "直播台名稱"])["計入總時數(H)"].cumsum().round(1)

            stream_filter_opts = ["全部直播台"] + (sorted(df_ym_sub["直播台名稱"].unique().tolist()) if not df_ym_sub.empty else [])
            sel_v_stream = vf2.selectbox("🎥 2. 篩選直播台", stream_filter_opts, key="vf_st")

            op_names_set = set()
            if not df_ym_sub.empty:
                for op_str in df_ym_sub["操作人員(備註)"]:
                    for clean_p in extract_clean_operator_names(op_str):
                        op_names_set.add(clean_p)
            op_filter_opts = ["全部人員"] + sorted(list(op_names_set))
            sel_v_op = vf3.selectbox("👤 3. 篩選操作人員", op_filter_opts, key="vf_op")

            date_filter_opts = ["全部日期"] + (sorted(df_ym_sub["日期"].unique().tolist(), reverse=True) if not df_ym_sub.empty else [])
            sel_v_date = vf4.selectbox("📆 4. 篩選特定日期", date_filter_opts, key="vf_dt")

            df_v_show = df_ym_sub.copy()
            if not df_v_show.empty:
                if sel_v_stream != "全部直播台":
                    df_v_show = df_v_show[df_v_show["直播台名稱"] == sel_v_stream]
                if sel_v_op != "全部人員":
                    df_v_show = df_v_show[df_v_show["操作人員(備註)"].apply(lambda x: sel_v_op in extract_clean_operator_names(x) or sel_v_op in str(x))]
                if sel_v_date != "全部日期":
                    df_v_show = df_v_show[df_v_show["日期"] == sel_v_date]

            st.divider()
            if df_v_show.empty:
                st.info(f"📅 在目前篩選條件（{sel_v_ym} / {sel_v_stream} / {sel_v_op} / {sel_v_date}）下尚無最終結算操台紀錄。")
            else:
                vk1, vk2, vk3, vk4 = st.columns(4)
                vk1.metric("🎬 篩選場次總筆數", f"{len(df_v_show)} 場")
                vk2.metric("⏱️ 篩選區間累加總時數", f"{format_hours_clean(df_v_show['計入總時數(H)'].sum())} H")
                vk3.metric("🎥 涉及直播台數量", f"{df_v_show['直播台名稱'].nunique()} 台")
                vk4.metric("📅 涵蓋天數", f"{df_v_show['日期'].nunique()} 天")

                # 1. 各直播台當月累加時數總表
                st.subheader(f"📊 各直播台【{sel_v_ym}】累加總時數彙整表")
                stream_sum_df = df_v_show.groupby("直播台名稱", as_index=False).agg(
                    開播場次數=("回報單號", "count"),
                    單場原始時數合計_H=("單場時數(H)", lambda x: round(x.sum(), 1)),
                    當月累加總時數_H=("計入總時數(H)", lambda x: round(x.sum(), 1)),
                    參與操作人員備註=("操作人員(備註)", lambda x: "、".join(dict.fromkeys([str(raw).strip() for raw in x if str(raw).strip()])))
                ).sort_values(by=["當月累加總時數_H", "直播台名稱"], ascending=[False, True]).reset_index(drop=True)
                st.dataframe(stream_sum_df, use_container_width=True)

                # 2. 逐日逐場操台明細表
                st.subheader("📋 每日操台時數明細表（含多人倍率如 `3H*2=6H` ＆ 同台當月逐日累加）")
                df_v_display = df_v_show[[
                    "日期", "時間區間", "實際分鐘", "計費人數", "時數顯示", "計入總時數(H)", "同台當月累計(H)", "直播台名稱", "操作人員(備註)", "來源/結算人"
                ]].sort_values(by=["日期", "直播台名稱", "時間區間"], ascending=[True, True, True]).reset_index(drop=True)
                st.dataframe(df_v_display, use_container_width=True)

                # 3. 匯出 Excel (.xlsx) 與 純文字 (.txt) 報表
                st.subheader("📥 一鍵導出對帳報表（支援 Excel 與 TXT 格式）")
                txt_lines = [
                    f"================ 操台時數彙整報表 ({sel_v_ym}) ================",
                    f"篩選條件：直播台={sel_v_stream} ｜ 操作人員={sel_v_op} ｜ 日期={sel_v_date}",
                    f"總計場次：{len(df_v_display)} 場 ｜ 區間累加總時數：{format_hours_clean(df_v_display['計入總時數(H)'].sum())}H",
                    "--------------------------------------------------------------",
                    "【一、各直播台當月累加總時數】"
                ]
                for _, sr in stream_sum_df.iterrows():
                    txt_lines.append(f"▪ {sr['直播台名稱']}：共 {format_hours_clean(sr['當月累加總時數_H'])}H ({sr['開播場次數']}場) ｜ 操作備註：{sr['參與操作人員備註']}")
                txt_lines.append("\n--------------------------------------------------------------")
                txt_lines.append("【二、每日操台明細（日期 ｜ 時間區間 ｜ 時數 ｜ 直播台 ｜ 操作人員備註 ｜ 當月同台累計）】")
                for _, dr in df_v_display.iterrows():
                    f_disp = dr["時數顯示"]
                    cum_s = f"累計:{format_hours_clean(dr['同台當月累計(H)'])}H"
                    txt_lines.append(f"{dr['日期']} ｜ {dr['時間區間']} ｜ {f_disp} ｜ {dr['直播台名稱']} ｜ 操作：{dr['操作人員(備註)']} ({cum_s})")
                txt_content = "\n".join(txt_lines)

                v_excel_buf = io.BytesIO()
                with pd.ExcelWriter(v_excel_buf, engine="openpyxl") as writer:
                    df_v_display.to_excel(writer, index=False, sheet_name="1_每日操台時數明細")
                    stream_sum_df.to_excel(writer, index=False, sheet_name="2_各直播台當月累加總表")
                    if handover_logs:
                        pd.DataFrame(handover_logs).to_excel(writer, index=False, sheet_name="3_前段交接備查紀錄(不計總時數)")
                    style_excel_File(writer)

                file_tag = f"{sel_v_ym}_{sel_v_stream}_{sel_v_op}".replace("全部月份", "ALL").replace("全部直播台", "ALL").replace("全部人員", "ALL")
                dl_b1, dl_b2 = st.columns(2)
                dl_b1.download_button(
                    label="📊 下載【操台時數與累加總表】Excel (.xlsx)",
                    data=v_excel_buf.getvalue(),
                    file_name=f"Caotai_Hours_{file_tag}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True
                )
                dl_b2.download_button(
                    label="📄 下載【操台時數對帳單】純文字檔 (.txt)",
                    data=txt_content.encode("utf-8-sig"),
                    file_name=f"Caotai_Hours_{file_tag}.txt",
                    mime="text/plain",
                    use_container_width=True
                )

                with st.expander("👁️ 預覽 / 直接複製 TXT 文字格式內容"):
                    st.code(txt_content, language="text")

                # 4. 管理員逐筆核對、原地修改與單內追加補台區
                st.divider()
                st.subheader("✏️ 管理員逐筆核對、原地修改與單內追加補台")
                unique_rids = df_v_show.sort_values(by="日期", ascending=False)["回報單號"].unique().tolist()
                st.caption(f"以下列出符合篩選條件的 **{len(unique_rids)}** 張單據，點開即可核對修正時間、人數倍率、備註人員或追加漏報台數：")

                for u_rid in unique_rids[:50]:
                    orig_rows = df_ct_raw[df_ct_raw["回報單號"] == u_rid]
                    if orig_rows.empty:
                        continue
                    orig_row = orig_rows.iloc[0]
                    is_backfill_doc = str(u_rid).startswith("CT_ADD_")
                    curr_sessions = parse_caotai_sessions_from_row(orig_row)
                    is_v_open = (st.session_state.verify_edit_id == u_rid)
                    s_preview = " / ".join([f"{s['stream']} {s['start']}~{s['end']} ({s['formula_str']}) [{s['operators']}]" for s in curr_sessions])
                    src_tag = f"🛠️管理員補登({orig_row.get('工作機或賴名稱','')})" if is_backfill_doc else f"結算送出人：{orig_row.get('姓名','')}"
                    card_hdr = f"📅 {orig_row.get('回報日期','')} ｜ {src_tag} ｜ 🎬 {s_preview}"

                    with st.expander(card_hdr, expanded=is_v_open):
                        with st.form(key=f"verify_mod_form_{u_rid}"):
                            vm_date = st.date_input("📅 歸屬日期", parse_date_safe(orig_row.get("回報日期", "")), key=f"vmd_{u_rid}")
                            edited_sessions = []
                            for s_idx, s_item in enumerate(curr_sessions):
                                st.markdown(f"**🎬 第 {s_idx+1} 台核對修正**")
                                vc1, vc2, vc3, vc4, vc5, vc6 = st.columns([2.1, 1.05, 1.05, 0.95, 1.6, 0.85])
                                curr_sn = s_item["stream"]
                                s_opts = all_streams_master if curr_sn in all_streams_master else ([curr_sn] + all_streams_master if curr_sn else all_streams_master)
                                e_sn = vc1.selectbox(f"直播台名稱 #{s_idx+1}", s_opts, index=s_opts.index(curr_sn) if curr_sn in s_opts else 0, key=f"vmsn_{u_rid}_{s_idx}")
                                e_st = vc2.time_input(f"開始 #{s_idx+1}", parse_time_safe(s_item["start"] or "19:00", datetime.time(19, 0)), step=60, key=f"vmst_{u_rid}_{s_idx}")
                                e_ed = vc3.time_input(f"結束 #{s_idx+1}", parse_time_safe(s_item["end"] or "22:00", datetime.time(22, 0)), step=60, key=f"vmed_{u_rid}_{s_idx}")
                                curr_mult = max(1, min(4, safe_int(s_item.get("multiplier", 1), 1)))
                                e_mult = vc4.selectbox(
                                    f"人數 #{s_idx+1}",
                                    [1, 2, 3, 4],
                                    index=[1, 2, 3, 4].index(curr_mult),
                                    format_func=lambda x: f"{x}人" if x == 1 else f"{x}人(*{x})",
                                    key=f"vmmult_{u_rid}_{s_idx}"
                                )
                                e_op = vc5.text_input(
                                    f"操作人員備註 #{s_idx+1}",
                                    value=s_item["operators"],
                                    placeholder="如：小明 或 小明3H/小華2H",
                                    key=f"vmop_{u_rid}_{s_idx}"
                                )
                                with vc6:
                                    st.write("")
                                    e_del = st.checkbox("移除此台", key=f"vmdel_{u_rid}_{s_idx}")
                                edited_sessions.append((e_sn, e_st, e_ed, e_mult, e_op, e_del))

                            st.markdown("---")
                            st.markdown("**➕ 在此單內直接追加補打一台漏報直播台（選填，不需追加請維持『不追加』）**")
                            ac1, ac2, ac3, ac4, ac5 = st.columns([2.2, 1.1, 1.1, 1.0, 1.8])
                            add_sn_sel = ac1.selectbox("追加直播台名稱", ["(不追加)"] + all_streams_master, index=0, key=f"vm_add_sn_{u_rid}")
                            add_st = ac2.time_input("追加開始時間", datetime.time(19, 0), step=60, key=f"vm_add_st_{u_rid}")
                            add_ed = ac3.time_input("追加結束時間", datetime.time(22, 0), step=60, key=f"vm_add_ed_{u_rid}")
                            add_mult = ac4.selectbox("追加人數", [1, 2, 3, 4], index=0, format_func=lambda x: f"{x}人" if x == 1 else f"{x}人(*{x})", key=f"vm_add_m_{u_rid}")
                            add_op = ac5.text_input("追加操作人員備註", value=str(orig_row.get("姓名", "")), placeholder="如：小明 或 小明3H/小華2H", key=f"vm_add_op_{u_rid}")

                            if st.form_submit_button("💾 儲存核對修改並自動重算總時數", type="primary", use_container_width=True):
                                new_sess_list = []
                                for e_sn, e_st, e_ed, e_mult, e_op, e_del in edited_sessions:
                                    if e_del:
                                        continue
                                    rm = calc_minutes(e_st, e_ed)
                                    bh = calc_op_hours_20min_rule(rm)
                                    th = round(bh * e_mult, 1)
                                    new_sess_list.append({
                                        "stream": e_sn,
                                        "start": e_st.strftime("%H:%M"),
                                        "end": e_ed.strftime("%H:%M"),
                                        "cross": (e_ed < e_st),
                                        "raw_min": int(round(rm)),
                                        "base_hours": bh,
                                        "multiplier": e_mult,
                                        "hours": th,
                                        "operators": e_op.strip() or orig_row.get("姓名", "")
                                    })

                                if add_sn_sel != "(不追加)":
                                    rm_a = calc_minutes(add_st, add_ed)
                                    bh_a = calc_op_hours_20min_rule(rm_a)
                                    th_a = round(bh_a * add_mult, 1)
                                    new_sess_list.append({
                                        "stream": add_sn_sel,
                                        "start": add_st.strftime("%H:%M"),
                                        "end": add_ed.strftime("%H:%M"),
                                        "cross": (add_ed < add_st),
                                        "raw_min": int(round(rm_a)),
                                        "base_hours": bh_a,
                                        "multiplier": add_mult,
                                        "hours": th_a,
                                        "operators": add_op.strip() or orig_row.get("姓名", "")
                                    })

                                if not new_sess_list and is_backfill_doc:
                                    delete_caotai_by_id(ws_caotai, ws_caotai_compact, ws_caotai_comp, u_rid)
                                    st.success("✅ 已移除該筆管理員補打紀錄！")
                                    time.sleep(0.4)
                                    st.rerun()
                                else:
                                    opt_sum_txt, names_sum_txt, tot_op_h = build_op_time_summary_from_sessions(new_sess_list)
                                    upd_d = dict(orig_row)
                                    upd_d.update({
                                        "回報日期": normalize_date_str(vm_date),
                                        "有無操台": "有" if new_sess_list else "無",
                                        "直播台名稱": names_sum_txt,
                                        "操台時間": opt_sum_txt,
                                        "操台時數(小時)": tot_op_h,
                                        "操台結構JSON": json.dumps(new_sess_list, ensure_ascii=False) if new_sess_list else ""
                                    })
                                    write_dict_to_sheet(ws_caotai, CAOTAI_HEADERS, upd_d, target_report_id=u_rid)
                                    clear_all_caches()
                                    st.success("✅ 已成功儲存核對修改並重算時數！")
                                    time.sleep(0.4)
                                    st.rerun()

                        if is_backfill_doc:
                            if st.session_state.confirm_del_id == f"vdel_{u_rid}":
                                vd1, vd2, _ = st.columns([1.2, 1.2, 4])
                                if vd1.button("✅ 確定撤回此筆補登單", key=f"vy_{u_rid}", type="primary"):
                                    delete_caotai_by_id(ws_caotai, ws_caotai_compact, ws_caotai_comp, u_rid)
                                    st.session_state.confirm_del_id = None
                                    st.rerun()
                                if vd2.button("❌ 取消", key=f"vn_{u_rid}"):
                                    st.session_state.confirm_del_id = None
                                    st.rerun()
                            else:
                                if st.button("🗑️ 撤回刪除此筆管理員補打單", key=f"vdel_btn_{u_rid}"):
                                    st.session_state.confirm_del_id = f"vdel_{u_rid}"
                                    st.rerun()

            if handover_logs:
                st.divider()
                with st.expander(f"🤝 檢視【前段交接紀錄（不重複計入直播台總時數）】共 {len(handover_logs)} 筆"):
                    df_ho = pd.DataFrame(handover_logs)
                    if sel_v_ym != "全部月份":
                        df_ho = df_ho[df_ho["月份"] == sel_v_ym]
                    st.dataframe(df_ho.sort_values(by="回報日期", ascending=False), use_container_width=True)

    # =========================================================================
    # ---------------- 功能 A1：黃金部門 - 每日工作回報 ----------------
    # =========================================================================
    elif choice == "📝 黃金部門 - 每日工作回報":
        st.title("✨ 黃金部門 - 每日工作回報單")
        if st.session_state.submit_success_msg:
            st.balloons()
            st.success(st.session_state.submit_success_msg)
            st.session_state.submit_success_msg = ""

        st.info(f"📌 填表人：**{user['name']}** ｜ ⏱️ 系統將自動計算您的當日上班時數與包貨效率！")
        fv = st.session_state.form_ver
        
        st.markdown("### 📌 步驟一：請先勾選今日有執行的作業項目")
        chk_c1, chk_c2, chk_c3, chk_c4, chk_c5, chk_c6 = st.columns(6)
        has_pack = chk_c1.checkbox("📦 今日有包貨", key=f"hp_{fv}")
        has_ship = chk_c2.checkbox("🚚 今日有寄貨", key=f"hs_{fv}")
        has_cs = chk_c3.checkbox("💬 今日有客服", key=f"hcs_{fv}")
        has_live = chk_c4.checkbox("🎥 今日有直播", key=f"hlv_{fv}")
        has_complaint_chk = chk_c5.checkbox("🚨 今日有客訴", key=f"hc_{fv}")
        has_8d = chk_c6.checkbox("📄 需附 8D 檔案", key=f"h8d_{fv}")

        st.divider()
        st.markdown("### 📝 步驟二：填寫今日工作內容")
        st.markdown("#### 一、 基礎出勤與作業數據")
        report_date = st.date_input("📅 回報歸屬日期 (預設為台灣今日)", get_tw_today(), key=f"g_date_{fv}")
        col1, col2 = st.columns(2)
        work_start = col1.time_input("🕒 上班時間", datetime.time(9, 0), step=60, key=f"g_ws_{fv}")
        work_end = col2.time_input("🕕 下班時間", datetime.time(18, 0), step=60, key=f"g_we_{fv}")
            
        pack_start, pack_end, pack_count = datetime.time(10, 0), datetime.time(12, 0), 0
        if has_pack:
            st.markdown("##### 📦 包貨紀錄")
            c_p1, c_p2, c_p3 = st.columns(3)
            pack_start = c_p1.time_input("包貨開始時間", datetime.time(10, 0), step=60, key=f"g_ps_{fv}")
            pack_end = c_p2.time_input("包貨結束時間", datetime.time(12, 0), step=60, key=f"g_pe_{fv}")
            pack_count = c_p3.number_input("個人包貨件數", min_value=1, value=1, step=1, key=f"g_pc_{fv}")

        ship_count = 0
        if has_ship:
            st.markdown("##### 🚚 寄貨紀錄")
            ship_count = st.number_input("今日寄貨件數", min_value=1, value=1, step=1, key=f"g_sc_{fv}")
            
        cs_start, cs_end = datetime.time(9, 0), datetime.time(18, 0)
        if has_cs:
            st.markdown("##### 💬 客服回覆紀錄")
            c_l1, c_l2 = st.columns(2)
            cs_start = c_l1.time_input("客服回覆開始", datetime.time(9, 0), step=60, key=f"g_css_{fv}")
            cs_end = c_l2.time_input("客服回覆結束", datetime.time(18, 0), step=60, key=f"g_cse_{fv}")

        live_start, live_end = datetime.time(19, 0), datetime.time(22, 0)
        if has_live:
            st.markdown("##### 🎥 直播紀錄")
            c_l3, c_l4 = st.columns(2)
            live_start = c_l3.time_input("今日直播開始", datetime.time(19, 0), step=60, key=f"g_lvs_{fv}")
            live_end = c_l4.time_input("今日直播結束", datetime.time(22, 0), step=60, key=f"g_lve_{fv}")

        c_who = c_where = c_when = c_what = c_why = c_how = ""
        if has_complaint_chk:
            st.divider()
            st.markdown("#### 二、 🚨 黃金部門 - 客訴 5W1H 詳細回報")
            c_who = st.text_input("1. 【Who】客人本名 + TK名 / 帳號名稱", key=f"g_cwho_{fv}")
            c_where = st.selectbox("2. 【Where】客訴發生管道", ["直播上", "LINE客服上", "LINE社群", "其他"], key=f"g_cwhere_{fv}")
            c_when = st.text_input("3. 【When】幾月幾號的訂單 及 客訴發生日期", key=f"g_cwhen_{fv}")
            c_what = st.text_area("4. 【What】發生什麼事 / 商品的問題 (請詳細打字說明)", key=f"g_cwhat_{fv}")
            c_why = st.text_area("5. 【Why】客訴背後原因分析", key=f"g_cwhy_{fv}")
            c_how = st.text_area("6. 【How】執行方法 / 解決方案 / 未來如何改善", key=f"g_chow_{fv}")

        uploaded_8d = None
        if has_8d:
            st.divider()
            st.markdown("#### 📄 重大異常 8D 報告檔案上傳")
            uploaded_8d = st.file_uploader("請上傳填妥之 8D 檔案", type=["png", "jpg", "jpeg", "xlsx", "xls", "docx", "doc", "pdf"], key=f"g_8d_{fv}")

        st.divider()
        st.markdown("#### 三、 📝 今日處理事項明細")
        gt_b1, gt_b2, _ = st.columns([1.5, 1.5, 4])
        if gt_b1.button(f"➕ 新增一列處理事項 (目前 {st.session_state.task_rows} 列)", key="g_add_top", use_container_width=True):
            st.session_state.task_rows += 1; st.rerun()
        if gt_b2.button("➖ 減少最後一列", key="g_sub_top", disabled=(st.session_state.task_rows <= 1), use_container_width=True):
            st.session_state.task_rows = max(1, st.session_state.task_rows - 1); st.rerun()
        
        raw_tasks_inputs = []
        for i in range(st.session_state.task_rows):
            t_col1, t_col2, t_col3 = st.columns([1.5, 1.5, 5])
            ts = t_col1.time_input(f"開始時間 #{i+1}", datetime.time(min(9 + i, 22), 0), key=f"ts_{fv}_{i}", step=60)
            te = t_col2.time_input(f"結束時間 #{i+1}", datetime.time(min(10 + i, 23), 0), key=f"te_{fv}_{i}", step=60)
            td = t_col3.text_input(f"處理事項內容 #{i+1}", placeholder="請輸入該時段具體完成的事項（無則留空即可）...", key=f"td_{fv}_{i}")
            raw_tasks_inputs.append((ts, te, td))

        gb_b1, gb_b2, _ = st.columns([1.5, 1.5, 4])
        if gb_b1.button("➕ 在下方繼續新增一列", key="g_add_bot", use_container_width=True):
            st.session_state.task_rows += 1; st.rerun()
        if gb_b2.button("➖ 移除最後一列", key="g_sub_bot", disabled=(st.session_state.task_rows <= 1), use_container_width=True):
            st.session_state.task_rows = max(1, st.session_state.task_rows - 1); st.rerun()

        st.divider()
        st.markdown("#### 四、 提案改善與同仁想法回饋")
        improvement_proposal = st.text_area("💡 提案改善欄位", key=f"g_imp_{fv}")
        peer_feedback = st.text_area("🤝 針對其他同仁有任何想法或建議 (僅主管後台可見)", key=f"g_peer_{fv}")

        if st.button("🚀 確認無誤，送出黃金部門今日回報", type="primary", use_container_width=True, key="g_sub_main"):
            tasks_list = [f"【{ts.strftime('%H:%M')} - {te.strftime('%H:%M')}】{td.strip()}" for ts, te, td in raw_tasks_inputs if td.strip()]
            has_complaint = "有" if has_complaint_chk else "無"

            if has_complaint == "有" and not all([c_who.strip(), c_when.strip(), c_what.strip(), c_why.strip(), c_how.strip()]):
                st.error("❌ 您勾選了「今日有客訴」，請將 5W1H 所有欄位填寫完整！")
            elif has_8d and uploaded_8d is None:
                st.error("❌ 您勾選了「需附 8D 檔案」，請務必選擇檔案上傳！")
            elif not tasks_list:
                st.error("❌ 請至少填寫一條「今日處理事項」！")
            else:
                try:
                    with st.spinner("🚀 正在安全傳送您的回報資料..."):
                        file_8d_name, file_8d_b64 = "", ""
                        if has_8d and uploaded_8d is not None:
                            file_8d_name, file_8d_b64 = compress_uploaded_files_for_sheet([{"prefix": "", "file": uploaded_8d}])

                        work_duration = calc_minutes(work_start, work_end)
                        pack_duration = calc_minutes(pack_start, pack_end) if has_pack else 0
                        min_per_pack = round(pack_duration / pack_count, 2) if (has_pack and pack_count > 0) else 0
                        cs_duration = calc_minutes(cs_start, cs_end) if has_cs else 0
                        live_duration = calc_minutes(live_start, live_end) if has_live else 0

                        clean_rdate = normalize_date_str(report_date)
                        was_overwritten = delete_existing_same_day_report(ws_reports, user["username"], clean_rdate)
                        now_tw = get_tw_now()
                        report_id = now_tw.strftime("%Y%m%d%H%M%S") + "_" + user["username"]
                        
                        new_data_dict = {
                            "回報單號": report_id, "送出時間": now_tw.strftime("%Y-%m-%d %H:%M:%S"),
                            "回報日期": clean_rdate, "帳號": user["username"], "姓名": user["name"],
                            "上班時間": work_start.strftime("%H:%M"), "下班時間": work_end.strftime("%H:%M"),
                            "上班總分鐘": work_duration,
                            "包貨開始": pack_start.strftime("%H:%M") if has_pack else "無",
                            "包貨結束": pack_end.strftime("%H:%M") if has_pack else "無",
                            "包貨件數": pack_count if has_pack else 0, "包貨總分鐘": pack_duration, "單件包貨耗時(分)": min_per_pack,
                            "客服開始": cs_start.strftime("%H:%M") if has_cs else "無",
                            "客服結束": cs_end.strftime("%H:%M") if has_cs else "無", "客服總分鐘": cs_duration,
                            "寄貨件數": ship_count if has_ship else 0,
                            "直播開始": live_start.strftime("%H:%M") if has_live else "無",
                            "直播結束": live_end.strftime("%H:%M") if has_live else "無", "直播總分鐘": live_duration,
                            "有無客訴": has_complaint, "客訴_Who": c_who, "客訴_Where": c_where, "客訴_When": c_when,
                            "客訴_What": c_what, "客訴_Why": c_why, "客訴_How": c_how,
                            "有無8D": "是" if has_8d else "否", "8D檔名": file_8d_name, "8D檔案編碼": file_8d_b64,
                            "今日處理事項": "\n".join(tasks_list), "提案改善": improvement_proposal, "對同仁想法": peer_feedback
                        }
                        write_dict_to_sheet(ws_reports, REPORT_HEADERS, new_data_dict)
                        clear_all_caches()
                        st.session_state.task_rows = 3
                        st.session_state.form_ver += 1
                        w_hr_disp = round(work_duration / 60.0, 2)
                        st.session_state.submit_success_msg = f"{'✅ 【覆蓋成功】' if was_overwritten else '🎉 【送出成功】'}您於 {clean_rdate} 的黃金部門回報已完成（當日上班時數：{w_hr_disp} 小時）！"
                        st.rerun()
                except ValueError as ve:
                    st.error(f"❌ {ve}")

        st.divider()
        with st.expander("🗂️ 檢視 / 撤回我近期已送出的黃金部門回報"):
            df_check = load_reports_df()
            if not df_check.empty:
                my_df = df_check[df_check["帳號"] == user["username"]].sort_values(by=["回報日期", "送出時間"], ascending=[False, False]).head(10)
                for _, mrow in my_df.iterrows():
                    m_id = mrow["回報單號"]
                    mc1, mc2 = st.columns([4, 2])
                    mc1.markdown(f"**📅 日期：{mrow['回報日期']}** ｜ 上下班：`{mrow['上班時間']}~{mrow['下班時間']}` ｜ 包貨：{safe_int(mrow.get('包貨件數', 0))}件 / 寄貨：{safe_int(mrow.get('寄貨件數', 0))}件")
                    with mc2:
                        if st.session_state.confirm_del_id == f"self_{m_id}":
                            sc1, sc2 = st.columns(2)
                            if sc1.button("✅ 確定刪除", key=f"yes_self_{m_id}", type="primary", use_container_width=True):
                                delete_report_by_id(ws_reports, ws_compact, ws_comp, m_id)
                                st.session_state.confirm_del_id = None; st.rerun()
                            if sc2.button("❌ 取消", key=f"no_self_{m_id}", use_container_width=True):
                                st.session_state.confirm_del_id = None; st.rerun()
                        else:
                            if st.button("🗑️ 撤回刪除", key=f"self_del_{m_id}", use_container_width=True):
                                st.session_state.confirm_del_id = f"self_{m_id}"; st.rerun()

    # =========================================================================
    # ---------------- 功能 A2：操台部門 - 每日工作回報 ----------------
    # =========================================================================
    elif choice == "🎛️ 操台部門 - 每日工作回報":
        st.title("🎛️ 操台部門 - 每日工作回報單")
        if st.session_state.submit_success_msg:
            st.balloons()
            st.success(st.session_state.submit_success_msg)
            st.session_state.submit_success_msg = ""

        st.info(
            f"📌 填表人：**{user['name']}** ｜ ⏱️ **重要規則提醒**：\n"
            f"1. **操台時數與多人倍率**：過 20 分鐘算半小時；若該台需算 2～4 人份時數，請在『👥 計費人數倍率』選擇 `2人 / 3人 / 4人`，系統會自動以 **`3H*2=6H`** 計算並累加！\n"
            f"2. **多人操作備註**：算兩組以上人員或前後接手的直播台，請統一由**【1 人（最後收尾同仁）】**代表送出，並在操作人員欄備註（如：`小明3H/小華2H`）；前段先離開的同仁請改勾**『🤝 我有前段交接給他人收尾的台』**。"
        )

        if is_mgr:
            render_stream_manager_box(user["name"], box_key="report_page")

        stream_dropdown_list = ["請選擇直播台..."] + load_stream_list()
        fv = st.session_state.form_ver
        
        st.markdown("### 📌 步驟一：請勾選今日作業狀態")
        ct_chk0, ct_chk_ho, ct_chk1, ct_chk2, ct_chk3 = st.columns([1.2, 1.6, 1.3, 1.1, 1.2])
        ct_has_stream_chk = ct_chk0.checkbox("🎛️ 今日有最終結算操台", value=True, key=f"ct_hst_{fv}")
        ct_has_handover_chk = ct_chk_ho.checkbox("🤝 我有前段交接給他人收尾的台", value=False, key=f"ct_hho_{fv}")
        ct_has_other_chk = ct_chk1.checkbox("🛠️ 今日有操台外事項", value=True, key=f"ct_ho_{fv}")
        ct_has_comp_chk = ct_chk2.checkbox("🚨 直播中有客訴", value=False, key=f"ct_hc_{fv}")
        ct_has_8d_chk = ct_chk3.checkbox("📄 需附 8D 檔案", value=False, key=f"ct_h8d_{fv}")

        st.divider()
        st.markdown("### 📝 步驟二：填寫今日工作內容")
        
        st.markdown("#### 一、 出勤時間與工作設備（支援多段班與跨日凌晨自動計時）")
        ct_col1, ct_col2 = st.columns(2)
        ct_date = ct_col1.date_input("📅 歸屬日期 * (若跨日到凌晨，請選上機當天的日期)", get_tw_today(), key=f"ct_date_{fv}")
        with ct_col2:
            ct_device = st.text_input("📱 工作機或賴名稱 *", placeholder="遠端人員無工作機填寫私人賴名稱", key=f"ct_dev_{fv}")
            st.caption("遠端人員無工作機填寫私人賴名稱")

        shift_entries = []
        preview_total_min = 0.0
        default_shift_times = [
            (datetime.time(13, 0), datetime.time(22, 0)),
            (datetime.time(19, 0), datetime.time(23, 30)),
            (datetime.time(0, 0), datetime.time(3, 0))
        ]
        for sh_i in range(st.session_state.ct_shift_rows):
            def_ws, def_we = default_shift_times[min(sh_i, 2)]
            sh_c1, sh_c2, sh_c3 = st.columns([2.2, 2.2, 2.6])
            seg_lbl = f" (第 {sh_i+1} 段)" if st.session_state.ct_shift_rows > 1 else ""
            s_ws = sh_c1.time_input(f"🕒 上班時間{seg_lbl} *", def_ws, step=60, key=f"ct_ws_{fv}_{sh_i}")
            s_we = sh_c2.time_input(f"🕕 下班時間{seg_lbl} *", def_we, step=60, key=f"ct_we_{fv}_{sh_i}")
            seg_min = calc_minutes(s_ws, s_we)
            seg_hr = round(seg_min / 60.0, 2)
            is_cross = (s_we < s_ws)
            preview_total_min += seg_min
            with sh_c3:
                st.write("")
                if is_cross:
                    st.info(f"🌙 跨日到隔天凌晨｜本段：**{seg_hr} 小時**")
                else:
                    st.success(f"⏱️ 本段工時：**{seg_hr} 小時** ({int(seg_min)} 分)")
            shift_entries.append((s_ws, s_we, is_cross, seg_min))

        sh_b1, sh_b2, sh_b3 = st.columns([2.0, 1.5, 3.5])
        if sh_b1.button("➕ 新增一段上下班時間 (兩段班/三段班)", key="sh_add_btn", use_container_width=True):
            st.session_state.ct_shift_rows += 1; st.rerun()
        if sh_b2.button("➖ 移除最後一段時間", key="sh_sub_btn", disabled=(st.session_state.ct_shift_rows <= 1), use_container_width=True):
            st.session_state.ct_shift_rows = max(1, st.session_state.ct_shift_rows - 1); st.rerun()
        if st.session_state.ct_shift_rows > 1:
            sh_b3.markdown(f"👉 **今日共 {st.session_state.ct_shift_rows} 段班，合計上班總工時：`{round(preview_total_min/60.0, 2)}` 小時**")

        # 二 A、最終結算操台區
        stream_entries = []
        if ct_has_stream_chk:
            st.divider()
            st.markdown("#### 二、 🎬 直播操台最終結算紀錄（獨立完成或由 1 人代表送出，正式計入總時數）")
            st.caption("💡 兩組以上人員操台請由 1 人代表填寫即可，可在『👤 操作／參與人員備註』註明如：`小明3H/小華2H`。")

            st_top_b1, st_top_b2, _ = st.columns([1.8, 1.4, 3.8])
            if st_top_b1.button(f"➕ 新增一台直播台 (目前共 {st.session_state.ct_stream_rows} 台)", key="st_add_top", use_container_width=True):
                st.session_state.ct_stream_rows += 1; st.rerun()
            if st_top_b2.button("➖ 移除最後一台", key="st_sub_top", disabled=(st.session_state.ct_stream_rows <= 1), use_container_width=True):
                st.session_state.ct_stream_rows = max(1, st.session_state.ct_stream_rows - 1); st.rerun()

            for s_idx in range(st.session_state.ct_stream_rows):
                with st.container(border=True):
                    st.markdown(f"##### 🎬 第 {s_idx + 1} 台直播操台結算紀錄")
                    sc1, sc2, sc3, sc4 = st.columns([2.2, 1.3, 2.0, 2.0])
                    sel_sn = sc1.selectbox(f"🎥 選擇直播台名稱 #{s_idx+1} *", stream_dropdown_list, index=0, key=f"ct_sn_{fv}_{s_idx}")
                    actual_sn = "" if sel_sn == "請選擇直播台..." else sel_sn
                    s_mult = sc2.selectbox(
                        f"👥 計費人數倍率 #{s_idx+1} *",
                        [1, 2, 3, 4],
                        index=0,
                        format_func=lambda x: "1 人 (單人計時)" if x == 1 else f"{x} 人同時 (*{x}倍)",
                        key=f"ct_mult_{fv}_{s_idx}"
                    )
                    s_ops = sc3.text_input(
                        f"👤 操作／參與人員備註 #{s_idx+1} *",
                        value=user["name"],
                        placeholder="如：小明（多人由1人填，如：小明3H/小華2H）",
                        key=f"ct_ops_{fv}_{s_idx}"
                    )
                    s_url = sc4.text_input(f"🔗 直播台粉專網址 #{s_idx+1} *", placeholder="請貼上該直播台對應粉專網址", key=f"ct_fu_{fv}_{s_idx}")

                    mc1, mc2, mc3, mc4 = st.columns([1.2, 1.2, 2.1, 2.5])
                    s_op_start = mc1.time_input(f"⏱️ 操台開始 #{s_idx+1} *", datetime.time(19, 0), step=60, key=f"ct_opst_{fv}_{s_idx}")
                    s_op_end = mc2.time_input(f"⏱️ 操台結束 #{s_idx+1} *", datetime.time(22, 0), step=60, key=f"ct_oped_{fv}_{s_idx}")
                    s_raw_min = calc_minutes(s_op_start, s_op_end)
                    s_base_h = calc_op_hours_20min_rule(s_raw_min)
                    s_tot_h = round(s_base_h * s_mult, 1)
                    s_formula_disp = format_op_formula(s_base_h, s_mult)
                    s_is_cross = (s_op_end < s_op_start)
                    with mc3:
                        st.write("")
                        cr_note = "🌙跨日｜" if s_is_cross else ""
                        st.success(f"{cr_note}{int(s_raw_min)}分 ➔ **{s_formula_disp}**")
                    with mc4:
                        prefix_title = f"【{actual_sn}】" if actual_sn else f"#{s_idx+1}"
                        st.markdown(f"<div style='font-size:14px; margin-bottom:4px;'>📊 {prefix_title} 總留言、點讚、分享 *</div>", unsafe_allow_html=True)
                        p_col1, p_col2 = st.columns([1.2, 2.5])
                        p_col1.text_input("前綴", value=f"{actual_sn} -" if actual_sn else "(先選台) -", disabled=True, label_visibility="collapsed", key=f"ct_mp_{fv}_{s_idx}")
                        s_met_nums = p_col2.text_input("數據", placeholder="填數字如：8553-523-325", label_visibility="collapsed", key=f"ct_met_{fv}_{s_idx}")

                    s_req = st.text_area(f"📋 直播需求 #{s_idx+1} *", placeholder="請詳細說明該台直播需求，禁止只打加單關鍵字反饋互動...", height=75, key=f"ct_req_{fv}_{s_idx}")
                    s_img = st.file_uploader(f"📸 附上【{actual_sn or f'第 {s_idx+1} 台'}】直播需求調整截圖 (選填)", type=["png", "jpg", "jpeg", "pdf"], key=f"ct_rimg_{fv}_{s_idx}")
                    s_rmet = st.text_area(f"✅ 直播需求是否達成 #{s_idx+1} *", placeholder="請依上題所述需求詳細說明，如未達成請詳述原因...", height=65, key=f"ct_rmet_{fv}_{s_idx}")

                    stream_entries.append({
                        "idx": s_idx + 1, "name": actual_sn, "url": s_url.strip(),
                        "op_start": s_op_start, "op_end": s_op_end, "is_cross": s_is_cross,
                        "raw_min": int(round(s_raw_min)), "base_h": s_base_h,
                        "mult": s_mult, "calc_h": s_tot_h,
                        "operators": s_ops.strip(), "met_nums": s_met_nums.strip(),
                        "req": s_req.strip(), "img": s_img, "rmet": s_rmet.strip()
                    })

            st_bot_b1, st_bot_b2, _ = st.columns([1.8, 1.4, 3.8])
            if st_bot_b1.button("➕ 在下方接著新增一台直播台", key="st_add_bot", use_container_width=True):
                st.session_state.ct_stream_rows += 1; st.rerun()
            if st_bot_b2.button("➖ 移除最後一台直播台", key="st_sub_bot", disabled=(st.session_state.ct_stream_rows <= 1), use_container_width=True):
                st.session_state.ct_stream_rows = max(1, st.session_state.ct_stream_rows - 1); st.rerun()

        # 二 B、前段交接紀錄區
        handover_entries = []
        if ct_has_handover_chk:
            st.divider()
            st.markdown("#### 🤝 前段交接操台紀錄區（僅留存個人交接紀錄，**不會重複計入直播台總時數**）")
            st.warning("⚠️ 此區專供「操前半段、後續交接給其他同仁收尾下播」的人員填寫！整場直播的總時數與最終數據，請統一由**最後一位收尾同仁**在上方最終結算區代表送出。")

            ho_b1, ho_b2, _ = st.columns([1.8, 1.4, 3.8])
            if ho_b1.button(f"➕ 新增一筆前段交接台 (目前 {st.session_state.ct_handover_rows} 筆)", key="ho_add_btn", use_container_width=True):
                st.session_state.ct_handover_rows += 1; st.rerun()
            if ho_b2.button("➖ 移除最後一筆交接", key="ho_sub_btn", disabled=(st.session_state.ct_handover_rows <= 1), use_container_width=True):
                st.session_state.ct_handover_rows = max(1, st.session_state.ct_handover_rows - 1); st.rerun()

            for h_i in range(st.session_state.ct_handover_rows):
                with st.container(border=True):
                    hc1, hc2, hc3, hc4 = st.columns([2.2, 1.2, 1.2, 2.2])
                    h_sn_sel = hc1.selectbox(f"🎥 交接直播台名稱 #{h_i+1} *", stream_dropdown_list, index=0, key=f"ho_sn_{fv}_{h_i}")
                    h_sn = "" if h_sn_sel == "請選擇直播台..." else h_sn_sel
                    h_st = hc2.time_input(f"您開始操台 #{h_i+1}", datetime.time(19, 0), step=60, key=f"ho_st_{fv}_{h_i}")
                    h_ed = hc3.time_input(f"您交接離開 #{h_i+1}", datetime.time(21, 0), step=60, key=f"ho_ed_{fv}_{h_i}")
                    h_next = hc4.text_input(f"👉 後續接手收尾同仁姓名 #{h_i+1} *", placeholder="例如：交接給 小華 收尾送出", key=f"ho_nx_{fv}_{h_i}")
                    h_note = st.text_input(f"📝 前段交接狀況備註 #{h_i+1} (選填)", placeholder="可簡述交接時段狀況或注意事項...", key=f"ho_nt_{fv}_{h_i}")
                    handover_entries.append({
                        "idx": h_i + 1, "stream": h_sn, "start": h_st, "end": h_ed,
                        "next_person": h_next.strip(), "note": h_note.strip()
                    })

        if not ct_has_stream_chk and not ct_has_handover_chk:
            st.divider()
            st.info("ℹ️ 您未勾選操台項目，本次回報將標記為**【當日無操台（純行政／操台外支援）】**。")

        # 三、客訴與 8D
        ct_c_who = ct_c_where = ct_c_when = ct_c_what = ct_c_why = ct_c_how = ""
        if ct_has_comp_chk:
            st.divider()
            st.markdown("#### 三、 🚨 直播中客訴 5W1H 詳細回報（有客訴必填）")
            cw1, cw2, cw3 = st.columns(3)
            ct_c_who = cw1.text_input("1. 【Who】操台人員姓名 *", value=user["name"], key=f"ct_cwho_{fv}")
            ct_c_where_sel = cw2.selectbox("2. 【Where】發生客訴之直播台 *", stream_dropdown_list, index=0, key=f"ct_cwhere_{fv}")
            ct_c_where = "" if ct_c_where_sel == "請選擇直播台..." else ct_c_where_sel
            ct_c_when = cw3.text_input("3. 【When】發生時間點 (幾點幾分在賴群組反映) *", placeholder="例如：21:35 在賴群組反映", key=f"ct_cwhen_{fv}")
            ct_c_what = st.text_area("4. 【What】客訴問題詳情 *", height=75, key=f"ct_cwhat_{fv}")
            ct_c_why = st.text_area("5. 【Why】客訴背後原因分析 *", height=75, key=f"ct_cwhy_{fv}")
            ct_c_how = st.text_area("6. 【How】當下處理方式 ／ 是否已處理完成 ／ 最終處理結果與未來改善 *", height=75, key=f"ct_chow_{fv}")

        ct_uploaded_8d = None
        if ct_has_8d_chk:
            st.divider()
            st.markdown("#### 📄 重大異常 8D 報告檔案上傳")
            ct_uploaded_8d = st.file_uploader("請上傳填妥之 8D 檔案", type=["png", "jpg", "jpeg", "xlsx", "xls", "docx", "doc", "pdf"], key=f"ct_u8d_{fv}")

        # 四、操台外處理事項明細 ＋ 4 大定量作業選填統計
        ct_raw_tasks_inputs = []
        find_p_cnt = find_p_min = ver_p_cnt = ver_p_min = ren_cnt = ren_min = gen_p_cnt = gen_p_min = 0

        if ct_has_other_chk:
            st.divider()
            st.markdown("#### 四、 🛠️ 操台外處理事項明細 ＆ 專項效率統計")
            with st.container(border=True):
                st.markdown("##### 📊 專項作業數量與耗時統計（選填，今日有執行該項目再填數字，無則維持 0 即可）")
                ph_c1, ph_c2, ph_c3 = st.columns([1.5, 1.5, 2.2])
                find_p_cnt = ph_c1.number_input("🖼️ 找照片數量 (張)", min_value=0, value=0, step=1, key=f"ct_fpc_{fv}")
                find_p_min = ph_c2.number_input("⏱️ 找照片花費時間 (分鐘)", min_value=0, value=0, step=5, key=f"ct_fpm_{fv}")
                with ph_c3:
                    st.write("")
                    if find_p_cnt > 0 and find_p_min > 0: st.success(f"⚡ 找照片效率：**{round(find_p_cnt / (find_p_min / 60.0), 1)} 張 / 小時**")

                pv_c1, pv_c2, pv_c3 = st.columns([1.5, 1.5, 2.2])
                ver_p_cnt = pv_c1.number_input("✅ 驗證照片數量 (張)", min_value=0, value=0, step=1, key=f"ct_vpc_{fv}")
                ver_p_min = pv_c2.number_input("⏱️ 驗證照片花費時間 (分鐘)", min_value=0, value=0, step=5, key=f"ct_vpm_{fv}")
                with pv_c3:
                    st.write("")
                    if ver_p_cnt > 0 and ver_p_min > 0: st.success(f"⚡ 驗證照片效率：**{round(ver_p_cnt / (ver_p_min / 60.0), 1)} 張 / 小時**")

                pr_c1, pr_c2, pr_c3 = st.columns([1.5, 1.5, 2.2])
                ren_cnt = pr_c1.number_input("✏️ 系統改名數量 (隻)", min_value=0, value=0, step=1, key=f"ct_rc_{fv}")
                ren_min = pr_c2.number_input("⏱️ 系統改名花費時間 (分鐘)", min_value=0, value=0, step=5, key=f"ct_rm_{fv}")
                with pr_c3:
                    st.write("")
                    if ren_cnt > 0 and ren_min > 0: st.success(f"⚡ 系統改名效率：**{round(ren_cnt / (ren_min / 60.0), 1)} 隻 / 小時**")

                pg_c1, pg_c2, pg_c3 = st.columns([1.5, 1.5, 2.2])
                gen_p_cnt = pg_c1.number_input("🤖 生成驗證照片數量 (張)", min_value=0, value=0, step=1, key=f"ct_gpc_{fv}")
                gen_p_min = pg_c2.number_input("⏱️ 生成驗證照片花費時間 (分鐘)", min_value=0, value=0, step=5, key=f"ct_gpm_{fv}")
                with pg_c3:
                    st.write("")
                    if gen_p_cnt > 0 and gen_p_min > 0: st.success(f"⚡ 生成驗證照效率：**{round(gen_p_cnt / (gen_p_min / 60.0), 1)} 張 / 小時**")

            ct_top_b1, ct_top_b2, _ = st.columns([1.6, 1.4, 4])
            if ct_top_b1.button(f"➕ 新增一列操台外事項 (目前 {st.session_state.ct_task_rows} 列)", key="ct_add_top", use_container_width=True):
                st.session_state.ct_task_rows += 1; st.rerun()
            if ct_top_b2.button("➖ 減少最後一列", key="ct_sub_top", disabled=(st.session_state.ct_task_rows <= 1), use_container_width=True):
                st.session_state.ct_task_rows = max(1, st.session_state.ct_task_rows - 1); st.rerun()

            for i in range(st.session_state.ct_task_rows):
                tc1, tc2, tc3 = st.columns([1.5, 1.5, 5])
                cts = tc1.time_input(f"開始時間 #{i+1}", datetime.time(min(13 + i, 22), 0), key=f"ct_ts_{fv}_{i}", step=60)
                cte = tc2.time_input(f"結束時間 #{i+1}", datetime.time(min(14 + i, 23), 0), key=f"ct_te_{fv}_{i}", step=60)
                ctd = tc3.text_input(f"操台外處理事項內容 #{i+1}", placeholder="請輸入該時段具體完成的操台外事項（無則留空即可）...", key=f"ct_td_{fv}_{i}")
                ct_raw_tasks_inputs.append((cts, cte, ctd))

            ct_bot_b1, ct_bot_b2, _ = st.columns([1.6, 1.4, 4])
            if ct_bot_b1.button("➕ 在下方繼續新增一列", key="ct_add_bot", use_container_width=True):
                st.session_state.ct_task_rows += 1; st.rerun()
            if ct_bot_b2.button("➖ 移除最後一列", key="ct_sub_bot", disabled=(st.session_state.ct_task_rows <= 1), use_container_width=True):
                st.session_state.ct_task_rows = max(1, st.session_state.ct_task_rows - 1); st.rerun()

        st.divider()
        st.markdown("#### 五、 💬 整體操台感受、主管提醒與提案改善")
        if ct_has_stream_chk or ct_has_handover_chk:
            ct_feeling = st.text_area("💬 直播台整體操台感受 *", placeholder="請詳述整體節奏、客人加單狀況、客人互動狀況、直播客人熱絡度等等...", height=85, key=f"ct_feel_{fv}")
        else:
            ct_feeling = "當日無操台"
        ct_sup_remind = st.text_area("📌 主管提醒改善事項 *", placeholder="請填寫主管提醒需改善與注意之事項與執行狀況（若無請填無）...", height=85, key=f"ct_sup_{fv}")
        ct_proposal = st.text_area("💡 提案改善", placeholder="請提供可以調整的地方或是建議（只有主管看得到呦~~~ 如果無也可以打無）", height=85, key=f"ct_prop_{fv}")

        if st.button("🚀 確認無誤，送出操台部門今日回報", type="primary", use_container_width=True, key="ct_sub_main"):
            ct_tasks_list = [f"【{cts.strftime('%H:%M')} - {cte.strftime('%H:%M')}】{ctd.strip()}" for cts, cte, ctd in ct_raw_tasks_inputs if ctd.strip()] if ct_has_other_chk else ["無"]
            if ct_has_other_chk and not ct_tasks_list and any([find_p_cnt > 0, ver_p_cnt > 0, ren_cnt > 0, gen_p_cnt > 0]):
                auto_p_notes = []
                if find_p_cnt > 0: auto_p_notes.append(f"找照片 {find_p_cnt} 張 ({find_p_min} 分鐘)")
                if ver_p_cnt > 0: auto_p_notes.append(f"驗證照片 {ver_p_cnt} 張 ({ver_p_min} 分鐘)")
                if ren_cnt > 0: auto_p_notes.append(f"系統改名 {ren_cnt} 隻 ({ren_min} 分鐘)")
                if gen_p_cnt > 0: auto_p_notes.append(f"生成驗證照片 {gen_p_cnt} 張 ({gen_p_min} 分鐘)")
                ct_tasks_list = [" / ".join(auto_p_notes)]

            missing_stream_idx = next((e["idx"] for e in stream_entries if not all([e["name"], e["url"], e["operators"], e["met_nums"], e["req"], e["rmet"]])), None) if ct_has_stream_chk else None
            missing_ho_idx = next((h["idx"] for h in handover_entries if not all([h["stream"], h["next_person"]])), None) if ct_has_handover_chk else None
            incomplete_extra_time = any([
                (find_p_cnt > 0 and find_p_min <= 0), (ver_p_cnt > 0 and ver_p_min <= 0),
                (ren_cnt > 0 and ren_min <= 0), (gen_p_cnt > 0 and gen_p_min <= 0)
            ])

            if not ct_has_stream_chk and not ct_has_handover_chk and not ct_has_other_chk:
                st.error("❌ 請至少勾選一項今日作業內容（最終結算操台、前段交接紀錄、或操台外事項）！")
            elif not all([ct_device.strip(), ct_sup_remind.strip()]) or ((ct_has_stream_chk or ct_has_handover_chk) and not ct_feeling.strip()):
                st.error("❌ 「工作機或賴名稱」、「整體操台感受」、「主管提醒改善事項」皆為必填！（若無主管提醒事項請填『無』）")
            elif ct_has_stream_chk and missing_stream_idx is not None:
                st.error(f"❌ 「第 {missing_stream_idx} 台直播操台結算紀錄」尚有必填欄位未選擇或未填寫完整！")
            elif ct_has_handover_chk and missing_ho_idx is not None:
                st.error(f"❌ 「前段交接台 #{missing_ho_idx}」請務必選擇直播台名稱並填寫接手收尾同仁姓名！")
            elif incomplete_extra_time:
                st.error("❌ 您填寫了專項作業數量，請務必填寫對應的「花費時間 (分鐘)」！")
            elif ct_has_other_chk and not ct_tasks_list:
                st.error("❌ 您勾選了「今日有操台外事項」，請至少填寫一列！（若無請取消勾選）")
            elif ct_has_comp_chk and not all([ct_c_who.strip(), ct_c_where.strip(), ct_c_when.strip(), ct_c_what.strip(), ct_c_why.strip(), ct_c_how.strip()]):
                st.error("❌ 您勾選了「直播中有客訴」，請選擇客訴直播台並將 5W1H 共 6 個欄位填寫完整！")
            elif ct_has_8d_chk and ct_uploaded_8d is None:
                st.error("❌ 您勾選了「需附 8D 檔案」，請務必上傳檔案！")
            else:
                try:
                    with st.spinner("🚀 正在安全傳送您的回報資料..."):
                        ws_strs = [s_ws.strftime("%H:%M") for s_ws, _, _, _ in shift_entries]
                        we_strs = [f"{s_we.strftime('%H:%M')}(跨日)" if is_cr else s_we.strftime("%H:%M") for _, s_we, is_cr, _ in shift_entries]
                        work_min = round(sum(seg_m for _, _, _, seg_m in shift_entries), 2)
                        work_hr = round(work_min / 60.0, 2)

                        sessions_json_list = []
                        if ct_has_stream_chk:
                            is_multi = len(stream_entries) > 1
                            urls_list, mets_list, reqs_list, rmets_list = [], [], [], []
                            raw_img_items = []
                            for e in stream_entries:
                                sn = e["name"]
                                sessions_json_list.append({
                                    "stream": sn,
                                    "start": e["op_start"].strftime("%H:%M"),
                                    "end": e["op_end"].strftime("%H:%M"),
                                    "cross": e["is_cross"],
                                    "raw_min": e["raw_min"],
                                    "base_hours": e["base_h"],
                                    "multiplier": e["mult"],
                                    "hours": e["calc_h"],
                                    "operators": e["operators"]
                                })
                                clean_nums = e["met_nums"]
                                full_met = clean_nums if (clean_nums.startswith(f"{sn}-") or clean_nums.startswith(f"{sn} -")) else f"{sn}-{clean_nums.lstrip('- ')}"
                                mets_list.append(full_met)
                                urls_list.append(f"【{sn}】{e['url']}" if is_multi else e["url"])
                                reqs_list.append(f"【{sn}】{e['req']}" if is_multi else e["req"])
                                rmets_list.append(f"【{sn}】{e['rmet']}" if is_multi else e["rmet"])
                                if e["img"] is not None:
                                    raw_img_items.append({"prefix": sn, "file": e["img"]})
                            opts_summary, names_joined, op_hr = build_op_time_summary_from_sessions(sessions_json_list)
                            img_name, img_b64 = compress_uploaded_files_for_sheet(raw_img_items)
                            has_op_flag = "有"
                        else:
                            names_joined = "前段交接(不計入總時數)" if ct_has_handover_chk else "當日無操台"
                            opts_summary = "無"
                            urls_list, mets_list, reqs_list, rmets_list = ["無"], ["無"], ["無"], ["無"]
                            img_name, img_b64 = "", ""
                            op_hr = 0.0
                            has_op_flag = "無"

                        ho_lines = []
                        if ct_has_handover_chk:
                            for h in handover_entries:
                                hm = calc_minutes(h["start"], h["end"])
                                hh = calc_op_hours_20min_rule(hm)
                                h_note_part = f"｜備註:{h['note']}" if h["note"] else ""
                                ho_lines.append(f"【{h['stream']}】前段 {h['start'].strftime('%H:%M')}~{h['end'].strftime('%H:%M')} (約{format_hours_clean(hh)}H，交接給 {h['next_person']} 收尾送出{h_note_part})")
                        handover_str = "\n".join(ho_lines) if ho_lines else "無"

                        ct_8d_name, ct_8d_b64 = "", ""
                        if ct_has_8d_chk and ct_uploaded_8d is not None:
                            ct_8d_name, ct_8d_b64 = compress_uploaded_files_for_sheet([{"prefix": "", "file": ct_uploaded_8d}])

                        f_rate_val = round(find_p_cnt / (find_p_min / 60.0), 1) if (ct_has_other_chk and find_p_cnt > 0 and find_p_min > 0) else 0.0
                        v_rate_val = round(ver_p_cnt / (ver_p_min / 60.0), 1) if (ct_has_other_chk and ver_p_cnt > 0 and ver_p_min > 0) else 0.0
                        r_rate_val = round(ren_cnt / (ren_min / 60.0), 1) if (ct_has_other_chk and ren_cnt > 0 and ren_min > 0) else 0.0
                        g_rate_val = round(gen_p_cnt / (gen_p_min / 60.0), 1) if (ct_has_other_chk and gen_p_cnt > 0 and gen_p_min > 0) else 0.0

                        clean_cdate = normalize_date_str(ct_date)
                        was_overwritten = delete_existing_same_day_report(ws_caotai, user["username"], clean_cdate)
                        now_tw = get_tw_now()
                        report_id = "CT_" + now_tw.strftime("%Y%m%d%H%M%S") + "_" + user["username"]
                        summary_comp_str = f"【Who】{ct_c_who}｜【Where】{ct_c_where}｜【When】{ct_c_when}｜【What】{ct_c_what}｜【Why】{ct_c_why}｜【How】{ct_c_how}" if ct_has_comp_chk else "無"

                        caotai_dict = {
                            "回報單號": report_id, "送出時間": now_tw.strftime("%Y-%m-%d %H:%M:%S"),
                            "回報日期": clean_cdate, "帳號": user["username"], "姓名": user["name"],
                            "工作機或賴名稱": ct_device.strip(),
                            "上班時間": "\n".join(ws_strs), "下班時間": "\n".join(we_strs),
                            "上班總分鐘": work_min, "上班總時數(小時)": work_hr,
                            "有無操台": has_op_flag,
                            "直播台名稱": names_joined, "直播台粉專網址": "\n".join(urls_list),
                            "操台時間": opts_summary, "操台時數(小時)": op_hr,
                            "總留言_點讚_分享": "\n".join(mets_list), "直播需求": "\n".join(reqs_list),
                            "直播需求是否達成": "\n".join(rmets_list),
                            "有無客訴": "有" if ct_has_comp_chk else "無",
                            "客訴_Who": ct_c_who.strip() if ct_has_comp_chk else "",
                            "客訴_Where": ct_c_where.strip() if ct_has_comp_chk else "",
                            "客訴_When": ct_c_when.strip() if ct_has_comp_chk else "",
                            "客訴_What": ct_c_what.strip() if ct_has_comp_chk else "",
                            "客訴_Why": ct_c_why.strip() if ct_has_comp_chk else "",
                            "客訴_How": ct_c_how.strip() if ct_has_comp_chk else "",
                            "直播中客訴": summary_comp_str, "操台外處理事項": "\n".join(ct_tasks_list),
                            "找照片數量": find_p_cnt if ct_has_other_chk else 0,
                            "找照片分鐘": find_p_min if ct_has_other_chk else 0,
                            "每小時找照片數": f_rate_val,
                            "驗證照片數量": ver_p_cnt if ct_has_other_chk else 0,
                            "驗證照片分鐘": ver_p_min if ct_has_other_chk else 0,
                            "每小時驗證照片數": v_rate_val,
                            "系統改名數量": ren_cnt if ct_has_other_chk else 0,
                            "系統改名分鐘": ren_min if ct_has_other_chk else 0,
                            "每小時系統改名數": r_rate_val,
                            "生成驗證照數量": gen_p_cnt if ct_has_other_chk else 0,
                            "生成驗證照分鐘": gen_p_min if ct_has_other_chk else 0,
                            "每小時生成驗證照數": g_rate_val,
                            "直播台整體操台感受": ct_feeling.strip(), "主管提醒改善事項": ct_sup_remind.strip(),
                            "提案改善": ct_proposal.strip() or "無",
                            "需求截圖檔名": img_name, "需求截圖編碼": img_b64,
                            "有無8D": "是" if ct_has_8d_chk else "否", "8D檔名": ct_8d_name, "8D檔案編碼": ct_8d_b64,
                            "操台結構JSON": json.dumps(sessions_json_list, ensure_ascii=False) if sessions_json_list else "",
                            "前段交接紀錄": handover_str
                        }

                        write_dict_to_sheet(ws_caotai, CAOTAI_HEADERS, caotai_dict)
                        clear_all_caches()

                        st.session_state.ct_shift_rows = 1
                        st.session_state.ct_task_rows = 3
                        st.session_state.ct_stream_rows = 1
                        st.session_state.ct_handover_rows = 1
                        st.session_state.form_ver += 1
                        st.session_state.submit_success_msg = f"{'✅ 【覆蓋成功】' if was_overwritten else '🎉 【送出成功】'}您於 {clean_cdate} 的回報已完成（總上班時數：{work_hr} 小時 / 計入結算操台總時數：{format_hours_clean(op_hr)} H）！"
                        st.rerun()
                except ValueError as ve:
                    st.error(f"❌ {ve}")

        st.divider()
        with st.expander("🗂️ 檢視 / 撤回我近期已送出的操台部門回報"):
            df_ct_check = load_caotai_df()
            if not df_ct_check.empty:
                my_ct_df = df_ct_check[df_ct_check["帳號"] == user["username"]].sort_values(by=["回報日期", "送出時間"], ascending=[False, False]).head(10)
                for _, mrow in my_ct_df.iterrows():
                    m_id = mrow["回報單號"]
                    mc1, mc2 = st.columns([4, 2])
                    sh_txt = format_shifts_display(mrow.get("上班時間", ""), mrow.get("下班時間", ""))
                    mc1.markdown(f"**📅 日期：{mrow['回報日期']}** ｜ 上下班：`{sh_txt}` ({mrow.get('上班總時數(小時)', '')}H) ｜ 直播台：{mrow['直播台名稱']}")
                    with mc2:
                        if st.session_state.confirm_del_id == f"self_ct_{m_id}":
                            sc1, sc2 = st.columns(2)
                            if sc1.button("✅ 確定刪除", key=f"yes_sct_{m_id}", type="primary", use_container_width=True):
                                delete_caotai_by_id(ws_caotai, ws_caotai_compact, ws_caotai_comp, m_id)
                                st.session_state.confirm_del_id = None; st.rerun()
                            if sc2.button("❌ 取消", key=f"no_sct_{m_id}", use_container_width=True):
                                st.session_state.confirm_del_id = None; st.rerun()
                        else:
                            if st.button("🗑️ 撤回刪除", key=f"self_ct_del_{m_id}", use_container_width=True):
                                st.session_state.confirm_del_id = f"self_ct_{m_id}"; st.rerun()

    # =========================================================================
    # ---------------- 功能 B：修改密碼 ----------------
    # =========================================================================
    elif choice == "🔒 修改密碼":
        st.title("🔒 修改個人密碼")
        with st.form("change_pw_form"):
            old_p = st.text_input("請輸入舊密碼 (或信箱收到的臨時密碼)", type="password")
            new_p1 = st.text_input("請輸入新密碼", type="password")
            new_p2 = st.text_input("請再次確認新密碼", type="password")
            pw_submit = st.form_submit_button("更新密碼", type="primary")
        if pw_submit:
            if new_p1 != new_p2:
                st.error("❌ 兩次新密碼輸入不一致！")
            elif hash_password(old_p) != user["password_hash"]:
                st.error("❌ 舊密碼輸入錯誤！")
            else:
                row_idx = find_user_row_idx(ws_users, user["username"])
                if row_idx:
                    new_hash = hash_password(new_p1)
                    ws_users.update_cell(row_idx, 2, new_hash)
                    clear_all_caches()
                    st.session_state.user_info["password_hash"] = new_hash
                    st.query_params["t"] = make_auth_token(user["username"], new_hash)
                    st.success("✅ 密碼更新成功！")

    # =========================================================================
    # ---------------- 功能 C：帳號與權限管理 (僅限最高管理員 is_super) ----------------
    # =========================================================================
    elif choice == "👥 帳號與權限管理" and is_super:
        st.title("👥 雙部門帳號、部門歸屬與三級權限管理中心（最高管理員專屬）")
        users_df = load_users_df()
        if not users_df.empty:
            display_users = users_df.copy()
            def fmt_role_label(r_row):
                un = str(r_row.get("登入帳號", "")).strip()
                rl = str(r_row.get("系統權限", "")).strip()
                if un == "admin" or rl == "super_admin":
                    return "🌟 最高管理員 (全權限)"
                elif rl == "admin":
                    return "🛡️ 一般管理員 (僅操台核對/補打/新增直播台/填回報)"
                return "👤 一般同仁 (僅填回報)"
            display_users["目前權限"] = display_users.apply(fmt_role_label, axis=1)
            st.dataframe(display_users[["登入帳號", "真實姓名", "所屬部門", "綁定信箱", "目前權限", "建立時間"]], use_container_width=True)

        st.divider()
        col_m1, col_m2 = st.columns(2)
        with col_m1:
            st.subheader("🛡️ 調整現有帳號部門 / 三級權限 / 密碼")
            if not users_df.empty:
                user_options = [f"{r['真實姓名']} (部門: {r.get('所屬部門','黃金部門')} | 帳號: {r['登入帳號']} | 權限: {r['系統權限']})" for _, r in users_df.iterrows()]
                selected_opt = st.selectbox("請選擇要操作的帳號", user_options)
                target_row = users_df.iloc[user_options.index(selected_opt)]
                target_uname = target_row["登入帳號"]
                
                dept_list = ["黃金部門", "操台部門", "跨部門(兩部門皆可填寫)"]
                curr_dept = target_row.get("所屬部門", "黃金部門")
                new_dept = st.selectbox("調整所屬部門：", dept_list, index=dept_list.index(curr_dept) if curr_dept in dept_list else 0)
                
                role_choices = ["staff", "admin", "super_admin"]
                curr_r_val = "super_admin" if target_uname == "admin" else str(target_row.get("系統權限", "staff")).strip()
                r_idx = role_choices.index(curr_r_val) if curr_r_val in role_choices else 0
                new_role = st.radio(
                    "選擇權限等級：",
                    role_choices,
                    index=r_idx,
                    format_func=lambda x: "👤 一般同仁 (僅填寫回報)" if x == "staff" else ("🛡️ 一般管理員 (僅可看操台核對、補打、新增直播台、填回報)" if x == "admin" else "🌟 最高管理員 (擁有全系統所有後台與帳號權限)")
                )
                if st.button("💾 儲存部門與權限變更", type="primary"):
                    if target_uname == "admin" and new_role != "super_admin":
                        st.error("❌ 預設最高管理員 `admin` 不可降級！")
                    else:
                        sheet_row = find_user_row_idx(ws_users, target_uname)
                        if sheet_row:
                            if ws_users.col_count < 7:
                                ws_users.add_cols(7 - ws_users.col_count)
                            ws_users.update_cell(sheet_row, 5, new_role)
                            ws_users.update_cell(sheet_row, 7, new_dept)
                            clear_all_caches()
                            if target_uname == user["username"]:
                                st.session_state.user_info["role"] = new_role
                                st.session_state.user_info["dept"] = new_dept
                            st.success("✅ 權限與部門更新成功！"); st.rerun()
                            
                st.markdown("---")
                force_pass = st.text_input("強制設定新密碼 (免信箱驗證)", placeholder="例如：gold8888", key="f_pass")
                if st.button("🔑 直接更新該帳號密碼") and force_pass.strip():
                    sheet_row = find_user_row_idx(ws_users, target_uname)
                    if sheet_row:
                        ws_users.update_cell(sheet_row, 2, hash_password(force_pass.strip()))
                        clear_all_caches()
                        st.success(f"✅ 已將密碼重設為：`{force_pass.strip()}`")

                st.markdown("---")
                confirm_del = st.checkbox(f"確認永久刪除「{target_row['真實姓名']} ({target_uname})」")
                if st.button("🗑️ 刪除此帳號", disabled=not confirm_del):
                    if target_uname in ["admin", user["username"]]:
                        st.error("❌ 無法刪除 `admin` 或目前登入中的帳號！")
                    else:
                        sheet_row = find_user_row_idx(ws_users, target_uname)
                        if sheet_row:
                            ws_users.delete_rows(sheet_row)
                            clear_all_caches(); st.rerun()

        with col_m2:
            st.subheader("➕ 由後台直接幫同仁建立帳號")
            adm_dept = st.selectbox("選擇所屬部門", ["黃金部門", "操台部門", "跨部門(兩部門皆可填寫)"], key="a_dept")
            adm_name = st.text_input("同仁真實姓名", key="a_name")
            adm_email = st.text_input("同仁常用信箱", key="a_email")
            adm_user = st.text_input("設定登入帳號", key="a_user")
            adm_pass = st.text_input("設定預設密碼", value="gold8888", key="a_pass")
            adm_role = st.selectbox(
                "初始權限",
                ["staff", "admin", "super_admin"],
                format_func=lambda x: "👤 一般同仁" if x == "staff" else ("🛡️ 一般管理員 (僅操台核對/補打/新增直播台/填回報)" if x == "admin" else "🌟 最高管理員 (全權限)")
            )
            if st.button("➕ 立即建立帳號", type="primary"):
                if not all([adm_name.strip(), adm_email.strip(), adm_user.strip(), adm_pass.strip()]):
                    st.warning("⚠️ 請填寫所有欄位！")
                elif not users_df.empty and adm_user.strip() in users_df["登入帳號"].values:
                    st.error("❌ 此登入帳號已經存在！")
                else:
                    if ws_users.col_count < 7:
                        ws_users.add_cols(7 - ws_users.col_count)
                    ws_users.append_row([adm_user.strip(), hash_password(adm_pass.strip()), adm_name.strip(), adm_email.strip(), adm_role, get_tw_now().strftime("%Y-%m-%d %H:%M:%S"), adm_dept])
                    clear_all_caches()
                    st.success(f"✅ 已建立 **{adm_name}** 帳號！"); st.rerun()

    # =========================================================================
    # ---------------- 功能 D：主管後台數據中心 (僅限最高管理員 is_super) ----------------
    # =========================================================================
    elif choice == "📊 主管後台數據中心" and is_super:
        curr_ym = get_tw_today().strftime("%Y-%m")
        curr_qtr = get_quarter_label(str(get_tw_today()))

        top_c1, top_c2 = st.columns([3.5, 1.2])
        top_c1.title("📊 最高主管後台數據中心")
        with top_c2:
            st.write("")
            if st.button("🔄 立即刷新最新數據與圖表", use_container_width=True):
                clear_all_caches(); st.rerun()

        dept_tab1, dept_tab2, dept_tab3 = st.tabs([
            "✨ 【黃金部門】數據與回報管理",
            "🎛️ 【操台部門】工時、專項效率分析與回報管理",
            "🚨 【季稽核專區】跨部門客訴區間查詢與匯出"
        ])

        # ==================== 分頁 1：黃金部門後台 ====================
        with dept_tab1:
            df = load_reports_df()
            if df.empty:
                st.info("目前黃金部門尚無任何回報資料。")
            else:
                for col in ["包貨件數", "包貨總分鐘", "單件包貨耗時(分)", "寄貨件數", "客服總分鐘", "直播總分鐘"]:
                    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0) if col in df.columns else 0
                df["上班總分鐘"] = df.apply(lambda r: calc_minutes_str(r.get("上班時間", "09:00"), r.get("下班時間", "18:00")), axis=1)
                df["上班時數(小時)"] = (df["上班總分鐘"] / 60.0).round(2)
                df["包貨總分鐘"] = df.apply(lambda r: calc_minutes_str(r.get("包貨開始", "無"), r.get("包貨結束", "無")) or r["包貨總分鐘"], axis=1)
                df["單件包貨耗時(分)"] = df.apply(lambda r: round(r["包貨總分鐘"] / r["包貨件數"], 2) if r["包貨件數"] > 0 else 0, axis=1)
                df["客服總分鐘"] = df.apply(lambda r: calc_minutes_str(r.get("客服開始", "無"), r.get("客服結束", "無")) or r["客服總分鐘"], axis=1)
                df["直播總分鐘"] = df.apply(lambda r: calc_minutes_str(r.get("直播開始", "無"), r.get("直播結束", "無")) or r["直播總分鐘"], axis=1)
                df["月份"] = df["回報日期"].astype(str).str.slice(0, 7)
                df["季度"] = df["回報日期"].apply(get_quarter_label)
                
                col_f1, col_f2, col_f3 = st.columns(3)
                filter_mode = col_f1.radio("統計週期維度", ["📅 依月份檢視", "📆 依季度檢視 (Q1~Q4)"], horizontal=True, key="g_fmode")
                if filter_mode == "📅 依月份檢視":
                    g_months_opts = ["全部月份"] + sorted(list(set(df["月份"].unique().tolist() + [curr_ym])), reverse=True)
                    sel_period = col_f2.selectbox("選擇統計月份 (預設當月)", g_months_opts, index=g_months_opts.index(curr_ym), key="g_fper")
                else:
                    g_qtr_opts = ["全部季度"] + sorted(list(set(df["季度"].unique().tolist() + [curr_qtr])), reverse=True)
                    sel_period = col_f2.selectbox("選擇統計季度 (預設當季)", g_qtr_opts, index=g_qtr_opts.index(curr_qtr), key="g_fqtr")
                sel_name = col_f3.selectbox("👤 選擇統計同仁", ["全部同仁"] + sorted(df["姓名"].unique().tolist()), key="g_fname")
                    
                filtered_df = df.copy()
                if filter_mode == "📅 依月份檢視" and sel_period != "全部月份":
                    filtered_df = filtered_df[filtered_df["月份"] == sel_period]
                elif filter_mode != "📅 依月份檢視" and sel_period != "全部季度":
                    filtered_df = filtered_df[filtered_df["季度"] == sel_period]
                if sel_name != "全部同仁":
                    filtered_df = filtered_df[filtered_df["姓名"] == sel_name]

                total_packs = int(filtered_df["包貨件數"].sum())
                total_pack_min = float(filtered_df["包貨總分鐘"].sum())
                k0, k1, k2, k3, k4, k5 = st.columns(6)
                k0.metric("🕒 區間上班總時數", f"{round(filtered_df['上班總分鐘'].sum() / 60.0, 1)} 小時")
                k1.metric("📦 區間總包貨件數", f"{total_packs} 件")
                k2.metric("⚡ 平均單件包貨耗時", f"{round(total_pack_min / total_packs, 2) if total_packs > 0 else 0} 分/件")
                k3.metric("🚚 區間總寄貨件數", f"{int(filtered_df['寄貨件數'].sum())} 件")
                k4.metric("💬 客服累計總時數", f"{round(filtered_df['客服總分鐘'].sum() / 60.0, 1)} 小時")
                k5.metric("🎥 直播累計總時數", f"{round(filtered_df['直播總分鐘'].sum() / 60.0, 1)} 小時")

                st.divider()
                if not filtered_df.empty:
                    summary_df = filtered_df.groupby("姓名").agg(
                        出勤回報天數=("回報單號", "count"),
                        當月上班總時數_小時=("上班總分鐘", lambda x: round(x.sum() / 60.0, 2)),
                        總包貨件數=("包貨件數", "sum"),
                        總包貨耗時_分=("包貨總分鐘", "sum"),
                        總寄貨件數=("寄貨件數", "sum"),
                        客服總時數_小時=("客服總分鐘", lambda x: round(x.sum() / 60.0, 2)),
                        直播總時數_小時=("直播總分鐘", lambda x: round(x.sum() / 60.0, 2)),
                        客訴發生次數=("有無客訴", lambda x: (x == "有").sum())
                    ).reset_index()
                    summary_df["平均每件包貨耗時(分/件)"] = summary_df.apply(lambda r: round(r["總包貨耗時_分"] / r["總包貨件數"], 2) if r["總包貨件數"] > 0 else 0, axis=1)
                    summary_df = summary_df[["姓名", "出勤回報天數", "當月上班總時數_小時", "總包貨件數", "總包貨耗時_分", "平均每件包貨耗時(分/件)", "總寄貨件數", "客服總時數_小時", "直播總時數_小時", "客訴發生次數"]]
                    st.subheader(f"📈 黃金部門 - 各同仁統計總表 ({sel_period} - {sel_name})")
                    st.dataframe(summary_df, use_container_width=True)

                    st.divider()
                    st.subheader("📈 每日包貨效率折線圖（橫軸：天 ／ 縱軸：單件包貨耗時分鐘）")
                    daily_pack_df = filtered_df[filtered_df["包貨件數"] > 0].copy()
                    if not daily_pack_df.empty:
                        daily_grouped = daily_pack_df.groupby(["回報日期", "姓名"], as_index=False).agg(當日包貨件數=("包貨件數", "sum"), 當日包貨總分鐘=("包貨總分鐘", "sum"))
                        daily_grouped["單件包貨耗時(分/件)"] = (daily_grouped["當日包貨總分鐘"] / daily_grouped["當日包貨件數"]).round(2)
                        sorted_all_dates = sorted(daily_grouped["回報日期"].unique().tolist())
                        daily_grouped = daily_grouped.sort_values(["回報日期", "姓名"])

                        fig_compare = px.line(daily_grouped, x="回報日期", y="單件包貨耗時(分/件)", color="姓名", markers=True, text="單件包貨耗時(分/件)",
                                              hover_data=["當日包貨件數", "當日包貨總分鐘"], category_orders={"回報日期": sorted_all_dates}, title="👥 各同仁包貨效率比較折線圖")
                        fig_compare.update_xaxes(type="category", categoryorder="array", categoryarray=sorted_all_dates)
                        fig_compare.update_traces(textposition="top center", connectgaps=True, marker=dict(size=9))
                        st.plotly_chart(fig_compare, use_container_width=True)
                else:
                    st.info(f"📅 目前「{sel_period}」尚無回報資料。")

                st.divider()
                col_dl1, col_dl2 = st.columns([2, 1])
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine="openpyxl") as writer:
                    if not filtered_df.empty: summary_df.to_excel(writer, index=False, sheet_name="1_人員工時與統計彙整")
                    filtered_df.drop(columns=["8D檔案編碼"], errors="ignore").to_excel(writer, index=False, sheet_name="2_每日作業明細")
                    style_excel_File(writer)
                safe_p = sel_period if "全部" not in sel_period else "ALL"
                col_dl1.download_button("📊 點擊下載【黃金部門】Excel 報表 (.xlsx)", data=output.getvalue(), file_name=f"Gold_Report_{safe_p}_{get_tw_today().strftime('%Y%m%d')}.xlsx", type="primary", use_container_width=True)
                if col_dl2.button("✨ 重新美化並同步 Google 試算表", key="sync_g_btn", use_container_width=True):
                    sync_pretty_sheets(ws_reports, ws_compact, ws_comp, apply_style=True); clear_all_caches(); st.success("✅ 已同步！")

                st.divider()
                st.subheader("📋 黃金部門 - 每日回報詳細內容檢視、修改與刪除管理")
                det_c1, det_c2, det_c3, det_c4 = st.columns(4)
                all_m_det = ["全部月份"] + sorted(list(set(df["月份"].unique().tolist() + [curr_ym])), reverse=True)
                default_g_det_m = sel_period if (filter_mode == "📅 依月份檢視" and sel_period in all_m_det) else curr_ym
                det_month = det_c1.selectbox("📅 檢視月份", all_m_det, index=all_m_det.index(default_g_det_m), key=f"det_m_sel_{default_g_det_m}")
                all_n_det = ["全部同仁"] + sorted(df["姓名"].unique().tolist())
                det_name = det_c2.selectbox("👤 檢視同仁", all_n_det, index=all_n_det.index(sel_name), key=f"det_n_sel_{sel_name}")
                detail_df = df.copy()
                if det_month != "全部月份": detail_df = detail_df[detail_df["月份"] == det_month]
                if det_name != "全部同仁": detail_df = detail_df[detail_df["姓名"] == det_name]
                det_date = det_c3.selectbox("📆 特定日期", ["全部日期"] + sorted(detail_df["回報日期"].unique().tolist(), reverse=True), key="det_d_sel")
                det_status = det_c4.selectbox("🚨 快篩", ["全部回報", "🚨 僅看有客訴", "📎 僅看有附8D報告"], key="det_s_sel")
                if det_date != "全部日期": detail_df = detail_df[detail_df["回報日期"] == det_date]
                if det_status == "🚨 僅看有客訴": detail_df = detail_df[detail_df["有無客訴"] == "有"]
                elif det_status == "📎 僅看有附8D報告": detail_df = detail_df[detail_df["有無8D"] == "是"]

                g_sorted_det = detail_df.sort_values(by=["回報日期", "送出時間"], ascending=[False, False]).reset_index(drop=True)
                if not g_sorted_det.empty:
                    g_pg1, g_pg2 = st.columns([2, 1])
                    g_page_size = g_pg2.selectbox("每頁顯示筆數", [25, 50, 100, 500], index=0, key="g_psize")
                    g_tot_pages = max(1, (len(g_sorted_det) - 1) // g_page_size + 1)
                    g_curr_p = g_pg1.number_input(f"📄 共 {len(g_sorted_det)} 筆紀錄｜切換頁碼 (共 {g_tot_pages} 頁)", min_value=1, max_value=g_tot_pages, value=1, step=1, key="g_pnum")
                    g_slice = g_sorted_det.iloc[(g_curr_p - 1) * g_page_size : g_curr_p * g_page_size]

                    for idx, row in g_slice.iterrows():
                        r_id = row.get("回報單號", f"idx_{idx}")
                        p_cnt_v, s_cnt_v = safe_int(row.get("包貨件數", 0)), safe_int(row.get("寄貨件數", 0))
                        exp_t = f"📅 {row.get('回報日期', '')} ｜ 👤 {row.get('姓名', '')} ｜ 🕒 {row.get('上班時間', '')}~{row.get('下班時間', '')} ({row.get('上班時數(小時)', 0)}H) ｜ 📦 包貨：{p_cnt_v}件 / 🚚 寄貨：{s_cnt_v}件"
                        is_ed = (st.session_state.edit_report_id == r_id)
                        with st.expander(exp_t, expanded=(idx == (g_curr_p - 1) * g_page_size or is_ed)):
                            for line in str(row.get("今日處理事項", "")).split("\n"):
                                if line.strip(): st.markdown(f"- {line}")
                            col_p1, col_p2 = st.columns(2)
                            col_p1.info(f"💡 提案改善：{row.get('提案改善', '') or '無'}")
                            col_p2.warning(f"🤝 對同仁想法：{row.get('對同仁想法', '') or '無'}")
                            foot_c1, foot_c2, foot_c3 = st.columns([2.5, 1.2, 1.3])
                            foot_c1.caption(f"單號：{r_id} ｜ 送出時間：{row.get('送出時間', '')}")
                            if is_ed:
                                if foot_c2.button("❌ 收合修改", key=f"cl_ed_{r_id}", use_container_width=True): st.session_state.edit_report_id = None; st.rerun()
                            else:
                                if foot_c2.button("✏️ 修改內容", key=f"adm_ed_{r_id}", use_container_width=True): st.session_state.edit_report_id = r_id; st.rerun()
                            with foot_c3:
                                if st.session_state.confirm_del_id == f"adm_{r_id}":
                                    dc1, dc2 = st.columns(2)
                                    if dc1.button("✅ 確定", key=f"y_adm_{r_id}", type="primary"): delete_report_by_id(ws_reports, ws_compact, ws_comp, r_id); st.session_state.confirm_del_id = None; st.rerun()
                                    if dc2.button("❌ 取消", key=f"n_adm_{r_id}"): st.session_state.confirm_del_id = None; st.rerun()
                                else:
                                    if st.button("🗑️ 刪除此筆", key=f"adm_del_{r_id}", use_container_width=True): st.session_state.confirm_del_id = f"adm_{r_id}"; st.rerun()

                            if is_ed:
                                with st.form(key=f"edit_form_{r_id}"):
                                    ec1, ec2, ec3, ec4 = st.columns(4)
                                    e_date = ec1.date_input("回報日期", parse_date_safe(row.get("回報日期", "")))
                                    e_name = ec2.text_input("姓名", value=str(row.get("姓名", "")))
                                    e_ws = ec3.time_input("上班時間", parse_time_safe(row.get("上班時間", "09:00")), step=60)
                                    e_we = ec4.time_input("下班時間", parse_time_safe(row.get("下班時間", "18:00"), datetime.time(18, 0)), step=60)
                                    ep1, ep2, ep3, ep4 = st.columns(4)
                                    e_ps = ep1.time_input("包貨開始", parse_time_safe(row.get("包貨開始", "10:00"), datetime.time(10, 0)), step=60)
                                    e_pe = ep2.time_input("包貨結束", parse_time_safe(row.get("包貨結束", "12:00"), datetime.time(12, 0)), step=60)
                                    e_pc = ep3.number_input("包貨件數", min_value=0, value=p_cnt_v, step=1)
                                    e_sc = ep4.number_input("寄貨件數", min_value=0, value=s_cnt_v, step=1)
                                    e_tasks = st.text_area("今日處理事項明細", value=str(row.get("今日處理事項", "")), height=90)
                                    if st.form_submit_button("💾 儲存修改", type="primary", use_container_width=True):
                                        new_w_dur = calc_minutes(e_ws, e_we)
                                        new_p_dur = calc_minutes(e_ps, e_pe) if e_pc > 0 else 0
                                        upd = dict(row)
                                        upd.update({
                                            "回報日期": normalize_date_str(e_date), "姓名": e_name.strip(),
                                            "上班時間": e_ws.strftime("%H:%M"), "下班時間": e_we.strftime("%H:%M"), "上班總分鐘": new_w_dur,
                                            "包貨開始": e_ps.strftime("%H:%M") if e_pc > 0 else "無", "包貨結束": e_pe.strftime("%H:%M") if e_pc > 0 else "無",
                                            "包貨件數": e_pc, "包貨總分鐘": new_p_dur, "單件包貨耗時(分)": round(new_p_dur / e_pc, 2) if e_pc > 0 else 0,
                                            "寄貨件數": e_sc, "今日處理事項": e_tasks.strip()
                                        })
                                        write_dict_to_sheet(ws_reports, REPORT_HEADERS, upd, target_report_id=r_id)
                                        clear_all_caches()
                                        st.session_state.edit_report_id = None; st.rerun()

        # ==================== 分頁 2：操台部門後台 ====================
        with dept_tab2:
            st.info("💡 若要依直播台、人員或日期匯出「操台時數對帳單 (Excel / TXT)」、補打漏報紀錄或檢視各台當月累加時數，可直接點擊左側選單的 **『📋 操台時數核對與匯出專頁』**！")
            df_ct = load_caotai_df()
            if df_ct.empty:
                st.info("目前操台部門尚無任何回報資料。")
            else:
                if "主管提醒改善事項" not in df_ct.columns:
                    df_ct["主管提醒改善事項"] = "無"
                df_ct["是否補單"] = df_ct["回報單號"].astype(str).str.startswith("CT_ADD_")
                df_ct["上班總分鐘"] = df_ct.apply(lambda r: 0 if r["是否補單"] else calc_minutes_str(r.get("上班時間", ""), r.get("下班時間", "")), axis=1)
                df_ct["上班總時數(小時)"] = (df_ct["上班總分鐘"] / 60.0).round(2)
                df_ct["操台時數(小時)"] = df_ct.apply(lambda r: round(sum(s["hours"] for s in parse_caotai_sessions_from_row(r)), 1) if parse_caotai_sessions_from_row(r) else parse_caotai_hours(r.get("操台時間", "")), axis=1)
                df_ct["有無操台_判定"] = df_ct.apply(lambda r: "無" if (str(r.get("有無操台", "")).strip() == "無" or str(r.get("直播台名稱", "")).strip() in ["當日無操台", "前段交接(不計入總時數)"]) else "有", axis=1)
                df_ct["判定有客訴"] = df_ct.apply(is_caotai_row_complaint, axis=1)
                df_ct["月份"] = df_ct["回報日期"].astype(str).str.slice(0, 7)

                df_ct[[
                    "找照片_張", "找照片_分", "找照片_時速",
                    "驗證_張", "驗證_分", "驗證_時速",
                    "改名_隻", "改名_分", "改名_時速",
                    "生圖_張", "生圖_分", "生圖_時速",
                    "是否舊文字解析"
                ]] = df_ct.apply(resolve_extra_metrics_row, axis=1)

                ct_f1, ct_f2 = st.columns(2)
                ct_months = ["全部月份"] + sorted(list(set(df_ct["月份"].unique().tolist() + [curr_ym])), reverse=True)
                sel_ct_month = ct_f1.selectbox("📅 選擇統計月份 (預設當月)", ct_months, index=ct_months.index(curr_ym), key="ct_m_top")
                ct_names = ["全部同仁"] + sorted(df_ct["姓名"].unique().tolist())
                sel_ct_name = ct_f2.selectbox("👤 選擇統計同仁", ct_names, key="ct_n_top")

                f_ct_df = df_ct.copy()
                if sel_ct_month != "全部月份": f_ct_df = f_ct_df[f_ct_df["月份"] == sel_ct_month]
                if sel_ct_name != "全部同仁": f_ct_df = f_ct_df[f_ct_df["姓名"] == sel_ct_name]

                real_att_days = int((~f_ct_df["是否補單"]).sum())
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("📅 區間出勤日報筆數", f"{real_att_days} 天")
                m2.metric("🕒 累計上班總時數", f"{round(f_ct_df['上班總時數(小時)'].sum(), 2)} 小時")
                m3.metric("🎛️ 累計結算操台總時數(含補打)", f"{round(f_ct_df['操台時數(小時)'].sum(), 1)} 小時")
                m4.metric("🚨 直播有客訴筆數", f"{int(f_ct_df['判定有客訴'].sum())} 筆")

                st.divider()
                if not f_ct_df.empty:
                    summary_records = []
                    for st_n, grp in f_ct_df.groupby("姓名"):
                        summary_records.append({
                            "姓名": st_n,
                            "出勤天數": int((~grp["是否補單"]).sum()),
                            "管理員補單筆數": int(grp["是否補單"].sum()),
                            "上班總時數_H": round(grp["上班總時數(小時)"].sum(), 2),
                            "結算操台總時數_H": round(grp["操台時數(小時)"].sum(), 1),
                            "總找照片_張": int(grp["找照片_張"].sum()),
                            "平均找照片_張每H": calc_weighted_hourly_rate(grp, "找照片_張", "找照片_分"),
                            "最高找照片_張每H": float(grp["找照片_時速"].max()),
                            "總驗證照_張": int(grp["驗證_張"].sum()),
                            "平均驗證照_張每H": calc_weighted_hourly_rate(grp, "驗證_張", "驗證_分"),
                            "最高驗證照_張每H": float(grp["驗證_時速"].max()),
                            "總系統改名_隻": int(grp["改名_隻"].sum()),
                            "平均改名_隻每H": calc_weighted_hourly_rate(grp, "改名_隻", "改名_分"),
                            "最高改名_隻每H": float(grp["改名_時速"].max()),
                            "總生成驗證照_張": int(grp["生圖_張"].sum()),
                            "平均生成驗證照_張每H": calc_weighted_hourly_rate(grp, "生圖_張", "生圖_分"),
                            "最高生成驗證照_張每H": float(grp["生圖_時速"].max()),
                            "客訴次數": int(grp["判定有客訴"].sum())
                        })
                    ct_summary_df = pd.DataFrame(summary_records)
                    st.subheader(f"📈 操台部門 - 各同仁工時與 4 大專項效率總表 ({sel_ct_month} - {sel_ct_name})")
                    st.dataframe(ct_summary_df, use_container_width=True)

                    st.divider()
                    period_tag_label = f"當月({sel_ct_month})" if sel_ct_month != "全部月份" else "歷史總計"
                    st.subheader(f"🏆 各同仁專項最高 ＆ {period_tag_label}平均紀錄（一鍵複製）")

                    def fmt_best_m(sub_df, cnt_col, min_col, rate_col, unit_name):
                        v_df = sub_df[sub_df[rate_col] > 0]
                        if not v_df.empty:
                            b_r = v_df.loc[v_df[rate_col].idxmax()]
                            return f"每小時 {b_r[rate_col]} {unit_name}（{b_r['回報日期']}：{safe_int(b_r[cnt_col])}{unit_name}/{safe_int(b_r[min_col])}分）"
                        return "尚無紀錄"

                    def fmt_avg_m(sub_df, cnt_col, min_col, unit_name):
                        v_df = sub_df[(sub_df[cnt_col] > 0) & (sub_df[min_col] > 0)]
                        if not v_df.empty:
                            tot_c, tot_m = safe_int(v_df[cnt_col].sum()), safe_int(v_df[min_col].sum())
                            return f"每小時 {round(tot_c / (tot_m / 60.0), 1)} {unit_name}（共 {tot_c}{unit_name}/{tot_m}分）"
                        return "尚無紀錄"

                    combined_lines = []
                    for st_n in ([sel_ct_name] if sel_ct_name != "全部同仁" else sorted(f_ct_df["姓名"].unique().tolist())):
                        sub_s = f_ct_df[f_ct_df["姓名"] == st_n]
                        if any([sub_s["找照片_張"].sum() > 0, sub_s["驗證_張"].sum() > 0, sub_s["改名_隻"].sum() > 0, sub_s["生圖_張"].sum() > 0]) or sel_ct_name != "全部同仁":
                            lb = f"【{st_n}】最高表現 👉 找照片：{fmt_best_m(sub_s,'找照片_張','找照片_分','找照片_時速','張')} ｜ 驗證：{fmt_best_m(sub_s,'驗證_張','驗證_分','驗證_時速','張')} ｜ 改名：{fmt_best_m(sub_s,'改名_隻','改名_分','改名_時速','隻')} ｜ 生圖：{fmt_best_m(sub_s,'生圖_張','生圖_分','生圖_時速','張')}"
                            la = f"【{st_n}】{period_tag_label}平均 📊 找照片：{fmt_avg_m(sub_s,'找照片_張','找照片_分','張')} ｜ 驗證：{fmt_avg_m(sub_s,'驗證_張','驗證_分','張')} ｜ 改名：{fmt_avg_m(sub_s,'改名_隻','改名_分','隻')} ｜ 生圖：{fmt_avg_m(sub_s,'生圖_張','生圖_分','張')}"
                            combined_lines.append(f"{lb}\n{la}")
                    if combined_lines:
                        st.code("\n\n".join(combined_lines), language="text")

                    st.divider()
                    st.subheader("📈 操台外事項 - 每日每小時效率折線圖")
                    def render_rate_chart(container, data_df, rate_col, cnt_col, min_col, title_str, y_label):
                        with container:
                            st.markdown(f"#### {title_str}")
                            valid_d = data_df[data_df[rate_col] > 0].copy()
                            if not valid_d.empty:
                                d_sorted = sorted(valid_d["回報日期"].unique().tolist())
                                valid_d = valid_d.sort_values(["回報日期", "姓名"])
                                fig = px.line(valid_d, x="回報日期", y=rate_col, color="姓名", markers=True, text=rate_col, hover_data=[cnt_col, min_col], category_orders={"回報日期": d_sorted})
                                fig.update_xaxes(type="category", categoryorder="array", categoryarray=d_sorted)
                                fig.update_traces(textposition="top center", connectgaps=True, marker=dict(size=9))
                                st.plotly_chart(fig, use_container_width=True)
                            else:
                                st.caption(f"尚無『{title_str}』紀錄。")

                    r1_c1, r1_c2 = st.columns(2)
                    render_rate_chart(r1_c1, f_ct_df, "找照片_時速", "找照片_張", "找照片_分", "🖼️ 每小時找照片 (張/H)", "張/H")
                    render_rate_chart(r1_c2, f_ct_df, "驗證_時速", "驗證_張", "驗證_分", "✅ 每小時驗證照片 (張/H)", "張/H")
                    r2_c1, r2_c2 = st.columns(2)
                    render_rate_chart(r2_c1, f_ct_df, "改名_時速", "改名_隻", "改名_分", "✏️ 每小時系統改名 (隻/H)", "隻/H")
                    render_rate_chart(r2_c2, f_ct_df, "生圖_時速", "生圖_張", "生圖_分", "🤖 每小時生成驗證照 (張/H)", "張/H")

                st.divider()
                st.subheader("📋 操台部門 - 每日回報詳細內容與刪除管理")
                ct_sorted_all = f_ct_df.sort_values(by=["回報日期", "送出時間"], ascending=[False, False]).reset_index(drop=True)
                if not ct_sorted_all.empty:
                    pg_c1, pg_c2 = st.columns([2.2, 1])
                    ct_page_size = pg_c2.selectbox("每頁顯示筆數", [25, 50, 100], index=0, key="ct_psize")
                    ct_tot_pages = max(1, (len(ct_sorted_all) - 1) // ct_page_size + 1)
                    ct_curr_page = pg_c1.number_input(f"📄 共 {len(ct_sorted_all)} 筆｜選擇頁碼 (1 ~ {ct_tot_pages})", min_value=1, max_value=ct_tot_pages, value=1, step=1, key="ct_pnum")
                    start_i = (ct_curr_page - 1) * ct_page_size
                    for idx, row in ct_sorted_all.iloc[start_i : start_i + ct_page_size].iterrows():
                        r_id = row.get("回報單號", f"ct_{idx}")
                        sh_inline = format_shifts_display(row.get("上班時間", ""), row.get("下班時間", ""))
                        add_tag = " 🛠️【管理員補登】" if row["是否補單"] else ""
                        exp_title = f"📅 {row.get('回報日期', '')}{add_tag} ｜ 👤 {row.get('姓名', '')} ｜ 🕒 {sh_inline} ({row.get('上班總時數(小時)', 0)}H) ｜ 🎥 {row.get('直播台名稱', '')} (計入:{row.get('操台時數(小時)', 0)}H)"
                        with st.expander(exp_title, expanded=(idx == start_i)):
                            st.markdown(f"- **操台結算明細**：`{str(row.get('操台時間', '')).replace(chr(10), ' / ')}`")
                            if str(row.get("前段交接紀錄", "")).strip() not in ["", "無"]:
                                st.warning(f"🤝 **前段交接紀錄 (不計入總時數)**：\n{row.get('前段交接紀錄', '')}")
                            st.markdown(f"- **操台外處理事項**：\n{row.get('操台外處理事項', '無')}")
                            f_c1, f_c2, f_c3 = st.columns(3)
                            f_c1.info(f"💬 整體操台感受：\n{row.get('直播台整體操台感受', '')}")
                            f_c2.success(f"📌 主管提醒改善事項：\n{row.get('主管提醒改善事項', '') or '無'}")
                            f_c3.warning(f"💡 提案改善：\n{row.get('提案改善', '無')}")
                            if st.session_state.confirm_del_id == f"adm_ct_{r_id}":
                                dc1, dc2 = st.columns(2)
                                if dc1.button("✅ 確定永久刪除", key=f"y_ct_{r_id}", type="primary"): delete_caotai_by_id(ws_caotai, ws_caotai_compact, ws_caotai_comp, r_id); st.session_state.confirm_del_id = None; st.rerun()
                                if dc2.button("❌ 取消", key=f"n_ct_{r_id}"): st.session_state.confirm_del_id = None; st.rerun()
                            else:
                                if st.button("🗑️ 刪除此筆操台回報", key=f"ct_del_{r_id}"): st.session_state.confirm_del_id = f"adm_ct_{r_id}"; st.rerun()

        # ==================== 分頁 3：季稽核專區 ====================
        with dept_tab3:
            st.subheader("🚨 季稽核專區：自訂時間區間 / 季度 客訴調閱與匯出中心")
            df_gold_all, df_ct_all = load_reports_df(), load_caotai_df()
            audit_rows = []
            if not df_gold_all.empty:
                for _, r in df_gold_all[(df_gold_all["有無客訴"] == "有") | (df_gold_all.get("有無8D", "否") == "是")].iterrows():
                    audit_rows.append({
                        "回報單號": r.get("回報單號", ""), "部門": "黃金部門",
                        "回報日期": normalize_date_str(r.get("回報日期", "")), "季度": get_quarter_label(r.get("回報日期", "")),
                        "填表同仁": r.get("姓名", ""), "1.【Who】對象/人員": f"客人：{r.get('客訴_Who', '')} (填表：{r.get('姓名', '')})",
                        "2.【Where】管道/直播台": r.get("客訴_Where", ""), "3.【When】發生時間/訂單日": r.get("客訴_When", ""),
                        "4.【What】客訴問題詳情": r.get("客訴_What", ""), "5.【Why】背後原因分析": r.get("客訴_Why", ""),
                        "6.【How】處理方式與改善結果": r.get("客訴_How", "")
                    })
            if not df_ct_all.empty:
                for _, r in df_ct_all.iterrows():
                    if is_caotai_row_complaint(r) or r.get("有無8D") == "是":
                        audit_rows.append({
                            "回報單號": r.get("回報單號", ""), "部門": "操台部門",
                            "回報日期": normalize_date_str(r.get("回報日期", "")), "季度": get_quarter_label(r.get("回報日期", "")),
                            "填表同仁": r.get("姓名", ""), "1.【Who】對象/人員": r.get("客訴_Who", "") or r.get("姓名", ""),
                            "2.【Where】管道/直播台": r.get("客訴_Where", "") or r.get("直播台名稱", ""),
                            "3.【When】發生時間/訂單日": r.get("客訴_When", ""),
                            "4.【What】客訴問題詳情": r.get("客訴_What", "") or r.get("直播中客訴", ""),
                            "5.【Why】背後原因分析": r.get("客訴_Why", ""), "6.【How】處理方式與改善結果": r.get("客訴_How", "")
                        })
            df_audit = pd.DataFrame(audit_rows)
            au_c1, au_c2, au_c3 = st.columns(3)
            q_list = ["全部季度"] + sorted(list(set((df_audit["季度"].unique().tolist() if not df_audit.empty else []) + [curr_qtr])), reverse=True)
            sel_au_q = au_c1.selectbox("選擇稽核季度 (預設當季)", q_list, index=q_list.index(curr_qtr))
            sel_au_dept = au_c2.selectbox("篩選部門", ["全部部門", "操台部門", "黃金部門"])
            sel_au_staff = au_c3.selectbox("篩選同仁", ["全部同仁"] + (sorted(df_audit["填表同仁"].unique().tolist()) if not df_audit.empty else []))

            if not df_audit.empty:
                f_audit = df_audit.copy()
                if sel_au_q != "全部季度": f_audit = f_audit[f_audit["季度"] == sel_au_q]
                if sel_au_dept != "全部部門": f_audit = f_audit[f_audit["部門"] == sel_au_dept]
                if sel_au_staff != "全部同仁": f_audit = f_audit[f_audit["填表同仁"] == sel_au_staff]
                st.dataframe(f_audit, use_container_width=True)
# === 程式碼完整結束 ===
