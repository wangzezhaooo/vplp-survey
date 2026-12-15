# -*- coding: utf-8 -*-
"""
教育数据隐私价值认知调查（网页版 / Streamlit）
由本地 tkinter 版本（7多级价格表.py）改写：
  - 环节完全一致：知情同意+人口统计 -> 注意事项 -> 7 组任务（3 组现金风险 MPL + 4 组隐私 VPLP） -> 结束结算
  - 结算规则一致：每组提交后随机抽一行结算，累计实验币按 500:1 折算
  - 数据保存：服务器本地 CSV + 可选在线表格/数据库（Supabase / Google Apps Script）
"""

import math
import os
import random
import time
from datetime import datetime

import pandas as pd
import requests
import streamlit as st

# ==================== 实验参数（与原桌面版一致） ====================
PAY_RATIO = 500  # 实验币 : 实际支付 = 500 : 1

RISK_BANK = [
    {"name": "risk1", "risk_pay": 700, "loss": 350,
     "cash_list": [700, 685, 670, 655, 640, 625, 610, 595, 580, 565, 550, 535, 520, 505,
                   490, 475, 460, 445, 430, 415, 400, 385, 370, 355, 350]},
    {"name": "risk2", "risk_pay": 440, "loss": 220,
     "cash_list": [440, 430, 420, 410, 400, 390, 380, 370, 360, 350, 340, 330, 320, 310,
                   300, 290, 280, 270, 260, 250, 240, 230, 220]},
    {"name": "risk3", "risk_pay": 320, "loss": 160,
     "cash_list": [320, 312, 304, 296, 288, 280, 272, 264, 256, 248, 240, 232, 224, 216,
                   208, 200, 192, 184, 176, 168, 160]},
]

PRIVACY_LIST = [
    {"key": "personal", "title": "个人基础数据",
     "desc": "姓名、身份证、一卡通、社保卡、借阅证、学生证、性别、年龄、出生日期、婚姻状况、宗教信仰、人脸、指纹、声纹、虹膜、照片、DNA、瞳孔、QQ账号、电子邮箱、系统账号、手机号、固话、病史、遗传史、心理健康、体检记录、身高、体重等",
     "risk_idx": 0},
    {"key": "rewards", "title": "奖惩数据",
     "desc": "国家奖学金、奖励名称、授奖单位、奖励级别、处分、警告、严重警告、留校察看、勒令退学籍、违纪记录等",
     "risk_idx": 1},
    {"key": "management", "title": "学生管理数据",
     "desc": "专业、学科、学历、就读形式、年级、退学记录、借阅历史、浏览记录、搜索痕迹、入离馆时间、贫困资助、助学贷款、减免学费、绿色通道、工作单位、所属部门、单位性质、工作职位等",
     "risk_idx": 2},
    {"key": "learning", "title": "学习数据",
     "desc": "挂科科目、挂科次数、重修科目、逃课记录、体测成绩、文体活动、出勤次数、缺勤原因等",
     "risk_idx": 2},
]

# 任务顺序：现金1 -> 个人 -> 现金2 -> 奖惩 -> 现金3 -> 管理 -> 学习
TASK_SEQ = [("cash", 0), ("privacy", 0), ("cash", 1), ("privacy", 1),
            ("cash", 2), ("privacy", 2), ("privacy", 3)]

CSV_COLUMNS = [
    "时间", "被试编号",
    "性别", "年龄段", "学历", "收入",
    "现金风险1_转换行", "现金风险2_转换行", "现金风险3_转换行",
    "个人基础数据_隐私转换行", "奖惩数据_隐私转换行",
    "学生管理数据_隐私转换行", "学习数据_隐私转换行",
    "累计结算金额（实验币）", "折算实际支付（元）",
    "现金风险1_r", "现金风险2_r", "现金风险3_r",
    "个人基础数据_VPLP", "奖惩数据_VPLP", "学生管理数据_VPLP", "学习数据_VPLP",
    "结算明细",
]

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


# ==================== 配置读取 ====================
def secret_get(section, key, default=""):
    """安全读取 st.secrets（未配置时不报错）"""
    try:
        return st.secrets[section][key]
    except Exception:
        return default


ADMIN_PW = str(secret_get("admin", "password", "vplp2026"))


def csv_path():
    """数据文件位置：优先环境变量 VPLP_DATA_DIR，其次 ./data"""
    target = os.environ.get("VPLP_DATA_DIR") or os.path.join(BASE_DIR, "data")
    try:
        os.makedirs(target, exist_ok=True)
        probe = os.path.join(target, ".write_test")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
    except Exception:
        target = os.path.join(os.path.dirname(BASE_DIR), "data")
        os.makedirs(target, exist_ok=True)
    return os.path.join(target, "web_edu_privacy_survey.csv")


# ==================== 数学：CRRA 与 VPLP ====================
def crra_u(w, r):
    if abs(r - 1.0) < 1e-8:
        return math.log(w)
    return (w ** (1.0 - r) - 1.0) / (1.0 - r)


# CRRA 系数的可识别区间。区间须覆盖真实极端值：历史 405 份数据里 r 落在
# -12.28 ~ 32.19（第一行就选 A / 最后一行仍选 B 的人），所以取 ±60 留足余量，
# 避免把极端被试截断成 ±10 而改变连续变量（只留 ±60 兜底防止无界）。
R_MIN, R_MAX = -60.0, 60.0


def calc_r(x, y, w):
    """由风险态度 MPL 切换点金额 w 反解 CRRA 系数 r

    说明：原桌面版用 f(r)=0 二分，但当 |r| 较大时 x^(1-r) 会下溢为 0，
    使 f 在远处恒为 0，被误判成根，结果所有被试都返回 25.0。
    这里改为先做符号扫描定位唯一变号区间（f 单调递减），再在该区间内二分，
    并对不可识别的极端选择截断到 [R_MIN, R_MAX]。
    """
    if w is None or w <= 0:
        return 0.0
    expected = 0.75 * x + 0.25 * (x - y)
    if abs(w - expected) < 1e-9:
        return 0.0

    def f(r):
        """u(z)=(z^(1-r)-1)/(1-r) 时，0.75u(x)+0.25u(x-y)-u(w)
        三个 -1/(1-r) 项相互抵消，可等价写成不含 -1 的稳定形式，避免大幅下溢"""
        p = 1.0 - r
        if abs(p) < 1e-12:
            return 0.75 * math.log(x) + 0.25 * math.log(x - y) - math.log(w)
        try:
            return (0.75 * math.exp(p * math.log(x))
                    + 0.25 * math.exp(p * math.log(x - y))
                    - math.exp(p * math.log(w))) / p
        except OverflowError:
            return float("inf")

    n, step = 8000, (R_MAX - R_MIN) / 8000
    f_lo = f(R_MIN)
    prev_r, prev_v = R_MIN, f_lo
    bracket = None
    for i in range(1, n + 1):
        r = R_MIN + step * i
        v = f(r)
        if prev_v > 0 and v <= 0:
            bracket = (prev_r, r)
            break
        prev_r, prev_v = r, v

    if bracket is None:
        # f 单调递减：左端已为负说明根在区间左侧（极度偏好风险），反之为极厌恶风险
        return R_MIN if f_lo < 0 else R_MAX

    lo, hi = bracket
    for _ in range(80):
        mid = (lo + hi) / 2.0
        if f(mid) > 0:
            lo = mid
        else:
            hi = mid
        if hi - lo < 1e-6:
            break
    return (lo + hi) / 2.0


def calc_vplp(x, w, r, p=0.25):
    """由 VPLP 任务切换点金额 w 和风险态度 r 反推 VPLP"""
    if w is None or w <= 0 or x <= 0:
        return None
    try:
        if abs(r - 1.0) < 1e-6:
            inner = (math.log(w) - (1.0 - p) * math.log(x)) / p
            return x - math.exp(inner)
        inner = (w ** (1.0 - r) - (1.0 - p) * x ** (1.0 - r)) / p
        if inner <= 0:
            return None
        return x - inner ** (1.0 / (1.0 - r))
    except Exception:
        return None


def actual_pay(amount):
    return amount / PAY_RATIO


# ==================== 结算 ====================
def settle_cash(cfg, choice_idx):
    amounts = cfg["cash_list"]
    i = random.randrange(len(amounts))
    if i < choice_idx:
        payout = amounts[i]
        detail = f"随机抽中第 {i + 1} 行。\n该行您选择安全方案A，获得 {payout} 元。"
    else:
        if random.random() < 0.75:
            payout = cfg["risk_pay"]
            detail = f"随机抽中第 {i + 1} 行。\n该行您选择风险方案B；未发生损失（75%），获得 {payout} 元。"
        else:
            payout = cfg["risk_pay"] - cfg["loss"]
            detail = f"随机抽中第 {i + 1} 行。\n该行您选择风险方案B；发生损失（25%），获得 {payout} 元。"
    return payout, detail


def settle_privacy(cfg, choice_idx, vplp):
    amounts = cfg["cash_list"]
    i = random.randrange(len(amounts))
    if i < choice_idx:
        payout = amounts[i]
        detail = f"随机抽中第 {i + 1} 行。\n该行您选择安全方案A，获得 {payout} 元。"
    else:
        if random.random() < 0.75:
            payout = cfg["risk_pay"]
            detail = f"随机抽中第 {i + 1} 行。\n该行您选择风险方案B；未发生泄露（75%），获得 {payout} 元。"
        else:
            if vplp is None:
                vplp_used, note = cfg["loss"], "（公式未能正常反推，按该组参考损失值回退结算）"
            else:
                vplp_used, note = vplp, ""
            payout = cfg["risk_pay"] - vplp_used
            detail = (f"随机抽中第 {i + 1} 行。\n该行您选择风险方案B；发生泄露（25%），"
                      f"按您该任务的等价认知推算 VPLP≈{vplp_used:.2f} 元，获得 {payout:.2f} 元。{note}")
    return payout, detail


# ==================== 状态管理 ====================
def init_state():
    ss = st.session_state
    ss.setdefault("stage", "consent")       # consent / instructions / tutorial / practice / task / result / finish
    ss.setdefault("step", 0)
    ss.setdefault("demo", {})
    ss.setdefault("risk_choice", {})
    ss.setdefault("privacy_choice", {})
    ss.setdefault("risk_r", {})
    ss.setdefault("privacy_vplp", {})
    ss.setdefault("total_payout", 0.0)
    ss.setdefault("settlements", [])
    ss.setdefault("result_text", "")
    ss.setdefault("saved", False)
    ss.setdefault("sid", "")
    ss.setdefault("push_status", "")


def reset_all():
    for k in ["stage", "step", "demo", "risk_choice", "privacy_choice", "risk_r",
              "privacy_vplp", "total_payout", "settlements", "result_text", "saved",
              "sid", "push_status"]:
        st.session_state.pop(k, None)
    init_state()


# ==================== 数据写入 ====================
def build_record():
    ss = st.session_state
    detail = " | ".join(f"{n}:{p:.2f}" for n, p, _ in ss.settlements)
    return {
        "时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "被试编号": ss.sid,
        "性别": ss.demo.get("gender", ""),
        "年龄段": ss.demo.get("age", ""),
        "学历": ss.demo.get("edu", ""),
        "收入": ss.demo.get("income", ""),
        "现金风险1_转换行": ss.risk_choice.get("risk1", ""),
        "现金风险2_转换行": ss.risk_choice.get("risk2", ""),
        "现金风险3_转换行": ss.risk_choice.get("risk3", ""),
        "个人基础数据_隐私转换行": ss.privacy_choice.get("personal", ""),
        "奖惩数据_隐私转换行": ss.privacy_choice.get("rewards", ""),
        "学生管理数据_隐私转换行": ss.privacy_choice.get("management", ""),
        "学习数据_隐私转换行": ss.privacy_choice.get("learning", ""),
        "累计结算金额（实验币）": round(ss.total_payout, 2),
        "折算实际支付（元）": round(actual_pay(ss.total_payout), 4),
        "现金风险1_r": round(ss.risk_r.get("risk1", 0.0), 4),
        "现金风险2_r": round(ss.risk_r.get("risk2", 0.0), 4),
        "现金风险3_r": round(ss.risk_r.get("risk3", 0.0), 4),
        "个人基础数据_VPLP": _fmt(ss.privacy_vplp.get("personal")),
        "奖惩数据_VPLP": _fmt(ss.privacy_vplp.get("rewards")),
        "学生管理数据_VPLP": _fmt(ss.privacy_vplp.get("management")),
        "学习数据_VPLP": _fmt(ss.privacy_vplp.get("learning")),
        "结算明细": detail,
    }


def _fmt(v):
    return "" if v is None else round(v, 4)


def save_local(record):
    path = csv_path()
    first = not os.path.exists(path)
    df = pd.DataFrame([record], columns=CSV_COLUMNS)
    df.to_csv(path, mode="a", header=first, index=False, encoding="utf-8-sig")
    return path


def _sb_conf():
    """返回 (base_url, key, table)；未配置时 base_url 为空串"""
    sb_url = secret_get("supabase", "url").strip()
    base = sb_url.rstrip("/")
    if base.endswith("/rest/v1"):
        base = base[: -len("/rest/v1")]
    return base, secret_get("supabase", "key").strip(), (secret_get("supabase", "table", "responses").strip() or "responses")


@st.cache_data(ttl=60, show_spinner=False)
def fetch_remote():
    """从 Supabase 读回全部答卷，用于容器重启后恢复数据"""
    base, key, table = _sb_conf()
    if not (base and key):
        return None, "未配置在线数据库"
    try:
        r = requests.get(
            f"{base}/rest/v1/{table}",
            params={"select": "*", "order": "时间.asc"},
            headers={"apikey": key, "Authorization": f"Bearer {key}",
                     "Prefer": "count=exact"},
            timeout=20)
        if r.status_code != 200:
            return None, f"读取失败({r.status_code}): {r.text[:150]}"
        rows = r.json()
        return pd.DataFrame(rows, columns=[c for c in CSV_COLUMNS if rows and c in rows[0]] or None), f"云端共 {len(rows)} 条"
    except Exception as e:
        return None, f"读取失败: {e}"


def save_remote(record):
    """可选：推送到 Supabase 或 Google 表格（Apps Script Web App）"""
    msgs = []
    sb_url = secret_get("supabase", "url").strip()
    sb_key = secret_get("supabase", "key").strip()
    sb_table = secret_get("supabase", "table", "responses").strip() or "responses"
    if sb_url and sb_key:
        # 兼容直接粘贴 .../rest/v1/ 结尾的地址，统一还原成项目根地址
        base = sb_url.rstrip("/")
        if base.endswith("/rest/v1"):
            base = base[: -len("/rest/v1")]
        try:
            r = requests.post(
                f"{base}/rest/v1/{sb_table}",
                headers={"apikey": sb_key, "Authorization": f"Bearer {sb_key}",
                         "Content-Type": "application/json", "Prefer": "return=minimal"},
                json=record, timeout=15)
            if r.status_code in (200, 201, 204):
                msgs.append("Supabase: 已写入")
            else:
                msgs.append(f"Supabase 失败({r.status_code}): {r.text[:200]}")
        except Exception as e:
            msgs.append(f"Supabase 失败: {e}")

    hook = secret_get("gsheet", "webhook_url")
    if hook:
        try:
            r = requests.post(hook, json=record, timeout=15)
            msgs.append(f"Google 表格: {r.status_code}")
        except Exception as e:
            msgs.append(f"Google 表格失败: {e}")

    return " / ".join(msgs) if msgs else "未配置在线存储（仅保存服务器 CSV）"


def load_data():
    path = csv_path()
    if not os.path.exists(path):
        return pd.DataFrame(columns=CSV_COLUMNS)
    try:
        return pd.read_csv(path, encoding="utf-8-sig")
    except Exception:
        return pd.DataFrame(columns=CSV_COLUMNS)


# ==================== 页面：同意书 + 人口统计 ====================
DEMO_QUESTIONS = [
    ("gender", "1. 您的性别", ["男", "女"]),
    ("age", "2. 您的年龄段", ["18~24", "25~30", "31~40", "41~50", "51~60", "61及以上"]),
    ("edu", "3. 您的最高学历", ["初中及以下", "高中/中专/技校", "大专", "本科", "硕士及以上"]),
    ("income", "4. 您的收入", ["无独立收入", "3000元以下", "3000~5000元", "5000~8000元",
                               "8000~12000元", "12000~20000元", "20000元以上"]),
]


def page_consent():
    st.markdown("## 知情同意与基本信息")
    st.markdown(
        "尊敬的参与者：\n\n"
        "感谢您参与本次研究。本研究旨在了解个人对教育数据隐私的价值认知。"
        "问卷采用匿名方式，所有数据仅用于学术分析，不会泄露您的个人身份信息。\n\n"
        "您有权随时退出，退出不会对您产生任何影响。完成问卷约需 10–15 分钟。\n"
        "如果您清楚上述内容并同意参与，请填写以下基本信息并点击“下一步”继续。"
    )
    st.divider()

    demo = {}
    for key, q, opts in DEMO_QUESTIONS:
        demo[key] = st.radio(q, opts, index=None, horizontal=True, key=f"demo_{key}")
        st.write("")

    if st.button("下一步", type="primary", width="stretch"):
        missing = [q for k, q, _ in DEMO_QUESTIONS if not demo.get(k)]
        if missing:
            st.error("请先选择：" + "、".join(missing))
        else:
            st.session_state.demo = demo
            st.session_state.stage = "instructions"
            st.rerun()


# ==================== 页面：注意事项 ====================
def page_instructions():
    st.markdown("## 注意事项")
    st.markdown(
        "1. **独立决策**：7 组任务相互独立，请针对当前任务独立判断，不要复用之前任务的选择习惯。\n"
        "2. **认真权衡**：请想象方案描述的收益与隐私提交结果为真实发生的事件，审慎做出选择。\n"
        "3. **退出权**：您可以在实验任何阶段自愿退出实验。\n"
        "4. **隐私承诺**：所有提交的教育数据仅用于学术研究，匿名存储，不向第三方泄露。\n\n"
        "接下来您将完成多组决策任务。每组任务会给您两个选项：\n"
        "- **选项 A（安全方案）**：直接拿到一笔固定数额的钱，没有不确定性；\n"
        "- **选项 B（风险方案）**：获得一笔较高金额，但同时存在 25% 概率的损失（或隐私泄露）风险。\n\n"
        "**您的最优策略是如实报告自己的真实偏好。**\n\n"
        "如果您故意高估确定性等价：当随机金额落在真实偏好和虚报数值之间时，您本可以拿到确定金额，却被追求风险方案；\n"
        "如果您故意低估确定性等价：当随机金额落在虚报数值和真实偏好之间时，您本可以选择风险方案，却只能拿到较低的确定金额。\n"
        "虚报偏好会带来潜在不利结果，真实表达您的偏好是最优选择。\n\n"
        f"**【结算方式】** 每个任务提交后，系统会从该任务中随机抽取一行结算。"
        f"全部任务完成后，累计实验金额按 {PAY_RATIO}:1 折算为实际支付。\n\n"
        "**【填表规则要求】**\n"
        "1. 请您逐行独立判断，选出该行您真正更想要的选项，不要跳行或随意作答。\n"
        "2. 随着确定金额逐行下降，您的偏好应当只发生一次转变（从偏好左侧的安全方案，转为偏好右侧的风险方案）。\n"
        "3. 每一行都可能成为最终真正兑现的那一行，因此请认真对待每一行。"
    )
    if st.button("下一步：操作教学", type="primary", width="stretch"):
        st.session_state.stage = "tutorial"
        st.rerun()


# ==================== 页面：操作教学 ====================
TUTORIAL_HTML = """
<div style="border:1px solid #d0d7de;border-radius:8px;overflow:hidden;margin:10px 0 4px;">
<table style="width:100%;border-collapse:collapse;font-size:14px;">
  <thead>
    <tr style="background:#f3f4f6;">
      <th style="padding:8px;border-bottom:1px solid #d0d7de;width:52px;">行号</th>
      <th style="padding:8px;border-bottom:1px solid #d0d7de;">安全方案A</th>
      <th style="padding:8px;border-bottom:1px solid #d0d7de;width:110px;">您的选择</th>
      <th style="padding:8px;border-bottom:1px solid #d0d7de;">风险方案B</th>
    </tr>
  </thead>
  <tbody>
    <tr style="background:#e6f4ea;"><td style="padding:7px;text-align:center;">1</td><td style="padding:7px;text-align:center;">获得 100 元</td><td style="padding:7px;text-align:center;">✅ 安全A</td><td style="padding:7px;text-align:center;color:#666;">获得 100 元，25% 概率损失 50 元</td></tr>
    <tr style="background:#e6f4ea;"><td style="padding:7px;text-align:center;">2</td><td style="padding:7px;text-align:center;">获得 90 元</td><td style="padding:7px;text-align:center;">✅ 安全A</td><td style="padding:7px;text-align:center;color:#666;">获得 100 元，25% 概率损失 50 元</td></tr>
    <tr style="background:#e6f4ea;"><td style="padding:7px;text-align:center;">3</td><td style="padding:7px;text-align:center;">获得 80 元</td><td style="padding:7px;text-align:center;">✅ 安全A</td><td style="padding:7px;text-align:center;color:#666;">获得 100 元，25% 概率损失 50 元</td></tr>
    <tr style="background:#d4edda;font-weight:600;"><td style="padding:7px;text-align:center;">4</td><td style="padding:7px;text-align:center;">获得 70 元</td><td style="padding:7px;text-align:center;">👈 转变点</td><td style="padding:7px;text-align:center;color:#666;font-weight:400;">获得 100 元，25% 概率损失 50 元</td></tr>
    <tr style="background:#fdecea;"><td style="padding:7px;text-align:center;">5</td><td style="padding:7px;text-align:center;">获得 60 元</td><td style="padding:7px;text-align:center;">❌ 风险B</td><td style="padding:7px;text-align:center;color:#666;">获得 100 元，25% 概率损失 50 元</td></tr>
    <tr style="background:#fdecea;"><td style="padding:7px;text-align:center;">6</td><td style="padding:7px;text-align:center;">获得 50 元</td><td style="padding:7px;text-align:center;">❌ 风险B</td><td style="padding:7px;text-align:center;color:#666;">获得 100 元，25% 概率损失 50 元</td></tr>
    <tr style="background:#fdecea;"><td style="padding:7px;text-align:center;">7</td><td style="padding:7px;text-align:center;">获得 40 元</td><td style="padding:7px;text-align:center;">❌ 风险B</td><td style="padding:7px;text-align:center;color:#666;">获得 100 元，25% 概率损失 50 元</td></tr>
  </tbody>
</table>
</div>
"""


def page_tutorial():
    st.markdown("## 操作教学")
    st.markdown(
        "在接下来的每个任务中，您会看到一张表格，每一行都有两个选项：\n\n"
        "- **安全方案A**：直接获得一笔固定金额。从上到下，金额逐渐减少。\n"
        "- **风险方案B**：获得一笔较高的金额，但有 25% 的概率发生损失"
        "（在风险态度任务中）或泄露您的隐私数据（在隐私价值任务中）。\n\n"
        "**填表方法：您只需在表格中点击“您的偏好发生转变”的那一行。**\n\n"
        "- 该行以及该行以上：您选择 **安全方案A**\n"
        "- 该行以下：您选择 **风险方案B**\n\n"
        "由于安全金额从上到下逐渐减少，您的偏好会逐渐从“喜欢安全”转变为“愿意冒险”，"
        "因此只需点击发生转变的那一行即可。\n\n"
        "下面是一个示例（**绿色行**即为点击的转变点）："
    )
    st.markdown(TUTORIAL_HTML, unsafe_allow_html=True)
    st.markdown(
        "**示例说明**：该参与者点击了第 4 行作为转变点。\n\n"
        "- → 第 1~4 行：选择安全方案A（其中第 4 行本身也算 A）\n"
        "- → 第 5~7 行：选择风险方案B\n\n"
        "接下来是一个**不计分、不影响报酬**的练习，用于确认您已掌握填表方法。"
    )
    if st.button("开始练习", type="primary", width="stretch"):
        st.session_state.stage = "practice"
        st.rerun()


# ==================== 页面：练习 ====================
PRACTICE_AMOUNTS = [100, 90, 80, 70, 60, 50, 40]
PRACTICE_B = "获得 100 元，25% 概率损失 50 元"


def mpl_picker(amounts, b_texts, key):
    """多级价格表：表格点选 + 下拉框双通道，返回选中行下标或 None"""
    table = pd.DataFrame({
        "行号": list(range(1, len(amounts) + 1)),
        "安全方案A": [f"获得 {a} 元" for a in amounts],
        "风险方案B": b_texts,
    })
    event = st.dataframe(
        table, hide_index=True, width="stretch",
        height=min(420, 40 + 35 * len(amounts)),
        on_select="rerun", selection_mode="single-row", key=f"mpl_{key}",
    )
    picked = event.selection.rows[0] if event.selection.rows else None
    sel = st.selectbox(
        "或在此直接选择转变行（手机端点不动表格时用这个）",
        list(range(1, len(amounts) + 1)), index=None, key=f"sel_{key}",
        placeholder="点击表格 或 在此选择第几行",
    )
    if sel:
        picked = sel - 1
    return picked


def page_practice():
    st.markdown("### 练习：试一试填转换点")
    st.caption("这是虚拟表格，不计分、不影响正式报酬，请放心练习。先点下面表格的一行，看看系统怎么理解您的选择。")
    st.markdown(
        "- **安全方案A**：获得固定金额；\n"
        f"- **风险方案B**：{PRACTICE_B}。"
    )
    picked = mpl_picker(PRACTICE_AMOUNTS, [PRACTICE_B] * len(PRACTICE_AMOUNTS), "practice")

    if picked is None:
        st.info("还没选择。请在表格里点一行，或用下方下拉框选择第几行。")
    else:
        total = len(PRACTICE_AMOUNTS)
        a_part = f"第 1~{picked + 1} 行"
        b_part = "（无，全部为安全方案A）" if picked == total - 1 else f"第 {picked + 2}~{total} 行"
        st.success(
            f"您点击了第 **{picked + 1}** 行作为转变点。\n\n"
            f"- → **{a_part}**：将被视为选择【安全方案A】\n"
            f"- → **{b_part}**：将被视为选择【风险方案B】\n\n"
            "如果这与您的真实偏好一致，说明您已掌握填表方法。"
            "如需重新练习，直接点另一行即可；确认无误后点下面的按钮开始正式任务。"
        )

    if st.button("进入正式实验", type="primary", width="stretch"):
        st.session_state.stage = "task"
        st.session_state.step = 0
        st.rerun()


# ==================== 页面：任务 ====================
def task_meta(kind, idx):
    """返回 (标题, 说明, 选项B文案生成器, 金额列表, 配置)"""
    if kind == "cash":
        cfg = RISK_BANK[idx]
        title = f"第 {idx + 1} 组 / 共 3 组 · 风险态度实验"
        desc = ("请在下方表格中，点击您发生偏好转变的那一行（该行及上方视为选择安全方案A，其下方视为选择风险方案B）。\n\n"
                f"- **安全方案A**：获得固定金额；\n"
                f"- **风险方案B**：获得 {cfg['risk_pay']} 元，同时有 25% 概率损失 {cfg['loss']} 元。")
        b_fn = lambda amt: f"获得 {cfg['risk_pay']} 元，25% 概率损失 {cfg['loss']} 元"
        return title, desc, b_fn, cfg["cash_list"], cfg

    p = PRIVACY_LIST[idx]
    cfg = RISK_BANK[p["risk_idx"]]
    title = f"隐私价值评估：{p['title']}"
    desc = (f"**【{p['title']}】包含**：{p['desc']}\n\n"
            "请在下方表格中，点击您发生偏好转变的那一行（该行及上方视为选择安全方案A，其下方视为选择风险方案B）。\n\n"
            f"- **安全方案A**：获得固定金额；\n"
            f"- **风险方案B**：获得 {cfg['risk_pay']} 元，同时有 25% 概率泄露您的{p['title']}。")
    b_fn = lambda amt: f"获得 {cfg['risk_pay']} 元，25% 概率泄露{p['title']}"
    return title, desc, b_fn, cfg["cash_list"], cfg


def page_task():
    step = st.session_state.step
    kind, idx = TASK_SEQ[step]
    title, desc, b_fn, amounts, cfg = task_meta(kind, idx)

    st.progress(step / len(TASK_SEQ), text=f"进度 {step + 1} / {len(TASK_SEQ)}")
    st.markdown(f"### {title}")
    st.markdown(desc)
    st.caption("点选表格中的任意一行即可；手机上如果点不动表格，用表格下方的下拉框选择。")

    picked = mpl_picker(amounts, [b_fn(a) for a in amounts], str(step))

    if picked is not None:
        st.info(f"当前选择：第 **{picked + 1}** 行 —— 该行及上方选 A（安全），其下方选 B（风险）。"
                f"即切换点金额为 {amounts[picked]} 元。")

    if st.button("提交本组选择", type="primary", width="stretch"):
        if picked is None:
            st.warning("请先在表格中点击一行，或使用下拉框选择转换行。")
            return
        commit_task(kind, idx, picked, cfg)
        st.session_state.stage = "result"
        st.rerun()


def commit_task(kind, idx, choice_idx, cfg):
    ss = st.session_state
    if kind == "cash":
        ss.risk_choice[cfg["name"]] = choice_idx
        w = cfg["cash_list"][choice_idx]
        r = calc_r(cfg["risk_pay"], cfg["loss"], w)
        ss.risk_r[cfg["name"]] = r
        payout, detail = settle_cash(cfg, choice_idx)
        task_name = f"现金风险-{cfg['name']}"
    else:
        p = PRIVACY_LIST[idx]
        ss.privacy_choice[p["key"]] = choice_idx
        w = cfg["cash_list"][choice_idx]
        r = ss.risk_r.get(cfg["name"], 0.0)
        vplp = calc_vplp(cfg["risk_pay"], w, r, p=0.25)
        ss.privacy_vplp[p["key"]] = vplp
        payout, detail = settle_privacy(cfg, choice_idx, vplp)
        task_name = f"隐私VPLP-{p['title']}"

    ss.total_payout += payout
    ss.settlements.append((task_name, payout, detail))
    ss.result_text = (
        f"### 本组结算结果\n\n{detail}\n\n"
        f"- 本次结算金额：**{payout:.2f} 元**（实验币）\n"
        f"- 本次实际支付：**{actual_pay(payout):.4f} 元**\n"
        f"- 累计结算金额：**{ss.total_payout:.2f} 元**（实验币）\n"
        f"- 累计实际支付：**{actual_pay(ss.total_payout):.4f} 元**\n\n"
        f"（全部任务完成后按 {PAY_RATIO}:1 折算结算）"
    )


# ==================== 页面：单组结算结果 ====================
def page_result():
    step = st.session_state.step
    st.progress((step + 1) / len(TASK_SEQ), text=f"进度 {step + 1} / {len(TASK_SEQ)}")
    st.success("提交成功，本组结果已随机抽取并结算。")
    st.markdown(st.session_state.result_text)

    if step + 1 < len(TASK_SEQ):
        label = "进入下一组任务"
    else:
        label = "完成全部任务，查看总结果"

    if st.button(label, type="primary", width="stretch"):
        st.session_state.step += 1
        st.session_state.stage = "task" if st.session_state.step < len(TASK_SEQ) else "finish"
        st.rerun()


# ==================== 页面：结束 & 保存 ====================
def page_finish():
    ss = st.session_state
    st.progress(1.0, text=f"进度 {len(TASK_SEQ)} / {len(TASK_SEQ)}")
    st.markdown("## 调查完成")

    detail_lines = "\n".join(f"- {name}：{payout:.2f} 元（实验币）" for name, payout, _ in ss.settlements)
    st.markdown(
        "感谢您参与本次教育数据隐私价值认知调查！\n\n"
        "您已经完成全部风险态度实验与隐私价值评估任务。\n\n"
        f"- 累计结算金额：**{ss.total_payout:.2f} 元**（实验币）\n"
        f"- 按 {PAY_RATIO}:1 折算实际支付：**{actual_pay(ss.total_payout):.4f} 元**\n\n"
        f"**任务结算明细**\n{detail_lines}"
    )

    if not ss.saved:
        if st.button("提交并保存我的数据", type="primary", width="stretch"):
            ts = time.strftime("%Y%m%d%H%M%S")
            ss.sid = f"{ts}_{random.randint(1000, 9999)}"
            record = build_record()
            try:
                path = save_local(record)
                local_msg = f"已写入服务器数据文件：{os.path.basename(path)}"
            except Exception as e:
                local_msg = f"服务器本地保存失败：{e}"
            ss.push_status = save_remote(record)
            ss.saved = True
            ss.save_msg = local_msg
            st.rerun()
    else:
        st.success("数据已保存，感谢您的参与！")
        st.caption(f"被试编号：{st.session_state.sid}")
        st.caption(f"存储状态：{getattr(ss, 'save_msg', '')}｜{ss.push_status}")
        st.download_button(
            "下载我的作答记录（CSV）",
            data=pd.DataFrame([build_record()], columns=CSV_COLUMNS)
                    .to_csv(index=False).encode("utf-8-sig"),
            file_name=f"my_response_{st.session_state.sid}.csv",
            mime="text/csv",
        )
        if st.button("我是下一位参与者（重新开始）", width="stretch"):
            reset_all()
            st.rerun()


# ==================== 侧边栏：研究者入口 ====================
def sidebar_admin():
    with st.sidebar:
        st.markdown("### 研究者入口")
        st.caption("受访者无需理会这里，可直接关闭侧边栏。")
        pw = st.text_input("管理密码", type="password", key="admin_pw")
        if pw and pw == ADMIN_PW:
            df = load_data()
            st.success(f"当前已收集 {len(df)} 份")
            if len(df):
                st.dataframe(df.tail(20), hide_index=True, width="stretch")
                st.download_button(
                    "下载全部数据（CSV）",
                    df.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"vplp_all_{datetime.now():%Y%m%d_%H%M}.csv",
                    mime="text/csv", width="stretch",
                )
                try:
                    import io
                    buf = io.BytesIO()
                    with pd.ExcelWriter(buf, engine="openpyxl") as w:
                        df.to_excel(w, index=False)
                    st.download_button(
                        "下载全部数据（Excel）", buf.getvalue(),
                        file_name=f"vplp_all_{datetime.now():%Y%m%d_%H%M}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch",
                    )
                except Exception as e:
                    st.caption(f"Excel 导出不可用：{e}")
            else:
                st.info("暂无数据")
            st.caption(f"数据文件：{csv_path()}")

            st.divider()
            st.markdown("**云端数据库（永久保存）**")
            rdf, rmsg = fetch_remote()
            if rdf is None:
                st.caption(rmsg)
            else:
                st.caption(rmsg)
                if len(rdf):
                    st.download_button(
                        "从云端下载全部数据（CSV）",
                        rdf.to_csv(index=False).encode("utf-8-sig"),
                        file_name=f"vplp_cloud_{datetime.now():%Y%m%d_%H%M}.csv",
                        mime="text/csv", width="stretch",
                    )
                else:
                    st.caption("云端暂无数据")
        elif pw:
            st.error("密码不正确")


# ==================== 主入口 ====================
def main():
    st.set_page_config(page_title="教育数据隐私价值认知调查", page_icon="🔒", layout="wide")
    st.markdown(
        """
        <style>
        .block-container {padding-top: 2.2rem; max-width: 1080px;}
        [data-testid="stSidebarNav"] {display: none;}
        footer {visibility: hidden;}
        </style>
        """,
        unsafe_allow_html=True,
    )
    init_state()
    sidebar_admin()

    stage = st.session_state.stage
    if stage == "consent":
        page_consent()
    elif stage == "instructions":
        page_instructions()
    elif stage == "tutorial":
        page_tutorial()
    elif stage == "practice":
        page_practice()
    elif stage == "task":
        if st.session_state.step >= len(TASK_SEQ):
            st.session_state.stage = "finish"
            st.rerun()
        else:
            page_task()
    elif stage == "result":
        page_result()
    else:
        page_finish()


if __name__ == "__main__":
    main()
